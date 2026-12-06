"""Queue/lease regressions on invented files; never starts Word or EndNote."""
from contextlib import ExitStack
import io
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
import uuid
from unittest.mock import MagicMock, patch

SCRIPTS = Path(__file__).resolve().parents[1] / "skills/endnote-cwyw/scripts"
sys.path.insert(0, str(SCRIPTS))
import native_jobs as jobs_module
import native_session as session
import format_cwyw as formatter


class FakeMutex:
    abandoned = False

    def __init__(self, **kwargs):
        self.held = False

    def __enter__(self):
        self.held = True
        return self

    def __exit__(self, *_):
        self.held = False


class NativeJobTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.env = patch.dict(os.environ, {"ENDNOTE_CWYW_STATE_DIR": str(self.root / "state")})
        self.env.start()
        self.addCleanup(self.env.stop)
        self.desktop = patch.object(jobs_module, "desktop_state", return_value={"processes": [], "windows": []})
        self.desktop.start()
        self.addCleanup(self.desktop.stop)
        self.source, self.library = self.root / "input.docx", self.root / "test.enl"
        self.source.write_bytes(b"invented source")
        self.library.write_bytes(b"invented enl")
        self.database = self.library.with_suffix(".Data") / "sdb/sdb.eni"
        self.database.parent.mkdir(parents=True)
        self.database.write_bytes(b"invented database")
        self.parameters = {"input": str(self.source), "enl": str(self.library), "output": str(self.root / "result.docx")}
        self.jobs = jobs_module.Jobs()

    def test_persistent_idempotent_submission_and_cancellation(self):
        job = self.jobs.submit(self.parameters)
        again = jobs_module.Jobs().submit(self.parameters)
        self.assertEqual(job["id"], again["id"])
        self.assertEqual(self.jobs.cancel(job["id"])["state"], "cancelled")
        self.assertFalse(self.jobs.run_one())

    def test_changed_queued_library_never_starts_native_process(self):
        job = self.jobs.submit(self.parameters)
        self.database.write_bytes(b"changed")
        with patch.object(jobs_module.subprocess, "Popen") as start:
            self.jobs.run_one()
        start.assert_not_called()
        self.assertEqual(self.jobs.status(job["id"])["state"], "failed_preflight")

    def test_pending_native_review_stops_the_next_job(self):
        first = self.jobs.submit(self.parameters)
        second = self.jobs.submit({**self.parameters, "output": str(self.root / "second.docx")})
        self.jobs.update(first["id"], "needs_attention", {"child_pid": 123})
        self.assertFalse(self.jobs.run_one())
        self.assertEqual(self.jobs.status(second["id"])["state"], "queued")
        self.assertIn("no process", self.jobs.cancel(first["id"])["cancel_notice"])

    def test_runner_identity_prevents_review_racing_startup(self):
        job = self.jobs.submit(self.parameters)
        self.jobs.update(job["id"], "running", {"worker_pid": 41})
        with patch.object(jobs_module, "NativeMutex", FakeMutex), patch.object(jobs_module, "process_alive", return_value=True):
            with self.assertRaisesRegex(RuntimeError, "queue runner"):
                self.jobs.resolve("Checked copied document and native process outcome")
        self.assertEqual(self.jobs.status(job["id"])["state"], "running")

    def test_missing_child_identity_cannot_be_cleared(self):
        job = self.jobs.submit(self.parameters)
        self.jobs.update(job["id"], "needs_attention", {})
        with patch.object(jobs_module, "NativeMutex", FakeMutex):
            with self.assertRaisesRegex(RuntimeError, "no verified child"):
                self.jobs.resolve("Checked copied document and native process outcome")

    def test_completed_review_is_recorded_without_requeue(self):
        job = self.jobs.submit(self.parameters)
        self.jobs.update(job["id"], "needs_attention", {"child_pid": 41})
        with patch.object(jobs_module, "NativeMutex", FakeMutex), patch.object(jobs_module, "process_alive", return_value=False):
            self.jobs.resolve("Verified output absent, sample unchanged, processes closed")
        self.assertEqual(self.jobs.status(job["id"])["state"], "reviewed")
        self.assertFalse(self.jobs.run_one())
        self.assertEqual(len(list((self.root / "state").glob("review-*.json"))), 1)

    def test_direct_native_owner_blocks_clearance_even_with_no_jobs(self):
        receipt = self.root / "state/desktop-operation.json"
        receipt.write_text(json.dumps({"state": "needs_attention", "pid": 41}), encoding="utf-8")
        with patch.object(jobs_module, "NativeMutex", FakeMutex), patch.object(jobs_module, "process_alive", return_value=True):
            with self.assertRaisesRegex(RuntimeError, "operation owner"):
                self.jobs.resolve("Checked output and closed native application windows")
        self.assertEqual(json.loads(receipt.read_text())["state"], "needs_attention")

    def test_success_requires_receipt_and_delivered_hash(self):
        job = self.jobs.submit(self.parameters)

        def child(command, **kwargs):
            self.assertIn("--expected-library-sha256", command)
            self.assertIn("--expected-database-sha256", command)
            Path(self.parameters["output"]).write_bytes(b"native output")
            report = Path(command[command.index("--report") + 1])
            report.write_text(json.dumps({"status": "PASS", "output_sha256": "wrong"}), encoding="utf-8")
            return MagicMock(pid=41, returncode=0, poll=lambda: 0)

        with patch.object(jobs_module.subprocess, "Popen", side_effect=child):
            self.jobs.run_one()
        self.assertEqual(self.jobs.status(job["id"])["state"], "needs_attention")
        self.assertEqual(self.jobs.status(job["id"])["detail"]["child_pid"], 41)

    def test_unknown_parameter_and_output_reuse_are_rejected(self):
        with self.assertRaises(ValueError):
            self.jobs.submit({**self.parameters, "shell": "anything"})
        Path(self.parameters["output"]).touch()
        with self.assertRaises(FileExistsError):
            self.jobs.submit(self.parameters)

    def test_abandoned_lease_stays_blocked_on_second_attempt(self):
        with patch.object(session, "NativeMutex", FakeMutex), patch.object(FakeMutex, "abandoned", True):
            with self.assertRaises(RuntimeError):
                session.NativeLease("format").acquire()
        with patch.object(session, "NativeMutex", FakeMutex):
            with self.assertRaises(RuntimeError):
                session.NativeLease("format").acquire()
        receipt = json.loads((self.root / "state/desktop-operation.json").read_text())
        self.assertEqual(receipt["state"], "needs_attention")

    def test_unknown_receipt_and_reentrant_acquire_fail_closed(self):
        path = self.root / "state/desktop-operation.json"
        path.write_text("{}", encoding="utf-8")
        with patch.object(session, "NativeMutex", FakeMutex):
            with self.assertRaises(RuntimeError):
                session.NativeLease("format").acquire()
            path.unlink()
            lease = session.NativeLease("format")
            lease.acquire()
            lock = lease.lock
            with self.assertRaises(RuntimeError):
                lease.acquire()
            self.assertTrue(lock.held)
            lease.finish(True)
            self.assertFalse(lock.held)

    def test_failed_receipt_write_releases_lock_and_leaves_running_evidence(self):
        with patch.object(session, "NativeMutex", FakeMutex):
            lease = session.NativeLease("format")
            lease.acquire()
            lock = lease.lock
            with patch.object(session, "write_json", side_effect=OSError("disk full")):
                with self.assertRaises(OSError):
                    lease.finish(True)
            self.assertFalse(lock.held)
            receipt = json.loads((self.root / "state/desktop-operation.json").read_text())
            self.assertEqual(receipt["state"], "running")

    def test_state_cannot_be_saved_in_library_data(self):
        with patch.dict(os.environ, {"ENDNOTE_CWYW_STATE_DIR": str(self.library.with_suffix(".Data") / "state")}):
            with self.assertRaises(ValueError):
                session.state_root()

    def test_layout_change_preserves_native_payload_and_escapes_style(self):
        variable = MagicMock(Value="<Layout><Style>Nature</Style><Other>keep</Other></Layout>")
        doc = MagicMock()
        doc.Variables.return_value = variable
        self.assertTrue(formatter.set_existing_layout_style(doc, "A & B"))
        self.assertEqual(variable.Value, "<Layout><Style>A &amp; B</Style><Other>keep</Other></Layout>")
        self.assertEqual(formatter.document_style(doc), "A & B")
        doc.Variables.side_effect = RuntimeError("no layout")
        self.assertFalse(formatter.set_existing_layout_style(doc, "Nature"))

    def test_control_timeout_is_not_retried_and_keeps_output_buffer_alive(self):
        api = MagicMock()
        api.SendMessageTimeoutW.return_value = 0
        buffer = object()
        before = len(formatter._TIMED_OUT_CONTROL_BUFFERS)
        with patch.object(formatter.ctypes, "WinDLL", return_value=api):
            with self.assertRaisesRegex(RuntimeError, "do not resend"):
                formatter.send_control_message(100, formatter.CB_GETLBTEXT, keepalive=buffer)
        self.assertEqual(api.SendMessageTimeoutW.call_count, 1)
        self.assertIs(formatter._TIMED_OUT_CONTROL_BUFFERS[before], buffer)
        formatter._TIMED_OUT_CONTROL_BUFFERS.pop()

    def test_invalid_control_length_stops_before_allocating_a_text_buffer(self):
        with patch.object(formatter, "send_control_message", side_effect=[1, 0, -1]) as send:
            with self.assertRaisesRegex(RuntimeError, "label length"):
                formatter.combo_items(100, MagicMock())
        self.assertEqual(send.call_count, 3)

    def test_mcp_lifecycle_has_only_json_output_and_durable_jobs(self):
        requests = [{"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {"protocolVersion": "2025-06-18"}}, {"jsonrpc": "2.0", "method": "notifications/initialized"}, {"jsonrpc": "2.0", "id": 2, "method": "tools/list"}, {"jsonrpc": "2.0", "id": 3, "method": "tools/call", "params": {"name": "endnote_job_status", "arguments": {}}}]
        completed = subprocess.run([sys.executable, "-B", "-X", "utf8", str(SCRIPTS / "native_jobs.py"), "serve"], input="\n".join(json.dumps(r) for r in requests) + "\n", capture_output=True, text=True, timeout=15, check=True)
        replies = [json.loads(line) for line in completed.stdout.splitlines()]
        self.assertEqual([r["id"] for r in replies], [1, 2, 3])
        self.assertEqual(len(replies[1]["result"]["tools"]), 5)

    @unittest.skipUnless(sys.platform == "win32", "real Windows kernel mutex")
    def test_real_mutex_serializes_two_python_processes(self):
        name = "Local\\EndNoteCWYWTest-" + uuid.uuid4().hex
        with patch.object(session, "MUTEX_NAME", name), session.NativeMutex(timeout=1):
            code = "import sys; sys.path.insert(0, sys.argv[1]); import native_session as s; s.MUTEX_NAME=sys.argv[2]; lock=s.NativeMutex(timeout=.2); lock.__enter__()"
            completed = subprocess.run([sys.executable, "-B", "-X", "utf8", "-c", code, str(SCRIPTS), name], capture_output=True, text=True, timeout=10)
            self.assertNotEqual(completed.returncode, 0)
            self.assertIn("Another CWYW operation", completed.stderr)


if __name__ == "__main__":
    unittest.main()
