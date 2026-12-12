"""Queue/lease regressions on invented files; never starts Word or EndNote."""
from contextlib import ExitStack, redirect_stderr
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

    def test_startup_without_child_requires_explicit_review_of_exact_job(self):
        job = self.jobs.submit(self.parameters)
        self.jobs.update(job["id"], "running", {"worker_pid": 41})
        with patch.object(jobs_module, "NativeMutex", FakeMutex), patch.object(jobs_module, "process_alive", return_value=False):
            with self.assertRaisesRegex(RuntimeError, "explicitly name"):
                self.jobs.resolve("Inspected stopped host, absent output and closed Office", ["another-job"])
            result = self.jobs.resolve("Inspected stopped host, absent output and closed Office", [job["id"]])
        self.assertEqual(result["startup_review_job_ids"], [job["id"]])
        self.assertEqual(self.jobs.status(job["id"])["state"], "reviewed")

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
        with (patch.object(formatter.ctypes, "WinDLL", return_value=api, create=True),
              patch.object(formatter.ctypes, "set_last_error", create=True),
              patch.object(formatter.ctypes, "get_last_error", return_value=1460, create=True)):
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
        self.assertEqual(len(replies[1]["result"]["tools"]), 6)
        self.assertIn("endnote_submit_import", {tool["name"] for tool in replies[1]["result"]["tools"]})

    @unittest.skipUnless(sys.platform == "win32", "real Windows kernel mutex")
    def test_real_mutex_serializes_two_python_processes(self):
        name = "Local\\EndNoteCWYWTest-" + uuid.uuid4().hex
        with patch.object(session, "MUTEX_NAME", name), session.NativeMutex(timeout=1):
            code = "import sys; sys.path.insert(0, sys.argv[1]); import native_session as s; s.MUTEX_NAME=sys.argv[2]; lock=s.NativeMutex(timeout=.2); lock.__enter__()"
            completed = subprocess.run([sys.executable, "-B", "-X", "utf8", "-c", code, str(SCRIPTS), name], capture_output=True, text=True, timeout=10)
            self.assertNotEqual(completed.returncode, 0)
            self.assertIn("Another CWYW operation", completed.stderr)


class QueuedImportTests(unittest.TestCase):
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
        self.config = self.root / "project.json"
        self.manifest = self.root / "batch/manifest.json"
        self.manifest.parent.mkdir()
        self.config.write_text("{}", encoding="utf-8")
        self.manifest.write_text("{}", encoding="utf-8")
        self.parameters = {
            "project_config": str(self.config),
            "manifest": str(self.manifest),
            "output_dir": str(self.root / "candidate"),
        }
        self.jobs = jobs_module.Jobs()

    def freeze(self, parameters):
        import hashlib
        params = dict(parameters)
        params.setdefault("timeout", 300)
        enl_sha = hashlib.sha256(b"canonical source enl").hexdigest()
        db_sha = hashlib.sha256(b"canonical source database").hexdigest()
        return {
            "kind": "import",
            "parameters": params,
            "plan": {
                "receipt_sha256": "frozen-plan",
                "source": {"enl_sha256": enl_sha, "database_sha256": db_sha},
                "new_unique_count": 1,
                "existing": {},
                "pending_item_ids": ["ref-00001"],
                "input_to_canonical": {"ref-00001": "ref-00001"},
                "dedup_before": {"active_count": 190, "library_id": "fixture-library"},
            },
            "input_hashes": {str(self.manifest): "frozen-manifest"},
            "canonical_data_tree_sha256": "fixture-tree",
            "delta_enw_sha256": hashlib.sha256(b"frozen delta enw").hexdigest(),
        }

    def test_persistent_idempotent_import_and_cancellation(self):
        with patch.object(jobs_module, "prepare_import", side_effect=self.freeze):
            job = self.jobs.submit_import(self.parameters)
            again = jobs_module.Jobs().submit_import(self.parameters)
        self.assertEqual(job["id"], again["id"])
        self.assertEqual(job["payload"]["kind"], "import")
        self.assertEqual(self.jobs.cancel(job["id"])["state"], "cancelled")
        self.assertFalse(self.jobs.run_one())

    def test_changed_import_plan_never_spawns_a_writer(self):
        with patch.object(jobs_module, "prepare_import", side_effect=self.freeze):
            job = self.jobs.submit_import(self.parameters)
            changed = self.freeze({**self.parameters, "timeout": 300})
            changed["plan"] = {**changed["plan"], "receipt_sha256": "changed-plan"}
            with patch.object(jobs_module, "prepare_import", return_value=changed):
                with patch.object(jobs_module.subprocess, "Popen") as start:
                    self.jobs.run_one()
        start.assert_not_called()
        status = self.jobs.status(job["id"])
        self.assertEqual(status["state"], "failed_preflight")
        self.assertIn("changed while queued", status["detail"]["error"])

    def run_fake_import(self, *, correct_hashes=True, failure=None, change_after=False, reuse_only=False):
        import bibliography_batch as batch

        calls = 0
        def prepare(parameters):
            nonlocal calls
            calls += 1
            value = self.freeze(parameters)
            if reuse_only:
                value["plan"] = {**value["plan"], "new_unique_count": 0, "existing": {"ref-00001": 60}, "pending_item_ids": []}
            if change_after and calls >= 3:
                value["plan"] = {**value["plan"], "receipt_sha256": "changed-during-native"}
            return value

        with patch.object(jobs_module, "prepare_import", side_effect=prepare):
            job = self.jobs.submit_import(self.parameters)
            frozen_plan = job["payload"]["plan"]

            def child(command, **kwargs):
                output = Path(self.parameters["output_dir"])
                library = output / "library/imported.enl"
                database = output / "library/imported.Data/sdb/sdb.eni"
                database.parent.mkdir(parents=True)
                library.write_bytes(b"candidate enl")
                database.write_bytes(b"canonical source database" if reuse_only else b"candidate database")
                before = output / "audit/before.eni"
                before.parent.mkdir(parents=True, exist_ok=True)
                before.write_bytes(b"canonical source database")
                delta = output / "audit/delta_import.enw"
                if not reuse_only:
                    delta.write_bytes(b"frozen delta enw")
                planned_new_ids = [] if reuse_only else [2470]
                readback = output / ("audit/before.eni" if reuse_only else "audit/after.eni")
                readback.parent.mkdir(parents=True, exist_ok=True)
                readback.write_bytes(database.read_bytes())
                readback_sha256 = jobs_module.digest(readback)
                expected_rid = 60 if reuse_only else 2470
                mapped_rid = 999 if failure == "mapping" else expected_rid
                before_count = 0 if failure == "absolute_count" else 190
                candidate = {
                    "status": "CANDIDATE_IMPORTED_REVIEW_REQUIRED",
                    "master_published": False,
                    "native_reopen": "UNVERIFIED",
                    "word_refresh": "NOT_RUN",
                    "plan": dict(frozen_plan),
                    "input_to_record_id": {"ref-00001": mapped_rid},
                    "native_result": {
                        "status": "PASS", "enl_path": str(library), "new_record_ids": planned_new_ids,
                        "before_active_count": before_count, "after_active_count": before_count + len(planned_new_ids),
                        "library_id": "fixture-library",
                        "source_signature": [frozen_plan["source"]["enl_sha256"], frozen_plan["source"]["database_sha256"]],
                        "readback_snapshot_path": str(readback),
                        "readback_snapshot_sha256": readback_sha256,
                        "candidate_database_sha256": readback_sha256,
                        "before_snapshot_path": str(before),
                        "before_snapshot_sha256": frozen_plan["source"]["database_sha256"],
                        "delta_enw_path": None if reuse_only else str(delta),
                        "delta_enw_sha256": None if reuse_only else job["payload"]["delta_enw_sha256"],
                        "by_pdf_id": {"ref-00001": {"record_id": mapped_rid, "sync_status": "reused_existing" if reuse_only else "newly_imported"}},
                        "import_info": None if reuse_only else {"cleanly_closed": True},
                    },
                }
                if failure == "plan":
                    candidate["plan"] = {**frozen_plan, "receipt_sha256": "another-plan"}
                candidate = batch.seal(candidate)
                if failure == "seal":
                    candidate["receipt_sha256"] = "invalid-seal"
                receipt_path = output / "candidate-receipt.json"
                receipt_path.write_text(json.dumps(candidate), encoding="utf-8")
                if failure == "live_db":
                    database.write_bytes(b"mutated after readback")
                if failure == "delta":
                    delta.write_bytes(b"tampered native input")
                if failure == "before":
                    before.write_bytes(b"tampered baseline")
                reported_library = library
                if failure == "enl":
                    reported_library = library.with_name("reported.enl")
                    reported_library.write_bytes(b"candidate enl")
                report = Path(command[command.index("--report") + 1])
                report.write_text(json.dumps({
                    "status": "PASS", "result_status": candidate["status"],
                    "enl_path": str(reported_library), "new_record_ids": planned_new_ids,
                    "master_published": False, "metadata_readback": "PASS",
                    "native_reopen": "UNVERIFIED", "word_refresh": "NOT_RUN",
                    "candidate_receipt_sha256": jobs_module.digest(receipt_path) if correct_hashes else "wrong",
                    "library_sha256": jobs_module.digest(reported_library),
                    "database_sha256": jobs_module.digest(database),
                }), encoding="utf-8")
                return MagicMock(pid=51, returncode=1 if failure == "returncode" else 0, poll=lambda: 0)

            with patch.object(jobs_module.subprocess, "Popen", side_effect=child):
                self.jobs.run_one()
            return self.jobs.status(job["id"])

    def test_import_success_requires_candidate_library_and_metadata_readback_hashes(self):
        status = self.run_fake_import()
        self.assertEqual(status["state"], "succeeded")
        self.assertEqual(status["detail"]["result"]["new_record_ids"], [2470])

    def test_import_readback_hash_mismatch_requires_attention(self):
        status = self.run_fake_import(correct_hashes=False)
        self.assertEqual(status["state"], "needs_attention")
        self.assertEqual(status["detail"]["child_pid"], 51)

    def test_import_invalid_seal_requires_attention(self):
        self.assertEqual(self.run_fake_import(failure="seal")["state"], "needs_attention")

    def test_import_from_another_plan_requires_attention(self):
        self.assertEqual(self.run_fake_import(failure="plan")["state"], "needs_attention")

    def test_import_report_and_candidate_library_binding_must_match(self):
        self.assertEqual(self.run_fake_import(failure="enl")["state"], "needs_attention")

    def test_pending_input_must_consume_a_verified_new_record_id(self):
        self.assertEqual(self.run_fake_import(failure="mapping")["state"], "needs_attention")

    def test_reuse_only_candidate_uses_before_snapshot_without_native_import(self):
        self.assertEqual(self.run_fake_import(reuse_only=True)["state"], "succeeded")

    def test_reused_input_must_match_its_frozen_existing_record_id(self):
        self.assertEqual(self.run_fake_import(reuse_only=True, failure="mapping")["state"], "needs_attention")

    def test_absolute_native_counts_must_match_the_frozen_snapshot(self):
        self.assertEqual(self.run_fake_import(failure="absolute_count")["state"], "needs_attention")

    def test_live_candidate_db_must_equal_the_verified_readback_snapshot(self):
        self.assertEqual(self.run_fake_import(failure="live_db")["state"], "needs_attention")

    def test_nonzero_native_child_cannot_be_reported_as_success(self):
        self.assertEqual(self.run_fake_import(failure="returncode")["state"], "needs_attention")

    def test_tampered_native_delta_enw_requires_attention(self):
        self.assertEqual(self.run_fake_import(failure="delta")["state"], "needs_attention")

    def test_tampered_before_snapshot_requires_attention(self):
        self.assertEqual(self.run_fake_import(failure="before")["state"], "needs_attention")

    def test_change_during_native_import_blocks_late_success(self):
        status = self.run_fake_import(change_after=True)
        self.assertEqual(status["state"], "needs_attention")
        self.assertIn("after native completion", status["detail"]["error"])

    def test_real_bibliography_manifest_library_and_protected_document_are_frozen(self):
        import hashlib
        import bibliography_batch as batch
        import library_registry as registry
        from test_bibliography_batch import nbib
        from test_handoff import create_docx, create_library

        (self.root / "real").mkdir()
        enl = create_library(self.root / "real", write_pdf=False)
        document = create_docx(self.root / "real/protected.docx")
        config_path = self.root / "real/project.json"
        config_path.write_text(json.dumps({
            "schema": "endnote-project/1", "canonical_enl": str(enl),
            "index_dir": str(self.root / "real/index"), "protected_docx": [str(document)],
        }), encoding="utf-8")
        source = self.root / "real/input.nbib"
        source.write_text(nbib(), encoding="utf-8")
        with patch.object(registry, "list_process_pids", return_value=[]):
            config = registry.load_config(config_path)
            client = batch.MetadataClient(self.root / "real/cache", offline=True)
            with redirect_stderr(io.StringIO()):
                batch.collect(config, source, self.root / "real/batch", client)
            registry.sync(config)
            parameters = {
                "project_config": str(config_path),
                "manifest": str(self.root / "real/batch/manifest.json"),
                "output_dir": str(self.root / "real/delivery"),
            }
            frozen = jobs_module.prepare_import(parameters)
            self.assertEqual(frozen["kind"], "import")
            self.assertIn(str(document.resolve()), frozen["input_hashes"])
            self.assertIn(str(config_path.resolve()), frozen["input_hashes"])
            self.assertIn(str((self.root / "real/batch/references.enw").resolve()), frozen["input_hashes"])
            # Windows may use an 8.3 alias for TEMP. Frozen keys use resolved paths.
            database = (enl.with_suffix(".Data") / "sdb/sdb.eni").resolve(strict=True)
            self.assertEqual(frozen["input_hashes"][str(database)], hashlib.sha256(database.read_bytes()).hexdigest())
            self.assertEqual(len(frozen["canonical_data_tree_sha256"]), 64)
            self.assertEqual(frozen["delta_enw_sha256"], batch.delta_enw_sha256(frozen["plan"], batch.read_manifest(self.root / "real/batch/manifest.json")))
            attachment = enl.with_suffix(".Data") / "PDF/frozen.pdf"
            attachment.parent.mkdir(parents=True, exist_ok=True)
            attachment.write_bytes(b"first attachment bytes")
            frozen = jobs_module.prepare_import(parameters)
            attachment.write_bytes(b"changed attachment bytes")
            self.assertNotEqual(jobs_module.prepare_import(parameters)["canonical_data_tree_sha256"], frozen["canonical_data_tree_sha256"])
            attachment.write_bytes(b"first attachment bytes")
            extra = attachment.with_name("extra.pdf")
            extra.write_bytes(b"unplanned new attachment")
            self.assertNotEqual(jobs_module.prepare_import(parameters)["canonical_data_tree_sha256"], frozen["canonical_data_tree_sha256"])
            extra.unlink()
            attachment.unlink()
            self.assertNotEqual(jobs_module.prepare_import(parameters)["canonical_data_tree_sha256"], frozen["canonical_data_tree_sha256"])
            attachment.write_bytes(b"first attachment bytes")
            self.assertEqual(jobs_module.prepare_import(parameters), frozen)
            (self.root / "real/batch/references.enw").write_text("changed", encoding="utf-8")
            with self.assertRaises(ValueError):
                jobs_module.prepare_import(parameters)


if __name__ == "__main__":
    unittest.main()
