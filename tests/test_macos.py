"""No desktop applications or real libraries are opened by this suite."""
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch
import os
import subprocess
import sys
import tempfile
import unittest

SCRIPTS = Path(__file__).resolve().parents[1] / "skills/endnote-cwyw/scripts"
sys.path.insert(0, str(SCRIPTS))
import macos_cwyw as mac
import native_session
import native_jobs
import _common


class MacTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name).resolve()
        self.enl = self.root / "Sample 测试 library.enl"
        self.enl.touch()
        self.db = _common.sdb_path_for_enl(self.enl)
        self.db.parent.mkdir(parents=True)
        self.db.touch()

    def test_closed_pair_rejects_ambiguous_and_partial_holders(self):
        with patch.object(sys, "platform", "darwin"), patch.object(subprocess, "run") as run:
            for status, data in ((1,"p2\ncEndNote 2025\nf2\nar\n"), (0,"p3\ncmdworker_shared\nf3\nau\n"),
                                 (1,"p4\ncOther\nf4\nar\n"), (0,""), (2,"")):
                run.return_value = SimpleNamespace(stdout=data, stderr="", returncode=status)
                with self.assertRaises(RuntimeError):
                    _common.require_closed_pair(self.enl)
            run.return_value = SimpleNamespace(stdout="p3\ncmdworker_shared\nf3\nar\n", stderr="", returncode=1)
            with self.assertRaisesRegex(RuntimeError, "mdworker_shared"):
                _common.require_closed_pair(self.enl)

    def test_spotlight_must_release_unchanged_files(self):
        busy = SimpleNamespace(stdout="p3\ncmdworker_shared\nftxt\na \n", stderr="", returncode=1)
        idle = SimpleNamespace(stdout="", stderr="", returncode=1)
        with (patch.object(sys, "platform", "darwin"), patch.object(subprocess, "run") as run,
              patch.object(_common.time, "sleep") as pause):
            run.side_effect = [busy, idle]
            _common.require_closed_pair(self.enl)
            run.side_effect = [busy, idle]
            pause.side_effect = lambda _: self.db.write_bytes(b"modified")
            with self.assertRaisesRegex(RuntimeError, "files changed"):
                _common.require_closed_pair(self.enl)

    def test_only_retry_a_read_only_probe_never_a_writer_or_endnote(self):
        reader = SimpleNamespace(stdout="p2\ncQuickLook\nf2\nar\n", stderr="", returncode=1)
        closed = SimpleNamespace(stdout="", stderr="", returncode=1)
        with patch.object(sys, "platform", "darwin"), patch.object(subprocess, "run") as run:
            run.side_effect = [reader, closed]
            _common.require_closed_pair(self.enl)
            self.assertEqual(run.call_count, 2)
            for holder in ("cEndNote 2025\nf1\nar", "cTest\nf1\naw", "cTest\nf1\nau"):
                run.reset_mock()
                run.side_effect = [SimpleNamespace(stdout="p1\n" + holder + "\n", stderr="", returncode=1)]
                with self.assertRaises(RuntimeError):
                    _common.require_closed_pair(self.enl)
                self.assertEqual(run.call_count, 1)

    def test_path_data_cannot_change_script(self):
        # Exercise quoting in argv without creating a Windows-invalid filename.
        quoted_path = self.root / 'Sample 测试 "library".enl'
        with patch.object(subprocess, "run", return_value=SimpleNamespace(stdout="matched\n", returncode=0)) as run:
            self.assertEqual(mac.apple(mac._WINDOW, quoted_path), "matched")
            self.assertNotIn(str(quoted_path), run.call_args.kwargs["input"])
            self.assertEqual(run.call_args.args[0][-1], str(quoted_path))
            self.assertFalse(run.call_args.kwargs.get("shell"))

    def test_timeout_dispatches_once(self):
        with patch.object(subprocess, "run", side_effect=subprocess.TimeoutExpired("osa", 5)) as run:
            with self.assertRaises(TimeoutError):
                mac.apple("test", timeout=5)
            self.assertEqual(run.call_count, 1)

    def test_process_change_prevents_close_and_clean_receipt(self):
        library = mac.Library(self.enl, 10)
        library.pid = 11
        with patch.object(library, "_pid", return_value=12), patch.object(mac, "apple") as dispatch:
            with self.assertRaisesRegex(RuntimeError, "restarted"):
                library.close()
            dispatch.assert_not_called()
        with patch.object(library, "_pid", side_effect=[11, 12]), patch.object(mac, "apple", return_value="matched") as dispatch:
            with self.assertRaisesRegex(RuntimeError, "restarted"):
                library.close()
            dispatch.assert_called_once_with(mac._WINDOW, self.enl, self.enl.as_uri(),
                                             self.enl.name, 11, "close", timeout=10)

    def test_unknown_installation_never_opens(self):
        with patch.object(mac,"preflight",return_value={"checks":{"matching_build":False}}), patch.object(mac,"apple") as send:
            with self.assertRaisesRegex(RuntimeError,"matching_build"):
                mac.Library(self.enl, 10).open()
            send.assert_not_called()

    @unittest.skipIf(os.name == "nt", "POSIX lock and pid check")
    def test_lock_and_dead_owner_receipt(self):
        with (patch.object(sys,"platform","darwin"), patch.object(Path,"home",return_value=self.root),
              patch.dict(os.environ, {"ENDNOTE_CWYW_STATE_DIR": str(self.root / "state")})):
            self.assertTrue(native_jobs.process_alive(os.getpid()))
            with native_session.NativeMutex(timeout=0):
                with self.assertRaises(TimeoutError):
                    with native_session.NativeMutex(timeout=0):
                        self.fail("second owner")
            session = native_session.NativeLease("test")
            session.acquire()
            session.finish(False)
            with self.assertRaisesRegex(RuntimeError, "earlier native"):
                native_session.NativeLease("test").acquire()

    @unittest.skipIf(os.name == "nt", "POSIX no-clobber publication")
    def test_atomic_json_race_preserves_other_writer(self):
        dest = self.root / "result.json"
        link = os.link
        def create_between_checks(tmp, target):
            target.write_bytes(b"other")
            link(tmp, target)
        with patch.object(os, "link", side_effect=create_between_checks):
            with self.assertRaises(FileExistsError):
                _common.write_json_atomic(dest, {})
        self.assertEqual(dest.read_bytes(), b"other")
