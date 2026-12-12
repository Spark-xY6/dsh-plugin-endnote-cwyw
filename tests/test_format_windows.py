"""Formatting on a simulated multi-library Windows desktop; no Office programs are started."""

from contextlib import ExitStack, redirect_stdout
import io
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import MagicMock, Mock, patch

SCRIPTS = Path(__file__).resolve().parents[1] / "skills/endnote-cwyw/scripts"
sys.path.insert(0, str(SCRIPTS))
import format_cwyw as formatter


class FormatWindowTests(unittest.TestCase):
    def test_report_cannot_replace_the_docx(self):
        with tempfile.TemporaryDirectory() as tmp:
            source, destination = Path(tmp) / "source.docx", Path(tmp) / "new.docx"
            source.touch()
            with patch.object(sys, "argv", ["format", "--input", str(source), "--output", str(destination),
                                            "--report", str(destination), "--preflight-only"]):
                with self.assertRaisesRegex(ValueError, "separate paths"):
                    formatter.main()
            self.assertFalse(destination.exists())

    def test_collect_report_keeps_regular_page_field_outside_endnote_counts(self):
        page = MagicMock()
        page.Code.Text = " PAGE "
        page.Result.Text = "1"
        document = MagicMock()
        document.Fields = [page]
        document.Content.Text = "Regular page field only"
        with patch.object(formatter, "document_style", return_value="Nature"):
            report = formatter.collect_com_report(document)
        self.assertEqual(report["ordinary_word_field_codes"], ["PAGE"])
        self.assertEqual(report["main_citation_fields"], 0)
        self.assertEqual(report["reference_list_fields"], 0)

    def test_target_lost_during_bind_does_not_close_an_unknown_window(self):
        with tempfile.TemporaryDirectory() as tmp:
            lib = Path(tmp) / "proposed.enl"
            lib.touch()
            with (patch.object(formatter, "list_process_pids", return_value=[]),
                  patch.object(formatter, "resolve_endnote_exe", return_value=Path("EndNote.exe")),
                  patch.object(formatter.subprocess, "Popen") as start,
                  patch.object(formatter.TargetWindow, "bind", side_effect=RuntimeError("two library windows"))):
                with self.assertRaisesRegex(RuntimeError, "two library windows"):
                    formatter.ensure_endnote_library_open(lib)
                start.return_value.terminate.assert_not_called()
                start.return_value.kill.assert_not_called()

    def test_foreign_dialog_same_pid_is_not_the_style_dialog(self):
        gui = Mock()
        con = Mock(GW_OWNER=4)
        processes = Mock()
        processes.GetWindowThreadProcessId.return_value = (1, 101)
        gui.IsWindowVisible.return_value = True
        gui.GetClassName.return_value = "#32770"
        owners = {30: 20, 20: 0, 31: 10}
        gui.GetWindow.side_effect = lambda hwnd, _: owners[hwnd]
        self.assertFalse(formatter.owned_word_dialog(30, 10, 101, gui, processes, con))
        self.assertTrue(formatter.owned_word_dialog(31, 10, 101, gui, processes, con))

    def test_same_pid_foreign_library_during_macro_prevents_save_and_close(self):
        self.run_simulated_format(foreign_during_macro=True, close_ok=True)

    def test_failed_target_close_does_not_publish_saved_candidate(self):
        self.run_simulated_format(foreign_during_macro=False, close_ok=False)

    def test_audited_candidate_published_after_verified_close(self):
        self.run_simulated_format(foreign_during_macro=False, close_ok=True)

    def test_requested_style_is_set_before_first_native_macro(self):
        self.run_simulated_format(foreign_during_macro=False, close_ok=True, style="Author-Date")

    def test_macro_error_is_not_recovered_or_published(self):
        self.run_simulated_format(foreign_during_macro=False, close_ok=True, macro_error=True)

    def test_word_process_must_exit_before_publication(self):
        self.run_simulated_format(foreign_during_macro=False, close_ok=True, word_exited=False)

    def test_word_close_error_is_not_hidden(self):
        self.run_simulated_format(foreign_during_macro=False, close_ok=True, word_close_error=True)

    def test_deadline_crossed_during_ownership_check_stops_next_action(self):
        target = Mock()
        isolation = formatter.FormatIsolation(target)
        isolation.deadline = 1.0
        with patch.object(formatter.time, "monotonic", side_effect=[0.0, 2.0]):
            with self.assertRaisesRegex(RuntimeError, "timed out"):
                isolation.check()
        target.require_exclusive.assert_called_once()
        with self.assertRaisesRegex(RuntimeError, "timed out"):
            isolation.check()

    def run_simulated_format(self, *, foreign_during_macro, close_ok, style=None,
                             macro_error=False, word_exited=True, word_close_error=False):
        with tempfile.TemporaryDirectory() as tmp, ExitStack() as stack:
            stack.enter_context(patch("native_session.NativeLease", return_value=Mock()))
            root = Path(tmp).resolve()
            source, output = root / "source.docx", root / "delivered.docx"
            lib, report = root / "test.enl", root / "report.json"
            source.write_bytes(b"frozen source")
            lib.touch()
            doc = MagicMock(FullName=str(source))
            variable = MagicMock(Value="<ENLayout><Style>Nature</Style></ENLayout>")
            doc.Variables.return_value = variable
            if style:
                stack.enter_context(patch("native_session.installed_styles", return_value=[style]))
            doc.ActiveWindow.Hwnd = 100
            app = MagicMock()
            app.ActiveDocument = doc
            app.Documents.Open.return_value = doc
            app.Documents.Count = 0
            app.Documents.Add.return_value.Windows.Item.return_value.Hwnd = 99
            if word_close_error:
                doc.Close.side_effect = RuntimeError("simulated Word close failure")
            receipt = Mock(pid=101, started=12345, exit_code=0 if word_exited else None)
            receipt.exited.return_value = word_exited
            stack.enter_context(patch.object(formatter, "WordProcessReceipt", return_value=receipt))
            recover = stack.enter_context(patch.object(formatter, "recover_running_document"))
            target = Mock()
            windows_of_owned_pid = [10]

            def require_target():
                if windows_of_owned_pid != [10]:
                    raise RuntimeError("Second library in owned EndNote process")

            target.require_exclusive.side_effect = require_target
            target.close.return_value = close_ok

            def run_macro(name):
                self.assertEqual(name, "ENFormatBibliography")
                if style:
                    self.assertEqual(formatter.document_style(doc), style)
                if foreign_during_macro:
                    windows_of_owned_pid.append(20)
                if macro_error:
                    error = RuntimeError("simulated RPC rejected after macro dispatch")
                    error.hresult = formatter.RPC_E_CALL_REJECTED
                    raise error

            app.Run.side_effect = run_macro
            staged = []

            def save(_doc, path, _expected, _timeout, _pythoncom, isolation):
                isolation.check()
                self.assertNotEqual(path, output)
                self.assertFalse(output.exists())
                path.write_bytes(b"native candidate")
                staged.append(path)
                return {}

            modules = {key: MagicMock() for key in
                       ("pythoncom", "win32com", "win32com.client", "win32con", "win32gui", "win32process")}
            modules["win32com"].client = modules["win32com.client"]
            modules["win32com.client"].DispatchEx.return_value = app
            modules["win32process"].GetWindowThreadProcessId.return_value = (1, 101)
            stack.enter_context(patch.dict(sys.modules, modules))
            stack.enter_context(patch.object(sys, "platform", "win32"))
            stack.enter_context(patch.object(formatter, "list_process_pids", return_value=[]))
            stack.enter_context(patch.object(formatter, "inspect_modal_dialogs", return_value=[]))
            stack.enter_context(patch.object(formatter, "ensure_endnote_library_open", return_value=(
                {"pid": 102, "enl": str(lib)}, target)))
            stack.enter_context(patch.object(formatter, "temporary_state", return_value={"citation_groups": 1, "record_ids": [2]}))
            stack.enter_context(patch.object(formatter, "audit", return_value={"status": "PASS", "fields": {}}))
            stack.enter_context(patch.object(formatter, "save_if_complete", side_effect=save))
            stack.enter_context(patch.object(sys, "argv", [
                "format", "--enl", str(lib), "--input", str(source), "--output", str(output), "--report", str(report)
            ] + (["--style", style] if style else [])))
            with io.TextIOWrapper(io.BytesIO(), encoding="utf-8") as stream, redirect_stdout(stream):
                result = formatter.main()
            detail = json.loads(report.read_text(encoding="utf-8"))
            self.assertEqual(source.read_bytes(), b"frozen source")
            expected_success = close_ok and not foreign_during_macro and not macro_error and word_exited and not word_close_error
            self.assertEqual(bool(output.exists()), expected_success)
            self.assertEqual(result, 0 if output.exists() else 1)
            if foreign_during_macro:
                self.assertIn("Second library", detail["worker"]["isolation_error"])
                self.assertEqual(windows_of_owned_pid, [10, 20])
                self.assertEqual(staged, [])
                target.close.assert_not_called()
            elif macro_error or not word_exited or word_close_error:
                target.close.assert_not_called()
                recover.assert_not_called()
                if macro_error:
                    app.Run.assert_called_once()
                    doc.Close.assert_not_called()
                    self.assertEqual(staged, [])
                if word_close_error:
                    self.assertIn("simulated Word close failure", detail["worker"]["word_close_error"])
            else:
                target.close.assert_called_once()
                if close_ok:
                    self.assertEqual(output.read_bytes(), b"native candidate")
                else:
                    self.assertEqual(staged[0].read_bytes(), b"native candidate")
