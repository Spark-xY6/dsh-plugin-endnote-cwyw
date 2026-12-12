# /// script
# requires-python = ">=3.10"
# dependencies = [
#     "pywin32>=306 ; sys_platform == 'win32'",
# ]
# ///

from __future__ import annotations

import argparse
import ctypes
from ctypes import wintypes
import hashlib
import json
import os
import re
import subprocess
import sys
import tempfile
import threading
import time
from pathlib import Path
from endnote_window import TargetWindow

from audit_cwyw_docx import (
    BIBLIOGRAPHY_HEADINGS,
    TEMPORARY_CITATION_RE,
    audit,
    parse_expected_ids,
    restore_media_from_base,
)


CB_GETCOUNT = 0x0146
CB_GETCURSEL = 0x0147
CB_GETLBTEXT = 0x0148
CB_GETLBTEXTLEN = 0x0149
CB_SETCURSEL = 0x014E
CBN_SELCHANGE = 1
CBN_SELENDOK = 9


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest().upper()


def temporary_state(path: Path) -> dict[str, object]:
    import zipfile
    from xml.etree import ElementTree as ET

    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    texts: list[str] = []
    with zipfile.ZipFile(path, "r") as archive:
        names = set(archive.namelist())
        for member in ("word/document.xml", "word/footnotes.xml", "word/endnotes.xml"):
            if member not in names:
                continue
            root = ET.fromstring(archive.read(member))
            texts.append("".join(node.text or "" for node in root.iter(f"{{{w_ns}}}t")))
    text = "\n".join(texts)
    citations = TEMPORARY_CITATION_RE.findall(text)
    ids = sorted({int(value) for citation in citations for value in re.findall(r"#(\d+)", citation)})
    return {"citation_groups": len(citations), "record_ids": ids, "citations": citations}


def resolve_endnote_exe() -> Path:
    import winreg
    reg_queries = [
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\EndNote.exe"),
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\EndNote.exe"),
        (winreg.HKEY_CLASSES_ROOT, r"EndNotePlus.ENW\shell\open\command"),
    ]
    for hive, subkey in reg_queries:
        try:
            with winreg.OpenKey(hive, subkey) as key:
                raw, _ = winreg.QueryValueEx(key, "")
        except OSError:
            continue
        cleaned = os.path.expandvars(str(raw).strip())
        if not cleaned:
            continue
        if cleaned.startswith('"'):
            parts = cleaned.split('"', 2)
            cand = Path(parts[1]) if len(parts) >= 2 else None
        elif Path(cleaned).is_file():
            cand = Path(cleaned)
        else:
            match = re.match(r"^(.*?\.exe)(?:\s|$)", cleaned, flags=re.IGNORECASE)
            cand = Path(match.group(1)) if match else None
        if cand is not None and cand.is_file():
            return cand
    raise RuntimeError("Could not locate EndNote.exe in Windows Registry")


def list_process_pids(image_names: set[str]) -> list[tuple[int, str]]:
    class PROCESSENTRY32W(ctypes.Structure):
        _fields_ = [
            ("dwSize", wintypes.DWORD),
            ("cntUsage", wintypes.DWORD),
            ("th32ProcessID", wintypes.DWORD),
            ("th32DefaultHeapID", ctypes.c_void_p),
            ("th32ModuleID", wintypes.DWORD),
            ("cntThreads", wintypes.DWORD),
            ("th32ParentProcessID", wintypes.DWORD),
            ("pcPriClassBase", ctypes.c_long),
            ("dwFlags", wintypes.DWORD),
            ("szExeFile", wintypes.WCHAR * 260),
        ]

    TH32CS_SNAPPROCESS = 0x00000002
    INVALID_HANDLE_VALUE = ctypes.c_void_p(-1).value
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel32.CreateToolhelp32Snapshot.argtypes = (wintypes.DWORD, wintypes.DWORD)
    kernel32.CreateToolhelp32Snapshot.restype = wintypes.HANDLE
    kernel32.Process32FirstW.argtypes = [wintypes.HANDLE, ctypes.POINTER(PROCESSENTRY32W)]
    kernel32.Process32NextW.argtypes = [wintypes.HANDLE, ctypes.POINTER(PROCESSENTRY32W)]
    kernel32.CloseHandle.argtypes = [wintypes.HANDLE]

    snap = kernel32.CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0)
    if snap in (None, INVALID_HANDLE_VALUE):
        raise ctypes.WinError(ctypes.get_last_error())
    targets = {name.casefold() for name in image_names}
    found: list[tuple[int, str]] = []
    try:
        entry = PROCESSENTRY32W()
        entry.dwSize = ctypes.sizeof(PROCESSENTRY32W)
        ok = kernel32.Process32FirstW(snap, ctypes.byref(entry))
        if not ok:
            raise ctypes.WinError(ctypes.get_last_error())
        while ok:
            exe = entry.szExeFile
            if exe.casefold() in targets:
                found.append((int(entry.th32ProcessID), exe))
            ok = kernel32.Process32NextW(snap, ctypes.byref(entry))
        if ctypes.get_last_error() != 18:
            raise ctypes.WinError(ctypes.get_last_error())
    finally:
        kernel32.CloseHandle(snap)
    return found


def ensure_endnote_library_open(enl_path: Path) -> tuple[dict[str, object], TargetWindow]:
    resolved_enl = enl_path.resolve()
    if not resolved_enl.is_file():
        raise FileNotFoundError(resolved_enl)
    existing = list_process_pids({"EndNote.exe"})
    if existing:
        raise RuntimeError(f"Close EndNote before opening the explicit library {resolved_enl.name}: {existing}")

    endnote_exe = resolve_endnote_exe()
    proc = subprocess.Popen([str(endnote_exe), str(resolved_enl)])
    target = TargetWindow.bind(proc, resolved_enl, timeout=35)
    return {
        "launched_by_us": True, "pid": proc.pid, "hwnd": target.hwnd,
        "enl": str(resolved_enl), "endnote_exe": str(endnote_exe),
    }, target


class FormatIsolation:
    """Once a foreign window is observed, this execution can no longer publish."""

    def __init__(self, target: TargetWindow):
        self.target = target
        self.error = ""
        self.deadline = None

    def check_deadline(self):
        if not self.error and self.deadline is not None and time.monotonic() >= self.deadline:
            self.error = "Native formatting timed out; inspect this attempt before any further action"
        if self.error:
            raise RuntimeError(self.error)

    def check(self) -> None:
        self.check_deadline()
        try:
            self.target.require_exclusive()
        except Exception as exc:
            self.error = f"Lost exclusive ownership of the EndNote target: {exc}"
            raise RuntimeError(self.error) from exc
        self.check_deadline()


class WordProcessReceipt:
    """Hold the original process handle; a reused PID cannot prove shutdown."""

    def __init__(self, pid):
        self.pid = pid
        self.kernel = ctypes.WinDLL("kernel32", use_last_error=True)
        self.kernel.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
        self.kernel.OpenProcess.restype = wintypes.HANDLE
        self.kernel.GetProcessTimes.argtypes = [wintypes.HANDLE] + [ctypes.POINTER(wintypes.FILETIME)] * 4
        self.kernel.GetProcessTimes.restype = wintypes.BOOL
        self.kernel.WaitForSingleObject.argtypes = [wintypes.HANDLE, wintypes.DWORD]
        self.kernel.WaitForSingleObject.restype = wintypes.DWORD
        self.kernel.GetExitCodeProcess.argtypes = [wintypes.HANDLE, ctypes.POINTER(wintypes.DWORD)]
        self.kernel.GetExitCodeProcess.restype = wintypes.BOOL
        self.kernel.CloseHandle.argtypes = [wintypes.HANDLE]
        self.kernel.CloseHandle.restype = wintypes.BOOL
        self.handle = self.kernel.OpenProcess(0x100000 | 0x1000, False, pid)
        if not self.handle:
            raise ctypes.WinError(ctypes.get_last_error())
        times = [wintypes.FILETIME() for _ in range(4)]
        if not self.kernel.GetProcessTimes(self.handle, *(ctypes.byref(t) for t in times)):
            self.close()
            raise ctypes.WinError(ctypes.get_last_error())
        self.started = times[0].dwHighDateTime << 32 | times[0].dwLowDateTime
        self.exit_code = None

    def exited(self, timeout=10):
        result = self.kernel.WaitForSingleObject(self.handle, int(timeout * 1000))
        if result not in (0, 0x102):
            raise ctypes.WinError(ctypes.get_last_error())
        if result != 0:
            return False
        code = wintypes.DWORD()
        if not self.kernel.GetExitCodeProcess(self.handle, ctypes.byref(code)):
            raise ctypes.WinError(ctypes.get_last_error())
        self.exit_code = code.value
        return self.exit_code == 0

    def close(self):
        if self.handle:
            self.kernel.CloseHandle(self.handle)
            self.handle = None


def direct_children(hwnd: int, win32gui: object, win32con: object) -> list[int]:
    children: list[int] = []
    child = win32gui.GetWindow(hwnd, win32con.GW_CHILD)
    while child:
        children.append(child)
        child = win32gui.GetWindow(child, win32con.GW_HWNDNEXT)
    return children


def find_control(hwnd: int, control_id: int, win32gui: object, win32con: object) -> int | None:
    for child in direct_children(hwnd, win32gui, win32con):
        if win32gui.GetDlgCtrlID(child) == control_id:
            return child
        nested = find_control(child, control_id, win32gui, win32con)
        if nested is not None:
            return nested
    return None


_TIMED_OUT_CONTROL_BUFFERS: list[object] = []


def send_control_message(hwnd, message, wparam=0, lparam=0, *, keepalive=None):
    """Bound native UI calls; timeout is an uncertain outcome, never a retry signal."""
    user32 = ctypes.WinDLL("user32", use_last_error=True)
    user32.SendMessageTimeoutW.argtypes = [
        wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM,
        wintypes.UINT, wintypes.UINT, ctypes.POINTER(ctypes.c_size_t),
    ]
    user32.SendMessageTimeoutW.restype = wintypes.LPARAM
    result = ctypes.c_size_t()
    ctypes.set_last_error(0)
    ok = user32.SendMessageTimeoutW(hwnd, message, wparam, lparam, 0x0002 | 0x0020, 1500, ctypes.byref(result))
    if not ok:
        if keepalive is not None:
            _TIMED_OUT_CONTROL_BUFFERS.append(keepalive)
        raise RuntimeError(f"Native control message {message:#x} did not complete (error {ctypes.get_last_error()}); preserve the dialog and inspect, do not resend")
    return ctypes.c_ssize_t(result.value).value


def combo_items(hwnd: int, win32gui: object) -> dict[str, object]:
    count = send_control_message(hwnd, CB_GETCOUNT)
    current = send_control_message(hwnd, CB_GETCURSEL)
    if count < 0 or count > 2000:
        raise RuntimeError("Unexpected style selector size; inspect the native dialog")
    items: list[str] = []
    deadline = time.monotonic() + 15
    for index in range(count):
        if time.monotonic() >= deadline:
            raise RuntimeError("Style selector read budget exhausted; inspect without repeating the operation")
        length = send_control_message(hwnd, CB_GETLBTEXTLEN, index)
        if length < 0 or length > 32768:
            raise RuntimeError("Unexpected native style label length")
        buffer = ctypes.create_unicode_buffer(length + 1)
        copied = send_control_message(hwnd, CB_GETLBTEXT, index, ctypes.addressof(buffer), keepalive=buffer)
        if copied < 0 or copied > length:
            raise RuntimeError("Native style selector changed during its read")
        items.append(buffer.value)
    return {"count": count, "current_index": current, "items": items}


def select_combo(hwnd: int, index: int) -> int:
    selected = send_control_message(hwnd, CB_SETCURSEL, index)
    if selected != index:
        raise RuntimeError("Native style selection was not accepted")
    return selected


def find_control_by_class(
    hwnd: int, class_name: str, win32gui: object, win32con: object
) -> int | None:
    target = class_name.casefold()
    for child in direct_children(hwnd, win32gui, win32con):
        if (win32gui.GetClassName(child) or "").casefold() == target:
            return child
        nested = find_control_by_class(child, class_name, win32gui, win32con)
        if nested is not None:
            return nested
    return None


def find_ok_button_fallback(
    hwnd: int, win32gui: object, win32con: object
) -> int | None:
    by_id = find_control(hwnd, 1, win32gui, win32con)
    if by_id is not None:
        return by_id
    for child in direct_children(hwnd, win32gui, win32con):
        if (win32gui.GetClassName(child) or "").casefold() == "button":
            label = (win32gui.GetWindowText(child) or "").strip()
            if label in {"OK", "确定", "&OK"}:
                return child
        nested = find_ok_button_fallback(child, win32gui, win32con)
        if nested is not None:
            return nested
    return None


def collect_static_texts(hwnd: int, win32gui: object, win32con: object) -> list[str]:
    texts: list[str] = []
    for child in direct_children(hwnd, win32gui, win32con):
        if (win32gui.GetClassName(child) or "").casefold() == "static":
            label = (win32gui.GetWindowText(child) or "").strip()
            if label:
                texts.append(label)
        texts.extend(collect_static_texts(child, win32gui, win32con))
    return texts


def owned_word_dialog(hwnd, document_hwnd, pid, win32gui, win32process, win32con) -> bool:
    if not document_hwnd or not win32gui.IsWindowVisible(hwnd) or win32gui.GetClassName(hwnd) != "#32770":
        return False
    seen = set()
    current = hwnd
    while current and current not in seen:
        if win32process.GetWindowThreadProcessId(current)[1] != pid:
            return False
        if current == document_hwnd:
            return True
        seen.add(current)
        current = win32gui.GetWindow(current, win32con.GW_OWNER)
    return False


def inspect_modal_dialogs(
    document_hwnd: int,
    pid: int,
    win32gui: object,
    win32process: object,
    win32con: object,
    *,
    exclude_hwnd: int | None = None,
) -> list[dict[str, object]]:
    if not document_hwnd:
        return []
    windows: list[int] = []
    win32gui.EnumWindows(lambda hwnd, _: windows.append(hwnd), None)
    found: list[dict[str, object]] = []
    for hwnd in windows:
        if exclude_hwnd is not None and hwnd == exclude_hwnd:
            continue
        if not owned_word_dialog(hwnd, document_hwnd, pid, win32gui, win32process, win32con):
            continue
        found.append(
            {
                "hwnd": int(hwnd),
                "pid": pid,
                "title": (win32gui.GetWindowText(hwnd) or "").strip(),
                "static_texts": collect_static_texts(hwnd, win32gui, win32con),
            }
        )
    return found


def find_style_dialog(
    process_id: int,
    document_hwnd: int,
    timeout: float,
    win32gui: object,
    win32process: object,
    win32con: object,
    isolation: FormatIsolation,
) -> tuple[int, int, int, int] | None:
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        isolation.check()
        windows: list[int] = []
        win32gui.EnumWindows(lambda hwnd, _: windows.append(hwnd), None)
        for hwnd in windows:
            if not owned_word_dialog(hwnd, document_hwnd, process_id, win32gui, win32process, win32con):
                continue
            combo = find_control(hwnd, 5049, win32gui, win32con)
            ok_button = find_control(hwnd, 1, win32gui, win32con)
            title = (win32gui.GetWindowText(hwnd) or "").casefold()
            recognized = any(name in title for name in ("configure bibliography", "format bibliography", "配置参考文献", "设置参考文献"))
            if combo is None and not recognized:
                continue
            if combo is None:
                combo = find_control_by_class(hwnd, "ComboBox", win32gui, win32con)
            if ok_button is None:
                ok_button = find_ok_button_fallback(hwnd, win32gui, win32con)
            if (combo is not None and ok_button is not None
                    and win32gui.GetClassName(combo).casefold() == "combobox"
                    and win32gui.GetClassName(ok_button).casefold() == "button"):
                ctrl_id = int(win32gui.GetDlgCtrlID(combo))
                return hwnd, combo, ok_button, ctrl_id
        time.sleep(0.1)
    return None


def document_style(document: object) -> str | None:
    from html import unescape
    try:
        value = document.Variables("EN.Layout").Value
    except Exception:
        return None
    match = re.search(r"<Style>(.*?)</Style>", str(value), flags=re.DOTALL)
    return unescape(match.group(1)) if match else None


def collect_com_report(document: object) -> dict[str, object]:
    fields = []
    for field in document.Fields:
        code = str(field.Code.Text or "").strip()
        result = str(field.Result.Text or "")
        main_citation = code.startswith("ADDIN EN.CITE") and not code.startswith("ADDIN EN.CITE.DATA")
        fields.append(
            {
                "code": code,
                "result": result,
                "superscript": int(field.Result.Font.Superscript or 0) if main_citation else 0,
            }
        )
    main = [
        field
        for field in fields
        if field["code"].startswith("ADDIN EN.CITE")
        and field["code"] != "ADDIN EN.CITE.DATA"
    ]
    data_fields = [field for field in fields if field["code"] == "ADDIN EN.CITE.DATA"]
    reference_lists = [field for field in fields if field["code"] == "ADDIN EN.REFLIST"]
    ordinary_word_field_codes = [field["code"] for field in fields if not field["code"].startswith("ADDIN EN.")]
    bibliography = reference_lists[0]["result"] if reference_lists else ""
    entries = [line.strip() for line in bibliography.split("\r") if line.strip()]
    heading_detected = False
    if entries and entries[0].casefold() in BIBLIOGRAPHY_HEADINGS:
        heading_detected = True
        entries = entries[1:]
    return {
        "main_citation_fields": len(main),
        "citation_data_fields": len(data_fields),
        "reference_list_fields": len(reference_lists),
        "bibliography_heading_detected": heading_detected,
        "bibliography_entry_count": len(entries),
        "temporary_citations_remaining": len(
            TEMPORARY_CITATION_RE.findall(document.Content.Text)
        ),
        "all_main_citations_superscript": bool(main)
        and all(field["superscript"] == -1 for field in main),
        "citation_results": [field["result"] for field in main],
        "ordinary_word_field_codes": ordinary_word_field_codes,
        "style_name": document_style(document),
    }


def report_complete(report: dict[str, object], expected: dict[str, object]) -> bool:
    if report["main_citation_fields"] != expected["main"]:
        return False
    if report["reference_list_fields"] != 1:
        return False
    if report["temporary_citations_remaining"] != 0:
        return False
    # Word exposes only rendered paragraphs here. The saved XML audit below
    # verifies each Annotated title/year and the requested entry count.
    if (expected.get("references") is not None and (report.get("style_name") or "").casefold() != "annotated"
            and report["bibliography_entry_count"] != expected["references"]):
        return False
    if expected.get("style") is not None and report["style_name"] != expected["style"]:
        return False
    if expected.get("superscript") and not report["all_main_citations_superscript"]:
        return False
    return True


def wait_for_complete(document: object, expected: dict[str, object], timeout: float, pythoncom: object) -> dict[str, object]:
    deadline = time.monotonic() + timeout
    stable = 0
    last_signature: tuple[object, ...] | None = None
    last_report: dict[str, object] = {}
    last_error = ""
    while time.monotonic() < deadline:
        pythoncom.PumpWaitingMessages()
        try:
            last_report = collect_com_report(document)
        except Exception as exc:
            last_error = f"{type(exc).__name__}: {exc}"
            time.sleep(0.5)
            continue
        signature = (
            last_report["main_citation_fields"],
            last_report["citation_data_fields"],
            last_report["reference_list_fields"],
            last_report["bibliography_entry_count"],
            last_report["temporary_citations_remaining"],
            last_report["style_name"],
        )
        if report_complete(last_report, expected):
            stable = stable + 1 if signature == last_signature else 1
            if stable >= 3:
                return last_report
        else:
            stable = 0
        last_signature = signature
        time.sleep(0.5)
    raise RuntimeError(f"CWYW output did not stabilize before timeout: {last_report}; last COM error: {last_error}")


RPC_E_CALL_REJECTED = -2147418111


def com_call_with_retry(
    fn,
    pythoncom: object,
    *,
    retries: int = 6,
    delay: float = 0.8,
):
    """Retry COM calls that return RPC_E_CALL_REJECTED (0x80010001) while Word/EndNote is busy."""
    for attempt in range(retries):
        try:
            return fn()
        except Exception as exc:
            if getattr(exc, "hresult", None) != RPC_E_CALL_REJECTED or attempt + 1 >= retries:
                raise
            pythoncom.PumpWaitingMessages()
            time.sleep(delay)


def save_if_complete(
    document: object,
    output: Path,
    expected: dict[str, object],
    timeout: float,
    pythoncom: object,
    isolation: FormatIsolation,
) -> dict[str, object]:
    report = wait_for_complete(document, expected, timeout, pythoncom)
    com_call_with_retry(document.Repaginate, pythoncom)
    def save():
        isolation.check()
        document.SaveAs2(str(output), FileFormat=16)
        isolation.check()
    com_call_with_retry(save, pythoncom)
    if not output.is_file():
        raise RuntimeError("Word SaveAs2 returned without creating the output")
    return report


def recover_running_document(
    source: Path,
    output: Path,
    expected: dict[str, object],
    timeout: float,
    word_pid: int,
    isolation: FormatIsolation,
) -> dict[str, object]:
    import pythoncom
    import win32com.client
    import win32process

    pythoncom.CoInitialize()
    document = None
    application = None
    owned = False
    try:
        candidate = win32com.client.GetActiveObject("Word.Application")
        document = next(
            (item for item in candidate.Documents if Path(item.FullName).resolve() == source),
            None,
        )
        if document is None:
            raise RuntimeError("No exact candidate document is present in the running Word application")
        owned = win32process.GetWindowThreadProcessId(document.ActiveWindow.Hwnd)[1] == word_pid
        if not owned:
            raise RuntimeError("Recovery document does not belong to this attempt's Word process")
        application = document.Application
        report = save_if_complete(document, output, expected, timeout, pythoncom, isolation)
        return {"status": "PASS", "report": report}
    finally:
        if owned and document is not None:
            try:
                document.Close(False)
            except Exception:
                pass
        if owned and application is not None:
            try:
                if application.Documents.Count == 0:
                    application.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def set_existing_layout_style(document, style):
    """Change only the style in a native-created EN.Layout; never synthesize fields/layout."""
    from xml.sax.saxutils import escape
    try:
        variable = document.Variables("EN.Layout")
        value = str(variable.Value)
    except Exception:
        return False
    matches = list(re.finditer(r"<Style>.*?</Style>", value, flags=re.DOTALL))
    if len(matches) != 1 or not value.startswith("<"):
        return False
    # This variable is EndNote's private layout format, not a stable public API.
    # Only replace the existing element; the native macro and independent audit decide success.
    match = matches[0]
    variable.Value = value[:match.start()] + "<Style>" + escape(style) + "</Style>" + value[match.end():]
    return True


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Convert EndNote temporary citations into genuine CWYW fields through Word."
    )
    parser.add_argument("--input", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    parser.add_argument("--enl", type=Path)
    parser.add_argument("--report", type=Path)
    parser.add_argument("--style")
    parser.add_argument("--style-route", choices=("auto", "layout", "dialog"), default="auto")
    parser.add_argument("--expect-main", type=int)
    parser.add_argument("--expect-references", type=int)
    parser.add_argument("--expect-record-ids")
    parser.add_argument("--expected-source-sha256")
    parser.add_argument("--expected-library-sha256")
    parser.add_argument("--expected-database-sha256")
    parser.add_argument("--require-superscript", action="store_true")
    parser.add_argument("--timeout", type=float, default=180.0)
    parser.add_argument("--preflight-only", action="store_true")
    return parser


def _main(lease) -> int:
    sys.stdout.reconfigure(encoding="utf-8")
    args = build_parser().parse_args()
    source = args.input.resolve()
    output = args.output.resolve()
    report_path = args.report.resolve() if args.report else None
    if not source.is_file():
        raise FileNotFoundError(source)
    if source == output:
        raise RuntimeError("Input and output must be different paths")
    if output.exists():
        raise FileExistsError(f"Refusing to overwrite output: {output}")
    if report_path == output:
        raise ValueError("The DOCX output and JSON report require separate paths")
    if report_path and report_path.exists():
        raise FileExistsError(f"Refusing to overwrite report: {report_path}")
    source_hash = sha256_file(source)
    if args.expected_source_sha256 and source_hash.casefold() != args.expected_source_sha256.casefold():
        raise RuntimeError(
            f"Frozen source hash changed: expected {args.expected_source_sha256}, found {source_hash}"
        )

    before = audit(source)
    temporary = temporary_state(source)
    existing_main = int(before.get("fields", {}).get("main_citation_fields", 0))
    inferred_main = existing_main + int(temporary["citation_groups"])
    expected_ids = parse_expected_ids(args.expect_record_ids)
    inferred_ids = sorted(
        set(before.get("fields", {}).get("record_ids_from_fields", []))
        | set(temporary["record_ids"])
    )
    expected = {
        "main": args.expect_main if args.expect_main is not None else inferred_main,
        "references": args.expect_references,
        "style": args.style,
        "superscript": args.require_superscript,
        "record_ids": expected_ids if expected_ids is not None else inferred_ids,
    }
    preflight_checks = {
        "source_hash_matches": True,
        "new_output_path": not output.exists(),
        "has_existing_or_temporary_citations": existing_main > 0
        or temporary["citation_groups"] > 0,
        "expected_main_not_less_than_existing": int(expected["main"]) >= existing_main,
        "explicit_record_ids_match_inferred": expected_ids is None
        or expected_ids == inferred_ids,
    }
    preflight = {
        "source": str(source),
        "source_sha256": source_hash,
        "output": str(output),
        "before_audit_status": before["status"],
        "existing_main_citations": existing_main,
        "temporary": temporary,
        "expected": expected,
        "checks": preflight_checks,
        "status": "PASS" if all(preflight_checks.values()) else "FAIL",
    }
    if args.preflight_only:
        print(json.dumps(preflight, ensure_ascii=False, indent=2))
        return 0 if preflight["status"] == "PASS" else 1
    if preflight["status"] != "PASS":
        print(json.dumps(preflight, ensure_ascii=False, indent=2))
        return 1
    if args.enl is None:
        raise ValueError("Supply --enl with the candidate library path for native Word formatting.")
    if sys.platform == "darwin":
        from macos_word import format_mac
        return format_mac(args, lease, preflight, source, output, report_path)
    if sys.platform != "win32":
        raise RuntimeError("Native CWYW requires macOS or Windows")
    from native_session import event, installed_styles
    if args.style and args.style_route != "dialog":
        styles = installed_styles()
        match = next((name for name in styles if name.casefold() == args.style.casefold()), None)
        if match is None:
            raise ValueError("Requested style was not found in installed .ens files; inspect styles or use the verified dialog route")
        args.style = match
        expected["style"] = match

    lease.acquire()
    for path, wanted in ((source, source_hash), (args.enl.resolve(), args.expected_library_sha256), (args.enl.resolve().with_suffix(".Data") / "sdb/sdb.eni", args.expected_database_sha256)):
        if wanted and sha256_file(path).casefold() != wanted.casefold():
            raise RuntimeError("Frozen input changed before native lease acquisition: " + path.name)
    event("opening_library", library=str(args.enl.resolve()))

    try:
        import pythoncom
        import win32com.client
        import win32con
        import win32gui
        import win32process
    except ImportError as exc:
        raise RuntimeError("pywin32 is required in the active Windows environment") from exc

    shared: dict[str, object] = {}
    word_process = []
    endnote_close_info: dict[str, object] | None = None
    style_selection: dict[str, object] | None = None
    handled_style_hwnd: int | None = None
    unexpected_seen_at: dict[int, float] = {}
    existing_word_pids = {pid for pid, _ in list_process_pids({"WINWORD.EXE"})}
    # Word produces a private candidate first. Only a successfully audited,
    # closed session can create the requested output path.
    candidate_dir = Path(tempfile.mkdtemp(prefix=".cwyw-word-", dir=output.parent))
    candidate_output = candidate_dir / output.name
    try:
        endnote_info, target = ensure_endnote_library_open(args.enl.resolve())
    except Exception:
        candidate_dir.rmdir()
        raise
    isolation = FormatIsolation(target)
    event("library_bound", pid=endnote_info["pid"])

    def record_unexpected_dialogs() -> None:
        try:
            isolation.check()
        except RuntimeError:
            return
        dialogs = inspect_modal_dialogs(
            int(shared.get("document_hwnd", 0)), int(shared.get("word_pid", 0)),
            win32gui,
            win32process,
            win32con,
            exclude_hwnd=handled_style_hwnd,
        )
        now = time.monotonic()
        active_hwnds = {int(d["hwnd"]) for d in dialogs}
        for stale in [h for h in unexpected_seen_at if h not in active_hwnds]:
            unexpected_seen_at.pop(stale, None)
        for d in dialogs:
            hwnd = int(d["hwnd"])
            # Do not flag Configure Bibliography while waiting to handle it
            if shared.get("dialog_stage") and style_selection is None and not shared.get("style_selection_error"):
                if find_control(hwnd, 5049, win32gui, win32con) is not None or find_control_by_class(hwnd, "ComboBox", win32gui, win32con) is not None:
                    continue
            first = unexpected_seen_at.setdefault(hwnd, now)
            if now - first > 3.0:
                shared["unexpected_modal_dialog"] = {
                    **d,
                    "visible_seconds": round(now - first, 2),
                }

    def worker() -> None:
        pythoncom.CoInitialize()
        application = None
        document = None
        scratch = None
        owned = False
        previous_alerts = None
        try:
            application = win32com.client.DispatchEx("Word.Application")
            isolation.check()
            scratch = application.Documents.Add(Visible=False)
            pid = win32process.GetWindowThreadProcessId(scratch.Windows.Item(1).Hwnd)[1]
            if not pid or pid in existing_word_pids:
                raise RuntimeError("Word COM did not open the candidate in a dedicated process")
            owned = True
            shared["word_pid"] = pid
            receipt = WordProcessReceipt(pid)
            word_process.append(receipt)
            shared["word_started_filetime"] = receipt.started
            event("word_started", pid=pid)
            application.Visible = True
            previous_alerts = application.DisplayAlerts
            application.DisplayAlerts = 0
            try:
                for addin in application.COMAddIns:
                    prog_id = str(getattr(addin, "ProgId", "") or "")
                    desc = str(getattr(addin, "Description", "") or "")
                    if (
                        "endnote.wordaddin.connect" in prog_id.casefold()
                        or "cite while you write" in desc.casefold()
                    ):
                        if not bool(addin.Connect):
                            addin.Connect = True
                        shared["cwyw_addin_connected"] = bool(addin.Connect)
                        break
            except Exception as addin_exc:
                shared["cwyw_addin_check_error"] = (
                    f"{type(addin_exc).__name__}: {addin_exc}"
                )
            scratch.Close(False)
            scratch = None
            isolation.check()
            document = application.Documents.Open(
                str(source), ReadOnly=False, AddToRecentFiles=False, Visible=True
            )
            if win32process.GetWindowThreadProcessId(document.ActiveWindow.Hwnd)[1] != pid:
                raise RuntimeError("Candidate document opened in an unverified Word window")
            shared["document_hwnd"] = int(document.ActiveWindow.Hwnd)
            shared["opened"] = True
            shared["format_started"] = True
            document.Activate()

            def run_native_macro(name):
                active = application.ActiveDocument
                if (Path(active.FullName).resolve() != source
                        or int(active.ActiveWindow.Hwnd) != shared["document_hwnd"]):
                    raise RuntimeError("Target Word document is no longer active")
                isolation.check()
                event("native_macro", name=name)
                result = application.Run(name)
                isolation.check()
                return result

            # EndNote caches the style on the first format call for this document.
            # A later variable edit can change the name while leaving numeric output
            # unchanged. Set an existing native layout before the first call.
            if args.style and args.style_route != "dialog":
                previous_style = document_style(document)
                shared["style_before_initial_format"] = previous_style
                if previous_style != args.style and set_existing_layout_style(document, args.style):
                    shared["style_route"] = "existing_native_layout"
                    event("style_layout", style=args.style)
                elif previous_style != args.style and args.style_route == "layout":
                    raise RuntimeError("Native EN.Layout is absent or unrecognized; use the inspected dialog route")
            # A rejected write may have reached the add-in. Never replay it blindly.
            run_native_macro("ENFormatBibliography")
            shared["initial_format_returned"] = True
            active = application.ActiveDocument
            if Path(active.FullName).resolve() != source:
                raise RuntimeError("The original candidate is no longer the active Word document")
            document = active
            if args.style:
                current_style = document_style(document)
                shared["style_after_initial_format"] = current_style
                if current_style == args.style:
                    shared["style_already_active"] = True
                elif shared.get("style_route") == "existing_native_layout":
                    raise RuntimeError("Native refresh did not retain requested layout style; inspect before retrying")
                else:
                    if args.style_route == "layout":
                        raise RuntimeError("Native EN.Layout is absent or unrecognized; use the inspected dialog route")
                    shared["style_route"] = "native_dialog"
                    shared["dialog_stage"] = True
                    run_native_macro("ENFormatBibliographyDlg")
                    shared["style_dialog_returned"] = True
                    run_native_macro("ENFormatBibliography")
                    shared["post_style_format_returned"] = True
            shared["com_report"] = save_if_complete(
                document, candidate_output, expected, args.timeout, pythoncom, isolation
            )
            shared["saved"] = True
            event("candidate_saved")
        except Exception as exc:
            shared["error"] = f"{type(exc).__name__}: {exc}"
            shared["needs_attention"] = True
        finally:
            if scratch is not None:
                try:
                    scratch.Close(False)
                except Exception:
                    pass
            if not shared.get("error") and not isolation.error:
                if document is not None:
                    try:
                        document.Close(False)
                    except Exception as exc:
                        shared["word_close_error"] = f"{type(exc).__name__}: {exc}"
                if owned and application is not None:
                    try:
                        if application.Documents.Count == 0:
                            application.Quit()
                        elif previous_alerts is not None:
                            application.DisplayAlerts = previous_alerts
                    except Exception as exc:
                        shared["word_close_error"] = f"{type(exc).__name__}: {exc}"
            pythoncom.CoUninitialize()

    thread = threading.Thread(target=worker, daemon=True)
    recovery: dict[str, object] | None = None
    word_close_info = {"cleanly_exited": False}
    try:
        isolation.check()
        native_deadline = time.monotonic() + args.timeout
        isolation.deadline = native_deadline
        thread.start()
        if args.style:
            deadline = native_deadline
            while time.monotonic() < deadline and not shared.get("dialog_stage"):
                if (
                    shared.get("error")
                    or isolation.error
                    or shared.get("style_already_active")
                    or shared.get("saved")
                    or not thread.is_alive()
                ):
                    break
                record_unexpected_dialogs()
                time.sleep(0.1)
            if shared.get("style_already_active"):
                style_selection = {"already_active": True, "requested": args.style}
            elif shared.get("dialog_stage") and not isolation.error:
                found = find_style_dialog(
                    int(shared["word_pid"]),
                    int(shared["document_hwnd"]),
                    max(0.0, min(native_deadline - time.monotonic(), 60.0)),
                    win32gui,
                    win32process,
                    win32con, isolation,
                )
                if found is None:
                    shared["style_selection_error"] = "Configure Bibliography dialog not found"
                else:
                    dialog, combo, ok_button, combo_ctrl_id = found
                    handled_style_hwnd = dialog

                    def check_style_owner():
                        isolation.check()
                        if not (owned_word_dialog(dialog, int(shared["document_hwnd"]), int(shared["word_pid"]),
                                                  win32gui, win32process, win32con)
                                and win32gui.IsChild(dialog, combo) and win32gui.IsChild(dialog, ok_button)):
                            raise RuntimeError("CWYW style dialog or its controls changed ownership")

                    check_style_owner()
                    before_combo = combo_items(combo, win32gui)
                    items = list(before_combo["items"])
                    if args.style not in items:
                        check_style_owner()
                        win32gui.PostMessage(dialog, win32con.WM_CLOSE, 0, 0)
                        shared["style_selection_error"] = (
                            f"Requested style {args.style!r} is not in the CWYW selector"
                        )
                    else:
                        index = items.index(args.style)
                        check_style_owner()
                        selected = select_combo(combo, index)
                        parent = win32gui.GetParent(combo)
                        for notification in (CBN_SELCHANGE, CBN_SELENDOK):
                            check_style_owner()
                            send_control_message(
                                parent,
                                win32con.WM_COMMAND,
                                combo_ctrl_id | (notification << 16),
                                combo,
                            )
                        after_combo = combo_items(combo, win32gui)
                        check_style_owner()
                        # A synchronous BM_CLICK can block outside the worker timeout.
                        # Queue it once; only macro completion and the saved audit prove success.
                        win32gui.PostMessage(ok_button, win32con.BM_CLICK, 0, 0)
                        style_selection = {
                            "before": before_combo,
                            "requested": args.style,
                            "selected_index": index,
                            "combo_ctrl_id": combo_ctrl_id,
                            "select_return": selected,
                            "after": after_combo,
                        }

        while thread.is_alive() and time.monotonic() < native_deadline:
            record_unexpected_dialogs()
            thread.join(timeout=0.25)
        if thread.is_alive():
            isolation.error = "Native formatting timed out; inspect this attempt before any further action"
            shared["needs_attention"] = True
        if word_process and not thread.is_alive():
            receipt = word_process[0]
            word_close_info.update(pid=receipt.pid, started_filetime=receipt.started)
            word_close_info["cleanly_exited"] = bool(
                not shared.get("error") and not shared.get("word_close_error") and receipt.exited()
            )
            word_close_info["exit_code"] = receipt.exit_code
        isolation.check()
    except Exception as exc:
        shared["session_error"] = f"{type(exc).__name__}: {exc}"
    finally:
        endnote_close_info = {"pid": endnote_info["pid"], "cleanly_exited": False}
        if not thread.is_alive() and not isolation.error and not shared.get("error") and word_close_info["cleanly_exited"]:
            try:
                isolation.check()
                endnote_close_info["cleanly_exited"] = target.close(timeout=15)
            except Exception as exc:
                endnote_close_info["error"] = f"{type(exc).__name__}: {exc}"
        if isolation.error:
            shared["isolation_error"] = isolation.error
        for receipt in word_process:
            receipt.close()

    after: dict[str, object] | None = None
    media_restore: dict[str, object] = {"status": "NOT_NEEDED"}
    if candidate_output.exists() and not thread.is_alive():
        audit_options = dict(
            base=source,
            expect_main=int(expected["main"]),
            expect_references=(
                int(expected["references"])
                if expected["references"] is not None
                else None
            ),
            expect_record_ids=list(expected["record_ids"]),
            expect_style=str(expected["style"]) if expected["style"] else None,
            require_superscript=bool(expected["superscript"]),
        )
        after = audit(candidate_output, **audit_options)
        diff = after.get("package_diff") or {}
        if diff.get("media_mismatch"):
            media_restore = {"status": "FAIL", "before_audit": after}
            added_or_removed = list(diff.get("added_members") or []) + list(diff.get("removed_members") or [])
            if any(name.startswith("word/media/") for name in added_or_removed):
                media_restore["error"] = "Word added or removed media; automatic byte restoration refused"
            elif after.get("verification", {}).get("package_structure", {}).get("status") == "PASS":
                restored_candidate = candidate_output.with_name("media-restored.docx")
                raw_candidate = candidate_output.with_name("native-before-media-restore.docx")
                try:
                    if raw_candidate.exists():
                        raise FileExistsError(raw_candidate)
                    restored = restore_media_from_base(candidate_output, source, restored_candidate)
                    restored_audit = audit(restored_candidate, **audit_options)
                    media_restore.update({
                        "restored_members": restored, "restored_audit": restored_audit,
                        "raw_native_output": str(raw_candidate), "raw_native_sha256": sha256_file(candidate_output),
                        "visual_qa": "UNVERIFIED",
                    })
                    if restored_audit["status"] == "PASS":
                        candidate_output.rename(raw_candidate)
                        restored_candidate.rename(candidate_output)
                        after = restored_audit
                        media_restore["status"] = "PASS"
                except Exception as exc:
                    media_restore["error"] = f"{type(exc).__name__}: {exc}"

    success = bool(
        candidate_output.exists()
        and after is not None
        and after["status"] == "PASS"
        and not thread.is_alive()
        and not shared.get("style_selection_error")
        and not shared.get("session_error")
        and not shared.get("isolation_error")
        and not shared.get("error")
        and not shared.get("word_close_error")
        and shared.get("saved")
        and word_close_info["cleanly_exited"]
        and endnote_close_info["cleanly_exited"]
    )
    if success:
        # On Windows rename fails atomically if another caller has created the destination.
        candidate_output.rename(output)
        event("published", output=str(output))
    if not thread.is_alive() and not any(candidate_dir.iterdir()):
        candidate_dir.rmdir()
    result = {
        "status": "PASS" if success else "FAIL",
        "preflight": preflight,
        "endnote_library": endnote_info,
        "endnote_close": endnote_close_info,
        "word_close": word_close_info,
        "style_selection": style_selection,
        "worker": shared,
        "thread_alive": thread.is_alive(),
        "recovery": recovery,
        "media_restore": media_restore,
        "verification": {
            "native_format": {"status": "PASS" if success and shared.get("saved") and not shared.get("error") else "FAIL"},
            "native_recovery": {"status": "NOT_PERFORMED", "policy": "failure_requires_review; no_automatic_recovery"},
            "native_reopen": {"status": "UNVERIFIED"},
            "native_roundtrip": {"status": "UNVERIFIED"},
            "visual_qa": {"status": "UNVERIFIED"},
        },
        "output_audit": after,
        "output_sha256": sha256_file(output) if output.exists() else None,
    }
    rendered = json.dumps(result, ensure_ascii=False, indent=2)
    if report_path:
        report_path.parent.mkdir(parents=True, exist_ok=True)
        with report_path.open("x", encoding="utf-8") as report:
            report.write(rendered + "\n")
    print(rendered)
    return 0 if success else 1


def main() -> int:
    from native_session import NativeLease
    lease = NativeLease("format")
    result = None
    try:
        result = _main(lease)
        return result
    finally:
        lease.finish(result == 0, "See the format report and stderr events; unresolved operations require review")


if __name__ == "__main__":
    raise SystemExit(main())
