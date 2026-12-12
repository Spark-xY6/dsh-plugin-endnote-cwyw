"""Shared, fail-closed CWYW lease and read-only desktop diagnostics.

Queue/lock design informed by felimet/endnote-for-word v1.6.0 (MIT).
This implementation keeps an interrupted operation on disk and never kills Office.
"""
from __future__ import annotations

import ctypes
from ctypes import wintypes
import hashlib
import json
import os
from pathlib import Path
import sys
import time
import uuid

MUTEX_NAME = "Local\\EndNoteForWordAgentBridge"


def state_root() -> Path:
    override = os.environ.get("ENDNOTE_CWYW_STATE_DIR")
    if override:
        root = Path(override)
        if not root.is_absolute():
            raise ValueError("ENDNOTE_CWYW_STATE_DIR must be absolute and shared by all clients")
    elif sys.platform == "darwin":
        root = Path.home() / "Library/Application Support/EndNoteCWYW"
    else:
        base = os.environ.get("LOCALAPPDATA")
        if not base:
            raise RuntimeError("LOCALAPPDATA is missing; configure one persistent absolute state directory")
        root = Path(base) / "EndNoteCWYW"
    root = root.resolve()
    if any(part.casefold().endswith(".data") or part.casefold() in {"skills", "scripts", "src", "bin", "codings"} for part in root.parts):
        raise ValueError("Store native state outside skill/code folders and EndNote .Data")
    root.mkdir(mode=0o700, parents=True, exist_ok=True)
    return root.resolve()


def digest(path: Path) -> str:
    result = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            result.update(chunk)
    return result.hexdigest()


def write_json(path: Path, value: object) -> None:
    temporary = path.with_name(path.name + "." + uuid.uuid4().hex + ".tmp")
    try:
        with temporary.open("x", encoding="utf-8") as stream:
            json.dump(value, stream, ensure_ascii=False, indent=2)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temporary, path)
    finally:
        temporary.unlink(missing_ok=True)


def event(stage: str, **detail: object) -> None:
    print("CWYW_EVENT=" + json.dumps({"stage": stage, "time": time.time(), **detail},
                                   ensure_ascii=False), file=sys.stderr, flush=True)


class NativeMutex:
    """Same-session mutex shared with the upstream bridge; errors never bypass it."""
    def __init__(self, timeout: float = 120):
        self.timeout, self.handle, self.held = timeout, None, False

    def __enter__(self):
        if sys.platform == "darwin":
            import fcntl
            # Use a per-user lock even if two clients configure different job directories.
            folder = Path.home() / "Library/Application Support/EndNoteCWYW"
            folder.mkdir(mode=0o700, parents=True, exist_ok=True)
            self.handle = (folder / "desktop.lock").open("a+b")
            deadline = time.monotonic() + self.timeout
            try:
                while True:
                    try:
                        fcntl.flock(self.handle, fcntl.LOCK_EX | fcntl.LOCK_NB)
                        self.held, self.abandoned = True, False
                        return self
                    except BlockingIOError:
                        if time.monotonic() >= deadline:
                            raise TimeoutError("Another CWYW operation holds the Mac desktop lease")
                        time.sleep(.2)
            except BaseException:
                self.handle.close()
                raise
        if sys.platform != "win32":
            raise RuntimeError("Native CWYW requires an interactive Mac or Windows desktop")
        self.kernel = ctypes.WinDLL("kernel32", use_last_error=True)
        self.kernel.CreateMutexW.argtypes = [ctypes.c_void_p, wintypes.BOOL, wintypes.LPCWSTR]
        self.kernel.CreateMutexW.restype = wintypes.HANDLE
        self.kernel.WaitForSingleObject.argtypes = [wintypes.HANDLE, wintypes.DWORD]
        self.kernel.WaitForSingleObject.restype = wintypes.DWORD
        self.kernel.ReleaseMutex.argtypes = [wintypes.HANDLE]
        self.kernel.ReleaseMutex.restype = wintypes.BOOL
        self.kernel.CloseHandle.argtypes = [wintypes.HANDLE]
        self.kernel.CloseHandle.restype = wintypes.BOOL
        self.handle = self.kernel.CreateMutexW(None, False, MUTEX_NAME)
        if not self.handle:
            raise ctypes.WinError(ctypes.get_last_error())
        deadline = time.monotonic() + self.timeout
        event("waiting_for_lock")
        try:
            while True:
                rc = self.kernel.WaitForSingleObject(self.handle, 200)
                if rc in (0, 0x80):
                    self.held = True
                    self.abandoned = rc == 0x80
                    return self
                if rc != 0x102:
                    raise ctypes.WinError(ctypes.get_last_error())
                if time.monotonic() >= deadline:
                    raise TimeoutError("Another CWYW operation holds the desktop lease; no native action started")
        except BaseException:
            self.__exit__(None, None, None)
            raise

    def __exit__(self, *_):
        if self.handle and sys.platform == "darwin":
            self.handle.close()
            self.handle, self.held = None, False
            return
        if self.handle:
            try:
                if self.held and not self.kernel.ReleaseMutex(self.handle):
                    raise ctypes.WinError(ctypes.get_last_error())
            finally:
                self.kernel.CloseHandle(self.handle)
                self.handle, self.held = None, False


def desktop_state() -> dict:
    """Read process/window metadata only; no activation, COM attachment or clicks."""
    if sys.platform == "darwin":
        from macos_cwyw import desktop
        return desktop()
    from format_cwyw import list_process_pids
    import win32gui
    import win32process
    processes = list_process_pids({"WINWORD.EXE", "ENDNOTE.EXE"})
    pids = {pid for pid, _ in processes}
    windows = []

    def collect(hwnd, _):
        pid = win32process.GetWindowThreadProcessId(hwnd)[1]
        if pid in pids and win32gui.IsWindowVisible(hwnd):
            kind = win32gui.GetClassName(hwnd)
            item = {"pid": pid, "hwnd": hwnd, "title": win32gui.GetWindowText(hwnd), "class": kind}
            if kind == "#32770" or kind.startswith("bosa_sdm"):
                controls = []

                def child(control, unused):
                    if win32gui.IsWindowVisible(control) and win32gui.GetClassName(control) in ("Button", "Static"):
                        label = win32gui.GetWindowText(control)
                        if label:
                            controls.append(label[:300])
                    return True

                win32gui.EnumChildWindows(hwnd, child, None)
                item["controls"] = controls[:25]
                item["manual_step"] = "Read this dialog. Close notices with Cancel; resolve reference/login choices yourself, then report the outcome."
            windows.append(item)
        return True

    win32gui.EnumWindows(collect, None)
    return {"processes": [{"pid": p, "name": n} for p, n in processes], "windows": windows}


class NativeLease:
    def __init__(self, operation: str):
        self.operation, self.lock, self.active = operation, None, False

    def acquire(self) -> None:
        if self.active or self.lock is not None:
            raise RuntimeError("NativeLease cannot be acquired twice")
        self.lock = NativeMutex()
        self.lock.__enter__()
        try:
            self.path = state_root() / "desktop-operation.json"
            old = json.loads(self.path.read_text(encoding="utf-8")) if self.path.exists() else {}
            if self.lock.abandoned:
                write_json(self.path, {"state": "needs_attention", "time": time.time(), "reason": "Windows reported an abandoned native mutex", "previous": old})
            if self.lock.abandoned or old.get("state") in ("running", "needs_attention"):
                raise RuntimeError("An earlier native operation needs review. Inspect its receipt and desktop, then use resolve with a review note; do not retry blindly.")
            if self.path.exists() and (not isinstance(old, dict) or old.get("state") not in ("succeeded", "reviewed")):
                raise RuntimeError("Unrecognized desktop receipt; inspect it before clearing or replacing it")
            self.receipt = {"operation": self.operation, "pid": os.getpid(), "started": time.time(), "state": "running"}
            write_json(self.path, self.receipt)
            self.active = True
        except BaseException:
            self.lock.__exit__(None, None, None)
            self.lock = None
            raise

    def finish(self, success: bool, detail: str = "") -> None:
        if not self.active:
            return
        self.receipt.update(state="succeeded" if success else "needs_attention", finished=time.time(), detail=detail)
        try:
            write_json(self.path, self.receipt)
        finally:
            self.active = False
            self.lock.__exit__(None, None, None)
            self.lock = None


def installed_styles() -> dict[str, Path]:
    if sys.platform == "darwin":
        from macos_cwyw import styles
        return styles()
    from format_cwyw import resolve_endnote_exe
    import winreg
    roots = [resolve_endnote_exe().parent / "Styles"]
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders") as key:
            documents = os.path.expandvars(winreg.QueryValueEx(key, "Personal")[0])
            roots.append(Path(documents) / "EndNote/Styles")
    except FileNotFoundError:
        pass
    styles = {}
    for root in roots:
        if root.is_dir():
            for path in sorted(root.glob("*.ens")):
                styles[path.stem] = path
    return styles


def probe(library: str | None = None) -> dict:
    import importlib.util
    if sys.platform not in {"darwin", "win32"}:
        return {"platform": sys.platform, "status": "NOT_READY", "checks": {"supported_desktop": False}}
    if sys.platform == "darwin":
        from macos_cwyw import preflight
        result = preflight(library)
        result["state_directory"] = str(state_root())
        return result
    import winreg
    from format_cwyw import resolve_endnote_exe
    result = {"platform": sys.platform, "state_directory": str(state_root()), "native_macro": "UNVERIFIED (use a copied-document format job)", "checks": {}}
    checks = result["checks"]
    for name, progid in (("word_registered", "Word.Application"), ("cwyw_registered", "EndNote.WordAddin.Connect")):
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, progid):
                checks[name] = True
        except FileNotFoundError:
            checks[name] = False
    checks["pywin32_available"] = importlib.util.find_spec("win32com") is not None
    try:
        result["endnote_executable"] = str(resolve_endnote_exe())
        result["styles"] = sorted(installed_styles())
        checks["endnote_installed"] = True
        checks["styles_available"] = bool(result["styles"])
    except (OSError, RuntimeError) as exc:
        checks["endnote_installed"] = False
        result["error"] = str(exc)
    if library:
        path = Path(library).resolve()
        checks["library_pair"] = path.suffix.lower() == ".enl" and path.is_file() and (path.with_suffix(".Data") / "sdb/sdb.eni").is_file()
        result["library"] = str(path)
    result["desktop"] = desktop_state() if checks["pywin32_available"] else {"status": "UNAVAILABLE", "reason": "pywin32 missing"}
    result["status"] = "PREFLIGHT_PASS" if all(checks.values()) else "NOT_READY"
    result["next"] = "Save and close existing Word/EndNote normally before an isolated format job. No process is closed by probe."
    return result
