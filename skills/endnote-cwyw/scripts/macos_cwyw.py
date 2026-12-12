"""Mac desktop adapter. No app-wide quit, SQL writes or blind retry of Apple events."""
from __future__ import annotations

from pathlib import Path
import os
import plistlib
import re
import subprocess
import sys
import time

from native_session import event

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "cite-from-pdfs/scripts"))
from _common import require_closed_pair

ENDNOTE = "com.ThomsonResearchSoft.EndNote"
WORD = "com.microsoft.Word"
SYSTEM_STARTUP = Path("/Library/Application Support/Microsoft/Office365/User Content.localized/Startup.localized/Word")
USER_STARTUP = Path.home() / "Library/Group Containers/UBF8T346G9.Office/User Content.localized/Startup.localized/Word"
BUNDLE = "EndNote CWYW Word 16.bundle"
REQUIREMENT = ('identifier "com.thomsonresearchsoft.cwyw" and anchor apple generic '
               'and certificate leaf[subject.OU] = "2Y4P62NL52"')


def _info(app):
    try:
        with (app / "Contents/Info.plist").open("rb") as f:
            return plistlib.load(f)
    except (OSError, plistlib.InvalidFileException):
        return {}


def _apps():
    candidates = []
    for base in (Path("/Applications"), Path.home() / "Applications"):
        candidates.extend(base.glob("EndNote*/EndNote*.app"))
        candidates.extend(base.glob("EndNote*.app"))
    return sorted({p.resolve() for p in candidates if _info(p).get("CFBundleIdentifier") == ENDNOTE})


def styles() -> dict[str, Path]:
    roots = [app.parent / "Styles" for app in _apps()]
    roots.extend((Path.home() / "Documents/EndNote/Styles", Path.home() / "Library/Application Support/EndNote/Styles"))
    return {file.stem: file for root in roots for file in sorted(root.glob("*.ens")) if file.is_file()}


def _processes():
    result = subprocess.run(["/bin/ps", "-axo", "pid=,comm="], check=True, capture_output=True,
                            text=True, errors="replace", timeout=10)
    rows = []
    for line in result.stdout.splitlines():
        match = re.match(r"^\s*(\d+)\s+(.+\.app)/Contents/MacOS/([^/]+)$", line)
        if match and (match[3] == "Microsoft Word" or re.fullmatch(r"EndNote(?: [X\d.]+)?", match[3])):
            rows.append({"pid": int(match[1]), "name": match[3], "path": match[2]})
    return rows


def desktop():
    return {"processes": _processes(), "windows": [], "window_inventory": "not_requested"}


def preflight(library=None):
    """Static preflight never launches Word, EndNote or System Events."""
    apps = _apps()
    app = apps[0] if len(apps) == 1 else None
    word = Path("/Applications/Microsoft Word.app")
    bundle = SYSTEM_STARTUP / BUNDLE
    sources = [p for root in (SYSTEM_STARTUP, USER_STARTUP) for p in root.glob("EndNote CWYW*.bundle")]
    signed = False
    if bundle.is_dir():
        signed = subprocess.run(["/usr/bin/codesign", "--verify", "--strict", "-R=" + REQUIREMENT, str(bundle)],
                                timeout=20, capture_output=True).returncode == 0
    version = _info(app).get("CFBundleShortVersionString") if app else None
    addon_version = _info(bundle).get("CFBundleShortVersionString")
    available = sorted(styles())
    checks = {
        "macos": sys.platform == "darwin", "word_installed": _info(word).get("CFBundleIdentifier") == WORD,
        "one_endnote_installation": bool(app), "official_addin_signature": signed,
        "single_system_addin": sources == [bundle], "matching_build": bool(version and version == addon_version),
        "osascript": os.access("/usr/bin/osascript", os.X_OK), "styles_available": bool(available),
    }
    if library:
        p = Path(library).resolve()
        checks["library_pair"] = p.suffix.lower() == ".enl" and p.is_file() and (p.with_suffix(".Data") / "sdb/sdb.eni").is_file()
    try:
        state = desktop()
        checks["process_inventory"] = True
    except (OSError, subprocess.SubprocessError):
        state = {"status": "UNAVAILABLE", "processes": []}
        checks["process_inventory"] = False
    return {"platform": sys.platform, "status": "PREFLIGHT_PASS" if all(checks.values()) else "NOT_READY",
            "checks": checks, "desktop": state, "styles": available, "library": str(library) if library else None,
            "word_executable": str(word), "word_version": _info(word).get("CFBundleShortVersionString"),
            "endnote_executable": str(app) if app else None, "endnote_version": version,
            "cwyw_addin": {"bundle": str(bundle), "version": addon_version, "signed": signed},
            "native_macro": "UNVERIFIED", "automation_access": "UNVERIFIED", "accessibility": "UNVERIFIED"}


def apple(script, *args, timeout=30):
    """Only constant scripts are executable. Pass all file names and values as argv."""
    try:
        proc = subprocess.run(["/usr/bin/osascript", "-", *map(str, args)], input=script, text=True,
                              capture_output=True, timeout=timeout, encoding="utf-8")
    except subprocess.TimeoutExpired as exc:
        raise TimeoutError("Apple event timed out. Inspect the original session. Do not resend.") from exc
    if proc.returncode:
        raise RuntimeError("Apple event failed. Inspect Automation/Accessibility and open dialogs. " +
                           proc.stderr.strip()[:600])
    return proc.stdout.rstrip("\r\n")


_OPEN = """
on run argv
 set expected to item 1 of argv
 set wantWord to item 2 of argv
 if wantWord is "word" then
  tell application id "com.microsoft.Word"
   if (count of documents) is not 0 then error "Close other Word documents first"
  end tell
 end if
 tell application id "com.ThomsonResearchSoft.EndNote"
  if (count of documents) is not 0 then error "Close existing EndNote libraries first"
  open (POSIX file expected as alias)
  if (count documents) is not 1 then error "Expected a single library"
  considering case
   if (POSIX path of (file of document 1 as alias)) is not expected then error "Wrong EndNote library"
  end considering
  return count (retrieve "all" records in document 1)
 end tell
end run
"""

# EndNote 2025.4.1 crashed on both 'close document' and 'close window'.
# Press only the matched, sheet-free library's own close button.
_WINDOW = """
on run argv
 set wanted to item 1 of argv
 set wantedURL to item 2 of argv
 set wantedName to item 3 of argv
 set wantedPID to (item 4 of argv) as integer
 if application id "com.ThomsonResearchSoft.EndNote" is not running then error "EndNote exited"
 tell application id "com.ThomsonResearchSoft.EndNote"
  if (count documents) is not 1 then error "Unexpected library count"
  considering case
   if (POSIX path of (file of document 1 as alias)) is not wanted then error "Library changed"
  end considering
 end tell
 tell application "System Events"
  set p to first application process whose bundle identifier is "com.ThomsonResearchSoft.EndNote"
  tell p
   if unix id is not wantedPID then error "EndNote process changed"
   set win to front window
   considering case
    if (name of win) is not wantedName or (value of attribute "AXDocument" of win) is not wantedURL then error "The target library must be the front EndNote window"
   end considering
   if (count of sheets of win) is not 0 then error "Resolve the EndNote dialog first"
   set closeButton to first button of win whose subrole is "AXCloseButton"
   if item 5 of argv is "close" then click closeButton
  end tell
 end tell
 return "matched"
end run
"""

_COUNT = """
if application id "com.ThomsonResearchSoft.EndNote" is not running then error "EndNote exited"
tell application id "com.ThomsonResearchSoft.EndNote" to return count of documents
"""


def require_idle():
    # On macOS both applications may remain running without open documents.
    result = apple("""
if application id "com.microsoft.Word" is running then
 tell application id "com.microsoft.Word"
  if (count documents) is not 0 then error "Close open Word documents first"
 end tell
end if
if application id "com.ThomsonResearchSoft.EndNote" is running then
 tell application id "com.ThomsonResearchSoft.EndNote"
  if (count documents) is not 0 then error "Close open EndNote libraries first"
 end tell
end if
return "idle"
""")
    if result != "idle":
        raise RuntimeError("Desktop is not idle")


class Library:
    """Lease is owned by the calling queue/formatter. Failed operations are never retried."""
    def __init__(self, path, timeout):
        self.path = Path(path).resolve(strict=True)
        self.timeout = float(timeout)
        if not 5 <= self.timeout <= 1800 or self.path.suffix.lower() != ".enl":
            raise ValueError("Expected a candidate .enl and a timeout between 5 and 1800 seconds")
        self.app = None
        self.pid = None

    def _pid(self):
        hosts = [r for r in _processes() if r["name"].startswith("EndNote")]
        if len(hosts) != 1 or Path(hosts[0]["path"]).resolve() != self.app:
            raise RuntimeError("Unexpected EndNote installation or process count")
        return hosts[0]["pid"]

    def check(self):
        if self.pid is None or self._pid() != self.pid:
            raise RuntimeError("EndNote exited or restarted. Inspect the candidate before retrying.")

    def window(self, action):
        self.check()
        result = apple(_WINDOW, self.path, self.path.as_uri(), self.path.name, self.pid, action, timeout=self.timeout)
        if result != "matched":
            raise RuntimeError("Cannot verify the library window")

    def open(self, *, word=False):
        info = preflight(self.path)
        failed = [k for k, ok in info["checks"].items() if not ok]
        if failed:
            raise RuntimeError("Mac preflight failed: " + ", ".join(failed))
        require_closed_pair(self.path)
        self.app = Path(info["endnote_executable"])
        event("opening_library", library=str(self.path))
        count = int(apple(_OPEN, self.path, "word" if word else "library", timeout=self.timeout))
        self.pid = self._pid()
        self.window("check")
        event("library_bound", pid=self.pid, active_count=count)
        return count

    def close(self):
        self.window("close")
        deadline = time.monotonic() + min(30, self.timeout)
        while True:
            self.check()
            if apple(_COUNT, timeout=10) == "0":
                break
            if time.monotonic() >= deadline:
                raise TimeoutError("EndNote has not released the library")
            time.sleep(.25)
        require_closed_pair(self.path)
        self.check()
        event("library_closed", pid=self.pid)
