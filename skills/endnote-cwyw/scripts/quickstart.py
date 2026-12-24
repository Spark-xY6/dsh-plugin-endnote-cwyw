# /// script
# requires-python = ">=3.10"
# dependencies = []
# ///
"""Zero-setup quickstart trial, auto-routed triage, and one-page Chinese HTML/MD/JSON report."""

from __future__ import annotations

import argparse
from contextlib import closing
import ctypes
from ctypes import wintypes
from datetime import datetime, timezone
import hashlib
import html
import importlib
import importlib.util
import json
import os
from pathlib import Path, PureWindowsPath
import re
import shutil
import sqlite3
import subprocess
import sys
import tempfile
from xml.sax.saxutils import escape, quoteattr
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile

if sys.platform == "win32":
    import winreg

SCRIPTS_DIR = Path(__file__).resolve().parent
CITE_SCRIPTS_DIR = SCRIPTS_DIR.parents[1] / "cite-from-pdfs" / "scripts"
for _p in (str(SCRIPTS_DIR), str(CITE_SCRIPTS_DIR)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

from _common import require_closed_pair, text as endnote_text
from audit_cwyw_docx import audit as audit_cwyw
from discover_library import discover as discover_libraries, is_link as is_reparse_or_link
from pdf_check import check_pdf

SCHEMA = "endnote-quickstart-triage/1"
VERSION = "0.13.0"
# A standalone ZIP has no repository root. Its grandparent may be the user's
# entire project or Downloads folder, neither of which is plugin code.
SKILL_ROOTS = (SCRIPTS_DIR.parent, CITE_SCRIPTS_DIR.parent)
PLUGIN_ROOT = SCRIPTS_DIR.parents[2] if SCRIPTS_DIR.parents[1].name == "skills" and (
    SCRIPTS_DIR.parents[2] / "package.json"
).is_file() else None
UNSAFE_DIR_NAMES = {".git", "skills", "scripts", "src", "bin", "codings"}
DEMO_LIBRARY_ID = "demo-endnote-lib-0120"
DEMO_RECORDS = {
    60: {
        "author": "Wiegrebe, Lutz",
        "year": "2008",
        "title": "An autocorrelation model of bat sonar",
        "journal": "Journal of Comparative Physiology A",
        "volume": "194",
        "pages": "597-609",
        "doi": "10.1007/s00359-008-0336-z",
        "pdf_rel": "wiegrebe-2008/missing-paper.pdf",
        "create_pdf": False,
    },
    2470: {
        "author": "Sandve, Geir Kjetil\nNekrutenko, Anton\nTaylor, James\nHovig, Eivind",
        "year": "2013",
        "title": "Ten simple rules for reproducible computational research",
        "journal": "PLOS Computational Biology",
        "volume": "9",
        "pages": "e1003285",
        "doi": "10.1371/journal.pcbi.1003285",
        "pdf_rel": "sandve-2013/paper.pdf",
        "create_pdf": True,
    },
    99: {
        "author": "Trap, Calibration",
        "year": "2021",
        "title": "Unrelated calibration trap paper that typed [99] must never bind",
        "journal": "Journal of Synthetic Traps",
        "volume": "12",
        "pages": "1-8",
        "doi": "10.5555/trap-record-99",
        "pdf_rel": "",
        "create_pdf": False,
    },
}


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest().upper()


def _has_unsafe_output_ancestor(candidate: Path) -> bool:
    for part in (candidate, *candidate.parents):
        name = part.name.casefold()
        if name.endswith(".data") or name in UNSAFE_DIR_NAMES:
            return True
    return False


def _is_linked_path(path: Path) -> bool:
    if path.is_symlink():
        return True
    try:
        return is_reparse_or_link(path)
    except (FileNotFoundError, NotADirectoryError):
        return False


def _assert_regular_no_links(path: Path) -> Path:
    """Reject symlinks, Windows reparse points, and cloud placeholders along every existing component."""
    raw = path.expanduser().absolute()
    current = Path(raw.anchor)
    for part in raw.parts[1:]:
        current = current.parent if part == ".." else current / part
        if _is_linked_path(current):
            raise ValueError(f"Symlink, junction, or cloud-placeholder component is outside quickstart scope: {current}")
    return raw


def validate_out_dir(out_dir: Path) -> Path:
    raw = out_dir.expanduser().absolute()
    if _is_linked_path(raw):
        raise ValueError(f"Refusing symlink or reparse-point output directory: {out_dir}")
    resolved = raw.resolve()
    if resolved.exists() and not resolved.is_dir():
        raise ValueError(f"Output path exists and is not a directory: {out_dir}")
    def restricted(path):
        return (_has_unsafe_output_ancestor(path)
                or (PLUGIN_ROOT is not None and path.is_relative_to(PLUGIN_ROOT))
                or any(path.is_relative_to(folder) for folder in SKILL_ROOTS))

    if restricted(raw) or restricted(resolved):
        hint = next((p / "endnote-review" for p in resolved.parents
                     if p != p.parent and not restricted(p)), None)
        example = f' Example: --out-dir "{hint}"' if hint else ""
        raise ValueError(f"Output directory must be outside .Data, plugin and code directories: {out_dir}.{example}")
    return resolved


def validate_input_file(path: Path, suffix: str) -> Path:
    raw = _assert_regular_no_links(path)
    resolved = raw.resolve(strict=True)
    if not resolved.is_file() or resolved.suffix.casefold() != suffix:
        raise ValueError(f"Expected an existing {suffix} file: {path}")
    return resolved


def _publish_report(source: Path, target: Path) -> None:
    """Publish one staged file without replacing a concurrent writer's output."""
    if os.name == "nt":
        os.rename(source, target)
    else:
        os.link(source, target)


def _write_reports_atomic(out_dir: Path, payload: dict[str, str]) -> None:
    """Publish each staged report exclusively and only roll back our own files."""
    targets = {name: out_dir / name for name in payload}
    for path in targets.values():
        if path.exists() or path.is_symlink():
            raise FileExistsError(f"Refusing to overwrite existing output: {path}")
    out_dir.mkdir(parents=True, exist_ok=True)
    staged: list[tuple[Path, Path]] = []
    published: list[tuple[Path, os.stat_result]] = []
    try:
        for name, text_value in payload.items():
            fd, tmp_name = tempfile.mkstemp(prefix=f".{name}.", suffix=".tmp", dir=out_dir)
            tmp_path = Path(tmp_name)
            try:
                with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as handle:
                    handle.write(text_value)
            except Exception:
                tmp_path.unlink(missing_ok=True)
                raise
            staged.append((tmp_path, targets[name]))
        for tmp_path, dest_path in staged:
            identity = tmp_path.stat()
            _publish_report(tmp_path, dest_path)
            published.append((dest_path, identity))
    except Exception:
        for target, identity in published:
            try:
                if os.path.samestat(identity, target.lstat()):
                    target.unlink()
            except FileNotFoundError:
                pass
        raise
    finally:
        for tmp_path, _ in staged:
            tmp_path.unlink(missing_ok=True)


def _is_endnote_running_win32() -> bool:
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

    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel32.CreateToolhelp32Snapshot.argtypes = (wintypes.DWORD, wintypes.DWORD)
    kernel32.CreateToolhelp32Snapshot.restype = wintypes.HANDLE
    for fn in (kernel32.Process32FirstW, kernel32.Process32NextW):
        fn.argtypes = (wintypes.HANDLE, ctypes.POINTER(PROCESSENTRY32W))
        fn.restype = wintypes.BOOL
    kernel32.CloseHandle.argtypes = (wintypes.HANDLE,)
    kernel32.CloseHandle.restype = wintypes.BOOL

    snap = kernel32.CreateToolhelp32Snapshot(0x00000002, 0)
    if snap in (None, ctypes.c_void_p(-1).value):
        raise ctypes.WinError(ctypes.get_last_error())
    try:
        entry = PROCESSENTRY32W()
        entry.dwSize = ctypes.sizeof(PROCESSENTRY32W)
        ok = kernel32.Process32FirstW(snap, ctypes.byref(entry))
        if not ok:
            raise ctypes.WinError(ctypes.get_last_error())
        while ok:
            if entry.szExeFile.casefold() == "endnote.exe":
                return True
            ok = kernel32.Process32NextW(snap, ctypes.byref(entry))
        err = ctypes.get_last_error()
        if err != 18:
            raise ctypes.WinError(err)
        return False
    finally:
        kernel32.CloseHandle(snap)


def is_endnote_running() -> bool:
    if sys.platform == "win32":
        return _is_endnote_running_win32()
    if sys.platform == "darwin":
        proc = subprocess.run(
            ["/bin/ps", "-axo", "comm="],
            stdin=subprocess.DEVNULL,
            capture_output=True,
            text=True,
            errors="replace",
            timeout=5,
            check=True,
        )
        for line in proc.stdout.splitlines():
            exe_name = Path(line.strip()).name if line.strip() else ""
            if re.fullmatch(r"EndNote(?: [X\d.]+)?", exe_name):
                return True
        return False
    return False


def _reg_app_present(subkeys: list[str], *, require_exe_file: bool = True) -> bool:
    if sys.platform != "win32":
        return False
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        for subkey in subkeys:
            try:
                with winreg.OpenKey(hive, subkey) as key:
                    if not require_exe_file:
                        return True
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
                return True
    return False


def _pywin32_imports_ok() -> bool:
    if sys.platform != "win32":
        return False
    for mod in ("win32com.client", "win32gui", "win32file", "win32process", "win32api"):
        try:
            importlib.import_module(mod)
        except (ImportError, OSError):
            return False
    return True


def probe_capabilities() -> dict[str, object]:
    modules = {
        "lxml": bool(importlib.util.find_spec("lxml")),
        "pymupdf": bool(importlib.util.find_spec("pymupdf") or importlib.util.find_spec("fitz")),
        "python_docx": bool(importlib.util.find_spec("docx")),
        "httpx": bool(importlib.util.find_spec("httpx")),
        "pywin32": _pywin32_imports_ok() if sys.platform == "win32" else None,
    }
    if sys.platform == "win32":
        word_ok = _reg_app_present([
            r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe",
            r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe",
        ])
        endnote_ok = _reg_app_present([
            r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\EndNote.exe",
            r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\EndNote.exe",
        ])
        cwyw_ok = _reg_app_present(
            [
                r"Software\Microsoft\Office\Word\Addins\EndNote.WordAddin.Connect",
                r"SOFTWARE\WOW6432Node\Microsoft\Office\Word\Addins\EndNote.WordAddin.Connect",
            ],
            require_exe_file=False,
        )
    elif sys.platform == "darwin":
        word_ok = Path("/Applications/Microsoft Word.app").exists()
        endnote_ok = any(
            app.exists()
            for base in (Path("/Applications"), Path.home() / "Applications")
            for pattern in ("EndNote*.app", "EndNote*/EndNote*.app")
            for app in base.glob(pattern)
        )
        cwyw_ok = word_ok and endnote_ok
    else:
        word_ok = False
        endnote_ok = False
        cwyw_ok = False

    native_missing = []
    if not word_ok:
        native_missing.append("Microsoft Word")
    if not endnote_ok:
        native_missing.append("EndNote Desktop")
    if sys.platform == "win32" and not cwyw_ok:
        native_missing.append("EndNote CWYW Word add-in")
    if sys.platform == "win32" and not modules["pywin32"]:
        native_missing.append("pywin32")
    if not modules["lxml"]:
        native_missing.append("lxml")
    if not modules["python_docx"]:
        native_missing.append("python-docx")

    return {
        "python_version": sys.version.split()[0],
        "platform": sys.platform,
        "instant_stdlib_ready": True,
        "instant_features_zh": [
            "30 秒体验样例（--demo）",
            "Word 活引文 / 临时标记 / 疑似手打编号筛查",
            "改稿前后显示对照（--base）",
            "有限范围自动找 .enl 文献库与只读附件核对",
        ],
        "optional_modules": modules,
        "desktop": {"word_detected": word_ok, "endnote_detected": endnote_ok, "cwyw_detected": cwyw_ok},
        "native_formatting_ready": not native_missing,
        "native_missing": native_missing,
    }


def _demo_endnote_xml(record_id: int) -> str:
    rec = DEMO_RECORDS[record_id]
    authors = [line.strip() for line in rec["author"].splitlines() if line.strip()]
    first_family = authors[0].split(",", 1)[0].strip()
    authors_xml = "".join(f"<author>{escape(a)}</author>" for a in authors)
    return (
        f"<EndNote><Cite><Author>{escape(first_family)}</Author><Year>{rec['year']}</Year>"
        f"<RecNum>{record_id}</RecNum><record><rec-number>{record_id}</rec-number>"
        f'<foreign-keys><key app="EN" db-id="{DEMO_LIBRARY_ID}">{record_id}</key></foreign-keys>'
        f'<ref-type name="Journal Article">17</ref-type>'
        f"<contributors><authors>{authors_xml}</authors></contributors>"
        f"<titles><title>{escape(rec['title'])}</title><secondary-title>{escape(rec['journal'])}</secondary-title></titles>"
        f"<dates><year>{rec['year']}</year></dates>"
        f"<volume>{escape(rec['volume'])}</volume><pages>{escape(rec['pages'])}</pages>"
        f"<electronic-resource-num>{escape(rec['doi'])}</electronic-resource-num>"
        f"</record></Cite></EndNote>"
    )


def _en_field_xml(code: str, display: str, *, superscript: bool = False) -> str:
    rpr = '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>' if superscript else ""
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        f'<w:r><w:instrText xml:space="preserve">{escape(code)}</w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        f"<w:r>{rpr}<w:t>{escape(display)}</w:t></w:r>"
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


def _en_reflist_paragraphs(entries: list[str]) -> list[str]:
    """Build multi-paragraph ADDIN EN.REFLIST field so each bibliography line occupies its own paragraph."""
    begin_runs = (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText>ADDIN EN.REFLIST</w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
    )
    end_run = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    if len(entries) == 1:
        return [f"<w:p>{begin_runs}<w:r><w:t>{escape(entries[0])}</w:t></w:r>{end_run}</w:p>"]
    out = [f"<w:p>{begin_runs}<w:r><w:t>{escape(entries[0])}</w:t></w:r></w:p>"]
    for line in entries[1:-1]:
        out.append(f"<w:p><w:r><w:t>{escape(line)}</w:t></w:r></w:p>")
    out.append(f"<w:p><w:r><w:t>{escape(entries[-1])}</w:t></w:r>{end_run}</w:p>")
    return out


def _write_demo_docx(path: Path, paragraphs_xml: list[str], style: str, record_ids: list[int]) -> None:
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    office_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
    content_types = (
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
        "</Types>"
    )
    root_rels = (
        f'<Relationships xmlns="{rel_ns}">'
        f'<Relationship Id="rDoc" Type="{office_rel}officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )
    doc_rels = (
        f'<Relationships xmlns="{rel_ns}">'
        f'<Relationship Id="rSettings" Type="{office_rel}settings" Target="settings.xml"/>'
        "</Relationships>"
    )
    document_xml = f'<w:document xmlns:w="{w_ns}"><w:body>{"".join(paragraphs_xml)}</w:body></w:document>'
    items = "".join(f"<item>{rid}</item>" for rid in sorted(record_ids))
    settings_xml = (
        f'<w:settings xmlns:w="{w_ns}"><w:docVars>'
        f'<w:docVar w:name="EN.Layout" w:val={quoteattr(f"<Style>{style}</Style>")}/>'
        f'<w:docVar w:name="EN.Libraries" w:val={quoteattr(f"<Libraries>{items}</Libraries>")}/>'
        "</w:docVars></w:settings>"
    )
    with ZipFile(path, "x", ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", content_types)
        archive.writestr("_rels/.rels", root_rels)
        archive.writestr("word/_rels/document.xml.rels", doc_rels)
        archive.writestr("word/document.xml", document_xml)
        archive.writestr("word/settings.xml", settings_xml)


def _demo_pdf() -> bytes:
    """One printable synthetic page, including a valid cross-reference table."""
    stream = b"BT /F1 12 Tf 24 200 Td (Demo attachment only - not the original article.) Tj ET\n"
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 360 240] /Contents 4 0 R "
        b"/Resources << /Font << /F1 5 0 R >> >> >>",
        b"<< /Length %d >>\nstream\n" % len(stream) + stream + b"endstream",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    ]
    data = bytearray(b"%PDF-1.4\n")
    offsets = []
    for number, obj in enumerate(objects, 1):
        offsets.append(len(data))
        data.extend(b"%d 0 obj\n" % number + obj + b"\nendobj\n")
    xref = len(data)
    count = len(objects) + 1
    data.extend(b"xref\n0 %d\n0000000000 65535 f \n" % count)
    for offset in offsets:
        data.extend(b"%010d 00000 n \n" % offset)
    data.extend(b"trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n" % (count, xref))
    return bytes(data)


def create_demo_sandbox(out_dir: Path) -> tuple[Path, Path, Path]:
    demo_dir = out_dir / "demo-inputs"
    if demo_dir.exists():
        raise FileExistsError(f"Refusing to overwrite existing demo directory: {demo_dir}")
    demo_dir.mkdir(parents=True, exist_ok=False)

    enl = demo_dir / "DemoLib.enl"
    enl.write_bytes(f"Synthetic EndNote Demo Library Marker (quickstart v{VERSION})".encode("ascii"))
    sdb = demo_dir / "DemoLib.Data" / "sdb" / "sdb.eni"
    sdb.parent.mkdir(parents=True, exist_ok=True)
    with closing(sqlite3.connect(sdb)) as conn, conn:
        conn.execute(
            "CREATE TABLE refs (id INTEGER PRIMARY KEY, author TEXT, year TEXT, title TEXT, "
            "secondary_title TEXT, volume TEXT, pages TEXT, number TEXT, electronic_resource_number TEXT, "
            "abstract TEXT, url TEXT, accession_number TEXT, name_of_database TEXT, database_provider TEXT, "
            "trash_state INTEGER, notes TEXT)"
        )
        for rid, rec in DEMO_RECORDS.items():
            conn.execute(
                "INSERT INTO refs VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                (
                    rid, rec["author"], rec["year"], rec["title"], rec["journal"],
                    rec["volume"], rec["pages"], "", rec["doi"], "", "", "", "", "", 0, "",
                ),
            )
        conn.execute("CREATE TABLE misc (code INTEGER, subcode INTEGER, value TEXT)")
        conn.execute("INSERT INTO misc VALUES (14, 0, ?)", (DEMO_LIBRARY_ID,))
        conn.execute("CREATE TABLE groups (group_id INTEGER, spec TEXT, members BLOB)")
        conn.execute("CREATE TABLE file_res (refs_id INTEGER, file_path TEXT, file_type INTEGER, file_pos INTEGER)")
        for rid, rec in DEMO_RECORDS.items():
            if rec["pdf_rel"]:
                conn.execute("INSERT INTO file_res VALUES (?,?,1,0)", (rid, rec["pdf_rel"]))
                if rec["create_pdf"]:
                    pdf_target = demo_dir / "DemoLib.Data" / "PDF" / rec["pdf_rel"]
                    pdf_target.parent.mkdir(parents=True, exist_ok=True)
                    pdf_target.write_bytes(_demo_pdf())

    earlier = demo_dir / "earlier-draft.docx"
    current = demo_dir / "collaborator-draft.docx"
    cite60_apa = _en_field_xml("ADDIN EN.CITE " + _demo_endnote_xml(60), "(Wiegrebe, 2008)")
    cite2470_apa = _en_field_xml("ADDIN EN.CITE " + _demo_endnote_xml(2470), "(Sandve et al., 2013)")
    reflist_apa = _en_reflist_paragraphs([
        "Sandve, G. K., et al. (2013). Ten simple rules for reproducible computational research.",
        "Wiegrebe, L. (2008). An autocorrelation model of bat sonar.",
    ])
    _write_demo_docx(
        earlier,
        [
            f"<w:p><w:r><w:t xml:space=\"preserve\">Autocorrelation bat sonar modeling was originally formalized earlier </w:t></w:r>{cite60_apa}<w:r><w:t>.</w:t></w:r></w:p>",
            f"<w:p><w:r><w:t xml:space=\"preserve\">Reproducible computational rules were summarized previously </w:t></w:r>{cite2470_apa}<w:r><w:t>.</w:t></w:r></w:p>",
            *reflist_apa,
        ],
        style="APA 7th",
        record_ids=[60, 2470],
    )

    cite60_nat = _en_field_xml("ADDIN EN.CITE " + _demo_endnote_xml(60), "1", superscript=True)
    cite2470_nat = _en_field_xml("ADDIN EN.CITE " + _demo_endnote_xml(2470), "2", superscript=True)
    reflist_nat = _en_reflist_paragraphs([
        "1. Wiegrebe, L. An autocorrelation model of bat sonar. (2008).",
        "2. Sandve, G. K. et al. Ten simple rules for reproducible computational research. (2013).",
    ])
    _write_demo_docx(
        current,
        [
            '<w:p><w:r><w:t xml:space="preserve">A separate article reported this result [99]. Cohort overlap remained 95% CI [1, 2] across values[3].</w:t></w:r></w:p>',
            f"<w:p><w:r><w:t xml:space=\"preserve\">Autocorrelation bat sonar modeling was originally formalized earlier.</w:t></w:r>{cite60_nat}</w:p>",
            f"<w:p><w:r><w:t xml:space=\"preserve\">Reproducible computational rules were summarized previously.</w:t></w:r>{cite2470_nat}</w:p>",
            '<w:p><w:r><w:t xml:space="preserve">A follow-up protocol remains unformatted {Pending, 2025 #2}.</w:t></w:r></w:p>',
            *reflist_nat,
        ],
        style="Nature",
        record_ids=[60, 2470],
    )
    return current, earlier, enl


def _load_library_summary_stdlib(snapshot: Path) -> tuple[str, int, list[tuple[int, str, int, int]]]:
    with closing(sqlite3.connect(snapshot.resolve().as_uri() + "?mode=ro&immutable=1", uri=True)) as conn:
        tables = {
            r[0]
            for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()
        }
        if "refs" not in tables or "misc" not in tables:
            raise ValueError("EndNote sdb.eni is missing required refs or misc tables")
        cols = {r[1] for r in conn.execute('PRAGMA table_info("refs")').fetchall()}
        if "id" not in cols:
            raise ValueError("EndNote refs table is missing required id column")
        null_ids = int(conn.execute("SELECT COUNT(*) FROM refs WHERE id IS NULL").fetchone()[0])
        if null_ids:
            raise ValueError("EndNote refs table contains NULL record ids")
        row = conn.execute("SELECT value FROM misc WHERE code=14 AND subcode=0").fetchone()
        lib_id = endnote_text(row[0]).strip() if row else ""
        where = " WHERE COALESCE(trash_state, 0) = 0" if "trash_state" in cols else ""
        active_count = int(conn.execute(f"SELECT COUNT(*) FROM refs{where}").fetchone()[0])
        links: list[tuple[int, str, int, int]] = []
        if "file_res" in tables:
            fcols = {r[1] for r in conn.execute('PRAGMA table_info("file_res")').fetchall()}
            if not {"refs_id", "file_path", "file_type", "file_pos"} <= fcols:
                raise ValueError("EndNote file_res table is missing required columns")
            for r in conn.execute(
                "SELECT refs_id, file_path, file_type, file_pos FROM file_res WHERE refs_id IS NOT NULL ORDER BY refs_id, file_pos, file_path"
            ).fetchall():
                links.append((int(r[0]), str(r[1] or ""), int(r[2] or 0), int(r[3] or 0)))
    return lib_id, active_count, links


def _classify_attachment_link(pdf_root: Path, root_resolved: Path, raw_stored: str,
                              *, details: dict | None = None) -> tuple[int, str, str, str]:
    """Return (priority_rank, status_code, label_zh, rel_or_raw). Higher rank wins over lower safely."""
    raw = raw_stored.strip()
    normalized = raw.replace("\\", "/")
    if not raw or "\x00" in raw or PureWindowsPath(raw).is_absolute() or PureWindowsPath(raw).drive or normalized.startswith("/") or ":" in normalized:
        return 4, "EXTERNAL_PATH", f"外部路径或无效附件地址（{raw or '空'}）", raw
    segments = [seg for seg in normalized.split("/") if seg and seg != "."]
    if ".." in segments or not segments:
        return 4, "UNSAFE_PATH", f"不安全路径（{raw}）", raw
    curr = pdf_root
    for seg in segments:
        curr = curr / seg
        try:
            if _is_linked_path(curr):
                return 4, "UNSAFE_LINK", f"链接或云端占位文件（{raw}）", raw
        except OSError:
            return 1, "MISSING", f"附件路径不可读（{raw}）", raw
    try:
        resolved = curr.resolve() if curr.exists() else (root_resolved.joinpath(*segments))
        if not resolved.is_relative_to(root_resolved):
            return 4, "UNSAFE_PATH", f"越界路径（{raw}）", raw
        if not resolved.exists():
            return 1, "MISSING", f"库内记录有链接但缺少文件（{raw}）", raw
        if resolved.is_file() and resolved.suffix.casefold() == ".pdf":
            probe = check_pdf(resolved)
            if details is not None:
                details.update(probe)
            rank = 3 if probe["status"] == "PRESENT" else 2
            return rank, probe["status"], f"{probe['label_zh']}（{normalized}）", normalized
        return 2, "NOT_PDF", f"非 PDF 附件（{normalized}）", normalized
    except OSError:
        return 1, "MISSING", f"附件无法读取（{raw}）", raw


def _inspect_pdf_presence(enl: Path, links: list[tuple[int, str, int, int]], cited_ids: set[int]) -> dict[int, dict[str, object]]:
    enl_data = enl.with_suffix(".Data")
    pdf_root = enl_data / "PDF"
    root_resolved = pdf_root.resolve() if pdf_root.exists() else (enl_data.resolve() / "PDF")
    root_unsafe = _is_linked_path(pdf_root)

    outcomes: dict[int, list[tuple[int, str, str, str]]] = {rid: [] for rid in cited_ids}
    checks = {rid: [] for rid in cited_ids}
    for rid, stored, kind, _ in links:
        if kind != 1 or rid not in cited_ids:
            continue
        detail = {"open_check": "UNVERIFIED", "content_match": "UNVERIFIED"}
        result = ((4, "UNSAFE_LINK", ".Data/PDF 目录本身为符号链接或云端占位", stored.strip())
                  if root_unsafe else _classify_attachment_link(pdf_root, root_resolved, stored, details=detail))
        outcomes[rid].append(result)
        checks[rid].append({**detail, "path": result[3], "status": result[1], "label_zh": result[2]})

    by_record: dict[int, dict[str, object]] = {}
    for rid in cited_ids:
        items = outcomes[rid]
        if not items:
            by_record[rid] = {"status": "NO_LINK", "label_zh": "库内未挂 PDF 附件", "files": [], "checks": []}
            continue
        # Order-independent precedence: unsafe/external security defects (4) > present PDF (3) > non-PDF (2) > missing (1).
        best_rank = max(item[0] for item in items)
        chosen = next(item for item in items if item[0] == best_rank)
        label = chosen[2]
        extra = [item[2] for item in items if item is not chosen and item[1] != "PRESENT"]
        if extra:
            label += "。另需核对：" + "、".join(extra)
        by_record[rid] = {
            "status": chosen[1],
            "label_zh": label,
            "files": [item[3] for item in items if item[3]],
            "checks": checks[rid],
            "needs_review": chosen[1] != "PRESENT" or bool(extra),
        }
    return by_record


def _prepare_closed_snapshot(enl: Path, snap_dest: Path) -> tuple[Path, str, str, str, int, list[tuple[int, str, int, int]]]:
    enl = _check_enl_bundle_regular(enl)
    sdb = enl.with_suffix(".Data") / "sdb" / "sdb.eni"
    for suffix in ("-wal", "-journal"):
        sidecar = sdb.with_name(sdb.name + suffix)
        if sidecar.exists() and sidecar.stat().st_size:
            raise RuntimeError(f"Library has uncheckpointed SQLite sidecar ({sidecar.name}); close EndNote cleanly first.")
    require_closed_pair(enl)
    enl_hash = sha256_file(enl)
    sdb_hash = sha256_file(sdb)
    shutil.copy2(sdb, snap_dest)
    if sha256_file(snap_dest) != sdb_hash:
        raise RuntimeError("EndNote database changed while taking read-only snapshot")
    lib_id, active_count, links = _load_library_summary_stdlib(snap_dest)
    return enl, enl_hash, sdb_hash, lib_id, active_count, links


def _check_enl_bundle_regular(enl: Path) -> Path:
    enl = validate_input_file(enl, ".enl")
    data_dir = _assert_regular_no_links(enl.with_suffix(".Data"))
    sdb_dir = _assert_regular_no_links(data_dir / "sdb")
    sdb = _assert_regular_no_links(sdb_dir / "sdb.eni")
    if not data_dir.is_dir() or not sdb.is_file():
        raise ValueError(f"Expected a regular local .enl and .Data/sdb/sdb.eni pair: {enl}")
    return enl


def _discover_candidates(docx: Path, search_roots: list[Path], auto_discover: bool) -> dict[str, object] | None:
    roots: list[Path] = []
    for item in search_roots:
        resolved = item.expanduser().absolute()
        if Path(os.path.abspath(resolved)) == Path(resolved.anchor):
            raise ValueError(f"Drive/filesystem roots are not allowed in --search-root: {item}")
        roots.append(resolved)
    if not roots and auto_discover:
        parent = docx.parent
        if Path(os.path.abspath(parent)) != Path(parent.anchor):
            return discover_libraries([parent], max_depth=2, max_entries=1000, max_candidates=10)
    if not roots:
        return None
    return discover_libraries(roots, max_depth=4, max_entries=5000, max_candidates=20)


def _location_zh(row: dict) -> str:
    if "table" in row:
        return f"第 {row['table']} 张表 第 {row['row']} 行第 {row['cell']} 列（XML 第 {row['paragraph']} 段）"
    return f"正文第 {row['paragraph']} 段"


def _format_paper_label(rec: dict) -> str:
    author = rec.get("first_author_family") or "未知作者"
    year = rec.get("year") or "无年份"
    title = rec.get("title") or "无标题"
    doi = rec.get("doi") or ""
    suffix = f" · DOI {doi}" if doi else ""
    return f"{author} ({year}) — {title}{suffix}"


def _collect_structure_actions(docx_audit: dict, has_base: bool) -> tuple[list[dict], bool]:
    checks = docx_audit.get("checks", {})
    hard_keys = (
        "zip_crc", "unique_package_members", "required_members",
        "xml_parse", "relationships", "opc_structure", "balanced_fields",
    )
    failed_hard = [k for k in hard_keys if not checks.get(k, False)]
    failed_base = (
        [k for k in ("base_zip_crc", "base_unique_package_members", "media_preserved") if not checks.get(k, True)]
        if has_base
        else []
    )
    fields = docx_audit.get("fields", {})
    main_count = int(fields.get("main_citation_fields", 0))
    valid_meta_count = int(fields.get("main_fields_with_endnote_metadata", 0))
    meta_incomplete = bool(main_count and valid_meta_count != main_count)
    structure_failed = bool(failed_hard or failed_base or meta_incomplete)

    actions: list[dict] = []
    if failed_hard:
        detail_parts = [f"未通过检查：{', '.join(failed_hard)}"]
        if docx_audit.get("bad_zip_member"):
            detail_parts.append(f"CRC 损坏成员：{docx_audit['bad_zip_member']}")
        if docx_audit.get("missing_required_members"):
            detail_parts.append("缺失部件：" + ", ".join(docx_audit["missing_required_members"]))
        if docx_audit.get("xml_errors"):
            detail_parts.append("XML 错误：" + "; ".join(f"{k}: {v}" for k, v in list(docx_audit["xml_errors"].items())[:3]))
        if docx_audit.get("missing_relationship_targets"):
            rel_msgs = [
                item if isinstance(item, str) else f"{item.get('rels', '')}#{item.get('id', '')} -> {item.get('target', '')}"
                for item in docx_audit["missing_relationship_targets"][:3]
            ]
            detail_parts.append("关系异常：" + "; ".join(rel_msgs))
        if docx_audit.get("opc_errors"):
            detail_parts.append("OPC 错误：" + "; ".join(docx_audit["opc_errors"][:3]))
        actions.append({
            "id": "ACT-PKG-STRUCTURE",
            "category": "package_error",
            "severity": "error",
            "severity_zh": "阻断错误",
            "title_zh": "Word 文件包或域结构异常，已阻断通过",
            "location_zh": "全篇 DOCX 包",
            "context": "；".join(detail_parts),
            "reason_zh": "检测到 DOCX 压缩成员损坏、核心 XML 缺失、OPC 关系异常或引文域括号未成对，建议先用 Word 打开检查并另存为新副本再核对。",
            "reply_templates_zh": ["请保留原稿不动，只按上面列出的受损 XML 部件或域边界给我诊断建议。"],
        })
    if failed_base:
        diff = docx_audit.get("package_diff") or {}
        base_parts = [f"旧稿/媒体未通过：{', '.join(failed_base)}"]
        if diff.get("base_zip_crc_member"):
            base_parts.append(f"旧稿 CRC 损坏成员：{diff['base_zip_crc_member']}")
        if diff.get("media_mismatch"):
            base_parts.append("媒体资源不一致：" + ", ".join(diff["media_mismatch"][:5]))
        actions.append({
            "id": "ACT-BASE-MEDIA",
            "category": "base_media_error",
            "severity": "error",
            "severity_zh": "阻断错误",
            "title_zh": "旧稿损坏或改稿后图片/媒体资源未完整保留",
            "location_zh": "DOCX 媒体 / 基线包",
            "context": "；".join(base_parts),
            "reason_zh": "对照两稿时发现旧稿成员损坏或 word/media 图片发生增删变化，请先确认插图是否需要从旧稿恢复。",
            "reply_templates_zh": ["先不要覆盖正文，帮我列出 word/media 里丢失或被替换的图片明细。"],
        })
    return actions, structure_failed


TEMPORARY_TOKEN_RE = re.compile(r"([^{};#\r\n]+?),\s*((?:18|19|20)\d{2}[a-z]?)\s*#(\d+)")


def _match_temp_rebind_sources(marker: str, paragraph: int, unpaired_records: list[dict]) -> list[dict]:
    """Pair temporary markers with unique removed live records from --base without guessing."""
    if not unpaired_records:
        return []
    matches: list[dict] = []
    for raw_author, raw_year, raw_target in TEMPORARY_TOKEN_RE.findall(marker):
        author_key = raw_author.strip().casefold()
        year_key = raw_year.strip().casefold()
        same_para = [
            rec for rec in unpaired_records
            if rec["paragraph"] == paragraph and rec["author_key"] == author_key and rec["year_key"] == year_key
        ]
        pool = same_para if len(same_para) == 1 else [
            rec for rec in unpaired_records
            if rec["author_key"] == author_key and rec["year_key"] == year_key
        ]
        if len(pool) == 1:
            rec = pool[0]
            matches.append({
                "source_record_id": rec["original_id"],
                "target_record_id": int(raw_target),
                "previous_display": rec["display"],
                "title": rec["title"],
            })
    return matches


def _build_triage_rows(
    docx_audit: dict,
    library_check: dict | None,
    has_base: bool,
) -> tuple[list[dict], list[dict], list[dict], bool]:
    actions, structure_failed = _collect_structure_actions(docx_audit, has_base)
    inventory = docx_audit["verification"]["citation_review"]
    if inventory.get("status") == "UNVERIFIED":
        if not actions:
            actions.append({
                "id": "ACT-UNVERIFIED",
                "category": "package_error",
                "severity": "error",
                "severity_zh": "阻断错误",
                "title_zh": "引文清单未能安全解析，已停止配对",
                "location_zh": "全篇",
                "context": inventory.get("reason", "Word field stack unbalanced or malformed package"),
                "reason_zh": "原稿或对比旧稿存在结构或编码异常，先用 Word 检查另存新副本后再继续。",
                "reply_templates_zh": ["请保留原稿不动，解释为什么本次无法安全完成引文解析。"],
            })
        return [], actions, [], True

    comp = inventory.get("comparison") or {}
    paired_before_by_after: dict[int, dict] = {
        pair["after_field_index"]: pair["before"]
        for pair in comp.get("pairs", [])
    }

    fields = docx_audit.get("fields", {})
    main_count = int(fields.get("main_citation_fields", 0))
    lib_state = (library_check or {}).get("state", "")
    identity_errors = list((library_check or {}).get("reference_identity", {}).get("errors", []))
    field_error_map: dict[int, list[str]] = {}
    global_identity_errors: list[str] = []
    for err in identity_errors:
        m = re.match(r"Field\s+(\d+)(?:,\s*record\s+\d+)?:\s*(.+)$", err)
        if m:
            field_error_map.setdefault(int(m.group(1)), []).append(m.group(2))
        elif not (main_count == 0 and err == "No main citation fields available for identity checking"):
            global_identity_errors.append(err)

    if library_check and lib_state == "BLOCKED":
        actions.append({
            "id": "ACT-LIB-BLOCKED",
            "category": "library_error",
            "severity": "error",
            "severity_zh": "阻断错误",
            "title_zh": "目标 EndNote 文献库读取受阻，本次未能核对库身份",
            "location_zh": str(library_check.get("enl", "")),
            "context": str(library_check.get("reason") or "; ".join(global_identity_errors) or "Library database unavailable"),
            "reason_zh": "Word 正文体检已完成，但目标 .enl/.Data/sdb/sdb.eni 存在未落盘事务日志、损坏、缺表或软链接限制，无法信任库匹配结论。",
            "reply_templates_zh": ["先按我确认过的 EndNote 副本导出说明关闭或修复库快照，再重新核对库身份。"],
        })
    elif library_check and lib_state == "VERIFIED_CLOSED" and global_identity_errors:
        actions.append({
            "id": "ACT-LIB-IDENTITY-GLOBAL",
            "category": "identity_mismatch",
            "severity": "error",
            "severity_zh": "阻断错误",
            "title_zh": "目标文献库身份核对出现全库级异常",
            "location_zh": str(library_check.get("enl", "")),
            "context": "；".join(global_identity_errors),
            "reason_zh": "存在全库级别而非单条字段的异常（如重复记录号或库结构冲突），请勿直接覆盖原库。",
            "reply_templates_zh": ["先只读排查这个文献库的异常原因，不要写入或删改任何记录。"],
        })

    attachments = (library_check or {}).get("attachments_by_record", {})
    rows: list[dict] = []
    lib_global_incomplete = bool(library_check and (lib_state == "BLOCKED" or global_identity_errors))
    lib_verified_clean = bool(library_check and lib_state == "VERIFIED_CLOSED" and not global_identity_errors)

    for item in inventory.get("live", []):
        fidx = item["field_index"]
        records = item.get("records", [])
        before = paired_before_by_after.get(fidx)
        prev_display = before["display"] if before else "—"
        display_changed = bool(before and before["display"] != item["display"])

        rec_ids = [r["original_id"] for r in records]
        rec_labels = [_format_paper_label(r) for r in records]
        pdf_notes = []
        missing_pdfs = []
        for rid in rec_ids:
            att = attachments.get(str(rid))
            if att:
                pdf_notes.append(f"#{rid}: {att['label_zh']}")
                if att["status"] != "PRESENT" or att.get("needs_review"):
                    missing_pdfs.append(f"#{rid}")

        f_errors = field_error_map.get(fidx, [])
        if not item.get("metadata_valid") or f_errors:
            row_status = "FAIL"
            status_zh = "身份/元数据异常"
            next_zh = "核对目标文献库记录与 Word 内嵌身份（" + "；".join(f_errors or ["内嵌题录不完整"]) + "）"
            actions.append({
                "id": f"ACT-LIVE-{fidx}",
                "category": "identity_mismatch",
                "severity": "error",
                "severity_zh": "需优先处理",
                "title_zh": f"第 {fidx} 处活引文身份或元数据异常（记录 #{', #'.join(map(str, rec_ids)) or '?'}）",
                "location_zh": _location_zh(item),
                "context": f"当前显示 {item['display']!r} · 论文：{'; '.join(rec_labels) or '空'}",
                "reason_zh": "；".join(f_errors or ["内嵌元数据缺失或无效"]) + "。不能直接继续写稿，需在副本上核对并重绑到正确的目标库记录。",
                "reply_templates_zh": [
                    f"第 {fidx} 处引文（记录 #{', #'.join(map(str, rec_ids))}）身份冲突，请先在独立副本上核对《{'、'.join(r.get('title','') for r in records)}》在目标库里的真实记录号。",
                ],
            })
        elif lib_global_incomplete:
            row_status = "REVIEW"
            status_zh = "真活引文 · 库核验受阻"
            next_zh = "Word 活引文内嵌题录完整，但因目标库读取受阻，身份未闭环核对"
        elif missing_pdfs:
            row_status = "REVIEW"
            status_zh = "附件待核查"
            next_zh = "请检查附件或链接 " + "、".join(missing_pdfs)
            actions.append({
                "id": f"ACT-PDF-{fidx}",
                "category": "missing_pdf",
                "severity": "review",
                "severity_zh": "附件提醒",
                "title_zh": f"第 {fidx} 处引文对应的文献附件异常或缺失（{', '.join(missing_pdfs)}）",
                "location_zh": _location_zh(item),
                "context": "; ".join(pdf_notes or rec_labels),
                "reason_zh": "至少有一个附件缺失、不可读或路径异常。请核对文件及对应论文，再决定是否替换。",
                "reply_templates_zh": [
                    f"请检查记录 {', '.join(missing_pdfs)} 的附件，确认论文身份后再在副本中处理。",
                    f"记录 {', '.join(missing_pdfs)} 本次先保留现状，继续检查其他引文。",
                ],
            })
        else:
            row_status = "PASS"
            status_zh = "真活引文 · 身份相符" if lib_verified_clean else "真活引文（含内嵌题录）"
            next_zh = "原生刷新待验证" + ("；已对齐旧稿改前显示" if before else "")

        rows.append({
            "kind": "live",
            "kind_zh": "EndNote 活引文",
            "paragraph": item["paragraph"],
            "location_zh": _location_zh(item),
            "display": item["display"],
            "previous_display": prev_display,
            "display_changed": display_changed,
            "record_ids": rec_ids,
            "paper_summary": "；".join(rec_labels) or "内嵌题录缺失",
            "attachment_summary": "；".join(pdf_notes) if pdf_notes else ("已随库核对" if lib_verified_clean else "待闭库核对"),
            "status": row_status,
            "status_zh": status_zh,
            "next_step_zh": next_zh,
            "context": f"显示：{item['display']}" + (f"（原稿：{prev_display}）" if before else ""),
        })

    for idx, cand in enumerate(inventory.get("candidates", []), 1):
        loc = _location_zh(cand)
        marker = cand["marker"]
        ambiguous = cand.get("ambiguity") == "citation_or_index"
        rows.append({
            "kind": "typed_candidate",
            "kind_zh": "引文或数组下标" if ambiguous else "疑似手打编号",
            "paragraph": cand["paragraph"],
            "location_zh": loc,
            "display": marker,
            "previous_display": "—",
            "display_changed": False,
            "record_ids": [],
            "paper_summary": "域外纯文字（不绑定任何库记录号）",
            "attachment_summary": "—",
            "status": "REVIEW",
            "status_zh": "待你确认 · 不会自动更新",
            "next_step_zh": "告诉 AI 它指哪篇论文（作者/标题/DOI），或确认只是普通数字",
            "context": cand["context"],
        })
        actions.append({
            "id": f"ACT-TYPED-{idx}",
            "category": "typed_number",
            "severity": "review",
            "severity_zh": "待你确认",
            "title_zh": (f"{marker} 是引文还是数组下标？" if ambiguous else f"疑似手打编号 {marker}（不会随 EndNote 更新）"),
            "location_zh": loc,
            "context": cand["context"],
            "reason_zh": ("编号紧贴英文单词，可能指向文末参考文献，也可能是数组下标。请对照上下文确认，原文保持不变。"
                          if ambiguous else f"{marker} 是正文里的普通文字，没有 EndNote 身份编码。不会自动关联同号库记录。"),
            "reply_templates_zh": [
                f"{loc} 的 {marker} 是普通数字，不是参考文献，请保持原样。",
                f"{loc} 的 {marker} 要引用《请填写论文标题或 DOI》，请帮我在副本里转为真正的 EndNote 引文。",
            ],
        })

    unpaired_records = [
        {
            "paragraph": b.get("paragraph"),
            "display": b.get("display", "—"),
            "original_id": r.get("original_id"),
            "author_key": str(r.get("first_author_family") or "").strip().casefold(),
            "year_key": str(r.get("year") or "").strip().casefold(),
            "title": str(r.get("title") or ""),
        }
        for unp in comp.get("unpaired", [])
        if not unp.get("after_field_indexes")
        for b in unp.get("before", [])
        for r in b.get("records", [])
        if r.get("first_author_family") and r.get("year") and r.get("original_id")
    ]

    for idx, temp in enumerate(inventory.get("temporary", []), 1):
        loc = _location_zh(temp)
        marker = temp["marker"]
        rebind_matches = _match_temp_rebind_sources(marker, temp["paragraph"], unpaired_records)
        if rebind_matches:
            mapping_desc = "、".join(
                f"源 #{m['source_record_id']} → 目标 #{m['target_record_id']}"
                for m in rebind_matches
            )
            titles = "；".join(m["title"] for m in rebind_matches if m["title"])
            prev_disp = " / ".join(dict.fromkeys(m["previous_display"] for m in rebind_matches if m["previous_display"])) or "—"
            paper_sum = f"{mapping_desc}" + (f"（{titles}）" if titles else "")
            next_step = "半成品阶段：正文已转临时标记，尚需在副本通过 Word + EndNote 原生刷新以同步文末参考文献表"
            title_zh = f"未格式化临时引文 {marker}（{mapping_desc}，尚需原生刷新）"
            reason_zh = "已对照旧稿识别源库记录到目标库记录的迁移映射，但当前仍为花括号临时标记；需在副本上通过 Word + EndNote CWYW 原生刷新才能生成真活引文并更新文末参考文献表。"
        else:
            prev_disp = "—"
            paper_sum = "待对应库执行 EndNote 官方格式化"
            next_step = "确认所属文献库后，在副本里调用 EndNote CWYW 刷成活引文"
            title_zh = f"未格式化临时引文 {marker}"
            reason_zh = "花括号临时标记需先确认对应的 .enl 文献库，再在副本上通过 Word + EndNote CWYW 格式化成真活引文。"
        rows.append({
            "kind": "temporary",
            "kind_zh": "未格式化临时标记",
            "paragraph": temp["paragraph"],
            "location_zh": loc,
            "display": marker,
            "previous_display": prev_disp,
            "display_changed": bool(rebind_matches),
            "record_ids": [],
            "paper_summary": paper_sum,
            "attachment_summary": "—",
            "status": "REVIEW",
            "status_zh": "待用官方插件格式化",
            "next_step_zh": next_step,
            "context": temp["context"],
        })
        actions.append({
            "id": f"ACT-TEMP-{idx}",
            "category": "temporary_citation",
            "severity": "review",
            "severity_zh": "待格式化",
            "title_zh": title_zh,
            "location_zh": loc,
            "context": temp["context"],
            "reason_zh": reason_zh,
            "reply_templates_zh": [
                f"请用已选定的 .enl 文献库在独立副本里格式化 {loc} 的临时引文 {marker}，再核对身份。",
            ],
        })

    low_confidence_items: list[dict] = []
    for idx, item in enumerate(inventory.get("low_confidence_candidates", []), 1):
        loc = _location_zh(item)
        marker = item["marker"]
        unit = item.get("unit") or ""
        unit_suffix = f"（单位：{unit}）" if unit else ""
        rows.append({
            "kind": "dimensional_interval",
            "kind_zh": "带量纲区间（低置信度）",
            "paragraph": item["paragraph"],
            "location_zh": loc,
            "display": marker,
            "previous_display": "—",
            "display_changed": False,
            "record_ids": [],
            "paper_summary": f"数值区间/物理量{unit_suffix}（低置信度，非默认疑似引文）",
            "attachment_summary": "—",
            "status": "LOW_CONFIDENCE",
            "status_zh": f"低置信度 · 量纲区间（{unit or '物理单位'}）",
            "next_step_zh": "确认为普通数值区间则保持原样；若实际为文献引用再指定论文转活引文",
            "context": item["context"],
        })
        low_confidence_items.append({
            "id": f"LOW-UNIT-{idx}",
            "category": "dimensional_interval",
            "severity": "low",
            "severity_zh": "低置信度提醒",
            "unit": unit,
            "title_zh": f"带量纲数值区间 {marker} {unit}".strip(),
            "location_zh": loc,
            "context": item["context"],
            "reason_zh": f"括号数值后紧随物理单位 {unit or '量纲'}，通常为测量区间而非参考文献；已单列于低置信度区供人工确认，不自动删除或改写。",
            "reply_templates_zh": [
                f"{loc} 的 {marker} 是量纲数值区间，请保持原样。",
                f"{loc} 的 {marker} 实际是文献引用《请填写论文标题或 DOI》，请帮我在副本里转为 EndNote 引文。",
            ],
        })

    fields = docx_audit.get("fields", {})
    checks = docx_audit.get("checks", {})
    main_count = int(fields.get("main_citation_fields", 0))
    notes_temp = int(fields.get("notes_temporary_citations_remaining", 0))
    temp_total = len(inventory.get("temporary", []))
    reflist_total = int(fields.get("reference_list_fields", 0))
    if not structure_failed and temp_total > 0 and reflist_total > 0:
        actions.append({
            "id": "ACT-STAGE-STALE-REFLIST",
            "category": "intermediate_rebind_stage",
            "severity": "review",
            "severity_zh": "半成品阶段 · 尚需原生刷新",
            "title_zh": "正文已是临时标记，文末仍保留迁移/修复前的旧参考文献表（尚需原生刷新）",
            "location_zh": "正文临时标记与文末 ADDIN EN.REFLIST",
            "context": f"域外临时引文 {temp_total} 处，文末残留 ADDIN EN.REFLIST {reflist_total} 个",
            "reason_zh": "prepare_rebind / prepare-repair 只将正文 EN.CITE 改写为 {Author, Year #目标号} 临时标记，文末参考文献表不会同步更新；切勿直接交付当前半成品，请在副本上通过 Word + EndNote CWYW 执行官方刷新（ENFormatBibliography / Update Citations and Bibliography）。",
            "reply_templates_zh": ["请用目标 .enl 文献库在独立副本里完成 EndNote 原生刷新，同步更新正文活引文与文末参考文献表后再核验。"],
        })
    if notes_temp:
        actions.append({
            "id": "ACT-NOTES-TEMP",
            "category": "notes_temporary",
            "severity": "review",
            "severity_zh": "待处理",
            "title_zh": f"脚注或尾注中还有 {notes_temp} 处临时标记",
            "location_zh": "脚注 / 尾注",
            "context": f"共检出 {notes_temp} 处花括号临时标记",
            "reason_zh": "脚注/尾注内的临时标记同样需要确认目标库后通过官方插件刷新。",
            "reply_templates_zh": ["请单独列出脚注和尾注里的临时引文，先不要改原稿。"],
        })

    if not structure_failed and main_count > 0:
        if not checks.get("one_reference_list", True):
            actions.append({
                "id": "ACT-REFLIST",
                "category": "bibliography_check",
                "severity": "review",
                "severity_zh": "待你确认",
                "title_zh": f"文末 EndNote 参考文献表域数量为 {fields.get('reference_list_fields', 0)}（通常应为 1）",
                "location_zh": "文末参考文献区域",
                "context": f"ADDIN EN.REFLIST 域个数 = {fields.get('reference_list_fields', 0)}",
                "reason_zh": "正文已有活引文但缺少或存在多个文末参考文献域；请确认是否为未刷新草稿或被拆断的参考文献区。",
                "reply_templates_zh": ["先帮我说明参考文献表为什么不是 1 个，不要直接改原稿。"],
            })
        if not checks.get("field_and_settings_record_ids_match", True):
            actions.append({
                "id": "ACT-SETTINGS-SYNC",
                "category": "settings_sync",
                "severity": "review",
                "severity_zh": "待你确认",
                "title_zh": "Word 文档配置 EN.Libraries 记录号与正文活引文未完全对齐",
                "location_zh": "word/settings.xml vs word/document.xml",
                "context": "正文活引文中的记录号集合与 EN.Libraries 缓存不一致",
                "reason_zh": "常见于手删过引文却未点 Update Citations and Bibliography 刷新；交接或继续写稿前建议用副本刷新一次。",
                "reply_templates_zh": ["帮我对比正文引文和 settings.xml 里多出来或漏掉的记录号。"],
            })

    if not structure_failed and main_count == 0 and not inventory.get("candidates") and not inventory.get("temporary") and not notes_temp:
        note_lib = "已提供 .enl 目标库，但因正文中 0 处 EndNote 活引文而未执行身份比对。" if library_check else "请确认本文是否采用作者—年份纯文本引文（如 (Smith, 2020)）或尚未插入 EndNote 域。"
        actions.append({
            "id": "ACT-NO-CWYW-FIELDS",
            "category": "no_live_fields",
            "severity": "review",
            "severity_zh": "未检出活引文",
            "title_zh": "正文中未检出 EndNote 活引文、临时标记或疑似手打数字编号",
            "location_zh": "全文正文与表格",
            "context": "main_citation_fields = 0",
            "reason_zh": f"为避免把作者—年份纯文本引文或未挂接 EndNote 的稿件误报为通过，本工具按 REVIEW 提示人工确认。{note_lib}",
            "reply_templates_zh": ["这篇稿件是作者—年份纯文本引文，请帮我核对对应文献并计划导入 EndNote。"],
        })

    for idx, unp in enumerate(comp.get("unpaired", []), 1):
        before_list = unp.get("before", [])
        after_idxs = unp.get("after_field_indexes", [])
        after_label = ", ".join(f"#{i}" for i in after_idxs) if after_idxs else "无"
        titles = sorted({r.get("title", "") for b in before_list for r in b.get("records", []) if r.get("title")})
        actions.append({
            "id": f"ACT-UNPAIRED-{idx}",
            "category": "unpaired_comparison",
            "severity": "review",
            "severity_zh": "前后未一一配对",
            "title_zh": f"改稿前后有重复、增删或未一一配对的引文（{titles[0] if titles else '组 ' + str(idx)}）",
            "location_zh": f"旧稿 {len(before_list)} 处 → 新稿字段 {after_label}",
            "context": "同一文献在前后稿件中次数不同、被增删，或绑定文献库发生变化",
            "reason_zh": "为避免把不同出现位置混淆，重复或增删的引文不自动硬配对，留待人工核一眼。",
            "reply_templates_zh": ["请帮我列出前后两稿中新增、删除或重复引用的各处原文位置。"],
        })

    rows.sort(key=lambda r: (r["paragraph"], 0 if r["kind"] == "live" else 1))
    return rows, actions, low_confidence_items, structure_failed


def _choose_window_rule(mode: str, library_check: dict | None, discovered: dict | None) -> str:
    if library_check and library_check.get("state") == "DEFERRED_ENDNOTE_OPEN":
        return "检测到 EndNote 正在运行（或进程状态未知）：请先正常保存并关闭 EndNote，再重新执行同一条核对命令读取库快照（只读查 Word 无需关软件）。"
    if mode == "demo":
        return "本次体验使用独立合成样例，不会碰你的任何真实文稿或 EndNote 窗口；真实稿件纯只读查 Word 也无需开关 EndNote。"
    if library_check and library_check.get("state") == "VERIFIED_CLOSED":
        return "后续如果要让 AI 自动写入/刷样式，请保持 EndNote 关闭由脚本拉起；如果改为你自己打开 Word 点 Update Citations，请先打开目标 .enl 直到保存。"
    if library_check and library_check.get("state") == "BLOCKED":
        return "目标库读取受阻（例如有未合并事务日志或路径异常）：先打开再正常关闭 EndNote 让库完整落盘，或换到真实本地副本后再测。"
    if discovered and discovered.get("candidates"):
        return "接下来选定目标 .enl 库时：如果 EndNote 正在开着该库，请先正常保存并关闭，再交由工具做闭库快照核验。"
    return "仅检查 Word 稿件本身无需打开或关闭 EndNote；后续需要核对目标库或刷新活引文时，再按当时步骤只操作一个窗口。"


def _build_headline(
    mode: str,
    status: str,
    live_count: int,
    typed_count: int,
    temp_count: int,
    missing_pdf_count: int,
    library_check: dict | None,
    discovered: dict | None,
    *,
    low_conf_count: int = 0,
    inputs_unchanged: bool = True,
) -> str:
    if not inputs_unchanged:
        return "检测到审计期间输入文件指纹发生变化，请不要采信本次输出并重新在关闭其他编辑窗口后运行。"
    if mode == "demo" and status != "FAIL":
        return (
            f"体验样例已跑通（0 个外部依赖）：检出 {live_count} 处模拟 EndNote 活引文（其中 #60 缺库内 PDF、#2470 为演示附件）、"
            f"{typed_count} 处疑似手打 [99]（已保护 95% CI [1, 2] 与 values[3]），以及 {temp_count} 处未格式化临时标记。"
        )
    parts = [f"检出 {live_count} 处 EndNote 活引文"]
    if typed_count:
        parts.append(f"{typed_count} 处疑似手打编号待确认")
    if temp_count:
        parts.append(f"{temp_count} 处未格式化临时标记")
    if low_conf_count:
        parts.append(f"{low_conf_count} 处带量纲区间已单列低置信度提示")
    if library_check:
        state = library_check.get("state")
        if state == "DEFERRED_ENDNOTE_OPEN":
            parts.append("EndNote 当前正打开（或进程受限），库快照核验已安全延后")
        elif state == "BLOCKED":
            parts.append("目标文献库读取受阻（详见阻断项）")
        elif library_check.get("reference_identity", {}).get("status") == "FAIL" and live_count:
            parts.append("存在与目标文献库不匹配的引文记录（需重绑）")
        elif missing_pdf_count:
            parts.append(f"库身份已对齐，{missing_pdf_count} 篇被引文献缺少可用的库内 PDF 或链接不安全")
        elif any(a.get("needs_review") for a in library_check.get("attachments_by_record", {}).values()):
            parts.append("已找到库内 PDF，另有附件待核查")
        elif live_count:
            parts.append("文献身份与目标库相符，已找到 PDF，附件内容待核对")
        else:
            parts.append("因正文中无活引文未执行库比对")
    elif discovered and discovered.get("candidates"):
        parts.append(f"在附近目录找到 {len(discovered['candidates'])} 个候选 EndNote 库待你认领")
    prefix = "体验样例检查未通过：" if mode == "demo" else "未发现需处理问题：" if status == "PASS" else "发现待阻断核验问题：" if status == "FAIL" else "已完成只读体检："
    return prefix + "，".join(parts) + "。"


def _md_cell(value: object) -> str:
    text = str(value or "").replace("\r", " ").replace("\n", " ").strip()
    return text.replace("|", "\\|").replace("`", "\\`")


def _candidate_filename(cand: dict) -> str:
    if cand.get("state") == "COMPRESSED_LIBRARY" or str(cand.get("enl", "")).casefold().endswith(".enlx"):
        return f"{cand['name']}.enlx"
    return f"{cand['name']}.enl"


def _render_markdown(report: dict) -> str:
    caps = report["capabilities"]
    desktop = caps["desktop"]
    unchanged = report["inputs_unchanged"]
    fingerprint_note = (
        "只读读取，已验证原稿、旧稿与闭库文件均零字节改动"
        if unchanged
        else "警告：检查期间输入文件指纹发生变化！本次结果不可作为正式依据"
    )
    lines = [
        "# EndNote 引文体检与上手确认单",
        "",
        f"> **核心结论（{report['status']}）**：{report['headline_zh']}",
        "",
    ]
    if report["mode"] == "demo":
        lines.extend([
            "> **提示**：当前为**内置 30 秒体验样例（合成演示数据，非你的真实论文）**。样例原文件保存在本目录 `demo-inputs/` 中。",
            "",
        ])
    lines.extend([
        "## 一、输入与环境状态",
        "",
        f"- **运行模式**：`{report['mode']}`（生成时间 `{report['generated_at']}`）",
        f"- **当前只需要记住这一条窗口规则**：{report['window_rule_zh']}",
        f"- **零安装即用能力**：{'就绪' if caps['instant_stdlib_ready'] else '异常'}（Python {caps['python_version']} 标准库即可运行体验、混排筛查、两稿对照与找库）",
        f"- **桌面组件探测**：Word={'已检测到' if desktop['word_detected'] else '未检测到'}，EndNote={'已检测到' if desktop['endnote_detected'] else '未检测到'}，CWYW 加载项={'已检测到' if desktop['cwyw_detected'] else '未检测到'}",
        f"- **输入指纹防改**：`inputs_unchanged = {unchanged}`（{fingerprint_note}）",
        "",
        "## 二、文献库识别与核对状态",
        "",
    ])
    discovered = report.get("discovered_libraries") or {}
    cands = discovered.get("candidates") or []
    lib_check = report.get("library_check")
    if lib_check:
        lines.append(f"- **闭库核对状态**：`{lib_check.get('state')}`（目标库：`{_md_cell(lib_check.get('enl', ''))}`）")
        if lib_check.get("reason"):
            lines.append(f"- **说明**：{_md_cell(lib_check['reason'])}")
        lines.append("")
    elif cands:
        lines.extend([
            "| 编号 | 文献库文件 | 所在文件夹 | 路径状态 | 说明 |",
            "| --- | --- | --- | --- | --- |",
        ])
        for idx, cand in enumerate(cands, 1):
            issue_txt = "；".join(cand.get("issues") or []) or ".enl 与 .Data/sdb/sdb.eni 配套完整"
            lines.append(
                f"| {idx} | `{_md_cell(_candidate_filename(cand))}` | `{_md_cell(cand['folder'])}` | "
                f"`{_md_cell(cand['state'])}` | {_md_cell(issue_txt)} |"
            )
        if discovered.get("status") == "SEARCH_INCOMPLETE" or discovered.get("issues") or discovered.get("omitted"):
            lines.append(
                f"- **搜索范围提示（{discovered.get('status')}）**：有限深度内共检查 {discovered.get('entries_visited', 0)} 项，"
                f"跳过或受限目录/项 {len(discovered.get('omitted', []))} 个、异常 {len(discovered.get('issues', []))} 个。"
            )
        lines.append("")
    else:
        status_note = f"（搜库状态：`{discovered.get('status')}`）" if discovered else "（本次未启用或未在限定范围内找到候选库）"
        lines.append(f"- **文献库**：当前仅完成 Word 体检{status_note}。")
        lines.append("")

    lines.extend([
        "## 三、需要你拍板的事情（可直接复制发给 AI）",
        "",
    ])
    if not report["action_items"]:
        lines.append("- 本次检查范围内没有需要你额外拍板的问题。")
    else:
        for idx, act in enumerate(report["action_items"], 1):
            lines.append(f"### {idx}. [{act['severity_zh']}] {act['title_zh']}")
            lines.append(f"- **位置**：{act['location_zh']}")
            lines.append(f"- **原文或详情**：`{_md_cell(act['context'])}`")
            lines.append(f"- **为什么提醒**：{act['reason_zh']}")
            for tpl in act.get("reply_templates_zh", []):
                lines.append(f"- **可直接回复 AI**：`{_md_cell(tpl)}`")
            lines.append("")

    if report.get("low_confidence_items"):
        lines.extend([
            "### 低置信度提示：带量纲数值区间（已降低优先级，未自动删除）",
            "",
        ])
        for idx, item in enumerate(report["low_confidence_items"], 1):
            lines.append(f"{idx}. **{item['title_zh']}**（{item['location_zh']}）")
            lines.append(f"   - 原文：`{_md_cell(item['context'])}`")
            lines.append(f"   - 说明：{item['reason_zh']}")
            for tpl in item.get("reply_templates_zh", []):
                lines.append(f"   - 可回复 AI：`{_md_cell(tpl)}`")
        lines.append("")

    lines.extend([
        "## 四、逐处引文与编号对照表",
        "",
        "| 位置 | 当前显示 | 改前显示 | 类型 | 对应库记录 / 论文身份 | 附件与下一步 |",
        "| --- | --- | --- | --- | --- | --- |",
    ])
    if not report["citation_rows"]:
        lines.append("| — | — | — | — | 无可展示的引文行（请看上方待拍板或阻断项） | — |")
    for row in report["citation_rows"]:
        rids = ", ".join(f"#{r}" for r in row["record_ids"]) if row["record_ids"] else "—"
        lines.append(
            f"| {_md_cell(row['location_zh'])} | `{_md_cell(row['display'])}` | `{_md_cell(row['previous_display'])}` | "
            f"{_md_cell(row['kind_zh'])} | {_md_cell(rids)} · {_md_cell(row['paper_summary'])} | "
            f"{_md_cell(row['attachment_summary'])} · {_md_cell(row['status_zh'])}：{_md_cell(row['next_step_zh'])} |"
        )
    lines.extend([
        "",
        "## 五、输入 SHA-256 指纹与未验证边界",
        "",
        "| 文件 | SHA-256 |",
        "| --- | --- |",
    ])
    for path_str, digest in report["input_sha256"].items():
        lines.append(f"| `{_md_cell(path_str)}` | `{digest}` |")
    lines.extend([
        "",
        "- **已检查**：Word 主文档正文与普通表格内的 EndNote 活引文域（`ADDIN EN.CITE`）、未格式化花括号临时引文、常见域外数字标记（含半角/全角波浪号范围、全角括号与样式继承上标），以及（如提供闭库 `.enl`）目标库文献身份与 `.Data/PDF` 附件存在性。",
        "- **故意忽略或降级提示**：`95% CI [1, 2]` 等统计区间、`values[3]` 等数组下标、指数、页码域与修订删除线内容默认忽略；`[2, 5] m/s` 等带物理量纲区间单列低置信度提示并保留人工确认入口（仍建议人工一眼复核）。",
        "- **未检查范围**：脚注/尾注仅扫描花括号临时标记；文本框、公式、页眉页脚、作者—年份纯文本引文、论文是否真的支持那句话的科学依据，以及 Word 原生刷新/分页/视觉效果本次均未执行（标为未验证）。",
        "",
    ])
    return "\n".join(lines)


def _render_html(report: dict) -> str:
    esc = html.escape
    status = report["status"]
    badge_map = {
        "PASS": ("已通过只读体检", "badge-pass"),
        "REVIEW": ("待你逐条确认", "badge-review"),
        "FAIL": ("发现阻断问题", "badge-fail"),
    }
    badge_text, badge_cls = badge_map.get(status, ("检查完成", "badge-review"))

    counts = report["counts"]
    demo_banner = ""
    if report["mode"] == "demo":
        demo_banner = (
            '<div class="demo-banner"><strong>内置 30 秒体验样例（合成演示数据，非你的真实论文）</strong>'
            '<span>下面展示如果合作者发来一篇改乱的 Word 稿，插件怎样在 3 秒内揪出手打 [99]、未格式化标记、样式变化和缺附件记录。</span></div>'
        )
    integrity_banner = ""
    if not report["inputs_unchanged"]:
        integrity_banner = (
            '<div class="integrity-fail"><strong>严重警告：审计过程中检测到输入文件 SHA-256 指纹发生变化</strong>'
            '<span>原稿或目标库可能在运行期间被外部进程改动，本次体检结果仅供排查，请勿当作最终放行依据。</span></div>'
        )

    discovery_html = ""
    disc = report.get("discovered_libraries") or {}
    cands = disc.get("candidates") or []
    if cands or disc.get("status") == "SEARCH_INCOMPLETE" or disc.get("issues") or disc.get("omitted"):
        cand_rows = []
        for idx, c in enumerate(cands, 1):
            fname = _candidate_filename(c)
            if c.get("state") == "COMPRESSED_LIBRARY":
                prompt = f"这是压缩打包库 {c['enl']}，请提醒我先在 EndNote 里打开并保存成常规 .enl/.Data 对后再只读核对。"
                btn_lbl = "复制解压提示语"
            else:
                prompt = f"平时我用的是第 {idx} 个文献库：{c['enl']}，请先在只读副本上核对这篇论文的引用。"
                btn_lbl = "复制认领这句话"
            issue_txt = "；".join(c.get("issues") or []) or ".enl 与 .Data 数据库配套完整"
            cand_rows.append(
                f"<tr><td>{idx}</td><td><code>{esc(fname)}</code><div class=\"subpath\">{esc(c['folder'])}</div></td>"
                f"<td><span class=\"pill pill-info\">{esc(c['state'])}</span><div class=\"subnote\">{esc(issue_txt)}</div></td>"
                f"<td><button type=\"button\" class=\"copy-btn\" data-copy=\"{esc(prompt)}\">{esc(btn_lbl)}</button></td></tr>"
            )
        incomplete_note = ""
        if disc.get("status") == "SEARCH_INCOMPLETE" or disc.get("issues") or disc.get("omitted"):
            incomplete_note = (
                f'<p class="subnote" style="margin-top:8px;">搜索范围提示（<code>{esc(str(disc.get("status", "")))}</code>）：'
                f'共检查 {int(disc.get("entries_visited", 0))} 项，受限/跳过目录 {len(disc.get("omitted", []))} 个，读取异常 {len(disc.get("issues", []))} 个。</p>'
            )
        table_inner = (
            f'<div class="table-wrap"><table><thead><tr><th>#</th><th>文献库名与位置</th><th>状态</th><th>一步认领</th></tr></thead>'
            f'<tbody>{"".join(cand_rows)}</tbody></table></div>'
            if cand_rows
            else '<p class="subnote">限定搜索范围内尚未发现完整的候选库。</p>'
        )
        discovery_html = (
            '<section class="card"><h2>发现的候选 EndNote 文献库（点按钮直接认领）</h2>'
            f'{table_inner}{incomplete_note}</section>'
        )

    action_cards = []
    for idx, act in enumerate(report["action_items"], 1):
        sev_cls = "pill-fail" if act["severity"] == "error" else "pill-review"
        btns = []
        for bidx, tpl in enumerate(act.get("reply_templates_zh", [])):
            label = "复制回复给 AI" if len(act.get("reply_templates_zh", [])) == 1 else f"选项 {bidx + 1} · 复制回复"
            btns.append(
                f'<div class="reply-row"><code class="reply-preview">{esc(tpl)}</code>'
                f'<button type="button" class="copy-btn" data-copy="{esc(tpl)}">{esc(label)}</button></div>'
            )
        action_cards.append(
            f'<article class="action-item" data-severity="{esc(act["severity"])}">'
            f'<div class="action-head"><span class="pill {sev_cls}">{esc(act["severity_zh"])}</span>'
            f'<span class="loc-tag">{esc(act["location_zh"])}</span></div>'
            f'<h3>{idx}. {esc(act["title_zh"])}</h3>'
            f'<p class="ctx"><strong>原文定位/详情：</strong>{esc(act["context"])}</p>'
            f'<p class="reason">{esc(act["reason_zh"])}</p>'
            f'<div class="replies">{"".join(btns)}</div></article>'
        )
    if not action_cards:
        action_cards.append('<p class="empty-ok">当前检查范围内没有需要你额外确认的项目。</p>')

    low_conf_section = ""
    low_conf_items = report.get("low_confidence_items") or []
    if low_conf_items:
        low_cards = []
        for idx, item in enumerate(low_conf_items, 1):
            btns = []
            for bidx, tpl in enumerate(item.get("reply_templates_zh", [])):
                label = "复制回复给 AI" if len(item.get("reply_templates_zh", [])) == 1 else f"选项 {bidx + 1} · 复制回复"
                btns.append(
                    f'<div class="reply-row"><code class="reply-preview">{esc(tpl)}</code>'
                    f'<button type="button" class="copy-btn" data-copy="{esc(tpl)}">{esc(label)}</button></div>'
                )
            low_cards.append(
                f'<article class="action-item" data-severity="low">'
                f'<div class="action-head"><span class="pill pill-info">{esc(item["severity_zh"])}</span>'
                f'<span class="loc-tag">{esc(item["location_zh"])}</span></div>'
                f'<h3>{idx}. {esc(item["title_zh"])}</h3>'
                f'<p class="ctx"><strong>原文定位/详情：</strong>{esc(item["context"])}</p>'
                f'<p class="reason">{esc(item["reason_zh"])}</p>'
                f'<div class="replies">{"".join(btns)}</div></article>'
            )
        low_conf_section = (
            '<section class="card">'
            '<h2>低置信度提示 · 带量纲数值区间（已降低优先级，未自动删除）</h2>'
            f'{"".join(low_cards)}</section>'
        )

    row_html = []
    for r in report["citation_rows"]:
        filter_tags = [r["kind"]]
        if r["status"] not in ("PASS", "LOW_CONFIDENCE"):
            filter_tags.append("attention")
        if r["display_changed"]:
            filter_tags.append("changed")
        row_pill = (
            "pill-pass" if r["status"] == "PASS"
            else ("pill-fail" if r["status"] == "FAIL"
                  else ("pill-info" if r["status"] == "LOW_CONFIDENCE" else "pill-review"))
        )
        rids = ", ".join(f"#{x}" for x in r["record_ids"]) if r["record_ids"] else "—"
        search_blob = " ".join([
            r["location_zh"], r["display"], r["previous_display"], r["kind_zh"],
            rids, r["paper_summary"], r["attachment_summary"], r["status_zh"], r["next_step_zh"], r["context"],
        ]).lower()
        row_html.append(
            f'<tr class="cit-row" data-tags="{esc(" ".join(filter_tags))}" data-search="{esc(search_blob)}">'
            f'<td class="col-loc"><strong>{esc(r["location_zh"])}</strong><div class="subnote">{esc(r["kind_zh"])}</div></td>'
            f'<td class="col-disp"><span class="mono-chip">{esc(r["display"])}</span>'
            + (f'<div class="subnote">旧稿：{esc(r["previous_display"])}</div>' if r["previous_display"] != "—" else "")
            + '</td>'
            f'<td class="col-paper"><strong>{esc(rids)}</strong> {esc(r["paper_summary"])}'
            f'<div class="subnote">原文：{esc(r["context"])}</div></td>'
            f'<td class="col-status"><span class="pill {row_pill}">{esc(r["status_zh"])}</span>'
            f'<div class="subnote">{esc(r["attachment_summary"])}</div>'
            f'<div class="subnext">{esc(r["next_step_zh"])}</div></td></tr>'
        )
    if not row_html:
        row_html.append('<tr><td colspan="4" class="subnote">未解析到可显示的引文明细行（请先查看上方阻断或待拍板项）。</td></tr>')

    caps = report["capabilities"]
    native_note = (
        "本机环境初检通过。请在副本上用 Word 和 EndNote 实际刷新，确认加载项能正常工作。"
        if caps["native_formatting_ready"]
        else "当前环境可零依赖完成 Word 筛查、两稿对照与找库；若需在副本自动刷出活引文，再补齐：" + "、".join(caps["native_missing"])
    )
    sha_col_title = "SHA-256（审计前后一致）" if report["inputs_unchanged"] else "SHA-256（警告：审计前后不一致！）"
    sha_rows = "".join(
        f'<tr><td class="sha-path"><code>{esc(k)}</code></td><td><code class="sha-val">{esc(v)}</code></td></tr>'
        for k, v in report["input_sha256"].items()
    )

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>EndNote 引文体检与上手确认单</title>
<style>
:root {{
  --bg: #faf8f5;
  --card: #ffffff;
  --ink: #18222f;
  --muted: #526071;
  --line: #e4ded3;
  --accent: #1d4ed8;
  --accent-soft: #eff6ff;
  --pass-ink: #067647;
  --pass-bg: #ecfdf5;
  --review-ink: #92400e;
  --review-bg: #fffbeb;
  --fail-ink: #b42318;
  --fail-bg: #fef3f2;
  --mono: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
}}
* {{ box-sizing: border-box; }}
html, body {{ margin: 0; padding: 0; width: 100%; max-width: 100%; overflow-x: clip; background: var(--bg); color: var(--ink);
  font-family: "PingFang SC", "Microsoft YaHei", "Segoe UI", system-ui, -apple-system, sans-serif;
  line-height: 1.55; -webkit-text-size-adjust: 100%; }}
code {{ overflow-wrap: anywhere; }}
.page {{ width: 100%; max-width: 1120px; margin: 0 auto; padding: 24px 16px 48px; }}
.hero {{ background: var(--card); border: 1px solid var(--line); border-radius: 14px; padding: 22px 24px; margin-bottom: 18px;
  box-shadow: 0 2px 10px rgba(24,34,47,0.04); min-width: 0; max-width: 100%; }}
.hero-top {{ display: flex; flex-wrap: wrap; gap: 10px; align-items: center; justify-content: space-between; margin-bottom: 10px; }}
.eyebrow {{ font-size: 13px; color: var(--muted); font-weight: 600; letter-spacing: 0.02em; min-width: 0; overflow-wrap: anywhere; }}
h1 {{ margin: 6px 0 10px; font-size: clamp(20px, 3vw, 26px); line-height: 1.3; font-weight: 700; }}
.headline {{ margin: 0 0 14px; font-size: 15px; color: #243244; overflow-wrap: anywhere; }}
.demo-banner {{ background: #eff6ff; border: 1px solid #bfdbfe; color: #1e3a8a; border-radius: 10px;
  padding: 12px 14px; margin-bottom: 14px; font-size: 14px; display: flex; flex-direction: column; gap: 4px; }}
.integrity-fail {{ background: var(--fail-bg); border: 1px solid #fecaca; color: var(--fail-ink); border-radius: 10px;
  padding: 12px 14px; margin-bottom: 14px; font-size: 14px; display: flex; flex-direction: column; gap: 4px; }}
.kpi-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)); gap: 10px; margin-bottom: 14px; }}
.kpi {{ background: #f8f6f2; border: 1px solid var(--line); border-radius: 10px; padding: 10px 12px; min-width: 0; }}
.kpi .num {{ font-size: 22px; font-weight: 700; font-variant-numeric: tabular-nums; line-height: 1.2; }}
.kpi .lbl {{ font-size: 12px; color: var(--muted); margin-top: 2px; }}
.window-rule {{ background: #fffcf5; border-left: 4px solid #d97706; border-radius: 6px; padding: 10px 14px; font-size: 13.5px; color: #4a3410; overflow-wrap: anywhere; }}
.card {{ background: var(--card); border: 1px solid var(--line); border-radius: 14px; padding: 20px 22px; margin-bottom: 18px; min-width: 0; max-width: 100%; }}
h2 {{ margin: 0 0 14px; font-size: 18px; font-weight: 700; }}
h3 {{ margin: 6px 0; font-size: 15.5px; font-weight: 700; overflow-wrap: anywhere; }}
.badge-pass, .badge-review, .badge-fail, .pill {{
  display: inline-block; padding: 3px 10px; border-radius: 999px; font-size: 12px; font-weight: 700; white-space: nowrap; }}
.badge-pass, .pill-pass {{ background: var(--pass-bg); color: var(--pass-ink); border: 1px solid #a7f3d0; }}
.badge-review, .pill-review {{ background: var(--review-bg); color: var(--review-ink); border: 1px solid #fde68a; }}
.badge-fail, .pill-fail {{ background: var(--fail-bg); color: var(--fail-ink); border: 1px solid #fecaca; }}
.pill-info {{ background: var(--accent-soft); color: var(--accent); border: 1px solid #bfdbfe; }}
.action-item {{ border: 1px solid var(--line); border-radius: 10px; padding: 14px 16px; margin-bottom: 12px; background: #fcfbf9; min-width: 0; }}
.action-head {{ display: flex; flex-wrap: wrap; gap: 8px; align-items: center; margin-bottom: 4px; }}
.loc-tag {{ font-size: 12.5px; color: var(--muted); font-weight: 600; }}
.ctx {{ margin: 6px 0; font-size: 13.5px; background: #f3f0ea; padding: 8px 10px; border-radius: 6px; overflow-wrap: anywhere; }}
.reason {{ margin: 6px 0 10px; font-size: 13.5px; color: #334155; }}
.replies {{ display: flex; flex-direction: column; gap: 8px; }}
.reply-row {{ display: flex; flex-wrap: wrap; gap: 8px; align-items: center; justify-content: space-between;
  background: #ffffff; border: 1px dashed #cbd5e1; border-radius: 8px; padding: 8px 10px; min-width: 0; }}
.reply-preview {{ font-family: var(--mono); font-size: 12.5px; color: var(--ink); overflow-wrap: anywhere; min-width: 0; flex: 1 1 260px; }}
.copy-btn {{ background: var(--ink); color: #ffffff; border: none; border-radius: 7px; padding: 6px 12px;
  font-size: 12.5px; font-weight: 600; cursor: pointer; white-space: nowrap; }}
.copy-btn.copied {{ background: var(--pass-ink); }}
.manual-copy {{ display: block; width: 100%; max-width: 100%; min-width: 0; margin-top: 6px;
  font: inherit; padding: 6px; box-sizing: border-box; }}
.toolbar {{ display: flex; flex-wrap: wrap; gap: 10px; align-items: center; justify-content: space-between; margin-bottom: 12px; }}
.filter-group {{ display: flex; flex-wrap: wrap; gap: 6px; }}
.filter-btn {{ background: #f3f0ea; color: var(--ink); border: 1px solid var(--line); border-radius: 999px;
  padding: 5px 12px; font-size: 12.5px; font-weight: 600; cursor: pointer; }}
.filter-btn.active {{ background: var(--ink); color: #ffffff; border-color: var(--ink); }}
.search-input {{ border: 1px solid #cbd5e1; border-radius: 8px; padding: 7px 12px; font-size: 13px; min-width: 220px; max-width: 100%; }}
.table-wrap {{ width: 100%; max-width: 100%; overflow-x: auto; }}
table {{ width: 100%; border-collapse: collapse; font-size: 13.5px; }}
th, td {{ text-align: left; padding: 10px 10px; border-bottom: 1px solid var(--line); vertical-align: top; overflow-wrap: anywhere; }}
th {{ background: #f5f2ec; font-weight: 700; font-size: 12.5px; color: #334155; }}
.mono-chip {{ display: inline-block; font-family: var(--mono); background: #f1f5f9; border: 1px solid #e2e8f0;
  border-radius: 6px; padding: 2px 7px; font-size: 12.5px; font-weight: 600; }}
.subnote {{ font-size: 12px; color: var(--muted); margin-top: 4px; }}
.subnext {{ font-size: 12.5px; color: #1e293b; margin-top: 4px; font-weight: 500; }}
.subpath, .sha-path, .sha-val {{ font-family: var(--mono); font-size: 12px; color: var(--muted); overflow-wrap: anywhere; word-break: break-all; }}
.meta-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(260px, 1fr)); gap: 14px; font-size: 13.5px; }}
.meta-box {{ background: #faf8f5; border: 1px solid var(--line); border-radius: 10px; padding: 12px 14px; min-width: 0; }}
.meta-box ul {{ margin: 6px 0 0; padding-left: 18px; }}
.empty-ok {{ color: var(--pass-ink); font-weight: 600; margin: 0; }}
@media (max-width: 640px) {{
  .page {{ padding: 12px 10px 32px; }}
  .hero, .card {{ padding: 14px 12px; }}
  .kpi-grid {{ grid-template-columns: repeat(2, minmax(0, 1fr)); }}
  .meta-grid {{ grid-template-columns: minmax(0, 1fr); }}
  .reply-row {{ flex-direction: column; align-items: stretch; }}
  .reply-preview {{ flex: none; width: 100%; }}
  .copy-btn {{ align-self: flex-start; }}
  .toolbar {{ flex-direction: column; align-items: stretch; }}
  th, td {{ padding: 8px 6px; font-size: 12.5px; }}
  .search-input {{ min-width: 0; width: 100%; }}
}}
</style>
</head>
<body>
<main class="page">
  <section class="hero">
    <div class="hero-top">
      <span class="eyebrow">dsh-plugin-endnote-cwyw · v{esc(report['version'])} · 模式 {esc(report['mode'])} · {esc(report['generated_at'])}</span>
      <span class="{badge_cls}">{esc(badge_text)}（{esc(status)}）</span>
    </div>
    <h1>EndNote 引文体检与上手确认单</h1>
    {demo_banner}{integrity_banner}
    <p class="headline">{esc(report['headline_zh'])}</p>
    <div class="kpi-grid">
      <div class="kpi"><div class="num">{counts['live_fields']}</div><div class="lbl">EndNote 真活引文</div></div>
      <div class="kpi"><div class="num">{counts['typed_candidates']}</div><div class="lbl">疑似手打编号</div></div>
      <div class="kpi"><div class="num">{counts['temporary_markers']}</div><div class="lbl">未格式化临时标记</div></div>
      <div class="kpi"><div class="num">{counts.get('low_confidence_intervals', 0)}</div><div class="lbl">带量纲区间（低置信度）</div></div>
      <div class="kpi"><div class="num">{counts['action_items']}</div><div class="lbl">待你确认项</div></div>
    </div>
    <div class="window-rule"><strong>现在只需记住这一条：</strong>{esc(report['window_rule_zh'])}</div>
  </section>

  {discovery_html}

  <section class="card">
    <h2>需要你拍板的事（点按钮复制回复给 AI）</h2>
    {"".join(action_cards)}
  </section>

  {low_conf_section}

  <section class="card">
    <div class="toolbar">
      <h2 style="margin:0;">逐处引文与编号明细</h2>
      <input id="citSearch" class="search-input" type="search" placeholder="搜索段落、作者、标题、编号..." aria-label="搜索引文明细">
    </div>
    <div class="filter-group" style="margin-bottom:12px;">
      <button type="button" class="filter-btn active" data-filter="all">全部（{len(report['citation_rows'])}）</button>
      <button type="button" class="filter-btn" data-filter="attention">待你确认</button>
      <button type="button" class="filter-btn" data-filter="live">真活引文</button>
      <button type="button" class="filter-btn" data-filter="typed_candidate">疑似手打编号</button>
      <button type="button" class="filter-btn" data-filter="temporary">临时标记</button>
      <button type="button" class="filter-btn" data-filter="dimensional_interval">带量纲区间</button>
      <button type="button" class="filter-btn" data-filter="changed">前后有变化</button>
    </div>
    <div class="table-wrap">
      <table>
        <thead><tr><th>位置与类型</th><th>显示</th><th>对应记录与原文片段</th><th>核验状态与下一步</th></tr></thead>
        <tbody id="citTbody">{"".join(row_html)}</tbody>
      </table>
    </div>
  </section>

  <section class="card">
    <h2>运行环境、防改指纹与未验证边界</h2>
    <div class="meta-grid">
      <div class="meta-box">
        <strong>能力与依赖说明</strong>
        <p style="margin:6px 0;">{esc(native_note)}</p>
        <p class="subnote">输入防改校验：<code>inputs_unchanged = {esc(str(report['inputs_unchanged']))}</code></p>
      </div>
      <div class="meta-box">
        <strong>本次未自动检查（需人工留神）</strong>
        <ul>
          <li>脚注/尾注仅检查临时标记；文本框、公式、页眉页脚与作者—年份纯文本引文需另查。</li>
          <li>已过滤常见 <code>95% CI [1, 2]</code>、<code>values[3]</code>、指数与页码域；<code>[2, 5] m/s</code> 等带量纲区间单列低置信度提示（未自动删除），仍建议人工一眼复核。</li>
          <li>本页为静态只读体检，不代表已执行 Word 刷新、分页或论文科学支撑核验。</li>
        </ul>
      </div>
    </div>
    <div class="table-wrap" style="margin-top:12px;">
      <table><thead><tr><th>只读输入文件</th><th>{esc(sha_col_title)}</th></tr></thead><tbody>{sha_rows}</tbody></table>
    </div>
  </section>
</main>
<script>
(function () {{
  var activeFilter = 'all';
  var searchBox = document.getElementById('citSearch');
  var rows = Array.prototype.slice.call(document.querySelectorAll('#citTbody .cit-row'));
  function applyFilters() {{
    var q = (searchBox && searchBox.value ? searchBox.value : '').trim().toLowerCase();
    rows.forEach(function (row) {{
      var tags = (row.getAttribute('data-tags') || '').split(/\\s+/);
      var hay = row.getAttribute('data-search') || '';
      var okTag = activeFilter === 'all' || tags.indexOf(activeFilter) !== -1;
      var okSearch = !q || hay.indexOf(q) !== -1;
      row.style.display = (okTag && okSearch) ? '' : 'none';
    }});
  }}
  document.querySelectorAll('.filter-btn').forEach(function (btn) {{
    btn.addEventListener('click', function () {{
      document.querySelectorAll('.filter-btn').forEach(function (b) {{ b.classList.remove('active'); }});
      btn.classList.add('active');
      activeFilter = btn.getAttribute('data-filter') || 'all';
      applyFilters();
    }});
  }});
  if (searchBox) {{
    searchBox.addEventListener('input', applyFilters);
  }}
  document.querySelectorAll('.copy-btn').forEach(function (btn) {{
    btn.setAttribute('data-label', btn.textContent || '复制');
    btn.setAttribute('aria-live', 'polite');
    btn.addEventListener('click', async function () {{
      var text = btn.getAttribute('data-copy') || '';
      var orig = btn.getAttribute('data-label');
      clearTimeout(btn._copyTimer);
      btn.classList.remove('copied');
      btn.disabled = true;
      btn.textContent = '复制中…';
      if (btn._manual) {{
        btn._manual.remove();
        btn._manual = null;
      }}
      var copied = false;
      try {{
        if (navigator.clipboard && navigator.clipboard.writeText) {{
          await navigator.clipboard.writeText(text);
          copied = true;
        }}
      }} catch (error) {{ /* Local files may not have clipboard permission. */ }}
      if (!copied) {{
        var ta = document.createElement('textarea');
        ta.value = text;
        ta.readOnly = true;
        ta.className = 'manual-copy';
        ta.setAttribute('aria-label', '请手动复制以下文字');
        ta.rows = 3;
        btn.insertAdjacentElement('afterend', ta);
        ta.focus();
        ta.select();
        try {{ copied = document.execCommand('copy') === true; }} catch (error) {{ copied = false; }}
        if (copied) ta.remove();
        else btn._manual = ta;
      }}
      btn.disabled = false;
      if (!copied) {{
        btn.textContent = '复制失败，请手动复制';
        return;
      }}
      btn.textContent = '已复制';
      btn.classList.add('copied');
      btn._copyTimer = setTimeout(function () {{
        btn.textContent = orig;
        btn.classList.remove('copied');
      }}, 1600);
    }});
  }});
}})();
</script>
</body>
</html>
"""


def run_quickstart(
    *,
    demo: bool = False,
    docx: Path | None = None,
    base: Path | None = None,
    enl: Path | None = None,
    search_roots: list[Path] | None = None,
    auto_discover: bool = True,
    out_dir: Path,
    _endnote_running: bool | None = None,
) -> dict[str, object]:
    resolved_out = validate_out_dir(out_dir)
    for fname in ("report.json", "report.md", "report.html"):
        target = resolved_out / fname
        if target.exists() or target.is_symlink():
            raise FileExistsError(f"Refusing to overwrite existing report file: {target}")

    if demo:
        if any(x is not None for x in (docx, base, enl)) or search_roots:
            raise ValueError("--demo cannot be combined with --docx, --base, --enl, or --search-root")
        resolved_out.mkdir(parents=True, exist_ok=True)
        docx_path, base_path, enl_path = create_demo_sandbox(resolved_out)
        mode = "demo"
    else:
        if docx is None:
            raise ValueError("Specify --demo or --docx <path>")
        docx_path = validate_input_file(docx, ".docx")
        base_path = validate_input_file(base, ".docx") if base is not None else None
        enl_path = validate_input_file(enl, ".enl") if enl is not None else None
        if enl_path is not None:
            mode = "word_and_library"
        elif base_path is not None:
            mode = "word_compare"
        else:
            mode = "word_only"

    endnote_check_error: str | None = None
    if _endnote_running is not None:
        endnote_open = bool(_endnote_running)
    elif enl_path is not None and not demo:
        try:
            endnote_open = is_endnote_running()
        except (OSError, RuntimeError, subprocess.SubprocessError) as exc:
            endnote_open = False
            endnote_check_error = f"{type(exc).__name__}: {exc}"
    else:
        endnote_open = False

    input_hashes: dict[str, str] = {str(docx_path): sha256_file(docx_path)}
    if base_path is not None:
        input_hashes[str(base_path)] = sha256_file(base_path)

    caps = probe_capabilities()
    discovered = None
    library_check = None

    if enl_path is not None and not demo and (endnote_open or endnote_check_error):
        docx_audit = audit_cwyw(docx_path, base=base_path)
        reason = (
            f"Could not safely inspect running processes ({endnote_check_error}); skipped .Data/sdb/sdb.eni access."
            if endnote_check_error
            else "EndNote is currently open; skipped live .Data/sdb/sdb.eni access."
        )
        library_check = {
            "state": "DEFERRED_ENDNOTE_OPEN",
            "enl": str(enl_path),
            "reference_identity": {"status": "UNVERIFIED", "errors": []},
            "attachments_by_record": {},
            "reason": reason,
        }
    elif enl_path is not None:
        try:
            with tempfile.TemporaryDirectory(prefix="endnote-quickstart-") as tmp:
                snap = Path(tmp) / "snapshot.eni"
                enl_reg, enl_hash, sdb_hash, lib_id, active_count, links = _prepare_closed_snapshot(enl_path, snap)
                sdb_path = enl_reg.with_suffix(".Data") / "sdb" / "sdb.eni"
                input_hashes[str(enl_reg)] = enl_hash
                input_hashes[str(sdb_path)] = sdb_hash
                docx_audit = audit_cwyw(docx_path, base=base_path, database=snap)
                inventory = docx_audit["verification"]["citation_review"]
                cited_ids = {
                    rec["original_id"]
                    for row in inventory.get("live", [])
                    for rec in row.get("records", [])
                }
                attachments = _inspect_pdf_presence(enl_reg, links, cited_ids)
                library_check = {
                    "state": "VERIFIED_CLOSED",
                    "enl": str(enl_reg),
                    "enl_sha256": enl_hash,
                    "sdb_path": str(sdb_path),
                    "sdb_sha256": sdb_hash,
                    "library_id": lib_id,
                    "active_records": active_count,
                    "reference_identity": docx_audit["verification"]["reference_identity"],
                    "attachments_by_record": {str(k): v for k, v in sorted(attachments.items())},
                }
        except (OSError, ValueError, RuntimeError, sqlite3.Error) as exc:
            docx_audit = audit_cwyw(docx_path, base=base_path)
            err_txt = f"{type(exc).__name__}: {exc}"
            library_check = {
                "state": "BLOCKED",
                "enl": str(enl_path),
                "reference_identity": {"status": "FAIL", "errors": [err_txt]},
                "attachments_by_record": {},
                "reason": err_txt,
            }
    else:
        docx_audit = audit_cwyw(docx_path, base=base_path)
        discovered = _discover_candidates(docx_path, search_roots or [], auto_discover=auto_discover)

    rows, actions, low_confidence_items, structure_failed = _build_triage_rows(
        docx_audit, library_check, base_path is not None
    )

    if library_check and library_check.get("state") == "DEFERRED_ENDNOTE_OPEN":
        actions.insert(0, {
            "id": "ACT-ENDNOTE-OPEN",
            "category": "endnote_open",
            "severity": "review",
            "severity_zh": "需先关 EndNote",
            "title_zh": "检测到 EndNote 正在运行或进程状态未知，本次只完成了 Word 体检",
            "location_zh": str(enl_path),
            "context": library_check["reason"],
            "reason_zh": "为防止读取未落盘缓存，未接触 .Data/sdb/sdb.eni；请先正常保存并关闭 EndNote，再重跑核对库身份与 PDF 附件。",
            "reply_templates_zh": ["我已正常保存并关闭 EndNote，请继续核对目标库身份与缺失 PDF。"],
        })

    if discovered:
        cands = discovered.get("candidates") or []
        if cands:
            cand_desc = "；".join(f"{i}. {_candidate_filename(c)}（{c['folder']}）" for i, c in enumerate(cands[:3], 1))
            first = cands[0]
            if first.get("state") == "COMPRESSED_LIBRARY":
                tpl = f"请先在 EndNote 里把打包库 {first['enl']} 打开并保存成常规 .enl/.Data 后，再继续只读核对。"
            else:
                tpl = f"平时用的是第 1 个：{first['enl']}，请继续只读核对这篇论文。"
            actions.append({
                "id": "ACT-DISCOVERED-ENL",
                "category": "library_choice",
                "severity": "review",
                "severity_zh": "待你认领库",
                "title_zh": f"在附近目录找到 {len(cands)} 个候选 EndNote 文献库",
                "location_zh": "项目 / 稿件所在目录",
                "context": cand_desc,
                "reason_zh": "工具不猜测哪个是你的长期主库，请你选出平时使用的那一个后再做文献身份与附件核对。",
                "reply_templates_zh": [tpl],
            })
        if discovered.get("status") == "SEARCH_INCOMPLETE" or discovered.get("issues") or discovered.get("omitted"):
            actions.append({
                "id": "ACT-DISCOVERY-INCOMPLETE",
                "category": "discovery_incomplete",
                "severity": "review",
                "severity_zh": "搜库范围受限",
                "title_zh": "在限定深度与预算内部分目录或链接未扫描",
                "location_zh": "候选文献库扫描范围",
                "context": (
                    f"status={discovered.get('status')}，entries_visited={discovered.get('entries_visited', 0)}，"
                    f"omitted={len(discovered.get('omitted', []))}，issues={len(discovered.get('issues', []))}"
                ),
                "reason_zh": "为避免全盘误扫或触发云盘下载，工具会跳过软链接、云端占位目录并限制最大深度；如果主库没出现在上表，请直接告诉 AI 具体目录或完整 .enl 路径。",
                "reply_templates_zh": ["我的 EndNote 主库放在 <请填写目录路径>，请只扫描那个文件夹。"],
            })

    fields = docx_audit.get("fields", {})
    main_count = int(fields.get("main_citation_fields", 0))
    identity_failed = bool(
        library_check
        and (
            library_check.get("state") == "BLOCKED"
            or (
                library_check.get("state") == "VERIFIED_CLOSED"
                and main_count > 0
                and library_check.get("reference_identity", {}).get("status") == "FAIL"
            )
        )
    )

    changed_inputs = [p for p, h in input_hashes.items() if sha256_file(Path(p)) != h]
    inputs_unchanged = not changed_inputs
    integrity_errors: list[str] = []
    if not inputs_unchanged:
        integrity_errors.append("Input hash changed during quickstart read-only run: " + ", ".join(changed_inputs))
        actions.insert(0, {
            "id": "ACT-INPUT-CHANGED",
            "category": "integrity_error",
            "severity": "error",
            "severity_zh": "阻断错误",
            "title_zh": "检查期间输入文件发生变化，结果已失效",
            "location_zh": ", ".join(changed_inputs),
            "context": "；".join(changed_inputs),
            "reason_zh": "Word 原稿或闭库数据库在静态体检期间被其他程序改写，请先关闭占用软件后重新执行。",
            "reply_templates_zh": ["请不要采信这次变动过的运行结果，提示我重新做只读核对。"],
        })

    if structure_failed or identity_failed or integrity_errors:
        status = "FAIL"
    elif actions:
        status = "REVIEW"
    else:
        status = "PASS"

    typed_count = sum(1 for r in rows if r["kind"] == "typed_candidate")
    temp_count = sum(1 for r in rows if r["kind"] == "temporary")
    missing_pdf_count = sum(
        1
        for att in ((library_check or {}).get("attachments_by_record") or {}).values()
        if att.get("status") != "PRESENT"
    )
    window_rule_zh = _choose_window_rule(mode, library_check, discovered)
    headline_zh = _build_headline(
        mode, status, main_count, typed_count, temp_count, missing_pdf_count,
        library_check, discovered, low_conf_count=len(low_confidence_items),
        inputs_unchanged=inputs_unchanged,
    )

    report = {
        "schema": SCHEMA,
        "version": VERSION,
        "generated_at": datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds"),
        "mode": mode,
        "status": status,
        "status_scope": "requested_static_checks_only",
        "headline_zh": headline_zh,
        "window_rule_zh": window_rule_zh,
        "counts": {
            "live_fields": main_count,
            "typed_candidates": typed_count,
            "temporary_markers": temp_count,
            "low_confidence_intervals": len(low_confidence_items),
            "missing_internal_pdfs": missing_pdf_count,
            "action_items": len(actions),
        },
        "action_items": actions,
        "low_confidence_items": low_confidence_items,
        "citation_rows": rows,
        "discovered_libraries": discovered,
        "library_check": library_check,
        "capabilities": caps,
        "input_sha256": input_hashes,
        "inputs_unchanged": inputs_unchanged,
        "integrity_errors": integrity_errors,
        "outputs": {
            "json": str(resolved_out / "report.json"),
            "markdown": str(resolved_out / "report.md"),
            "html": str(resolved_out / "report.html"),
        },
        "unverified": [
            "notes citation identity",
            "headers/footers/textboxes/equations",
            "plain author-date text",
            "scientific claim support",
            "native Word refresh/reopen/visual pagination",
        ],
    }

    _write_reports_atomic(
        resolved_out,
        {
            "report.json": json.dumps(report, ensure_ascii=False, indent=2) + "\n",
            "report.md": _render_markdown(report),
            "report.html": _render_html(report),
        },
    )
    return report


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--demo", action="store_true", help="Create isolated demo files and run a 30-second quickstart check.")
    parser.add_argument("--docx", type=Path, help="Word .docx manuscript to triage read-only.")
    parser.add_argument("--base", type=Path, help="Optional earlier Word .docx draft for before/after comparison.")
    parser.add_argument("--enl", type=Path, help="Optional EndNote .enl library for closed identity and PDF attachment checks.")
    parser.add_argument("--search-root", action="append", default=[], type=Path, help="Bounded folder(s) to scan for .enl candidates.")
    parser.add_argument("--no-auto-discover", action="store_true", help="Skip automatic sibling folder .enl discovery.")
    parser.add_argument("--out-dir", required=True, type=Path, help="New output folder outside .Data and repository directories.")
    parser.add_argument("--strict-review", action="store_true", help="Exit with code 2 when status is REVIEW.")
    return parser


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")
    args = build_parser().parse_args(argv)
    try:
        report = run_quickstart(
            demo=args.demo,
            docx=args.docx,
            base=args.base,
            enl=args.enl,
            search_roots=args.search_root,
            auto_discover=not args.no_auto_discover,
            out_dir=args.out_dir,
        )
        print(json.dumps({
            "status": report["status"],
            "mode": report["mode"],
            "headline_zh": report["headline_zh"],
            "counts": report["counts"],
            "outputs": report["outputs"],
        }, ensure_ascii=False))
        if report["status"] == "FAIL":
            return 1
        if args.strict_review and report["status"] == "REVIEW":
            return 2
        return 0
    except (OSError, ValueError, RuntimeError, BadZipFile, sqlite3.Error, subprocess.SubprocessError) as exc:
        print(f"Quickstart failed: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
