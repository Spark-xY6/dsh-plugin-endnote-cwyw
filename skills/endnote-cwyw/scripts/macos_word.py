"""Format isolated local DOCX copies with Word for Mac and the official CWYW macro."""
from __future__ import annotations

import json
import os
from pathlib import Path
import re
import shutil
import tempfile
from xml.sax.saxutils import escape, unescape
from zipfile import ZipFile

from audit_cwyw_docx import audit, sha256_file
from macos_cwyw import apple, Library, styles
from native_session import event
from _common import check_work_path, copy_sdb_snapshot, read_endnote_active_records, read_library_id, sdb_path_for_enl
from sync_to_endnote import tree_hashes, verify_library_contents, verify_raw_records_preserved

_WORD = """
on verifyPath(actualPath, expectedPath)
 considering case
  if actualPath is not expectedPath then error "Active Word document changed"
 end considering
end verifyPath
on verifyPair(expectedLib, expectedDoc)
 if application id "com.ThomsonResearchSoft.EndNote" is not running then error "EndNote exited"
 tell application id "com.ThomsonResearchSoft.EndNote"
  if (count documents) is not 1 then error "Unexpected EndNote library count"
  considering case
   if (POSIX path of (file of document 1 as alias)) is not expectedLib then error "EndNote library changed"
  end considering
 end tell
 tell application id "com.microsoft.Word"
  if (count of documents) is not 1 then error "Unexpected Word document count"
  my verifyPath((POSIX path of (full name of active document as alias)), expectedDoc)
 end tell
end verifyPair

on run argv
 set expectedLib to item 1 of argv
 set expectedDoc to item 2 of argv
 set wordFile to POSIX file expectedDoc as alias
 set op to item 3 of argv
 set newLayout to item 4 of argv
 tell application id "com.microsoft.Word"
  if op is "open" or op is "reopen" then
   if (count of documents) is not 0 then error "Existing Word document"
   open wordFile
  end if
  my verifyPair(expectedLib, expectedDoc)
  if op is "open" then
   if (count of variables of active document) is 0 then return "NO_LAYOUT"
   if not ((name of every variable of active document) contains "EN.Layout") then return "NO_LAYOUT"
   return variable value of variable "EN.Layout" of active document
  end if
  if op is "refresh" then
   if newLayout is not "" then
    if (variable value of variable "EN.Layout" of active document) is not (item 5 of argv) then error "Layout changed"
    set variable value of variable "EN.Layout" of active document to newLayout
   end if
   my verifyPair(expectedLib, expectedDoc)
   run VB macro macro name "ENFormatBibliography"
   my verifyPair(expectedLib, expectedDoc)
   return variable value of variable "EN.Layout" of active document
  end if
  if op is "save" then
   save active document
   my verifyPair(expectedLib, expectedDoc)
   if not (saved of active document) then error "Word did not confirm save"
  else if op is not "reopen" then
   error "Unrecognized Word action"
  end if
  if (count of fields of active document) < 2 then error "Missing native fields"
  set layoutValue to variable value of variable "EN.Layout" of active document
  my verifyPair(expectedLib, expectedDoc)
  close active document saving no
  if (count of documents) is not 0 then error "Unexpected Word document after close"
  return layoutValue
 end tell
end run
"""


def _style(layout):
    matches = list(re.finditer(r"<Style>(.*?)</Style>", layout, re.DOTALL))
    if len(matches) != 1:
        raise ValueError("Expected a single native EndNote style in EN.Layout")
    return matches[0]


def _word(library, docx, style):
    def call(op, new="", previous=""):
        library.check()
        event("word_" + op)
        result = apple(_WORD, library.path, docx, op, new, previous, timeout=library.timeout)
        library.check()
        return result

    layout = call("open")
    bootstrap = layout == "NO_LAYOUT"
    if bootstrap:
        # Let CWYW itself create a native layout. No fabricated fields/variables.
        layout = call("refresh")
    match = _style(layout)
    changed = bool(style and unescape(match[1]) != style)
    if changed:
        updated = layout[:match.start(1)] + escape(style) + layout[match.end(1):]
        layout = call("refresh", updated, layout)
    elif not bootstrap:
        layout = call("refresh")
    final_style = unescape(_style(layout)[1])
    if style and final_style != style:
        raise RuntimeError("Word did not apply the requested style")
    if unescape(_style(call("save"))[1]) != final_style:
        raise RuntimeError("Unexpected style at save")
    saved_hash = sha256_file(docx)
    if unescape(_style(call("reopen"))[1]) != final_style or sha256_file(docx) != saved_hash:
        raise RuntimeError("Saved document failed the Word reopen check")
    return {"style": final_style, "native_layout_created": bootstrap, "changed_style": changed}


def _precheck(args, expected, source, output, report, library):
    if args.style_route == "dialog":
        raise ValueError("The Windows dialog route is unavailable on macOS")
    if args.style:
        match = [name for name in styles() if name.casefold() == args.style.casefold()]
        if len(match) != 1:
            raise ValueError("Expected one installed EndNote style")
        expected["style"] = match[0]
    if not expected["record_ids"]:
        raise ValueError("No positive target record IDs identified")
    check_work_path(source, ".docx")
    check_work_path(output, ".docx")
    if report:
        check_work_path(report, ".json")
    if not output.parent.is_dir():
        raise ValueError("Create the local output directory first")
    if args.output.is_symlink() or (args.report and args.report.is_symlink()):
        raise ValueError("Refusing a symbolic-link destination")
    if args.enl.is_symlink() or library.with_suffix(".Data").is_symlink():
        raise ValueError("Use a regular candidate library")
    with ZipFile(source) as z:
        if any(path.casefold().endswith("vbaproject.bin") for path in z.namelist()):
            raise ValueError("Macro-bearing documents are not supported")


def format_mac(args, lease, preflight, source, output, report):
    expected = preflight["expected"]
    library = Library(args.enl, args.timeout)
    _precheck(args, expected, source, output, report, library.path)
    db = sdb_path_for_enl(library.path)
    for path, digest in ((library.path, args.expected_library_sha256), (db, args.expected_database_sha256)):
        if digest and sha256_file(path).casefold() != digest.casefold():
            raise RuntimeError("Frozen library inputs changed")
    # Kept private on failure for manual review. Never replace a concurrent output.
    stage = Path(tempfile.mkdtemp(dir=output.parent, prefix="CWYW-Mac-"))
    candidate = stage / "candidate.docx"
    result = {"status": "FAIL", "backend": "macOS", "preflight": preflight,
              "endnote_library": {"enl": str(library.path)}, "review_directory": str(stage),
              "verification": {"native_format": {"status": "UNVERIFIED"}, "native_reopen": {"status": "UNVERIFIED"},
                               "visual_qa": {"status": "UNVERIFIED"}, "native_roundtrip": {"status": "UNVERIFIED"}}}
    try:
        shutil.copyfile(source, candidate)
        if sha256_file(candidate) != preflight["source_sha256"]:
            raise RuntimeError("Source changed before formatting")
        before = copy_sdb_snapshot(library.path, stage / "before.eni")
        attachments = tree_hashes(library.path.with_suffix('.Data') / 'PDF')
        records = read_endnote_active_records(before)
        if set(expected["record_ids"]) - records.keys():
            raise ValueError("Target record missing or in Trash")
        if preflight["existing_main_citations"]:
            identity = audit(candidate, database=before)["verification"]["reference_identity"]
            if identity["status"] != "PASS":
                raise ValueError("Existing citations are not bound to this candidate. Rebind before refreshing.")
        lease.acquire()
        if (sha256_file(db) != sha256_file(before) or sha256_file(source) != preflight["source_sha256"]
                or (args.expected_library_sha256 and sha256_file(library.path).casefold() != args.expected_library_sha256.casefold())
                or (args.expected_database_sha256 and sha256_file(before).casefold() != args.expected_database_sha256.casefold())):
            raise RuntimeError("Frozen input changed while waiting for the desktop")
        if library.open(word=True) != len(records):
            raise RuntimeError("Active record count changed before opening Word")
        result["style_selection"] = _word(library, candidate, expected["style"])
        result["verification"]["native_reopen"]["status"] = "PASS"
        library.close()
        after = copy_sdb_snapshot(library.path, stage / "after.eni")
        if read_library_id(after) != read_library_id(before):
            raise RuntimeError("Target library identity changed")
        verify_raw_records_preserved(before, after, [])
        verify_library_contents(before, after, library.path, {}, attachments)
        proof = audit(candidate, base=source, database=after, expect_main=expected["main"],
                      expect_references=expected["references"], expect_record_ids=expected["record_ids"],
                      expect_style=expected["style"], require_superscript=expected["superscript"])
        result["output_audit"] = proof
        if proof["status"] != "PASS" or sha256_file(candidate) != proof["sha256"]:
            raise RuntimeError("Native output failed field, identity or media checks")
        if sha256_file(source) != preflight["source_sha256"] or sha256_file(db) != sha256_file(after):
            raise RuntimeError("Inputs changed after validation")
        os.link(candidate, output)
        result["output_sha256"] = proof["sha256"]
        result["verification"]["native_format"]["status"] = "PASS"
        result["status"] = "PASS"
        result.pop("review_directory")
        event("published", output=str(output))
        try:
            shutil.rmtree(stage)
        except OSError as exc:
            result["cleanup_warning"] = str(exc)
            result["review_directory"] = str(stage)
    except Exception as exc:
        result["error"] = f"{type(exc).__name__}: {exc}"
        result["verification"]["native_format"]["status"] = "FAIL"
        result["status"] = "FAIL"
    rendered = json.dumps(result, ensure_ascii=False, indent=2)
    if report:
        report.parent.mkdir(parents=True, exist_ok=True)
        with report.open("x", encoding="utf-8") as stream:
            stream.write(rendered + "\n")
    print(rendered)
    return 0 if result["status"] == "PASS" else 1
