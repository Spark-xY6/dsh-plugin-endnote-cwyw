# /// script
# requires-python = ">=3.10"
# dependencies = ["lxml>=4.9"]
# ///
"""Read-only citation, attachment and permanent-library checks on closed copies."""

from __future__ import annotations

import argparse
from contextlib import closing
import hashlib
import json
import os
from pathlib import Path, PureWindowsPath
import re
import sqlite3
import stat
import sys
import tempfile

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "cite-from-pdfs" / "scripts"))
from _common import check_work_path, copy_sdb_snapshot, read_endnote_active_records, read_library_id, sdb_path_for_enl
from audit_cwyw_docx import audit
from inspect_endnote_snapshot import group_name, parse_members
from pdf_check import check_pdf
from rebind_cwyw import document_citations


SCHEMA = "endnote-handoff-audit/1"


def digest(path: Path) -> str:
    result = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            result.update(block)
    return result.hexdigest()


def merge_fingerprints(current: dict, observed: dict) -> None:
    for path, sha in observed.items():
        if path in current and current[path] != sha:
            raise RuntimeError(f"Input changed between audit stages: {path}")
        current[path] = sha


def regular_path(path: Path) -> Path:
    """Reject links/reparse points before resolving or reading a file."""
    path = path.absolute()
    for part in (path, *path.parents):
        if not part.exists() and not part.is_symlink():
            continue
        info = part.lstat()
        if part.is_symlink() or getattr(info, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT:
            raise ValueError(f"Symlink/reparse point is outside this audit: {part}")
    return path.resolve()


def library_snapshot(enl: Path, scratch: Path, label: str) -> dict:
    enl = regular_path(enl)
    if enl.suffix.lower() != ".enl" or not enl.is_file():
        raise ValueError(f"Expected an existing .enl and matching .Data: {enl}")
    source = regular_path(sdb_path_for_enl(enl))
    frozen = {str(enl): digest(enl), str(source): digest(source)}
    snapshot = copy_sdb_snapshot(enl, scratch / f"{label}.eni")
    if digest(snapshot) != frozen[str(source)]:
        raise RuntimeError("Database changed while copying the read-only snapshot")
    with closing(sqlite3.connect(snapshot.as_uri() + "?mode=ro&immutable=1", uri=True)) as connection:
        columns = {row[1] for row in connection.execute('PRAGMA table_info("refs")')}
        if not {"id", "trash_state", "title", "author", "year"} <= columns:
            raise ValueError("refs must expose record identity and trash_state")
        links = [tuple(row) for row in connection.execute(
            "SELECT refs_id, file_path, file_type, file_pos FROM file_res ORDER BY refs_id, file_pos, file_path")]
        groups = {}
        for gid, spec, members in connection.execute("SELECT group_id, spec, members FROM groups"):
            name = group_name(spec)
            if gid in groups:
                raise ValueError(f"Duplicate group ID: {gid!r}")
            groups[gid] = {"name": name, "spec": spec, "members": sorted(parse_members(members))}
        # Store full rows for exact preservation of protected, already-cited records.
        names = [row[1] for row in connection.execute('PRAGMA table_info("refs")')]
        rows = {int(row[names.index("id")]): tuple(row) for row in connection.execute("SELECT * FROM refs")}
    return {"enl": enl, "snapshot": snapshot, "library_id": read_library_id(snapshot),
            "records": read_endnote_active_records(snapshot), "links": links, "groups": groups,
            "raw_columns": names, "raw_rows": rows, "frozen": frozen}


def attachment_path(pdf_root: Path, stored: object) -> tuple[str, Path | None]:
    raw = str(stored or "").strip()
    normalized = raw.replace("\\", "/")
    if not raw or "\x00" in raw:
        return "INVALID_PATH", None
    if PureWindowsPath(raw).is_absolute() or PureWindowsPath(raw).drive or normalized.startswith("/") or ":" in normalized:
        return "EXTERNAL_PATH", None
    if ".." in normalized.split("/"):
        return "UNSAFE_PATH", None
    candidate = pdf_root / normalized
    try:
        candidate = regular_path(candidate)
    except ValueError:
        return "UNSAFE_LINK", None
    if not candidate.is_relative_to(pdf_root.resolve()):
        return "UNSAFE_PATH", None
    if not candidate.exists():
        return "MISSING", candidate
    if not candidate.is_file() or candidate.suffix.lower() != ".pdf":
        return "NOT_PDF_FILE", candidate
    return "PRESENT", candidate


def attachment_inventory(library: dict, cited: set[int], sources: dict[int, list[Path]]) -> dict:
    root = library["enl"].with_suffix(".Data") / "PDF"
    rows, linked, hashes, warnings = [], set(), {}, []
    probes = {}
    source_hashes = {}
    source_frozen = {}
    for rid, paths in sources.items():
        if rid not in cited:
            raise ValueError(f"Source PDF record #{rid} is not cited in the audited document")
        source_hashes[rid] = set()
        for path in paths:
            source = regular_path(path)
            if source.is_relative_to(library["enl"].with_suffix(".Data")):
                raise ValueError("Independent source PDF must be outside the audited .Data folder")
            if not source.is_file() or source.suffix.lower() != ".pdf":
                raise ValueError(f"Expected an independent source PDF: {source}")
            sha = digest(source)
            source_hashes[rid].add(sha)
            source_frozen[str(source)] = sha
    for rid, stored, kind, position in library["links"]:
        if kind != 1:
            continue
        status, path = attachment_path(root, stored)
        probe = None
        if status == "PRESENT":
            # Keep attachment_path() strictly about paths for byte-preservation audits.
            key = (path, rid in cited)
            if key not in probes:
                probes[key] = check_pdf(path, try_open=rid in cited)
            probe = probes[key]
            status = probe["status"]
        row = {"record_id": rid, "stored_path": str(stored), "file_position": position,
               "record_active": rid in library["records"], "cited": rid in cited,
               "presence": status, "source_match": "UNVERIFIED"}
        if probe:
            row["pdf_check"] = probe
        if path is not None:
            linked.add(path)
        if status == "PRESENT":
            row["bytes"] = path.stat().st_size
            if rid in sources:
                if path not in hashes:
                    hashes[path] = digest(path)
                sha = hashes[path]
                row["sha256"] = sha
                row["source_match"] = "MATCH" if sha in source_hashes[rid] else "DIFFERENT"
        elif rid in sources:
            row["source_match"] = "MISSING_OR_UNAVAILABLE"
        rows.append(row)
    orphan_files = []
    if root.exists():
        regular_path(root)
        def inventory_error(error):
            raise OSError(error.errno, f"PDF inventory incomplete: {error.strerror or error}", error.filename)
        for directory, directories, files in os.walk(root, followlinks=False, onerror=inventory_error):
            for name in list(directories):
                try:
                    regular_path(Path(directory) / name)
                except ValueError:
                    directories.remove(name)
                    warnings.append(f"Unscanned linked directory: {Path(directory) / name}")
            for name in files:
                path = Path(directory) / name
                if path.suffix.lower() != ".pdf":
                    continue
                try:
                    path = regular_path(path)
                except ValueError:
                    warnings.append(f"Unscanned linked file: {path}")
                    continue
                if path not in linked:
                    orphan_files.append(path.relative_to(root).as_posix())
    source_results = []
    for rid, expected in sorted(source_hashes.items()):
        actual = {row.get("sha256") for row in rows if row["record_id"] == rid and row["presence"] == "PRESENT"}
        source_results.append({"record_id": rid, "expected_sha256": sorted(expected),
                               "status": "PASS" if expected <= actual else "FAIL"})
    present_ids = {row["record_id"] for row in rows if row["presence"] == "PRESENT"}
    missing_cited = sorted(cited - present_ids)
    counts = {name: sum(row["presence"] == name for row in rows) for name in sorted({r["presence"] for r in rows})}
    return {"pdf_links": len(rows), "presence_counts": counts, "links": rows,
            "cited_records_without_internal_pdf": missing_cited, "orphan_pdf_files": sorted(orphan_files),
            "source_pdf_checks": source_results, "source_files": source_frozen, "warnings": warnings,
            "checked_attachment_sha256": {str(path): sha for path, sha in hashes.items()},
            "scope": "All internal PDFs screened for header and trailer. Cited PDFs also probed for first-page access when possible. "
                     "File contents hashed only for explicitly supplied source records. "
                     "Source hashes prove byte equality to supplied files, not scientific support or independent source correctness."}


def named_groups(library: dict, names: list[str]) -> dict:
    selected = {}
    for name in names:
        matches = [gid for gid, row in library["groups"].items() if row["name"] == name]
        if len(matches) != 1:
            raise ValueError(f"Required group {name!r} needs exactly one match; found {len(matches)}")
        selected[matches[0]] = library["groups"][matches[0]]
    return selected


def preservation(before: dict, after: dict, protected: set[int], group_names: list[str] | None) -> dict:
    problems = []
    if before["library_id"] != after["library_id"]:
        problems.append("Library ID differs from the baseline")
    for rid in sorted(protected):
        if rid not in after["records"]:
            problems.append(f"Protected record #{rid} is absent or in Trash")
        elif before["raw_columns"] != after["raw_columns"] or before["raw_rows"].get(rid) != after["raw_rows"].get(rid):
            problems.append(f"Protected record #{rid} changed or was absent from baseline")
    removed_links = sorted(set(before["links"]) - set(after["links"]), key=str)
    if removed_links:
        problems.append("Baseline attachment link relations were removed or changed")
    selected = named_groups(before, group_names) if group_names is not None else before["groups"]
    changed_groups = [{"id": gid, "name": row["name"]} for gid, row in selected.items()
                      if row != after["groups"].get(gid)]
    if changed_groups:
        problems.append("Required baseline group membership changed")
    changed_files, fingerprints = [], {}
    for rid, stored, kind, _ in before["links"]:
        if kind != 1:
            continue
        old_status, old = attachment_path(before["enl"].with_suffix(".Data") / "PDF", stored)
        if old_status != "PRESENT":
            continue  # Existing broken links are reported separately, never called restored.
        new_status, new = attachment_path(after["enl"].with_suffix(".Data") / "PDF", stored)
        old_hash = digest(old)
        fingerprints[str(old)] = old_hash
        new_hash = digest(new) if new_status == "PRESENT" else None
        if new_hash is not None:
            fingerprints[str(new)] = new_hash
        if new_hash != old_hash:
            changed_files.append({"record_id": rid, "stored_path": stored})
    if changed_files:
        problems.append("A previously present linked PDF is missing or changed")
    return {"status": "FAIL" if problems else "PASS", "protected_record_ids": sorted(protected),
            "checked_groups": [{"id": gid, "name": row["name"]} for gid, row in selected.items()],
            "removed_attachment_links": removed_links,
            "changed_groups": changed_groups, "changed_files": changed_files, "errors": problems,
            "checked_pdf_sha256": fingerprints,
            "scope": "Exact protected rows, selected group definitions/members, all baseline links and previously present linked PDF bytes. "
                     "This is not a deduplication merge-map audit or a full .Data tree preservation check."}


def load_project(path: Path | None) -> dict | None:
    if path is None:
        return None
    path = regular_path(path)
    value = json.loads(path.read_text(encoding="utf-8-sig"))
    if value.get("schema") != "endnote-project/1":
        raise ValueError("Expected project config schema endnote-project/1")
    if not isinstance(value.get("canonical_enl"), str) or not value["canonical_enl"]:
        raise ValueError("Project config must name canonical_enl")
    def relative(item):
        if not isinstance(item, str) or not item:
            raise ValueError("Project paths must be non-empty strings")
        p = Path(item)
        return regular_path(p if p.is_absolute() else path.parent / p)
    value["canonical_enl"] = relative(value["canonical_enl"])
    protected = value.get("protected_docx", [])
    if not isinstance(protected, list) or not protected:
        raise ValueError("Project config must explicitly name at least one protected_docx")
    value["protected_docx"] = [relative(p) for p in protected]
    names = value.get("required_groups", [])
    if not isinstance(names, list) or not all(isinstance(n, str) and n for n in names) or len(names) != len(set(names)):
        raise ValueError("required_groups must contain unique non-empty group names")
    style = value.get("expected_style")
    if style is not None and (not isinstance(style, str) or not style.strip()):
        raise ValueError("expected_style must be a non-empty string when supplied")
    value["required_groups"] = names
    value["config_sha256"] = digest(path)
    value["config_path"] = str(path)
    return value


def audit_handoff(docx: Path, enl: Path, *, source_pdfs=None, require_cited_pdf=False,
                  baseline_enl: Path | None = None, project_config: Path | None = None,
                  role="snapshot") -> dict:
    if role not in {"primary", "candidate", "snapshot"}:
        raise ValueError("role must be primary, candidate or snapshot")
    docx = regular_path(docx)
    doc_before = digest(docx)
    config = load_project(project_config)
    with tempfile.TemporaryDirectory(prefix="endnote-handoff-") as directory:
        scratch = Path(directory)
        library = library_snapshot(enl, scratch, "target")
        style = config.get("expected_style") if config else None
        word = audit(docx, database=library["snapshot"], expect_style=style)
        groups, positions = document_citations(docx)
        citations = [{"paragraph": position[0], "offset_without_whitespace": position[1],
                      "record_id": row["original_id"], "library_ids": row["library_ids"]}
                     for group, position in zip(groups, positions, strict=True) for row in group.records]
        cited = {row["record_id"] for row in citations}
        attachments = attachment_inventory(library, cited, source_pdfs or {})
        identity_report = word["verification"]["reference_identity"]
        identity_status = identity_report.get("status", "UNVERIFIED")
        identity_matches = identity_report.get("matches", [])
        identity_errors = identity_report.get("errors", [])
        for check in attachments["source_pdf_checks"]:
            rid = check["record_id"]
            rid_errors = [err for err in identity_errors if re.match(rf"Field\s+\d+,\s*record\s+{rid}:", err)]
            rid_matched = bool(
                any(m["record_id"] == rid for m in identity_matches)
                and not rid_errors
            )
            check["paper_identity_status"] = (
                "PASS" if rid_matched else ("FAIL" if identity_status == "FAIL" else "UNVERIFIED")
            )
            if check["status"] == "FAIL":
                has_present = any(
                    row["record_id"] == rid and row["presence"] == "PRESENT"
                    for row in attachments["links"]
                )
                if has_present and check["paper_identity_status"] == "PASS":
                    check["mismatch_reason"] = "ATTACHMENT_BYTES_DIFFER_SAME_PAPER_IDENTITY"
                elif not has_present:
                    invalid = any(row["record_id"] == rid and "pdf_check" in row for row in attachments["links"])
                    check["mismatch_reason"] = "UNUSABLE_INTERNAL_PDF" if invalid else "MISSING_INTERNAL_PDF"
                else:
                    check["mismatch_reason"] = "PAPER_IDENTITY_OR_RECORD_MISMATCH"
            else:
                check["mismatch_reason"] = None
        required = {"document_structure_and_identity": word["status"] == "PASS",
                    "supplied_source_pdf_matches": all(row["status"] == "PASS" for row in attachments["source_pdf_checks"])}
        if require_cited_pdf:
            required["all_cited_records_have_internal_pdf"] = not attachments["cited_records_without_internal_pdf"]
        protected, historical_protected, protected_docs = set(cited), set(), []
        citation_warnings = []
        if word["decision"] == "REVIEW":
            citation_warnings.append("Check possible citations outside fields in document_audit.verification.citation_review")
        contract = {"status": "UNVERIFIED", "reason": "No project config supplied", "role": role}
        fingerprints = {str(docx): doc_before}
        for observed in (library["frozen"], attachments["source_files"], attachments["checked_attachment_sha256"]):
            merge_fingerprints(fingerprints, observed)
        baseline = None
        if config:
            canonical = config["canonical_enl"]
            contract_errors = []
            if (role == "primary") != (library["enl"] == canonical):
                contract_errors.append("Declared library role does not match canonical_enl path")
            baseline_enl = baseline_enl or canonical
            for protected_doc in config["protected_docx"]:
                merge_fingerprints(fingerprints, {str(protected_doc): digest(protected_doc)})
                proof = audit(protected_doc, database=library["snapshot"])
                old_groups, _ = document_citations(protected_doc)
                ids = sorted({r["original_id"] for g in old_groups for r in g.records})
                protected.update(ids)
                historical_protected.update(ids)
                protected_docs.append({"path": str(protected_doc), "sha256": fingerprints[str(protected_doc)],
                                       "record_ids": ids, "status": proof["status"], "decision": proof["decision"]})
                if proof["decision"] == "REVIEW":
                    citation_warnings.append(f"Review citation markers in protected document: {protected_doc.name}")
                if proof["status"] != "PASS":
                    contract_errors.append(f"Protected document does not resolve to candidate: {protected_doc.name}")
            available_names = [row["name"] for row in library["groups"].values()]
            missing_groups = [name for name in config["required_groups"] if available_names.count(name) == 0]
            ambiguous_groups = [name for name in config["required_groups"] if available_names.count(name) > 1]
            if missing_groups:
                contract_errors.append("Required groups are absent")
            if ambiguous_groups:
                contract_errors.append("Required group names are ambiguous")
            contract = {"status": "FAIL" if contract_errors else "PASS", "role": role,
                        "canonical_enl": str(canonical), "config_sha256": config["config_sha256"],
                        "protected_documents": protected_docs, "missing_groups": missing_groups,
                        "ambiguous_groups": ambiguous_groups,
                        "errors": contract_errors, "publication_performed": False}
            merge_fingerprints(fingerprints, {config["config_path"]: config["config_sha256"]})
            required["project_contract"] = not contract_errors
        baseline_proof = {"status": "UNVERIFIED", "reason": "No baseline library supplied"}
        if baseline_enl:
            baseline = library_snapshot(baseline_enl, scratch, "baseline")
            merge_fingerprints(fingerprints, baseline["frozen"])
            # Previously trashed IDs are existing records, not new additions.
            baseline_ids = set(baseline["raw_rows"])
            preserved_ids = protected & baseline_ids
            missing_historical = historical_protected - baseline_ids
            names = config["required_groups"] if config else None
            baseline_proof = preservation(baseline, library, preserved_ids, names)
            baseline_proof["record_scope"] = {
                "baseline_active_ids": sorted(protected & set(baseline["records"])),
                "baseline_inactive_ids": sorted(preserved_ids - set(baseline["records"])),
                "new_current_document_ids": sorted(cited - baseline_ids),
                "absent_historical_protected_ids": sorted(missing_historical),
            }
            if config:
                for protected_doc in contract["protected_documents"]:
                    protected_doc["absent_from_baseline"] = sorted(set(protected_doc["record_ids"]) - baseline_ids)
            if missing_historical:
                message = f"Preservation is unestablished for historical protected IDs absent from baseline: {sorted(missing_historical)}"
                baseline_proof["errors"].append(message)
                baseline_proof["status"] = "FAIL"
                contract["errors"].append(message)
                contract["status"] = "FAIL"
                required["project_contract"] = False
            merge_fingerprints(fingerprints, baseline_proof["checked_pdf_sha256"])
            required["baseline_preservation"] = baseline_proof["status"] == "PASS"
        changed_inputs = [path for path, sha in fingerprints.items() if digest(Path(path)) != sha]
        required["inputs_unchanged_during_audit"] = not changed_inputs
        warnings = citation_warnings + list(attachments["warnings"])
        if any(
            row.get("mismatch_reason") == "ATTACHMENT_BYTES_DIFFER_SAME_PAPER_IDENTITY"
            for row in attachments["source_pdf_checks"]
        ):
            warnings.append(
                "Supplied source PDF bytes differ from internal library PDF while paper bibliographic identity matches "
                "(for example, an annotated or re-saved PDF copy rather than a different paper)"
            )
        if any(row["presence"] != "PRESENT" for row in attachments["links"]):
            warnings.append("Some existing attachment links are unavailable; see per-link presence states")
        if attachments["orphan_pdf_files"]:
            warnings.append("Unlinked PDF files are present; no automatic ownership is inferred")
        if attachments["cited_records_without_internal_pdf"] and not require_cited_pdf:
            warnings.append("Some cited records have no internal PDF; this was not a required gate")
        status = "FAIL" if not all(required.values()) else "REVIEW" if warnings else "PASS"
        return {"schema": SCHEMA, "status": status, "status_scope": "Requested read-only checks only; native editing remains unverified",
                "docx": str(docx), "library": str(library["enl"]), "library_id": library["library_id"],
                "active_records": len(library["records"]), "citation_groups": len(groups), "citations": citations,
                "required_checks": required, "document_audit": word, "attachments": attachments,
                "source_pdf_verification": "PASS" if attachments["source_pdf_checks"] and required["supplied_source_pdf_matches"] else
                    "FAIL" if attachments["source_pdf_checks"] else "UNVERIFIED",
                "baseline_preservation": baseline_proof, "project_contract": contract,
                "native_format": "UNVERIFIED", "native_reopen": "UNVERIFIED", "native_delete_refresh_reinsert": "UNVERIFIED",
                "input_sha256": fingerprints, "changed_inputs": changed_inputs, "warnings": warnings,
                "database_integrity_check": "NOT_RUN: read-only tables and snapshot hashes are not SQLite integrity_check"}


def build_parser():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--docx", type=Path, required=True)
    parser.add_argument("--enl", type=Path, required=True)
    parser.add_argument("--report", type=Path, required=True, help="New JSON outside all .Data directories")
    parser.add_argument("--source-pdf", action="append", default=[], metavar="RECORD=PATH",
                        help="Independent source PDF; may be repeated. Checks byte identity, not scientific support.")
    parser.add_argument("--require-cited-pdf", action="store_true", help="Fail if any cited record lacks an internal PDF")
    parser.add_argument("--baseline-enl", type=Path, help="Closed baseline; compares protected rows, groups, old links and PDF bytes")
    parser.add_argument("--project-config", type=Path, help="endnote-project/1 JSON; paths relative to this file")
    parser.add_argument("--role", choices=("primary", "candidate", "snapshot"), default="snapshot")
    return parser


def main(argv=None):
    args = build_parser().parse_args(argv)
    try:
        report_path = check_work_path(args.report, ".json")
        if report_path.exists():
            raise FileExistsError(f"Refusing to overwrite report: {report_path}")
        sources = {}
        for item in args.source_pdf:
            rid, sep, path = item.partition("=")
            if not sep or not rid.isdecimal() or int(rid) < 1 or not path:
                raise ValueError("--source-pdf expects positive RECORD=PATH")
            sources.setdefault(int(rid), []).append(Path(path))
        result = audit_handoff(args.docx, args.enl, source_pdfs=sources, require_cited_pdf=args.require_cited_pdf,
                               baseline_enl=args.baseline_enl, project_config=args.project_config, role=args.role)
        report_path.parent.mkdir(parents=True, exist_ok=True)
        with report_path.open("x", encoding="utf-8") as handle:
            json.dump(result, handle, ensure_ascii=False, indent=2)
            handle.write("\n")
        print(json.dumps({"status": result["status"], "report": str(report_path),
                          "citation_groups": result["citation_groups"], "pdf_links": result["attachments"]["pdf_links"]}))
        return 1 if result["status"] == "FAIL" else 0
    except (OSError, ValueError, RuntimeError, KeyError, sqlite3.Error) as error:
        print(f"Handoff audit failed: {error}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
