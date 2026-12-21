# /// script
# requires-python = ">=3.10"
# dependencies = []
# ///

from __future__ import annotations

import argparse
import base64
import hashlib
import json
import posixpath
import re
import sqlite3
import sys
import zipfile
from contextlib import closing
from pathlib import Path
from xml.etree import ElementTree as ET

from citation_review import compare_reviews, review


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CONTENT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
OFFICE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
W = f"{{{W_NS}}}"
TEMPORARY_CITATION_RE = re.compile(
    r"\{[^{}#\r\n]+?#\d+(?:\s*;[^{}#\r\n]*?#\d+)*\}"
)
BIBLIOGRAPHY_HEADINGS = {
    "references",
    "bibliography",
    "works cited",
    "literature cited",
    "参考文献",
}


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest().upper()


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest().upper()


def read_package(path: Path) -> tuple[list[str], dict[str, bytes], str | None]:
    with zipfile.ZipFile(path, "r") as archive:
        names = archive.namelist()
        bad_member = archive.testzip()
        members = {name: archive.read(name) for name in names}
    return names, members, bad_member


def relationship_target(rels_name: str, target: str) -> str:
    if rels_name == "_rels/.rels":
        base = ""
    else:
        source_name = rels_name.replace("/_rels/", "/")[: -len(".rels")]
        base = posixpath.dirname(source_name)
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(base, target))


def validate_relationships(members: dict[str, bytes]) -> list[dict[str, str]]:
    missing: list[dict[str, str]] = []
    for name, data in members.items():
        if not name.endswith(".rels"):
            continue
        root = ET.fromstring(data)
        if root.tag != f"{{{REL_NS}}}Relationships":
            missing.append({"rels": name, "id": "", "target": "INVALID_RELATIONSHIPS_ROOT"})
        seen_ids = set()
        for relationship in root.findall(f"{{{REL_NS}}}Relationship"):
            rid = relationship.get("Id", "")
            if not rid or rid in seen_ids or not relationship.get("Type") or not relationship.get("Target"):
                missing.append({"rels": name, "id": rid, "target": "INVALID_OR_DUPLICATE_RELATIONSHIP"})
            seen_ids.add(rid)
            if relationship.get("TargetMode") == "External":
                continue
            target = relationship_target(name, relationship.get("Target", ""))
            if target not in members:
                missing.append(
                    {
                        "rels": name,
                        "id": relationship.get("Id", ""),
                        "target": target,
                    }
                )
    return missing


def validate_opc(members: dict[str, bytes]) -> list[str]:
    """Require a connected Word package and content-type mappings, not loose XML."""
    errors = []
    roots = {}
    for name in ("[Content_Types].xml", "_rels/.rels", "word/_rels/document.xml.rels"):
        if name not in members:
            errors.append(f"Missing OPC part: {name}")
            continue
        try:
            roots[name] = ET.fromstring(members[name])
        except ET.ParseError:
            errors.append(f"Malformed OPC part: {name}")
    content_types = roots.get("[Content_Types].xml")
    if content_types is not None:
        if content_types.tag != f"{{{CONTENT_NS}}}Types":
            errors.append("Invalid content-types root element or namespace")
        defaults, overrides = {}, {}
        for node in content_types:
            media_type = (node.get("ContentType") or "").strip()
            if not media_type or "/" not in media_type:
                errors.append("Empty or invalid OPC ContentType")
            if node.tag == f"{{{CONTENT_NS}}}Default":
                extension = (node.get("Extension") or "").casefold()
                if not extension or "/" in extension or "." in extension or extension in defaults:
                    errors.append("Invalid or duplicate content-type extension")
                defaults[extension] = media_type
            elif node.tag == f"{{{CONTENT_NS}}}Override":
                part = node.get("PartName") or ""
                if not part.startswith("/") or part[1:] not in members or part in overrides:
                    errors.append(f"Invalid, missing, or duplicate override part: {part}")
                overrides[part] = media_type
            else:
                errors.append("Unsupported content-types child element")
        mapped = {}
        for name in members:
            if name == "[Content_Types].xml" or name.endswith("/"):
                continue
            mapped[name] = overrides.get("/" + name) or defaults.get(name.rsplit(".", 1)[-1].casefold())
            if not mapped[name]:
                errors.append(f"No content-type mapping for {name}")
        required_types = {
            "word/document.xml": "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
            "word/settings.xml": "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml",
        }
        required_types.update({name: "application/vnd.openxmlformats-package.relationships+xml"
                               for name in members if name.endswith(".rels")})
        for name, expected in required_types.items():
            if mapped.get(name) != expected:
                errors.append(f"Incorrect content type for {name}")
    for rel_name, suffix, target in (
        ("_rels/.rels", "officeDocument", "word/document.xml"),
        ("word/_rels/document.xml.rels", "settings", "word/settings.xml"),
    ):
        root = roots.get(rel_name)
        if root is None:
            continue
        if root.tag != f"{{{REL_NS}}}Relationships":
            errors.append(f"Invalid relationships root: {rel_name}")
        links = [node for node in root.findall(f"{{{REL_NS}}}Relationship") if node.get("Type") == OFFICE_REL + suffix]
        if len(links) != 1 or links[0].get("TargetMode") == "External" or relationship_target(
            rel_name, links[0].get("Target", "")
        ) != target:
            errors.append(f"Expected one internal {suffix} relationship to {target}")
    return errors


def decode_field_data(text: str) -> str:
    if not text.strip():
        return ""
    try:
        return base64.b64decode("".join(text.split()), validate=True).decode(
            "utf-8", errors="replace"
        )
    except Exception:
        return ""


def record_ids(text: str) -> set[int]:
    values = re.findall(r"<(?:RecNum|rec-number)>(\d+)</(?:RecNum|rec-number)>", text)
    return {int(value) for value in values}


def endnote_records(text: str) -> tuple[list[dict[str, object]], list[str]]:
    """Parse the embedded records; marker strings alone are not metadata."""
    payloads = re.findall(r"<EndNote(?:\s[^>]*)?>.*?</EndNote>", text, flags=re.DOTALL)
    if len(payloads) != 1:
        return [], ["Expected exactly one embedded EndNote XML payload"]
    try:
        root = ET.fromstring(payloads[0])
    except ET.ParseError as exc:
        return [], [f"Invalid embedded EndNote XML: {exc}"]
    cites = root.findall("Cite")
    if not cites:
        return [], ["Embedded EndNote XML contains no Cite records"]
    records, errors = [], []
    for index, cite in enumerate(cites, 1):
        record = cite.find("record")
        rid_text = cite.findtext("RecNum", "").strip()
        if record is None or not rid_text.isdecimal() or int(rid_text) <= 0:
            errors.append(f"Cite {index}: missing record or positive RecNum")
            continue
        rid = int(rid_text)
        embedded_id = record.findtext("rec-number", "").strip()
        if embedded_id and embedded_id != rid_text:
            errors.append(f"Cite {index}: record number conflicts with RecNum")
        title_node = record.find("./titles/title")
        title = "".join(title_node.itertext()).strip() if title_node is not None else ""
        authors = ["".join(node.itertext()).strip()
                   for node in record.findall("./contributors/authors/author")]
        authors = [author for author in authors if author]
        year = (record.findtext("./dates/year") or "").strip()
        doi = record.findtext("electronic-resource-num", "").strip()
        accession = record.findtext("accession-num", "").strip()
        # Anonymous works can carry a title/year and a persistent identifier.
        # Do not use Cite/Author or Cite/Year as a substitute for missing record data.
        if not title or not year or not (authors or doi or accession):
            errors.append(f"Cite {index}: record needs title, year, and author or persistent identifier")
        keys = record.findall("./foreign-keys/key")
        en_keys = [node for node in keys if node.get("app") == "EN"]
        if any((node.text or "").strip() != rid_text for node in en_keys):
            errors.append(f"Cite {index}: EndNote foreign key conflicts with RecNum")
        libraries = sorted({node.get("db-id") for node in en_keys
                            if node.get("db-id") and (node.text or "").strip() == rid_text})
        first = authors[0] if authors else ""
        family = first.split(",", 1)[0].strip()
        if "," not in first and " " in first:
            family = first.rsplit(" ", 1)[-1]
        records.append({
            "original_id": rid, "library_ids": libraries, "title": title,
            "raw_authors": authors, "first_author_family": family, "year": year,
            "doi": doi, "accession_number": accession,
            "name_of_database": record.findtext("remote-database-name", ""),
            "journal": record.findtext("./periodical/full-title") or record.findtext("./titles/secondary-title", ""),
            "volume": record.findtext("volume", ""), "pages": record.findtext("pages", ""),
        })
    return records, errors


def annotated_count(paragraphs: list[str], citations: list[dict]) -> int | None:
    """Require one visible title/year per cited work, in any bibliography order.

    The built-in Annotated style follows each entry with optional abstract
    paragraphs. Counting just IDs would hide a missing or duplicate entry.
    """
    def normalized(s):
        return " " + " ".join(re.findall(r"\w+", s.casefold())) + " "

    expected = {}
    for field in citations:
        for record in field["embedded_records"]:
            key = (tuple(record["library_ids"]), record["original_id"])
            signature = normalized(record["title"]), normalized(record["year"])
            if not all(item.strip() for item in signature) or expected.setdefault(key, signature) != signature:
                return None
    seen = set()
    for paragraph in paragraphs:
        line = normalized(paragraph)
        matches = [key for key, (title, year) in expected.items() if title in line and year in line]
        if len(matches) == 1 and matches[0] not in seen:
            seen.add(matches[0])
        elif matches or not seen or re.search(r"\((?:18|19|20)\d{2}[a-z]?\)\s*\.", paragraph):
            return None  # ambiguous, duplicated or unrecognised entry
    return len(seen) if expected and seen == expected.keys() else None


def parse_fields(document_xml: bytes, *, style: str | None = None) -> dict[str, object]:
    root = ET.fromstring(document_xml)
    stack: list[dict[str, object]] = []
    completed: list[dict[str, object]] = []
    visible_parts: list[str] = []
    deleted_parts: list[str] = []
    paragraph_index = 0
    stack_errors = 0

    for paragraph in root.iter(W + "p"):
        paragraph_index += 1
        for run in paragraph.iter(W + "r"):
            run_properties = run.find(W + "rPr")
            superscript = False
            if run_properties is not None:
                align = run_properties.find(W + "vertAlign")
                superscript = align is not None and align.get(W + "val") == "superscript"
            for child in list(run):
                if child.tag == W + "fldChar":
                    kind = child.get(W + "fldCharType")
                    if kind == "begin":
                        encoded = "".join(
                            node.text or "" for node in child.findall(".//" + W + "fldData")
                        )
                        stack.append(
                            {
                                "begin_paragraph": paragraph_index,
                                "code_parts": [],
                                "data": decode_field_data(encoded),
                                "separated": False,
                                "result_parts": [],
                                "result_paragraphs": set(),
                                "result_paragraph_texts": {},
                                "result_superscript": [],
                            }
                        )
                    elif kind == "separate" and stack:
                        stack[-1]["separated"] = True
                    elif kind == "end" and stack:
                        completed.append(stack.pop())
                    elif kind in {"end", "separate"}:
                        stack_errors += 1
                elif child.tag == W + "instrText" and stack:
                    stack[-1]["code_parts"].append(child.text or "")
                elif child.tag == W + "t":
                    text = child.text or ""
                    visible_parts.append(text)
                    for field in stack:
                        if field["separated"]:
                            field["result_parts"].append(text)
                            field["result_paragraph_texts"].setdefault(
                                paragraph_index, []
                            ).append(text)
                            if text.strip():
                                field["result_paragraphs"].add(paragraph_index)
                                field["result_superscript"].append(superscript)
                elif child.tag == W + "delText":
                    deleted_parts.append(child.text or "")

    fields = []
    for field in completed:
        code = "".join(field["code_parts"]).strip()
        data = str(field["data"])
        metadata = code + data
        ids = sorted(record_ids(metadata))
        is_main = code.startswith("ADDIN EN.CITE") and not code.startswith("ADDIN EN.CITE.DATA")
        embedded_records, metadata_errors = endnote_records(metadata) if is_main else ([], [])
        ordered_paragraphs = [
            "".join(parts).strip()
            for _, parts in sorted(field["result_paragraph_texts"].items())
            if "".join(parts).strip()
        ]
        fields.append(
            {
                "begin_paragraph": field["begin_paragraph"],
                "code": code,
                "result": "".join(field["result_parts"]),
                "result_paragraph_count": len(field["result_paragraphs"]),
                "result_paragraphs_ordered": ordered_paragraphs,
                "all_nonempty_result_runs_superscript": bool(field["result_superscript"])
                and all(field["result_superscript"]),
                "has_endnote_xml": bool(embedded_records) and not metadata_errors,
                "embedded_records": embedded_records,
                "metadata_errors": metadata_errors,
                "record_ids": ids,
            }
        )

    main = [
        field
        for field in fields
        if field["code"].startswith("ADDIN EN.CITE")
        and not field["code"].startswith("ADDIN EN.CITE.DATA")
    ]
    data_fields = [field for field in fields if field["code"] == "ADDIN EN.CITE.DATA"]
    reference_lists = [field for field in fields if field["code"] == "ADDIN EN.REFLIST"]
    ordinary_word_field_codes = [field["code"] for field in fields if not field["code"].startswith("ADDIN EN.")]
    bibliography_heading_detected = False
    ref_paragraphs = []
    if reference_lists:
        ref_paragraphs = list(reference_lists[0]["result_paragraphs_ordered"])
        if ref_paragraphs and ref_paragraphs[0].strip().casefold() in BIBLIOGRAPHY_HEADINGS:
            bibliography_heading_detected = True
            ref_paragraphs = ref_paragraphs[1:]
    annotated = (style or "").strip().casefold() == "annotated" and bool(reference_lists)
    bibliography_entry_count = annotated_count(ref_paragraphs, main) if annotated else len(ref_paragraphs)
    visible_text = "".join(visible_parts)
    deleted_text = "".join(deleted_parts)
    ids_from_fields = sorted(
        {record_id for field in main for record_id in field["record_ids"]}
    )
    return {
        "balanced_field_stack": not stack and not stack_errors,
        "all_fields": fields,
        "main_citation_fields": len(main),
        "citation_data_fields": len(data_fields),
        "reference_list_fields": len(reference_lists),
        "bibliography_heading_detected": bibliography_heading_detected,
        "bibliography_entry_count": bibliography_entry_count,
        "bibliography_paragraph_count": len(ref_paragraphs),
        "bibliography_count_method": "annotated_title_year" if annotated else "nonempty_paragraphs",
        "citation_results": [field["result"] for field in main],
        "ordinary_word_field_codes": ordinary_word_field_codes,
        "main_fields_with_endnote_metadata": sum(
            bool(field["has_endnote_xml"]) for field in main
        ),
        "metadata_errors": [
            {"field_index": index, "errors": field["metadata_errors"]}
            for index, field in enumerate(main, 1) if field["metadata_errors"]
        ],
        "all_main_citations_superscript": bool(main)
        and all(field["all_nonempty_result_runs_superscript"] for field in main),
        "record_ids_from_fields": ids_from_fields,
        "temporary_citations_remaining": len(TEMPORARY_CITATION_RE.findall(visible_text)),
        "deleted_temporary_citations": len(TEMPORARY_CITATION_RE.findall(deleted_text)),
    }


def count_notes_temporary_citations(members: dict[str, bytes]) -> int:
    total = 0
    for note_member in ("word/footnotes.xml", "word/endnotes.xml"):
        if note_member not in members:
            continue
        root = ET.fromstring(members[note_member])
        para_texts = []
        for paragraph in root.iter(W + "p"):
            parts = []
            for run in paragraph.iter(W + "r"):
                for child in list(run):
                    if child.tag == W + "t":
                        parts.append(child.text or "")
            if parts:
                para_texts.append("".join(parts))
        total += len(TEMPORARY_CITATION_RE.findall("\n".join(para_texts)))
    return total


def restore_media_from_base(docx: Path, base: Path, out_path: Path) -> list[str]:
    if out_path.exists():
        raise FileExistsError(f"Refusing to overwrite restored output: {out_path}")
    if out_path.resolve() in {docx.resolve(), base.resolve()}:
        raise RuntimeError("Restored output path must differ from docx and base")
    _, base_members, base_bad = read_package(base)
    if base_bad is not None:
        raise RuntimeError(f"Base DOCX has corrupt zip member: {base_bad}")
    _, current_members, current_bad = read_package(docx)
    if current_bad is not None:
        raise RuntimeError(f"Output DOCX has corrupt zip member: {current_bad}")
    source_media = {name for name in base_members if name.startswith("word/media/")}
    current_media = {name for name in current_members if name.startswith("word/media/")}
    if source_media != current_media:
        raise RuntimeError("Media members were added or removed; byte restoration cannot repair their relationships")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    restored: list[str] = []
    with zipfile.ZipFile(docx, "r") as src_zip, zipfile.ZipFile(
        out_path, "w", compression=zipfile.ZIP_DEFLATED
    ) as dst_zip:
        for info in src_zip.infolist():
            data = src_zip.read(info.filename)
            if (
                info.filename.startswith("word/media/")
                and info.filename in base_members
                and data != base_members[info.filename]
            ):
                data = base_members[info.filename]
                restored.append(info.filename)
            new_info = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            new_info.compress_type = zipfile.ZIP_DEFLATED
            dst_zip.writestr(new_info, data)
    return restored


def parse_settings(settings_xml: bytes) -> dict[str, object]:
    root = ET.fromstring(settings_xml)
    variables = {
        node.get(W + "name", ""): node.get(W + "val", "")
        for node in root.iter(W + "docVar")
    }
    layout = variables.get("EN.Layout", "")
    libraries = variables.get("EN.Libraries", "")
    style_match = re.search(r"<Style>(.*?)</Style>", layout, flags=re.DOTALL)
    ids = sorted({int(value) for value in re.findall(r"<item>(\d+)</item>", libraries)})
    return {
        "style_name": __import__("html").unescape(style_match.group(1)) if style_match else None,
        "record_ids_from_settings": ids,
        "has_endnote_layout": bool(layout),
        "has_endnote_libraries": bool(libraries),
    }


def parse_expected_ids(value: str | None) -> list[int] | None:
    if value is None:
        return None
    ids = sorted({int(item.strip()) for item in value.split(",") if item.strip()})
    if not ids:
        raise ValueError("--expect-record-ids did not contain any IDs")
    return ids


def verify_reference_identity(fields: dict[str, object], database: Path | None) -> dict[str, object]:
    if database is None:
        return {"status": "UNVERIFIED", "reason": "No frozen target database supplied"}
    result: dict[str, object] = {"status": "FAIL", "database": str(database), "matches": [], "errors": []}
    try:
        database = database.resolve(strict=True)
        if not database.is_file():
            raise ValueError("Expected a frozen database file")
        if database.parent.name.casefold() == "sdb":
            raise ValueError("Use a frozen copy outside the live .Data/sdb directory")
        for suffix in ("-wal", "-journal"):
            sidecar = database.with_name(database.name + suffix)
            if sidecar.exists() and sidecar.stat().st_size:
                raise ValueError("Frozen snapshot has pending SQLite sidecar data")
        initial_hash = sha256_file(database)
        result["sha256"] = initial_hash
        sibling = Path(__file__).resolve().parents[2] / "cite-from-pdfs" / "scripts"
        sys.path.insert(0, str(sibling))
        try:
            from _common import read_endnote_active_records, read_library_id, parse_endnote_authors
            from reference_identity import Identity, compare
        finally:
            sys.path.pop(0)
        with closing(sqlite3.connect(database.as_uri() + "?mode=ro&immutable=1", uri=True)) as connection:
            columns = {row[1] for row in connection.execute('PRAGMA table_info("refs")')}
            if not {"id", "title", "year", "author", "trash_state"} <= columns:
                raise ValueError("Snapshot lacks required reference identity or Trash columns")
            if connection.execute("SELECT id FROM refs GROUP BY id HAVING COUNT(*) > 1 LIMIT 1").fetchone():
                raise ValueError("Snapshot contains duplicate record IDs")
        library_id = read_library_id(database)
        records = read_endnote_active_records(database)
        result["library_id"] = library_id
        main = [field for field in fields.get("all_fields", [])
                if field["code"].startswith("ADDIN EN.CITE")
                and not field["code"].startswith("ADDIN EN.CITE.DATA")]
        if not main:
            result["errors"].append("No main citation fields available for identity checking")
        for index, field in enumerate(main, 1):
            if field["metadata_errors"] or not field["embedded_records"]:
                result["errors"].append(f"Field {index}: invalid or incomplete embedded metadata")
                continue
            for embedded in field["embedded_records"]:
                rid = embedded["original_id"]
                if embedded["library_ids"] != [library_id] or rid not in records:
                    result["errors"].append(f"Field {index}, record {rid}: not an active record bound to the target library")
                    continue
                row = dict(embedded)
                authors = parse_endnote_authors("\n".join(row["raw_authors"]))
                if authors:
                    row["first_author_family"] = authors[0]["family"]
                outcome = compare(Identity.from_record(row), Identity.from_record(records[rid]))
                if outcome not in {"doi", "pmid", "title_author_year", "title_variant"}:
                    result["errors"].append(f"Field {index}, record {rid}: bibliographic identity {outcome}")
                else:
                    result["matches"].append({"field_index": index, "record_id": rid, "matched_by": outcome})
        if sha256_file(database) != initial_hash:
            result["errors"].append("Snapshot changed during identity checking")
        result["checked_citations"] = len(result["matches"])
        result["status"] = "FAIL" if result["errors"] else "PASS"
    except (OSError, ValueError, RuntimeError, sqlite3.Error, ImportError) as exc:
        result["errors"].append(f"{type(exc).__name__}: {exc}")
    return result


def audit(
    docx: Path,
    *,
    base: Path | None = None,
    expect_main: int | None = None,
    expect_data: int | None = None,
    expect_references: int | None = None,
    expect_record_ids: list[int] | None = None,
    expect_style: str | None = None,
    require_superscript: bool = False,
    database: Path | None = None,
    allowed_changed_members: list[str] | None = None,
) -> dict[str, object]:
    if allowed_changed_members is not None and base is None:
        raise ValueError("An allowed-member policy requires a frozen base DOCX")
    names, members, bad_member = read_package(docx)
    required = {"[Content_Types].xml", "_rels/.rels", "word/document.xml",
                "word/settings.xml", "word/_rels/document.xml.rels"}
    missing_required = sorted(required - set(members))
    xml_errors: dict[str, str] = {}
    for name, data in members.items():
        if name.endswith(".xml") or name.endswith(".rels"):
            try:
                ET.fromstring(data)
            except Exception as exc:
                xml_errors[name] = f"{type(exc).__name__}: {exc}"
    missing_relationships = validate_relationships(members) if not xml_errors else []
    opc_errors = validate_opc(members)
    settings = (
        parse_settings(members["word/settings.xml"])
        if "word/settings.xml" in members and "word/settings.xml" not in xml_errors
        else {}
    )
    fields = (
        parse_fields(members["word/document.xml"], style=settings.get("style_name"))
        if "word/document.xml" in members and "word/document.xml" not in xml_errors
        else {}
    )
    notes_temp_count = count_notes_temporary_citations(members) if not xml_errors else 0
    if fields:
        fields["notes_temporary_citations_remaining"] = notes_temp_count
    inventory = (
        review(members, fields, TEMPORARY_CITATION_RE, BIBLIOGRAPHY_HEADINGS)
        if fields and not xml_errors and bad_member is None and len(names) == len(set(names))
        else {"status": "UNVERIFIED", "reason": "Malformed or ambiguous package"}
    )

    field_ids = fields.get("record_ids_from_fields", [])
    settings_ids = settings.get("record_ids_from_settings", [])
    checks: dict[str, bool] = {
        "zip_crc": bad_member is None,
        "unique_package_members": len(names) == len(set(names)),
        "required_members": not missing_required,
        "xml_parse": not xml_errors,
        "relationships": not missing_relationships,
        "opc_structure": not opc_errors,
        "balanced_fields": bool(fields.get("balanced_field_stack")),
        "has_main_citations": int(fields.get("main_citation_fields", 0)) > 0,
        "one_reference_list": fields.get("reference_list_fields") == 1,
        "no_temporary_citations": (
            fields.get("temporary_citations_remaining") == 0 and notes_temp_count == 0
        ),
        "all_main_fields_have_metadata": fields.get("main_fields_with_endnote_metadata")
        == fields.get("main_citation_fields")
        and int(fields.get("main_citation_fields", 0)) > 0,
        "field_and_settings_record_ids_match": field_ids == settings_ids and bool(field_ids),
    }
    if fields.get("bibliography_count_method") == "annotated_title_year":
        checks["annotated_entries_matched"] = fields["bibliography_entry_count"] is not None
    if expect_main is not None:
        checks["expected_main_citations"] = fields.get("main_citation_fields") == expect_main
    if expect_data is not None:
        checks["expected_data_fields"] = fields.get("citation_data_fields") == expect_data
    if expect_references is not None:
        checks["expected_references"] = fields.get("bibliography_entry_count") == expect_references
    if expect_record_ids is not None:
        checks["expected_field_record_ids"] = field_ids == expect_record_ids
        checks["expected_settings_record_ids"] = settings_ids == expect_record_ids
    if expect_style is not None:
        checks["expected_style"] = settings.get("style_name") == expect_style
    if require_superscript:
        checks["all_main_citations_superscript"] = bool(
            fields.get("all_main_citations_superscript")
        )

    structure_pass = bool(checks) and all(checks.values())
    identity = verify_reference_identity(fields, database)
    if database is not None:
        checks["reference_identity"] = identity["status"] == "PASS"
    verification = {
        "citation_review": inventory,
        "package_structure": {"status": "PASS" if structure_pass else "FAIL", "scope": "main_document_fields_and_package_integrity"},
        "reference_identity": identity,
        "media_preservation": {"status": "UNVERIFIED", "reason": "No frozen base DOCX supplied"},
        "package_changes": {"status": "UNVERIFIED", "reason": "No explicit allowed-member policy supplied"},
        "native_format": {"status": "UNVERIFIED", "reason": "Static package audit does not run Word or EndNote"},
        "native_reopen": {"status": "UNVERIFIED"},
        "native_roundtrip": {"status": "UNVERIFIED"},
        "visual_qa": {"status": "UNVERIFIED"},
        "notes_citation_metadata": {"status": "UNVERIFIED", "reason": "Notes are scanned for temporary citations only"},
    }

    package_diff: dict[str, object] | None = None
    if base is not None:
        base_names, base_members, base_bad_member = read_package(base)
        baseline = {"status": "UNVERIFIED"}
        if base_bad_member is None and len(set(base_names)) == len(base_names) and "word/document.xml" in base_members:
            try:
                previous_fields = parse_fields(base_members["word/document.xml"])
                baseline = review(base_members, previous_fields, TEMPORARY_CITATION_RE, BIBLIOGRAPHY_HEADINGS)
            except ET.ParseError:
                pass  # A malformed base cannot supply a display comparison.
        inventory["comparison"] = compare_reviews(baseline, inventory)
        inventory["marker_status"] = inventory["status"]
        if inventory["comparison"]["status"] == "UNVERIFIED":
            inventory["status"] = "UNVERIFIED"
        elif inventory["comparison"]["unpaired"]:
            inventory["status"] = "REVIEW"
        shared = sorted(set(members) & set(base_members))
        changed = [name for name in shared if members[name] != base_members[name]]
        media_names = sorted(name for name in set(members) | set(base_members) if name.startswith("word/media/"))
        media_mismatch = [
            name
            for name in media_names
            if name not in base_members or name not in members or members[name] != base_members[name]
        ]
        package_diff = {
            "base": str(base),
            "base_sha256": sha256_file(base),
            "base_zip_crc_member": base_bad_member,
            "member_order_equal": names == base_names,
            "added_members": sorted(set(members) - set(base_members)),
            "removed_members": sorted(set(base_members) - set(members)),
            "changed_members": changed,
            "media_count": sum(name.startswith("word/media/") for name in members),
            "base_media_count": sum(name.startswith("word/media/") for name in base_members),
            "media_mismatch": media_mismatch,
        }
        checks["base_zip_crc"] = base_bad_member is None
        checks["base_unique_package_members"] = len(base_names) == len(set(base_names))
        checks["media_preserved"] = not media_mismatch
        verification["media_preservation"] = {"status": "PASS" if not media_mismatch else "FAIL", "mismatched_members": media_mismatch}
        if allowed_changed_members is not None:
            allowed = set(allowed_changed_members)
            if any(not name or name.startswith("/") or "\\" in name or ".." in name.split("/") for name in allowed):
                raise ValueError("Allowed members must be exact safe package-relative names")
            differences = set(changed) | set(package_diff["added_members"]) | set(package_diff["removed_members"])
            unexpected = sorted(differences - allowed)
            checks["changes_within_allowed_members"] = not unexpected
            verification["package_changes"] = {
                "status": "PASS" if not unexpected else "FAIL",
                "allowed_members": sorted(allowed), "unexpected_members": unexpected,
                "scope": "member_level_only; does not prove non-target text inside allowed members unchanged",
            }

    public_fields = dict(fields)
    public_fields.pop("all_fields", None)
    ordinary_word_fields = []
    for name in sorted(members):
        if not re.fullmatch(r"word/(?:document|header\d+|footer\d+|footnotes|endnotes)\.xml", name) or name in xml_errors:
            continue
        for field in parse_fields(members[name])["all_fields"]:
            if not field["code"].startswith("ADDIN EN."):
                ordinary_word_fields.append({"part": name, "code": field["code"], "result": field["result"]})
    # Native formatters consume the existing strict status. A heuristic must not
    # discard a correctly formatted candidate. The CLI and handoff use decision.
    static_status = "PASS" if checks and all(checks.values()) else "FAIL"
    return {
        "decision": "FAIL" if static_status == "FAIL" else
                    "REVIEW" if inventory["status"] != "NO_CANDIDATES" else "PASS",
        "status": static_status,
        "status_scope": "requested_static_checks_only",
        "verification": verification,
        "docx": str(docx),
        "sha256": sha256_file(docx),
        "package_member_count": len(names),
        "bad_zip_member": bad_member,
        "missing_required_members": missing_required,
        "xml_errors": xml_errors,
        "missing_relationship_targets": missing_relationships,
        "opc_errors": opc_errors,
        "fields": public_fields,
        "ordinary_word_fields": ordinary_word_fields,
        "settings": settings,
        "checks": checks,
        "package_diff": package_diff,
    }


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Audit genuine EndNote CWYW fields and DOCX package integrity."
    )
    parser.add_argument("--docx", required=True, type=Path)
    parser.add_argument("--base", type=Path)
    parser.add_argument("--database", type=Path, help="Frozen target sdb.eni snapshot outside the live library")
    parser.add_argument("--allow-changed-member", action="append", default=None,
                        help="Exact package member allowed to differ from --base; repeat as needed. Media must still match.")
    parser.add_argument("--expect-main", type=int)
    parser.add_argument("--expect-data", type=int)
    parser.add_argument("--expect-references", type=int)
    parser.add_argument("--expect-record-ids")
    parser.add_argument("--expect-style")
    parser.add_argument("--require-superscript", action="store_true")
    parser.add_argument("--restore-media-out", type=Path)
    parser.add_argument("--report", type=Path)
    parser.add_argument("--review-only", action="store_true",
                        help="Inventory citations without requiring live fields or a library. Optional --base and --report.")
    return parser


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    parser = build_parser()
    args = parser.parse_args()
    if args.review_only and any(v is not None and v is not False for k, v in vars(args).items()
                                if k not in {"docx", "base", "report", "review_only"}):
        parser.error("--review-only accepts only --docx, --base and --report")
    docx = args.docx.resolve()
    base = args.base.resolve() if args.base else None
    if not docx.is_file():
        raise FileNotFoundError(docx)
    if base is not None and not base.is_file():
        raise FileNotFoundError(base)
    if args.restore_media_out is not None and base is None:
        raise RuntimeError("--restore-media-out requires --base")
    expected_ids = parse_expected_ids(args.expect_record_ids)
    result = audit(
        docx,
        base=base,
        expect_main=args.expect_main,
        expect_data=args.expect_data,
        expect_references=args.expect_references,
        expect_record_ids=expected_ids,
        expect_style=args.expect_style,
        require_superscript=args.require_superscript,
        database=args.database,
        allowed_changed_members=args.allow_changed_member,
    )
    if args.restore_media_out is not None:
        mismatched = list((result.get("package_diff") or {}).get("media_mismatch") or [])
        if mismatched:
            restore_out = args.restore_media_out.resolve()
            restored = restore_media_from_base(docx, base, restore_out)
            result["restored_media_docx"] = str(restore_out)
            result["restored_media_files"] = restored
            result["restored_audit"] = audit(
                restore_out,
                base=base,
                expect_main=args.expect_main,
                expect_data=args.expect_data,
                expect_references=args.expect_references,
                expect_record_ids=expected_ids,
                expect_style=args.expect_style,
                require_superscript=args.require_superscript,
                database=args.database,
                allowed_changed_members=args.allow_changed_member,
            )
        else:
            result["restored_media_files"] = []
    if args.review_only:
        result = {**result["verification"]["citation_review"], "docx": str(docx),
                  "sha256": result["sha256"], "base_sha256": (result["package_diff"] or {}).get("base_sha256")}
    else:
        result["static_status"] = result["status"]
        result["status"] = result["decision"]
    rendered = json.dumps(result, ensure_ascii=False, indent=2)
    if args.report:
        report = args.report.resolve()
        if report.exists():
            raise FileExistsError(f"Refusing to overwrite report: {report}")
        report.parent.mkdir(parents=True, exist_ok=True)
        with report.open("x", encoding="utf-8") as handle:
            handle.write(rendered + "\n")
    print(rendered)
    return {"PASS": 0, "NO_CANDIDATES": 0, "REVIEW": 2}.get(result["status"], 1)


if __name__ == "__main__":
    raise SystemExit(main())

