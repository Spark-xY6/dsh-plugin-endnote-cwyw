"""Persistent, local EndNote index, conservative dedup plans and repair receipts.

Only the sidecar index is written. EndNote databases are always read-only snapshots.
"""
from __future__ import annotations

import argparse
import base64
from contextlib import closing, contextmanager
from datetime import datetime, timezone
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import sqlite3
import sys
import tempfile
import threading
from zipfile import ZipFile
from urllib.parse import unquote, urlsplit
from uuid import uuid4

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "cite-from-pdfs" / "scripts"))
from _common import (check_work_path, list_process_pids, parse_endnote_authors, require_closed_pair,
                     normalize_doi, pubmed_id, read_library_id, sdb_path_for_enl, text)
from reference_identity import Identity, compare
from inspect_endnote_snapshot import group_name, parse_members
from rebind_cwyw import read_citations, prepare_rebind
from audit_cwyw_docx import parse_fields
from audit_handoff import attachment_path, regular_path
from lxml import etree

SCHEMA = "endnote-index/1"
EQUIVALENT = {"doi", "pmid", "title_author_year"}
NATIVE = {"format": "UNVERIFIED", "reopen": "UNVERIFIED", "visual_qa": "UNVERIFIED"}
_LOCK_THREADS = {}
_LOCK_THREADS_GUARD = threading.Lock()


def _lock_file(handle):
    if os.name == "nt":
        import msvcrt
        handle.seek(0)
        msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
    else:
        import fcntl
        fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)


def parser_version():
    directory = Path(__file__).resolve().parent
    common = directory.parents[1] / "cite-from-pdfs" / "scripts"
    return signature([digest(directory / name) for name in
                      ("library_registry.py", "rebind_cwyw.py", "audit_cwyw_docx.py", "inspect_endnote_snapshot.py")]
                     + [digest(common / name) for name in ("_common.py", "reference_identity.py")])


def digest(path):
    checksum = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            checksum.update(block)
    return checksum.hexdigest()


def encoded(value):
    if isinstance(value, bytes):
        return {"base64": base64.b64encode(value).decode("ascii")}
    if isinstance(value, dict):
        return {str(k): encoded(v) for k, v in value.items()}
    if isinstance(value, (list, tuple)):
        return [encoded(v) for v in value]
    return value


def signature(value):
    return hashlib.sha256(json.dumps(encoded(value), sort_keys=True,
                                   ensure_ascii=False).encode("utf-8")).hexdigest()


def write_json(path, value, *, replace=False):
    path = check_work_path(Path(path), ".json")
    if path.exists() and not replace:
        raise FileExistsError(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, name = tempfile.mkstemp(dir=path.parent, prefix=f".{path.name}.", suffix=".tmp")
    temporary = Path(name)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            json.dump(value, handle, ensure_ascii=False, indent=2)
            handle.write("\n")
            handle.flush()
            os.fsync(handle.fileno())
        if replace:
            os.replace(temporary, path)
        elif os.name == "nt":
            os.rename(temporary, path)
        else:
            # Same-directory hard-link publication is atomic and never overwrites.
            os.link(temporary, path)
    finally:
        temporary.unlink(missing_ok=True)


def load_config(path):
    path = Path(path).resolve(strict=True)
    config = json.loads(path.read_text(encoding="utf-8"))
    if config.get("schema") != "endnote-project/1":
        raise ValueError("Expected endnote-project/1 configuration")
    def locate(value):
        p = Path(value)
        return (path.parent / p).resolve() if not p.is_absolute() else p.resolve()
    enl = locate(config["canonical_enl"])
    if enl.suffix.lower() != ".enl" or not enl.is_file():
        raise ValueError("canonical_enl must be an existing permanent .enl")
    index = check_work_path(locate(config["index_dir"]))
    code_root = Path(__file__).resolve().parents[3]
    if index.is_relative_to(code_root) or any(p.lower() in {"scripts", "src", "bin", "codings"} for p in index.parts):
        raise ValueError("Keep persistent state outside code/skill directories")
    documents = config.get("protected_docx")
    if not isinstance(documents, list) or any(not isinstance(p, str) for p in documents):
        raise ValueError("protected_docx must explicitly list document paths")
    if not documents and config.get("uncited_library") is not True:
        raise ValueError("Name protected documents or explicitly declare uncited_library=true")
    config.update(_path=str(path), canonical_enl=str(enl), index_dir=str(index),
                  protected_docx=sorted({str(locate(p)) for p in documents}))
    return config


@contextmanager
def locked(index):
    """Serialize on an OS-held byte lock; owner JSON is diagnostic and never unlinked."""
    index = Path(index)
    index.mkdir(parents=True, exist_ok=True)
    owner_path = index / "writer.lock"
    mutex_path = index / "writer.mutex"
    key = os.path.normcase(str(mutex_path.resolve()))
    with _LOCK_THREADS_GUARD:
        thread_lock = _LOCK_THREADS.setdefault(key, threading.Lock())
    if not thread_lock.acquire(blocking=False):
        raise FileExistsError(f"Persistent registry is locked in this process: {owner_path}")
    handle = None
    try:
        try:
            flags = os.O_RDWR | os.O_CREAT | getattr(os, "O_BINARY", 0) | getattr(os, "O_NOFOLLOW", 0)
            descriptor = os.open(mutex_path, flags, 0o666)
            handle = os.fdopen(descriptor, "r+b")
            handle.seek(0)
            if not handle.read(1):
                handle.seek(0)
                handle.write(b"\0")
                handle.flush()
            _lock_file(handle)
        except OSError as exc:
            raise FileExistsError(
                f"Persistent registry is actively locked: {owner_path}. Inspect the recorded owner/process; "
                "stale files alone are not a lock and neither file should be deleted while its owner is active."
            ) from exc
        # Keep owner metadata outside the byte-locked file so Windows operators
        # can read it during an active operation. It is never used for unlocking.
        with owner_path.open("w", encoding="utf-8") as owner:
            json.dump({"owner": uuid4().hex, "pid": os.getpid()}, owner, ensure_ascii=False)
            owner.flush()
            os.fsync(owner.fileno())
        yield
    finally:
        try:
            if handle is not None:
                # Descriptor close releases the OS lock even after a crash/exception.
                handle.close()
        finally:
            thread_lock.release()


def closed_source(config):
    if sys.platform == "win32" and list_process_pids("EndNote.exe"):
        raise RuntimeError("Save and close EndNote normally before snapshot/sync; no process is closed automatically")
    enl = Path(config["canonical_enl"])
    require_closed_pair(enl)
    database = sdb_path_for_enl(enl)
    for suffix in ("-wal", "-journal"):
        pending = database.with_name(database.name + suffix)
        if pending.exists() and pending.stat().st_size:
            raise RuntimeError(f"Pending database transaction: {pending}")
    return {"enl": str(enl), "enl_sha256": digest(enl), "database": str(database),
            "database_sha256": digest(database)}


def read_snapshot(path):
    path = Path(path).resolve(strict=True)
    check_work_path(path)
    if path.parent.name.lower() == "sdb":
        raise ValueError("Read a frozen snapshot outside live .Data/sdb")
    library_id = read_library_id(path)
    with closing(sqlite3.connect(path.as_uri() + "?mode=ro&immutable=1", uri=True)) as conn:
        conn.row_factory = sqlite3.Row
        columns = {r[1] for r in conn.execute('PRAGMA table_info("refs")')}
        if not {"id", "title", "author", "year", "trash_state"} <= columns:
            raise ValueError("Incomplete EndNote record schema")
        records = {}
        for row in conn.execute("SELECT * FROM refs"):
            raw = dict(row)
            rid = str(int(raw["id"]))
            if rid in records:
                raise ValueError("Duplicate record number in snapshot")
            authors = parse_endnote_authors(raw["author"])
            item = {"record_id": int(rid), "title": text(raw["title"]), "year": text(raw["year"]),
                    "authors": authors, "first_author_family": authors[0]["family"] if authors else "",
                    "doi": normalize_doi(raw.get("electronic_resource_number")), "pmid": pubmed_id(raw),
                    "journal": text(raw.get("secondary_title")), "volume": text(raw.get("volume")),
                    "pages": text(raw.get("pages")), "issue": text(raw.get("number")),
                    "abstract": text(raw.get("abstract")), "keywords": text(raw.get("keywords")),
                    "reference_type": text(raw.get("reference_type")),
                    "trash_state": int(raw["trash_state"] or 0), "raw": encoded(raw)}
            records[rid] = item
        groups = {}
        for row in conn.execute("SELECT group_id, spec, members FROM groups"):
            gid = str(row["group_id"])
            if gid in groups:
                raise ValueError("Duplicate group ID")
            members = sorted(parse_members(row["members"]))
            if any(str(rid) not in records for rid in members):
                raise ValueError("Group references absent records")
            groups[gid] = {"name": group_name(row["spec"]), "spec": encoded(row["spec"]), "members": members}
        links = [encoded(dict(row)) for row in conn.execute("SELECT * FROM file_res")]
    return {"library_id": library_id, "records": records, "groups": groups, "links": links}


def document_record(path):
    path = Path(path).resolve(strict=True)
    before = digest(path)
    # 只接受重绑器可完整解析的活域；未支持的域不应被误当成没有引用。
    with ZipFile(path) as package:
        data = package.read("word/document.xml")
        root = etree.fromstring(data, parser=etree.XMLParser(resolve_entities=False, no_network=True))
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        if root.xpath(".//w:fldSimple", namespaces=ns):
            raise ValueError("Simple fields require separate protection review")
        for revision in root.xpath(".//w:del|.//w:ins|.//w:moveFrom|.//w:moveTo", namespaces=ns):
            if revision.xpath(".//w:fldChar|.//w:instrText", namespaces=ns):
                raise ValueError("Citation fields in tracked revisions require separate review")
        baseline = parse_fields(data)
        if (not baseline["balanced_field_stack"] or baseline["metadata_errors"] or
                baseline["main_fields_with_endnote_metadata"] != baseline["main_citation_fields"]):
            raise ValueError("Incomplete or contradictory embedded citation metadata")
        for name in package.namelist():
            if name.startswith("word/") and name.endswith(".xml") and name != "word/document.xml":
                part = package.read(name)
                parsed = etree.fromstring(part, parser=etree.XMLParser(resolve_entities=False, no_network=True))
                instructions = "".join(parsed.xpath(".//w:instrText/text()|.//w:fldSimple/@w:instr", namespaces=ns))
                if "EN.CITE" in instructions or parse_fields(part)["main_citation_fields"]:
                    raise ValueError(f"Citation fields outside the main document require review: {path}: {name}")
    groups = read_citations(path)
    if not groups:
        raise ValueError(f"No supported genuine CWYW citations; cannot prove citation protection: {path}")
    citations = [dict(row, group=i) for i, group in enumerate(groups, 1) for row in group.records]
    if digest(path) != before:
        raise RuntimeError(f"Document changed during indexing: {path}")
    return {"sha256": before, "groups": len(groups), "citations": citations}


def read_state(config):
    path = Path(config["index_dir"]) / "index.json"
    state = json.loads(path.read_text(encoding="utf-8"))
    if state.get("schema") != SCHEMA or state["source"]["enl"] != config["canonical_enl"]:
        raise ValueError("Index schema/master path mismatch; never silently rebuild or switch libraries")
    return state


def assert_fresh(config, state):
    if state.get("parser_sha256") != parser_version():
        raise ValueError("Parser changed; sync the persistent index before planning or repair")
    if closed_source(config) != state["source"]:
        raise ValueError("Library changed; sync the persistent index before using record IDs")
    if sorted(state["documents"]) != config["protected_docx"]:
        raise ValueError("Protected-document scope changed; sync first")
    for name, record in state["documents"].items():
        if digest(name) != record["sha256"]:
            raise ValueError(f"Protected document changed; sync first: {name}")


def project_protection(config_path, enl, *, config=None):
    if config is None:
        config = load_config(config_path)
    elif Path(config.get("_path", "")).resolve() != Path(config_path).resolve():
        raise ValueError("Verified project config object belongs to another path")
    if Path(enl).resolve() != Path(config["canonical_enl"]):
        raise ValueError("Project import source must be the configured canonical library")
    state = read_state(config)
    assert_fresh(config, state)
    if any(row["status"] != "OK" for row in diagnose(state)):
        raise ValueError("Repair unresolved protected citations before adding references")
    ids = {row["original_id"] for doc in state["documents"].values() for row in doc["citations"]}
    hashes = {path: doc["sha256"] for path, doc in state["documents"].items()}
    hashes[str(Path(config_path).resolve())] = digest(config_path)
    return ids, hashes


def equivalent(left, right):
    a, b = text(left.get("reference_type")), text(right.get("reference_type"))
    if a and b and a.isdecimal() == b.isdecimal() and a.casefold() != b.casefold():
        return False
    return compare(Identity.from_record(left), Identity.from_record(right)) in EQUIVALENT


def diagnose(state, documents=None):
    result = []
    records = state["library"]["records"]
    library_id = state["library"]["library_id"]
    edges = {
        str(m["old_id"]): (m, event)
        for event in state.get("dedup_history", [])
        if event.get("publication") == "published"
        for m in event["mappings"]
    }
    for path, document in (documents if documents is not None else state["documents"]).items():
        for row in document["citations"]:
            old = str(row["original_id"])
            entry = {"document": path, "group": row["group"], "record_id": int(old), "status": "OK"}
            if row["library_ids"] != [library_id]:
                entry["status"] = "FOREIGN_LIBRARY"
            elif old in records and records[old]["trash_state"] == 0:
                if not equivalent(row, records[old]):
                    entry["status"] = "IDENTITY_MISMATCH"
            else:
                visited, current, provenance = set(), old, []
                valid_chain = True
                while current in edges:
                    mapping, event = edges[current]
                    if current in visited or not equivalent(row, mapping["old_record"]):
                        valid_chain = False
                        break
                    visited.add(current)
                    provenance.append({
                        "old_id": int(current),
                        "keeper_id": int(mapping["keeper_id"]),
                        "plan_sha256": event.get("plan_sha256", ""),
                        "after_sha256": event.get("after_sha256", ""),
                        "receipt_sha256": event.get("receipt_sha256", ""),
                        "recorded_utc": event.get("recorded_utc", ""),
                        "published_utc": event.get("published_utc", ""),
                    })
                    current = str(mapping["keeper_id"])
                target = records.get(current)
                if visited and valid_chain and target and target["trash_state"] == 0 and equivalent(row, target):
                    entry.update(
                        status="DEDUP_REPAIR_AVAILABLE",
                        keeper_id=int(current),
                        chain=sorted(map(int, visited)),
                        dedup_provenance=provenance,
                    )
                else:
                    entry["status"] = "TRASHED" if old in records else "MISSING"
                    entry["candidate_ids"] = sorted(int(rid) for rid, rec in records.items()
                                                    if rec["trash_state"] == 0 and equivalent(row, rec))
                    entry["cause"] = "UNPROVEN; review Trash, backups, dedup receipts and Traveling Library"
            result.append(entry)
    return result


def distinct_review(state, left, right):
    """Reuse an evidence-backed decision only while both record identities are unchanged."""
    ids = sorted([left["record_id"], right["record_id"]])
    for decision in reversed(state.get("pair_reviews", [])):
        if (decision.get("record_ids") == ids and
                decision.get("library_id") == state["library"]["library_id"] and
                decision.get("decision") == "distinct_publications" and
                decision.get("record_sha256") == {str(r["record_id"]): signature(r) for r in (left, right)}):
            return decision
    return None


def record_review(config, review_path):
    """Record checked primary-source evidence; this never authorizes record deletion."""
    supplied = json.loads(Path(review_path).read_text(encoding="utf-8"))
    if supplied.get("schema") != "endnote-pair-review/1":
        raise ValueError("Expected endnote-pair-review/1")
    index = Path(config["index_dir"])
    with locked(index):
        state = read_state(config)
        assert_fresh(config, state)
        ids = supplied.get("record_ids")
        if (not isinstance(ids, list) or len(ids) != 2 or
                any(type(i) is not int or i <= 0 for i in ids) or ids != sorted(set(ids))):
            raise ValueError("Provide two sorted, distinct positive record IDs")
        records = [state["library"]["records"][str(i)] for i in ids]
        fingerprints = {str(r["record_id"]): signature(r) for r in records}
        if (supplied.get("library_id") != state["library"]["library_id"] or
                supplied.get("record_sha256") != fingerprints or
                any(r["trash_state"] != 0 for r in records)):
            raise ValueError("Review library, active records or fingerprints do not match")
        dois = [Identity.from_record(r).doi for r in records]
        pmids = [Identity.from_record(r).pmid for r in records]
        if (not all(dois) or dois[0] == dois[1] or
                (all(pmids) and pmids[0] == pmids[1]) or equivalent(*records)):
            raise ValueError("Distinct-publication review requires non-conflicting, different DOIs")
        evidence = supplied.get("evidence", [])
        if (supplied.get("decision") != "distinct_publications" or
                not isinstance(supplied.get("reason"), str) or not supplied["reason"].strip() or
                not isinstance(evidence, list) or len(evidence) != 2):
            raise ValueError("Provide the decision, explanation and primary-source evidence for both records")
        for rid, doi in zip(ids, dois):
            witnesses = [e for e in evidence if isinstance(e, dict) and e.get("record_id") == rid]
            if len(witnesses) != 1:
                raise ValueError("Each record needs exactly one evidence entry")
            witness = witnesses[0]
            url = urlsplit(str(witness.get("url", "")))
            finding = witness.get("finding")
            if (normalize_doi(witness.get("doi")) != doi or url.scheme not in {"https", "http"} or
                    not url.netloc or not isinstance(finding, str) or not finding.strip()):
                raise ValueError("Evidence must name the matching DOI, source URL and inspected finding")
        if distinct_review(state, *records):
            return {"status": "ALREADY_RECORDED", "record_ids": ids}
        archive = index / "history" / (signature(state) + ".json")
        if not archive.exists():
            write_json(archive, state)
        decision = dict(supplied, reviewed_utc=datetime.now(timezone.utc).isoformat())
        state.setdefault("pair_reviews", []).append(decision)
        state["dedup_plan"] = plan_dedup(state)
        assert_fresh(config, state)
        write_json(index / "index.json", state, replace=True)
        return {"status": "RECORDED", "record_ids": ids,
                "review_groups": len(state["dedup_plan"]["review"]),
                "reviewed_distinct": len(state["dedup_plan"]["reviewed_distinct"])}


def plan_dedup(state):
    library = state["library"]
    active = {int(rid): rec for rid, rec in library["records"].items() if rec["trash_state"] == 0}
    problems = [row for row in diagnose(state) if row["status"] != "OK"]
    protected = {row["original_id"] for doc in state["documents"].values() for row in doc["citations"]
                 if row["library_ids"] == [library["library_id"]]}
    # 只在共享强标识符或完整标准化题名的桶里找候选；模糊匹配不授权删除。
    buckets = {}
    identities = {rid: Identity.from_record(row) for rid, row in active.items()}
    for rid, ident in identities.items():
        for key in (("doi", ident.doi), ("pmid", ident.pmid), ("title", ident.title)):
            if key[1]:
                buckets.setdefault(key, set()).add(rid)
    pairs = {tuple(sorted((a, b))) for ids in buckets.values() for a in ids for b in ids if a < b}
    adjacency = {}
    reviews, reviewed_distinct = [], []
    for a, b in sorted(pairs):
        outcome = compare(identities[a], identities[b])
        if equivalent(active[a], active[b]):
            adjacency.setdefault(a, set()).add(b)
            adjacency.setdefault(b, set()).add(a)
        elif outcome != "different":
            decision = distinct_review(state, active[a], active[b])
            if decision:
                reviewed_distinct.append(decision)
            else:
                reviews.append({"record_ids": [a, b], "reason": "identity_conflict_or_incomplete_evidence"})
    blocked_ids = {rid for review in reviews for rid in review["record_ids"]}
    seen, groups, mappings = set(), [], []
    for seed in sorted(adjacency):
        if seed in seen:
            continue
        todo, members = [seed], set()
        while todo:
            rid = todo.pop()
            if rid not in members:
                members.add(rid)
                todo.extend(adjacency.get(rid, set()) - members)
        seen.update(members)
        ids = sorted(members)
        if members & blocked_ids or any(not equivalent(active[a], active[b]) for a in ids for b in ids if a < b):
            reviews.append({"record_ids": ids, "reason": "non_equivalent_or_conflicting_component"})
            continue
        cited = sorted(members & protected)
        if len(cited) > 1:
            reviews.append({"record_ids": ids, "cited_ids": cited, "reason": "multiple_cited_versions_keep_all"})
            continue
        keeper = cited[0] if cited else max(ids)
        removed = sorted(members - {keeper})
        group_union = [gid for gid, group in library["groups"].items() if members & set(group["members"])]
        group = {"record_ids": ids, "keeper_id": keeper, "remove_ids": removed,
                 "reason": "cited_record" if cited else "largest_record_id", "group_union": group_union,
                 "metadata_and_attachments_require_preservation": True}
        groups.append(group)
        for rid in removed:
            mappings.append({"old_id": rid, "keeper_id": keeper, "old_record": active[rid],
                             "keeper_record": active[keeper], "old_groups": [gid for gid in group_union
                             if rid in library["groups"][gid]["members"]]})
    plan = {"schema": "endnote-dedup-plan/1", "library_id": library["library_id"],
            "source": state["source"], "documents": {p: d["sha256"] for p, d in state["documents"].items()},
            "scope": "explicit_protected_documents_only", "protected_ids": sorted(protected),
            "active_count": len(active), "groups": groups, "review": reviews,
            "reviewed_distinct": reviewed_distinct,
            "mappings": mappings, "citation_problems": problems,
            "status": "BLOCKED" if problems else "REVIEW" if reviews else "READY",
            "execution": "PLAN_ONLY; native Trash plus post-audit required"}
    plan["plan_sha256"] = signature(plan)
    return plan


def sync(config):
    index = Path(config["index_dir"])
    with locked(index):
        old = read_state(config) if (index / "index.json").exists() else None
        if old and set(old["documents"]) - set(config["protected_docx"]):
            raise ValueError("Refusing to silently forget protected documents; preserve them in configuration")
        source = closed_source(config)
        snapshot = index / "snapshots" / (source["database_sha256"] + ".eni")
        snapshot.parent.mkdir(parents=True, exist_ok=True)
        if not snapshot.exists():
            with snapshot.open("xb") as out, Path(source["database"]).open("rb") as inp:
                shutil.copyfileobj(inp, out)
        if digest(snapshot) != source["database_sha256"]:
            raise ValueError("Snapshot hash mismatch")
        version = parser_version()
        reuse = bool(old and old.get("parser_sha256") == version and
                     old["source"]["database_sha256"] == source["database_sha256"])
        library = old["library"] if reuse else read_snapshot(snapshot)
        if old and library["library_id"] != old["library"]["library_id"]:
            raise ValueError("Permanent library identity changed; explicit migration required")
        documents, reused_docs = {}, 0
        for name in config["protected_docx"]:
            if old and old.get("parser_sha256") == version and name in old["documents"] and digest(name) == old["documents"][name]["sha256"]:
                documents[name] = old["documents"][name]
                reused_docs += 1
            else:
                documents[name] = document_record(name)
        state = {"schema": SCHEMA, "parser_sha256": version, "source": source, "snapshot": str(snapshot), "library": library,
                 "documents": documents, "dedup_history": old.get("dedup_history", []) if old else [],
                 "pair_reviews": old.get("pair_reviews", []) if old else [],
                 "knowledge_cards": old.get("knowledge_cards", {}) if old else {},
                 "card_sources": old.get("card_sources", {}) if old else {},
                 "card_aliases": old.get("card_aliases", {}) if old else {},
                 "format_policy": old.get("format_policy") if old else
                    {"phase": "draft", "profile": "none", "asked": False, "choice": "defer_to_final"},
                 "updated_utc": datetime.now(timezone.utc).isoformat()}
        for event in state["dedup_history"]:
            if event.get("publication") == "staged" and event["after_sha256"] == source["database_sha256"]:
                event.update(publication="published", published_utc=state["updated_utc"])
                for mapping in event["mappings"]:
                    state["card_aliases"][str(mapping["old_id"])] = str(mapping["keeper_id"])
        assert_fresh(config, state)
        plan = plan_dedup(state)
        if old:
            archive = index / "history" / (signature(old) + ".json")
            if not archive.exists():
                write_json(archive, old)
        state["dedup_plan"] = plan
        write_json(index / "index.json", state, replace=True)
    return {"status": "INDEXED", "index": str(index / "index.json"), "library_id": library["library_id"],
            "active_records": plan["active_count"], "trash_records": len(library["records"]) - plan["active_count"],
            "library_cache_reused": reuse, "documents_reused": reused_docs, "documents_total": len(documents),
            "dedup_status": plan["status"], "proposed_removals": len(plan["mappings"]),
            "review_groups": len(plan["review"]), "citation_problems": len(plan["citation_problems"]),
            "native": NATIVE}


def record_dedup(config, plan_path, after_path, receipt_path):
    index = Path(config["index_dir"])
    with locked(index):
        state = read_state(config)
        if state.get("parser_sha256") != parser_version() or sorted(state["documents"]) != config["protected_docx"]:
            raise ValueError("Parser or protected-document scope changed; resync and replan before recording deduplication")
        plan = json.loads(Path(plan_path).read_text(encoding="utf-8"))
        if plan != plan_dedup(state) or plan["status"] == "BLOCKED" or not plan["mappings"]:
            raise ValueError("Plan differs from indexed source/documents, is blocked or has no removals")
        for name, sha in plan["documents"].items():
            if digest(name) != sha:
                raise ValueError("A protected document changed after planning")
        after_hash = digest(after_path)
        after = read_snapshot(after_path)
        if digest(after_path) != after_hash or after["library_id"] != plan["library_id"]:
            raise ValueError("Unstable or foreign post-dedup snapshot")
        before = state["library"]
        mapping = {str(m["old_id"]): str(m["keeper_id"]) for m in plan["mappings"]}
        if set(after["records"]) != set(before["records"]):
            raise ValueError("Use recoverable Trash; unexpected added or permanently removed records")
        for rid, old in before["records"].items():
            new = after["records"][rid]
            if rid in mapping:
                if new["trash_state"] == 0 or not equivalent(old, new):
                    raise ValueError(f"Planned record was not correctly moved to Trash: {rid}")
            elif old["trash_state"] != new["trash_state"] or not equivalent(old, new):
                # 无完整身份的旧记录仍可通过原始行完全相等来证明保留。
                if old["raw"] != new["raw"]:
                    raise ValueError(f"Unexpected record identity/state change: {rid}")
        if set(before["groups"]) != set(after["groups"]):
            raise ValueError("Groups were added or lost")
        for gid, group in before["groups"].items():
            expected = sorted({int(mapping.get(str(rid), str(rid))) for rid in group["members"]})
            observed = after["groups"][gid]
            if observed["members"] != expected or observed["spec"] != group["spec"]:
                raise ValueError(f"Group union/preservation failed: {gid}")
        # 附件关系必须保留；本函数不替代 PDF 字节与字段合并的独立核验。
        if not {signature(x) for x in before["links"]} <= {signature(x) for x in after["links"]}:
            raise ValueError("Existing attachment links were lost")
        receipt = json.loads(Path(receipt_path).read_text(encoding="utf-8"))
        for key, value in {"plan_sha256": plan["plan_sha256"], "before_sha256": plan["source"]["database_sha256"],
                           "after_sha256": after_hash, "native_trash": "PASS", "metadata_preservation": "PASS",
                           "attachment_bytes": "PASS"}.items():
            if receipt.get(key) != value:
                raise ValueError(f"Independent native/post-audit receipt missing or mismatched: {key}")
        event = {"plan_sha256": plan["plan_sha256"], "after_sha256": after_hash,
                 "publication": "staged",
                 "receipt_path": str(Path(receipt_path).resolve()), "receipt_sha256": digest(receipt_path),
                 "mappings": plan["mappings"], "recorded_utc": datetime.now(timezone.utc).isoformat()}
        if any(e["plan_sha256"] == plan["plan_sha256"] for e in state["dedup_history"]):
            return {"status": "ALREADY_RECORDED"}
        state["dedup_history"].append(event)
        write_json(index / "index.json", state, replace=True)
    return {"status": "RECORDED", "mappings": len(mapping), "next": "Publish only if authorized, then sync and diagnose"}


def basis_hash(record):
    return signature({key: record.get(key) for key in ("record_id", "title", "doi", "pmid", "authors", "year",
                                                      "journal", "volume", "pages", "abstract", "keywords")})


def pdf_inventory(state, rid):
    root = Path(state["source"]["enl"]).with_suffix(".Data") / "PDF"
    result = []
    for link in state["library"]["links"]:
        if str(link.get("refs_id")) == str(rid):
            kind, path = attachment_path(root, link.get("file_path"))
            if kind == "EXTERNAL_PATH":
                stored = text(link.get("file_path"))
                parsed = urlsplit(stored)
                if parsed.scheme.lower() == "file":
                    local = unquote(parsed.path)
                    if re.match(r"^/[A-Za-z]:", local):
                        local = local[1:]
                    if parsed.netloc:
                        local = "//" + parsed.netloc + local
                    candidate = Path(local)
                else:
                    candidate = Path(stored)
                if candidate.is_absolute():
                    candidate = regular_path(candidate)
                    if candidate.is_file() and candidate.suffix.lower() == ".pdf":
                        kind, path = "PRESENT", candidate
                    elif not candidate.exists():
                        kind = "MISSING"
            result.append({"status": kind, "path": str(path) if path else None,
                           "stored": link.get("file_path")})
    return result


def load_card_source(path):
    source = json.loads(Path(path).read_text(encoding="utf-8"))
    expected = source.get("source_sha256")
    if source.get("schema") != "endnote-card-source/1" or expected != signature({k: v for k, v in source.items() if k != "source_sha256"}):
        raise ValueError("Card-source receipt integrity failed")
    return source


def source_is_current(state, source):
    if source.get("parser_sha256") != parser_version():
        return False
    record = state["library"]["records"].get(str(source["record_id"]))
    if not record or source["basis_sha256"] != basis_hash(record):
        return False
    for pdf in source.get("pdfs", []):
        for name in [pdf["path"], *pdf.get("path_aliases", [])]:
            if not Path(name).is_file() or digest(name) != pdf["sha256"]:
                return False
    available = {item["path"] for item in pdf_inventory(state, source["record_id"]) if item["status"] == "PRESENT"}
    available.update(name for name in source.get("explicit_pdf_paths", []) if Path(name).is_file())
    if available - {name for pdf in source.get("pdfs", []) for name in [pdf["path"], *pdf.get("path_aliases", [])]}:
        return False
    return True


def card_source(config, rid, explicit_pdf=None):
    index = Path(config["index_dir"])
    with locked(index):
        state = read_state(config)
        assert_fresh(config, state)
        record = state["library"]["records"].get(str(rid))
        if not record or record["trash_state"]:
            raise ValueError("Card source requires an active verified record")
        inventory = pdf_inventory(state, rid)
        paths = {item["path"] for item in inventory if item["status"] == "PRESENT"}
        explicit_paths = set()
        if explicit_pdf:
            explicit_paths.add(str(Path(explicit_pdf).resolve(strict=True)))
        old_path = state["card_sources"].get(str(rid))
        if old_path and Path(old_path).is_file():
            previous = load_card_source(old_path)
            explicit_paths.update(previous.get("explicit_pdf_paths", []))
            paths.update(str(Path(name).resolve()) for name in explicit_paths if Path(name).is_file())
            if (sorted(explicit_paths) == previous.get("explicit_pdf_paths", []) and
                    paths == {name for p in previous.get("pdfs", []) for name in [p["path"], *p.get("path_aliases", [])]}
                    and source_is_current(state, previous)):
                return {"status": previous["status"], "source": old_path, "reused": True,
                        "instruction": "Read every page before authoring a full-text card; extraction alone is not reading"}
        paths.update(str(Path(name).resolve()) for name in explicit_paths if Path(name).is_file())
        source = {"schema": "endnote-card-source/1", "parser_sha256": parser_version(), "record_id": rid, "library_id": state["library"]["library_id"],
                  "basis_sha256": basis_hash(record), "title": record["title"], "abstract": record["abstract"],
                  "attachment_inventory": inventory, "explicit_pdf_paths": sorted(explicit_paths),
                  "pdfs": [], "created_utc": datetime.now(timezone.utc).isoformat()}
        if paths:
            try:
                import pymupdf as fitz
            except ModuleNotFoundError:  # Early 1.24 releases only provided the legacy module.
                import fitz
            source["basis_kind"] = "fulltext"
            source["status"] = "FULLTEXT_EXTRACTED_READING_REQUIRED"
            by_hash = {}
            for name in sorted(paths):
                path = Path(name)
                sha = digest(path)
                if sha in by_hash:
                    by_hash[sha].setdefault("path_aliases", []).append(str(path))
                    continue
                with fitz.open(path) as document:
                    if document.needs_pass or document.page_count == 0:
                        raise ValueError(f"Locked or empty PDF: {path}")
                    pages = []
                    for number, page in enumerate(document, 1):
                        content = page.get_text(sort=True)
                        pages.append({"page": number, "text": content, "has_images": bool(page.get_images())})
                        print(f"[FULLTEXT] record={rid} page={number}/{document.page_count}", file=sys.stderr)
                    empty = [p["page"] for p in pages if not p["text"].strip()]
                    suspicious = [p["page"] for p in pages if len(re.sub(r"\s", "", p["text"])) < 100 and p["has_images"]]
                    if empty or suspicious:
                        source["status"] = "OCR_OR_VISUAL_REVIEW_REQUIRED"
                    source["pdfs"].append({"path": str(path), "sha256": sha, "pages_total": len(pages),
                                            "pages_extracted": len(pages), "empty_pages": empty,
                                            "image_dominant_pages": suspicious, "pages": pages})
                    by_hash[sha] = source["pdfs"][-1]
                if digest(path) != sha:
                    raise ValueError("PDF changed during full-text indexing")
        else:
            if any(item["status"] in {"EXTERNAL_PATH", "UNSAFE_PATH", "UNSAFE_LINK", "INVALID_PATH"} for item in inventory):
                raise ValueError("Unresolved external/unsafe attachment; inspect it or supply the actual local --pdf before abstract fallback")
            source.update(basis_kind="title_abstract", status="NO_FULLTEXT_AVAILABLE",
                          downgrade_reason="No accessible internal PDF or explicitly supplied PDF; see attachment inventory")
        source["source_sha256"] = signature(source)
        target = index / "card-sources" / f"{rid}-{source['source_sha256']}.json"
        if not target.exists():
            write_json(target, source)
        state["card_sources"][str(rid)] = str(target)
        write_json(index / "index.json", state, replace=True)
    return {"status": source["status"], "source": str(target), "reused": False,
            "basis_kind": source["basis_kind"], "pages_total": sum(pdf["pages_total"] for pdf in source["pdfs"]),
            "instruction": "Read every page, inspect figures/tables as needed, then annotate with page-grounded claims"}


def annotate(config, rid, card_path):
    index = Path(config["index_dir"])
    with locked(index):
        state = read_state(config)
        assert_fresh(config, state)
        source_path = state["card_sources"].get(str(rid))
        if not source_path:
            raise ValueError("Run card-source first; full text takes precedence over abstracts")
        source = load_card_source(source_path)
        if not source_is_current(state, source):
            raise ValueError("Card source is stale or a full-text attachment became available; refresh card-source")
        card = json.loads(Path(card_path).read_text(encoding="utf-8"))
        if card.get("source_sha256") != source["source_sha256"] or card.get("basis_kind") != source["basis_kind"]:
            raise ValueError("Card must cite the exact full-text-first source receipt")
        for key in ("summary", "research_question", "methods", "main_findings", "limitations", "citation_uses"):
            if not isinstance(card.get(key), str) or not card[key].strip():
                raise ValueError(f"Missing authored card section: {key}")
        if not isinstance(card.get("topics"), list) or not card["topics"] or any(not isinstance(v, str) or not v.strip() for v in card["topics"]):
            raise ValueError("Provide meaningful topic keywords, including bilingual synonyms where useful")
        if source["basis_kind"] == "fulltext":
            expected = {pdf["sha256"]: list(range(1, pdf["pages_total"] + 1)) for pdf in source["pdfs"]}
            if card.get("pages_read") != expected:
                raise ValueError("Full-text cards require explicit coverage of every page, including pages after 30")
            if source["status"] == "OCR_OR_VISUAL_REVIEW_REQUIRED":
                raise ValueError("PDF text is incomplete; provide an OCR-corrected PDF source and regenerate before full-text acceptance")
            if card.get("figures_tables_reviewed") is not True:
                raise ValueError("Review figures/tables and record figures_tables_reviewed=true; do not infer from extracted text")
        claims = card.get("claims")
        if not isinstance(claims, list) or not claims:
            raise ValueError("Provide claims with exact source quotes and physical page numbers")
        for claim in claims:
            quote = claim.get("quote", "")
            if not isinstance(claim.get("claim"), str) or not claim["claim"].strip() or not isinstance(quote, str) or not quote.strip():
                raise ValueError("Empty claim or quote")
            if source["basis_kind"] == "fulltext":
                matches = [pdf for pdf in source["pdfs"] if pdf["sha256"] == claim.get("pdf_sha256")]
                page = claim.get("page")
                if len(matches) != 1 or not isinstance(page, int) or not 1 <= page <= matches[0]["pages_total"]:
                    raise ValueError("Invalid claim PDF or one-based physical page")
                content = matches[0]["pages"][page - 1]["text"]
            else:
                content = source["title"] + "\n" + source["abstract"]
            if " ".join(quote.split()) not in " ".join(content.split()):
                raise ValueError("Claim quote not found in the declared source page")
        card.update(record_id=rid, library_id=state["library"]["library_id"], basis_sha256=source["basis_sha256"],
                    source_path=source_path, saved_utc=datetime.now(timezone.utc).isoformat(),
                    validation="page_coverage_and_quotes_checked; scientific_support_is_agent_review")
        old = state["knowledge_cards"].get(str(rid))
        if old:
            archive = index / "card-history" / (signature(old) + ".json")
            if not archive.exists():
                write_json(archive, old)
        state["knowledge_cards"][str(rid)] = card
        write_json(index / "index.json", state, replace=True)
    return {"status": "CARD_SAVED", "record_id": rid, "basis_kind": card["basis_kind"]}


def search_tokens(value):
    return " ".join(re.findall(r"[a-z0-9]+|[\u4e00-\u9fff]", value.casefold()))


def page_matches(source, query, mode, limit=3):
    """Return bounded verbatim page excerpts, never synthesized support claims."""
    terms = search_tokens(query).split()
    phrase = " ".join(terms)
    found = []
    for pdf in source["pdfs"]:
        for page in pdf["pages"]:
            content = page["text"]
            tokens = list(re.finditer(r"[a-z0-9]+|[\u4e00-\u9fff]", content, re.IGNORECASE))
            values = [m.group().casefold() for m in tokens]
            positions = [i for i, value in enumerate(values) if value in terms]
            if mode == "phrase":
                positions = [i for i in positions if " ".join(values[i:i + len(terms)]) == phrase]
            if not positions:
                continue
            start = max(0, tokens[positions[0]].start() - 90)
            end = min(len(content), start + 360)
            found.append({"kind": "pdf_page", "pdf_path": pdf["path"], "pdf_sha256": pdf["sha256"],
                          "physical_page": page["page"], "excerpt": content[start:end],
                          "excerpt_start": start, "excerpt_end": end,
                          "matched_terms": sorted(set(values) & set(terms)),
                          "query_phrase_on_page": mode == "phrase"})
            if len(found) == limit:
                return found
    return found


def search_cards(config, state, query, limit=10, *, mode="any", author=None, year_from=None, year_to=None):
    """Reuse the existing index; exact matching/filtering is opt-in."""
    if mode not in {"any", "all", "phrase"}:
        raise ValueError("Search mode must be any, all or phrase")
    if type(limit) is not int or not 1 <= limit <= 1000:
        raise ValueError("Search limit must be between 1 and 1000")
    for year in (year_from, year_to):
        if year is not None and (type(year) is not int or not 1 <= year <= 9999):
            raise ValueError("Search year bounds must be integers from 1 to 9999")
    if year_from is not None and year_to is not None and year_from > year_to:
        raise ValueError("Search year range is reversed")
    terms = search_tokens(query).split()
    if not terms:
        raise ValueError("Query has no searchable terms")
    author_terms = search_tokens(author).split() if author is not None else []
    if author is not None and not author_terms:
        raise ValueError("Author filter has no searchable terms")
    unique_terms = sorted(set(terms))
    match = ('"' + ' '.join(terms) + '"') if mode == "phrase" else (" AND " if mode == "all" else " OR ").join(
        '"' + term + '"' for term in unique_terms)
    index = Path(config["index_dir"])
    path = index / "search.sqlite3"
    updated = 0
    sources = {}
    with locked(index), closing(sqlite3.connect(path)) as conn, conn:
        conn.execute("CREATE TABLE IF NOT EXISTS fingerprints (rid TEXT PRIMARY KEY, hash TEXT)")
        conn.execute("CREATE VIRTUAL TABLE IF NOT EXISTS papers USING fts5(rid UNINDEXED,title,body)")
        stored = dict(conn.execute("SELECT rid,hash FROM fingerprints"))
        active = {rid for rid, record in state["library"]["records"].items() if not record["trash_state"]}
        for rid in set(stored) - active:
            conn.execute("DELETE FROM papers WHERE rid=?", (rid,))
            conn.execute("DELETE FROM fingerprints WHERE rid=?", (rid,))
        for rid in sorted(active):
            record = state["library"]["records"][rid]
            card = state.get("knowledge_cards", {}).get(rid)
            source_path = state.get("card_sources", {}).get(rid)
            inherited = [old for old, new in state.get("card_aliases", {}).items() if new == rid]
            source = load_card_source(source_path) if source_path and Path(source_path).is_file() else None
            source_current = bool(source and source_is_current(state, source))
            sources[rid] = (source, source_current)
            fingerprint = signature(["search/2", basis_hash(record), card, source_path, source_current,
                                     [state.get("knowledge_cards", {}).get(old) for old in inherited]])
            if stored.get(rid) == fingerprint:
                continue
            body = " ".join(text(record.get(k)) for k in ("doi", "pmid", "abstract", "keywords"))
            body += " " + " ".join(" ".join(a.values()) for a in record["authors"])
            if (card and source_current and card["basis_sha256"] == basis_hash(record)
                    and card["source_sha256"] == source["source_sha256"]):
                body += " " + " ".join(card["topics"]) + " " + " ".join(card[k] for k in
                            ("summary", "research_question", "methods", "main_findings", "limitations", "citation_uses"))
            if source_current:
                body += " " + " ".join(p["text"] for pdf in source["pdfs"] for p in pdf["pages"])
            for old in inherited:
                historical = state.get("knowledge_cards", {}).get(old)
                if historical:
                    body += " " + historical["summary"] + " " + " ".join(historical["topics"])
            conn.execute("DELETE FROM papers WHERE rid=?", (rid,))
            conn.execute("INSERT INTO papers VALUES (?,?,?)", (rid, search_tokens(record["title"]), search_tokens(body)))
            conn.execute("INSERT OR REPLACE INTO fingerprints VALUES (?,?)", (rid, fingerprint))
            updated += 1
        ranked = list(conn.execute("SELECT rid,bm25(papers,0,3,1) FROM papers WHERE papers MATCH ? ORDER BY 2,rid", (match,)))
    eligible = []
    excluded = {"author": 0, "year_missing_or_unrecognized": 0, "year_outside_range": 0}
    for rid, score in ranked:
        record = state["library"]["records"][rid]
        author_values = [set(search_tokens(" ".join(a.values())).split()) for a in record["authors"]]
        if author_terms and not any(set(author_terms) <= values for values in author_values):
            excluded["author"] += 1
            continue
        if year_from is not None or year_to is not None:
            if not re.fullmatch(r"[0-9]{4}", record["year"]):
                excluded["year_missing_or_unrecognized"] += 1
                continue
            year = int(record["year"])
            if (year_from is not None and year < year_from) or (year_to is not None and year > year_to):
                excluded["year_outside_range"] += 1
                continue
        eligible.append((rid, score))
    hits = []
    for rid, score in eligible[:limit]:
        record = state["library"]["records"][rid]
        card = state.get("knowledge_cards", {}).get(rid)
        source_path = state.get("card_sources", {}).get(rid)
        source, source_current = sources[rid]
        current = bool(card and source_current and card["source_sha256"] == source["source_sha256"])
        hits.append({"record_id": int(rid), "title": record["title"], "doi": record["doi"], "score": -score,
                     "authors": record["authors"], "year": record["year"],
                     "basis_sha256": basis_hash(record), "card_status": "CURRENT" if current else "STALE" if card else "NOT_AUTHORED",
                     "basis_kind": card["basis_kind"] if current else "metadata_search_only",
                     "summary": card["summary"] if current else None, "abstract_excerpt": record["abstract"][:600],
                     "topics": card["topics"] if current else record["keywords"], "card_source": source and source_path,
                     "matched_evidence": page_matches(source, query, mode) if source_current else [],
                     "evidence_scope": "verbatim_text_location_only; read_page_context_before_citing",
                     "inherited_card_ids_for_review": [old for old, new in state.get("card_aliases", {}).items() if new == rid],
                     "used_in": sorted(path for path, doc in state["documents"].items() if any(
                         row["original_id"] == int(rid) and row["library_ids"] == [state["library"]["library_id"]] for row in doc["citations"]))})
    return {"retrieval": "persistent_SQLite_FTS5_BM25_fulltext_and_authored_topics; no_embedding_service", "query": query,
            "query_mode": mode, "filters": {"author": author, "year_from": year_from, "year_to": year_to},
            "matched_before_filters": len(ranked), "matched_after_filters": len(eligible),
            "excluded_by_filters": excluded, "returned": len(hits), "limit": limit,
            "search_rows_updated": updated, "freshness": "cached_snapshot; revalidate library identity and source before actual citation", "hits": hits}


def prepare_repair(config, docx, output):
    state = read_state(config)
    assert_fresh(config, state)
    docx = Path(docx).resolve(strict=True)
    output = check_work_path(Path(output), ".docx")
    if output.exists() or output == docx:
        raise FileExistsError("Repair output must be a new candidate")
    document = document_record(docx)
    problems = diagnose(state, {str(docx): document})
    if any(row["status"] not in {"OK", "DEDUP_REPAIR_AVAILABLE"} for row in problems):
        raise ValueError("Unproven or foreign citation identity; review before repair")
    by_key = {(row["group"], row["record_id"]): row for row in problems}
    with ZipFile(docx) as package:
        has_reflist = bool(parse_fields(package.read("word/document.xml"))["reference_list_fields"])
    groups = read_citations(docx)
    resolved = {"library_id": state["library"]["library_id"], "by_pdf_id": {}}
    repairs = []
    for i, group in enumerate(groups, 1):
        for row in group.records:
            finding = by_key[i, row["original_id"]]
            rid = finding.get("keeper_id", row["original_id"])
            record = state["library"]["records"][str(rid)]
            family, year = record["first_author_family"], record["year"]
            if not family or re.search(r"[{};#\r\n]", family) or not re.fullmatch(r"(?:18|19|20)\d{2}", year):
                raise ValueError("Unsafe temporary citation metadata")
            token = f"{family}, {year} #{rid}"
            resolved["by_pdf_id"][row["pdf_id"]] = {"record_id": rid, "citation_token": token}
            if finding["status"] == "DEDUP_REPAIR_AVAILABLE":
                repairs.append({
                    "group": i,
                    "old_record_id": row["original_id"],
                    "keeper_id": rid,
                    "citation_token": token,
                    "chain": finding.get("chain", []),
                    "basis": "published_dedup_history",
                    "dedup_provenance": finding.get("dedup_provenance", []),
                })
    output.parent.mkdir(parents=True, exist_ok=True)
    if digest(docx) != document["sha256"]:
        raise ValueError("Input changed before repair")
    changed = prepare_rebind(docx, output, groups, resolved)
    if digest(docx) != document["sha256"]:
        raise ValueError("Input changed during repair; candidate must not be used")
    return {"status": "PREPARED_TEMPORARY_CITATIONS" if changed else "NO_REPAIR_NEEDED",
            "output": str(output) if changed else None, "input_sha256": document["sha256"],
            "delivery_stage": (
                "PREPARED_TEMPORARY_CITATIONS_REQUIRES_NATIVE_REFRESH"
                if changed
                else "NO_REPAIR_NEEDED"
            ),
            "stale_reflist_retained": bool(changed and has_reflist),
            "repairs": repairs,
            "required_next": "Official ENFormatBibliography on isolated candidate, identity/media audit and native reopen",
            "native": NATIVE}


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("command", choices=["sync", "status", "search", "plan-dedup", "record-dedup", "record-review", "diagnose", "prepare-repair", "format-policy", "card-source", "annotate"])
    parser.add_argument("--project-config", type=Path, required=True)
    parser.add_argument("--output", type=Path)
    parser.add_argument("--docx", type=Path)
    parser.add_argument("--query")
    parser.add_argument("--match", dest="search_mode", choices=["any", "all", "phrase"], default="any")
    parser.add_argument("--author")
    parser.add_argument("--year-from", type=int)
    parser.add_argument("--year-to", type=int)
    parser.add_argument("--limit", type=int, default=10)
    parser.add_argument("--record-id", type=int)
    parser.add_argument("--pdf", type=Path)
    parser.add_argument("--card", type=Path)
    parser.add_argument("--plan", type=Path)
    parser.add_argument("--after-snapshot", type=Path)
    parser.add_argument("--receipt", type=Path)
    parser.add_argument("--review", type=Path)
    parser.add_argument("--choice", choices=["defer_to_final", "audit_only", "optimize_now"])
    parser.add_argument("--phase", choices=["draft", "final"], default="draft")
    parser.add_argument("--profile", choices=["none", "qualify-nature"], default="none")
    args = parser.parse_args(argv)
    try:
        config = load_config(args.project_config)
        if args.command == "sync":
            result = sync(config)
        elif args.command == "record-review":
            if not args.review:
                raise ValueError("record-review needs --review")
            result = record_review(config, args.review)
        elif args.command == "record-dedup":
            if not all([args.plan, args.after_snapshot, args.receipt]):
                raise ValueError("record-dedup needs --plan, --after-snapshot and --receipt")
            result = record_dedup(config, args.plan, args.after_snapshot, args.receipt)
        elif args.command == "prepare-repair":
            if not args.docx or not args.output:
                raise ValueError("prepare-repair needs --docx and --output")
            result = prepare_repair(config, args.docx, args.output)
        elif args.command == "card-source":
            if not args.record_id:
                raise ValueError("card-source needs --record-id")
            result = card_source(config, args.record_id, args.pdf)
        elif args.command == "annotate":
            if not args.record_id or not args.card:
                raise ValueError("annotate needs --record-id and --card")
            result = annotate(config, args.record_id, args.card)
        elif args.command == "format-policy":
            if not args.choice:
                raise ValueError("Record the user's actual answer with --choice; do not infer consent")
            with locked(config["index_dir"]):
                state = read_state(config)
                state["format_policy"] = {"phase": args.phase, "profile": args.profile, "asked": True, "choice": args.choice}
                write_json(Path(config["index_dir"]) / "index.json", state, replace=True)
                result = state["format_policy"]
        else:
            state = read_state(config)
            if args.command == "status":
                result = {"schema": state["schema"], "source": state["source"], "format_policy": state["format_policy"],
                          "document_count": len(state["documents"]), "freshness": "NOT_CHECKED; sync before mutations"}
            else:
                if args.command != "search":
                    assert_fresh(config, state)
                if args.command == "plan-dedup":
                    result = plan_dedup(state)
                elif args.command == "diagnose":
                    docs = {str(args.docx.resolve()): document_record(args.docx)} if args.docx else None
                    findings = diagnose(state, docs)
                    result = {"status": "PASS" if all(r["status"] == "OK" for r in findings) else "REVIEW", "citations": findings}
                else:
                    if not args.query or not args.query.strip():
                        raise ValueError("search needs --query")
                    result = search_cards(config, state, args.query, limit=args.limit, mode=args.search_mode,
                                          author=args.author, year_from=args.year_from, year_to=args.year_to)
        if args.output and args.command != "prepare-repair":
            write_json(args.output, result)
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return 1 if result.get("status") in {"BLOCKED", "REVIEW"} else 0
    except (OSError, ValueError, RuntimeError, KeyError, sqlite3.Error) as exc:
        print(f"ERROR: {type(exc).__name__}: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
