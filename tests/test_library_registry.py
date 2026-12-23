"""Synthetic fixtures only; no native Word, EndNote, network or user libraries."""
from contextlib import closing, redirect_stdout, redirect_stderr
import copy
import io
import json
import os
from pathlib import Path
import shutil
import sqlite3
import struct
import subprocess
import sys
import tempfile
import time
import unittest
from zipfile import ZipFile
from unittest.mock import patch

import fitz
from test_handoff import create_library, create_docx, TITLE, LIBRARY_ID
import library_registry as registry
import index_pdf_folder
from reference_identity import RecordIndex
from sync_to_endnote import plan_import
from test_citations import article


class RegistryTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name).resolve()
        self.enl = create_library(self.root, write_pdf=False)
        self.database = self.enl.with_suffix(".Data") / "sdb" / "sdb.eni"
        self.docx = create_docx(self.root / "protected.docx")
        self.config_path = self.root / "project.json"
        self.config_path.write_text(json.dumps({"schema": "endnote-project/1", "canonical_enl": str(self.enl),
            "index_dir": str(self.root / "state"), "protected_docx": [str(self.docx)]}), encoding="utf-8")
        self.config = registry.load_config(self.config_path)
        self.process_patch = patch.object(registry, "list_process_pids", return_value=[])
        self.process_patch.start()
        self.addCleanup(self.process_patch.stop)

    def sql(self, statement, parameters=()):
        with closing(sqlite3.connect(self.database)) as conn, conn:
            conn.execute(statement, parameters)

    def duplicate(self):
        self.sql("INSERT INTO refs SELECT 3,author,year,title,electronic_resource_number,trash_state,notes FROM refs WHERE id=1")

    def state(self):
        return registry.read_state(self.config)

    def make_pdf(self, pages=2, blank=False):
        path = self.enl.with_suffix(".Data") / "PDF" / "folder" / "paper.pdf"
        path.parent.mkdir(parents=True, exist_ok=True)
        with fitz.open() as document:
            for number in range(1, pages + 1):
                page = document.new_page()
                if not blank:
                    page.insert_text((72, 72), f"Synthetic demonstration page {number}. Evidence token lastpage{number}.")
            document.save(path)
        return path

    def source(self):
        with redirect_stderr(io.StringIO()):
            result = registry.card_source(self.config, 1)
        return result, json.loads(Path(result["source"]).read_text(encoding="utf-8"))

    def authored(self, source):
        card = {"source_sha256": source["source_sha256"], "basis_kind": source["basis_kind"],
                "summary": "Synthetic evidence summary", "research_question": "Synthetic question",
                "methods": "Synthetic design", "main_findings": "Synthetic result", "limitations": "Illustration only",
                "citation_uses": "Demonstrates a workflow", "topics": ["workflow", "演示"], "figures_tables_reviewed": True}
        if source["basis_kind"] == "fulltext":
            card["pages_read"] = {p["sha256"]: list(range(1, p["pages_total"] + 1)) for p in source["pdfs"]}
            card["claims"] = [{"claim": "Synthetic evidence", "quote": "Evidence token lastpage1.",
                               "pdf_sha256": source["pdfs"][0]["sha256"], "page": 1}]
        else:
            card["claims"] = [{"claim": "Synthetic title evidence", "quote": TITLE}]
        return card

    def save_card(self, card):
        path = self.root / "authored.json"
        path.write_text(json.dumps(card), encoding="utf-8")
        return registry.annotate(self.config, 1, path)

    def test_repeat_sync_reuses_library_and_document_without_reparse(self):
        registry.sync(self.config)
        with patch.object(registry, "read_snapshot", side_effect=AssertionError("reparsed library")), \
             patch.object(registry, "document_record", side_effect=AssertionError("reparsed document")):
            result = registry.sync(self.config)
        self.assertTrue(result["library_cache_reused"])
        self.assertEqual(result["documents_reused"], 1)

    def test_numeric_database_type_does_not_conflict_with_embedded_type_name(self):
        self.sql("ALTER TABLE refs ADD reference_type INTEGER DEFAULT 17")
        registry.sync(self.config)
        self.assertTrue(all(item["status"] == "OK" for item in registry.diagnose(self.state())))

    def test_cited_lower_id_wins_and_uncited_uses_largest(self):
        self.duplicate()
        registry.sync(self.config)
        self.assertEqual(registry.plan_dedup(self.state())["groups"][0]["keeper_id"], 1)
        state = self.state()
        state["documents"] = {}
        self.assertEqual(registry.plan_dedup(state)["groups"][0]["keeper_id"], 3)
        self.assertEqual(RecordIndex({1: article("first"), 3: article("last")}).match(article("query")), 3)

    def test_two_cited_versions_are_retained(self):
        self.duplicate()
        registry.sync(self.config)
        state = self.state()
        other = copy.deepcopy(state["documents"][str(self.docx)])
        other["citations"][0]["original_id"] = 3
        state["documents"]["other.docx"] = other
        plan = registry.plan_dedup(state)
        self.assertEqual(plan["mappings"], [])
        self.assertEqual(plan["review"][0]["reason"], "multiple_cited_versions_keep_all")

    def test_each_actual_cited_version_survives_import_planning(self):
        items = [article("one", original_id=1, library_ids=[LIBRARY_ID]),
                 article("three", original_id=3, library_ids=[LIBRARY_ID])]
        resolved, _, _ = plan_import(items, {1: article("a"), 3: article("b")}, {1, 3}, LIBRARY_ID)
        self.assertEqual(resolved, {"one": 1, "three": 3})

    def test_conflicting_doi_never_deduplicates(self):
        self.duplicate()
        self.sql("UPDATE refs SET electronic_resource_number='10.5555/other-version' WHERE id=3")
        registry.sync(self.config)
        plan = registry.plan_dedup(self.state())
        self.assertEqual(plan["mappings"], [])
        self.assertTrue(plan["review"])

    def distinct_review_fixture(self):
        self.duplicate()
        self.sql("UPDATE refs SET electronic_resource_number='10.5555/other-version' WHERE id=3")
        registry.sync(self.config)
        state = self.state()
        records = [state["library"]["records"][str(i)] for i in [1, 3]]
        review = {"schema": "endnote-pair-review/1", "library_id": LIBRARY_ID,
                  "record_ids": [1, 3], "decision": "distinct_publications", "reason": "Synthetic separate works",
                  "record_sha256": {str(r["record_id"]): registry.signature(r) for r in records},
                  "evidence": [{"record_id": r["record_id"], "doi": r["doi"],
                                "url": "https://example.org/synthetic", "finding": "Synthetic test evidence"}
                               for r in records]}
        path = self.root / "pair-review.json"
        path.write_text(json.dumps(review), encoding="utf-8")
        return path, review

    def test_review_survives_sync_without_mutating_library_or_protected_document(self):
        path, _ = self.distinct_review_fixture()
        before = [registry.digest(p) for p in (self.enl, self.database, self.docx)]
        self.assertEqual(registry.record_review(self.config, path)["status"], "RECORDED")
        self.assertEqual(registry.record_review(self.config, path)["status"], "ALREADY_RECORDED")
        registry.sync(self.config)
        plan = registry.plan_dedup(self.state())
        self.assertEqual(plan["review"], [])
        self.assertEqual(plan["mappings"], [])
        self.assertEqual(len(plan["reviewed_distinct"]), 1)
        self.assertEqual(before, [registry.digest(p) for p in (self.enl, self.database, self.docx)])

    def test_changed_reviewed_record_returns_to_review(self):
        path, _ = self.distinct_review_fixture()
        registry.record_review(self.config, path)
        self.sql("UPDATE refs SET notes='Changed metadata' WHERE id=3")
        registry.sync(self.config)
        plan = registry.plan_dedup(self.state())
        self.assertEqual(plan["reviewed_distinct"], [])
        self.assertEqual(plan["review"][0]["record_ids"], [1, 3])
        with self.assertRaisesRegex(ValueError, "fingerprints"):
            registry.record_review(self.config, path)

    def test_review_cannot_hide_equivalent_records_or_claim_other_library(self):
        path, review = self.distinct_review_fixture()
        review["library_id"] = "wrong-library"
        path.write_text(json.dumps(review), encoding="utf-8")
        with self.assertRaisesRegex(ValueError, "library"):
            registry.record_review(self.config, path)
        review["library_id"] = LIBRARY_ID
        self.sql("UPDATE refs SET electronic_resource_number=(SELECT electronic_resource_number FROM refs WHERE id=1) WHERE id=3")
        registry.sync(self.config)
        review["record_sha256"] = {str(i): registry.signature(self.state()["library"]["records"][str(i)]) for i in [1, 3]}
        path.write_text(json.dumps(review), encoding="utf-8")
        with self.assertRaisesRegex(ValueError, "different DOIs"):
            registry.record_review(self.config, path)

    def test_review_requires_both_matching_source_entries_and_current_state(self):
        path, review = self.distinct_review_fixture()
        original = copy.deepcopy(review)
        for change in (lambda r: r.update(evidence=[]),
                       lambda r: r["evidence"][1].update(record_id=1),
                       lambda r: r["evidence"][1].update(doi="10.5555/wrong"),
                       lambda r: r["evidence"][1].update(finding=None),
                       lambda r: r["evidence"][1].update(url="file:///local.txt")):
            review = copy.deepcopy(original)
            change(review)
            path.write_text(json.dumps(review), encoding="utf-8")
            with self.assertRaises(ValueError):
                registry.record_review(self.config, path)
        path.write_text(json.dumps(original), encoding="utf-8")
        self.sql("UPDATE refs SET notes='unsynced' WHERE id=3")
        with self.assertRaisesRegex(ValueError, "Library changed"):
            registry.record_review(self.config, path)

    def alter_docx(self, transform):
        with ZipFile(self.docx) as source:
            contents = [(info, source.read(info.filename)) for info in source.infolist()]
        with ZipFile(self.docx, "w") as target:
            for info, data in contents:
                target.writestr(info, transform(data) if info.filename == "word/document.xml" else data)

    def test_simple_fields_and_malformed_embedded_record_are_rejected(self):
        self.alter_docx(lambda data: data.replace(b"</w:body>", b'<w:p><w:fldSimple w:instr="ADDIN EN.CITE"/></w:p></w:body>'))
        with self.assertRaisesRegex(ValueError, "Simple fields"):
            registry.sync(self.config)
        create_docx(self.docx)
        self.alter_docx(lambda data: data.replace(b"rec-number&gt;1&lt;", b"rec-number&gt;999&lt;"))
        with self.assertRaisesRegex(ValueError, "metadata"):
            registry.sync(self.config)

    def test_source_drift_and_dropped_document_scope_refused(self):
        registry.sync(self.config)
        self.sql("UPDATE refs SET year='2020' WHERE id=2")
        with self.assertRaisesRegex(ValueError, "Library changed"):
            registry.assert_fresh(self.config, self.state())
        config = dict(self.config, protected_docx=[])
        with self.assertRaisesRegex(ValueError, "forget"):
            registry.sync(config)

    def test_foreign_library_blocks_dedup(self):
        create_docx(self.docx, library_id="foreign-library-123")
        registry.sync(self.config)
        self.assertEqual(registry.plan_dedup(self.state())["status"], "BLOCKED")

    def test_split_note_citation_and_stale_parser_are_rejected(self):
        with ZipFile(self.docx, "a") as package:
            package.writestr("word/footnotes.xml", '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote><w:p><w:r><w:instrText>ADDIN EN.</w:instrText></w:r><w:r><w:instrText>CITE</w:instrText></w:r></w:p></w:footnote></w:footnotes>')
        with self.assertRaisesRegex(ValueError, "outside the main"):
            registry.sync(self.config)
        create_docx(self.docx)
        registry.sync(self.config)
        state = self.state()
        state["parser_sha256"] = "old-version"
        with self.assertRaisesRegex(ValueError, "Parser changed"):
            registry.assert_fresh(self.config, state)

    def test_external_file_uri_and_duplicate_bytes_use_fulltext_once(self):
        internal = self.make_pdf()
        external = self.root / "external.pdf"
        shutil.copyfile(internal, external)
        self.sql("INSERT INTO file_res VALUES (1,?,1,1)", (external.as_uri(),))
        registry.sync(self.config)
        _, source = self.source()
        self.assertEqual(source["basis_kind"], "fulltext")
        self.assertEqual(len(source["pdfs"]), 1)
        self.assertEqual(len(source["pdfs"][0]["path_aliases"]), 1)
        self.assertEqual(self.save_card(self.authored(source))["status"], "CARD_SAVED")

    def test_source_receipt_tampering_is_rejected(self):
        self.make_pdf()
        registry.sync(self.config)
        result, source = self.source()
        source["pdfs"][0]["pages"][0]["text"] = "changed"
        Path(result["source"]).write_text(json.dumps(source), encoding="utf-8")
        with self.assertRaisesRegex(ValueError, "integrity"):
            self.save_card(self.authored(source))

    def test_explicit_fulltext_binding_survives_later_calls(self):
        internal = self.make_pdf()
        external = self.root / "explicit.pdf"
        internal.rename(external)
        registry.sync(self.config)
        with redirect_stderr(io.StringIO()):
            first = registry.card_source(self.config, 1, external)
            again = registry.card_source(self.config, 1)
        self.assertEqual(again["source"], first["source"])
        self.assertTrue(again["reused"])
        self.assertEqual(registry.load_card_source(again["source"])["basis_kind"], "fulltext")

    def test_writer_lock_and_identity_switch_refused(self):
        registry.sync(self.config)
        active = registry.locked(self.config["index_dir"])
        active.__enter__()
        try:
            with self.assertRaises(FileExistsError):
                registry.sync(self.config)
        finally:
            active.__exit__(None, None, None)
        self.sql("UPDATE misc SET value='other-library-123'")
        with self.assertRaisesRegex(ValueError, "identity changed"):
            registry.sync(self.config)

    def test_os_writer_lock_releases_without_unlink_or_replacement_race(self):
        registry.sync(self.config)
        lock = Path(self.config["index_dir"]) / "writer.lock"
        first = registry.locked(self.config["index_dir"])
        first.__enter__()
        first_owner = json.loads(lock.read_text(encoding="utf-8"))["owner"]
        with self.assertRaises(FileExistsError):
            registry.locked(self.config["index_dir"]).__enter__()
        first.__exit__(None, None, None)
        second = registry.locked(self.config["index_dir"])
        second.__enter__()
        try:
            self.assertNotEqual(json.loads(lock.read_text(encoding="utf-8"))["owner"], first_owner)
        finally:
            second.__exit__(None, None, None)
        self.assertTrue(lock.is_file())
        with registry.locked(self.config["index_dir"]):
            pass
        self.assertTrue(lock.is_file())

    def test_os_writer_lock_blocks_a_second_python_process(self):
        index = self.root / "cross-process-index"
        ready = self.root / "child-lock-ready"
        release = self.root / "child-lock-release"
        scripts = str(Path(registry.__file__).resolve().parent)
        code = (
            "import sys,time; from pathlib import Path; "
            "sys.path.insert(0,sys.argv[1]); import library_registry as r; "
            "index,ready,release=map(Path,sys.argv[2:5]); "
            "exec('with r.locked(index):\\n ready.write_text(\\\"locked\\\")\\n"
            " while not release.exists(): time.sleep(.02)')"
        )
        child = subprocess.Popen([sys.executable, "-B", "-X", "utf8", "-c", code, scripts, str(index), str(ready), str(release)],
                                 stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
        try:
            deadline = time.monotonic() + 10
            while not ready.exists() and child.poll() is None and time.monotonic() < deadline:
                time.sleep(.02)
            self.assertTrue(ready.exists(), f"Child did not acquire OS lock: {child.stderr.read() if child.poll() is not None else 'timeout'}")
            with self.assertRaises(FileExistsError):
                registry.locked(index).__enter__()
        finally:
            release.write_text("release", encoding="utf-8")
            stdout, stderr = child.communicate(timeout=10)
        self.assertEqual(child.returncode, 0, stderr)
        with registry.locked(index):
            pass

    def test_fulltext_has_no_thirty_page_cap_and_search_index_reuses_rows(self):
        self.make_pdf(35)
        registry.sync(self.config)
        result, source = self.source()
        self.assertEqual(result["pages_total"], 35)
        self.assertEqual(source["basis_kind"], "fulltext")
        first = registry.search_cards(self.config, self.state(), "lastpage35")
        second = registry.search_cards(self.config, self.state(), "lastpage35")
        self.assertEqual(first["hits"][0]["record_id"], 1)
        self.assertEqual(second["search_rows_updated"], 0)
        self.assertEqual(second["hits"][0]["card_status"], "NOT_AUTHORED")

    def search_fixture(self):
        registry.sync(self.config)
        state = self.state()
        template = copy.deepcopy(state["library"]["records"]["1"])
        state["library"]["records"] = {}
        for rid, title, author, year in [(1, "alpha beta gamma", "Lovelace", "2013"),
                                         (2, "alpha noise beta", "Other", "2008"),
                                         (3, "gamma alpha", "Lovelace", "")]:
            record = copy.deepcopy(template)
            record.update(record_id=rid, title=title, authors=[{"family": author, "given": "Ada"}],
                          year=year, abstract="", keywords="", doi="", pmid="", trash_state=0)
            state["library"]["records"][str(rid)] = record
        return state

    def test_search_modes_preserve_any_and_make_phrase_order_explicit(self):
        state = self.search_fixture()
        ids = lambda result: sorted(h["record_id"] for h in result["hits"])
        self.assertEqual(ids(registry.search_cards(self.config, state, "beta gamma")), [1, 2, 3])
        self.assertEqual(ids(registry.search_cards(self.config, state, "beta gamma", mode="all")), [1])
        self.assertEqual(ids(registry.search_cards(self.config, state, "alpha beta", mode="phrase")), [1])
        self.assertEqual(ids(registry.search_cards(self.config, state, "beta alpha", mode="phrase")), [])

    def test_author_is_searchable_and_filter_precedes_limit(self):
        state = self.search_fixture()
        found = registry.search_cards(self.config, state, "Lovelace")
        self.assertEqual(sorted(h["record_id"] for h in found["hits"]), [1, 3])
        filtered = registry.search_cards(self.config, state, "alpha", author="Other", limit=1)
        self.assertEqual([h["record_id"] for h in filtered["hits"]], [2])
        self.assertEqual(filtered["excluded_by_filters"]["author"], 2)
        self.assertEqual(filtered["matched_before_filters"], 3)
        self.assertEqual(filtered["matched_after_filters"], 1)

    def test_year_missing_is_visible_and_bounds_are_inclusive(self):
        state = self.search_fixture()
        result = registry.search_cards(self.config, state, "alpha", year_from=2013, year_to=2013)
        self.assertEqual([h["record_id"] for h in result["hits"]], [1])
        self.assertEqual(result["excluded_by_filters"]["year_missing_or_unrecognized"], 1)
        self.assertEqual(result["excluded_by_filters"]["year_outside_range"], 1)
        self.assertEqual(len(registry.search_cards(self.config, state, "alpha")["hits"]), 3)

    def test_search_options_reject_invalid_values_and_treat_syntax_as_text(self):
        state = self.search_fixture()
        for kwargs in ({"limit": -1}, {"limit": 1001}, {"limit": True}, {"mode": "raw"},
                       {"year_from": 2014, "year_to": 2013}, {"year_to": "2013"}, {"author": "***"}):
            with self.subTest(kwargs=kwargs), self.assertRaises(ValueError):
                registry.search_cards(self.config, state, "alpha", **kwargs)
        self.assertEqual(registry.search_cards(self.config, state, 'alpha " OR *', mode="phrase")["hits"], [])

    def test_page_evidence_is_verbatim_and_stale_pdf_is_not_searchable(self):
        pdf = self.make_pdf(2)
        registry.sync(self.config)
        _, source = self.source()
        state = self.state()
        result = registry.search_cards(self.config, state, "Evidence token lastpage2", mode="phrase")
        evidence = result["hits"][0]["matched_evidence"][0]
        self.assertEqual(evidence["physical_page"], 2)
        page = source["pdfs"][0]["pages"][1]["text"]
        self.assertEqual(evidence["excerpt"], page[evidence["excerpt_start"]:evidence["excerpt_end"]])
        self.assertEqual(evidence["pdf_sha256"], registry.digest(pdf))
        self.assertEqual(registry.search_cards(self.config, state, "lastpage2")["search_rows_updated"], 0)
        pdf.write_bytes(b"changed fixture PDF; no longer the indexed source")
        stale = registry.search_cards(self.config, state, "lastpage2")
        self.assertEqual(stale["hits"], [])
        self.assertGreater(stale["search_rows_updated"], 0)

    def test_old_card_text_is_excluded_after_source_refresh(self):
        self.make_pdf(2)
        registry.sync(self.config)
        _, source = self.source()
        card = self.authored(source)
        card["summary"] = "ObsoleteCardOnlyToken"
        self.save_card(card)
        self.assertEqual(len(registry.search_cards(self.config, self.state(), "ObsoleteCardOnlyToken")["hits"]), 1)
        self.make_pdf(3)
        self.source()
        state = self.state()
        self.assertEqual(registry.search_cards(self.config, state, "ObsoleteCardOnlyToken")["hits"], [])
        fresh = registry.search_cards(self.config, state, "lastpage3")["hits"][0]
        self.assertEqual(fresh["card_status"], "STALE")
        self.assertEqual(fresh["matched_evidence"][0]["physical_page"], 3)

    def test_existing_search_rows_rebuild_once_for_author_index(self):
        state = self.search_fixture()
        registry.search_cards(self.config, state, "alpha")
        database = Path(self.config["index_dir"]) / "search.sqlite3"
        with closing(sqlite3.connect(database)) as conn, conn:
            conn.execute("UPDATE fingerprints SET hash='legacy-search-fingerprint'")
        first = registry.search_cards(self.config, state, "Lovelace")
        second = registry.search_cards(self.config, state, "Lovelace")
        self.assertEqual(first["search_rows_updated"], 3)
        self.assertEqual(second["search_rows_updated"], 0)
        self.assertEqual(sorted(h["record_id"] for h in second["hits"]), [1, 3])

    def test_authored_fulltext_card_requires_all_pages_and_true_page_quote(self):
        self.make_pdf(2)
        registry.sync(self.config)
        _, source = self.source()
        card = self.authored(source)
        valid = copy.deepcopy(card)
        card["pages_read"][source["pdfs"][0]["sha256"]] = [1]
        with self.assertRaisesRegex(ValueError, "every page"):
            self.save_card(card)
        card = copy.deepcopy(valid)
        card["claims"][0]["page"] = 2
        with self.assertRaisesRegex(ValueError, "quote not found"):
            self.save_card(card)
        self.assertEqual(self.save_card(valid)["status"], "CARD_SAVED")
        self.assertEqual(registry.search_cards(self.config, self.state(), "演示")["hits"][0]["card_status"], "CURRENT")

    def test_no_abstract_downgrade_when_fulltext_available(self):
        self.make_pdf()
        registry.sync(self.config)
        _, source = self.source()
        card = self.authored(source)
        card["basis_kind"] = "title_abstract"
        with self.assertRaisesRegex(ValueError, "full-text-first"):
            self.save_card(card)

    def test_abstract_only_card_becomes_stale_when_pdf_arrives(self):
        registry.sync(self.config)
        _, source = self.source()
        self.assertEqual(source["basis_kind"], "title_abstract")
        self.save_card(self.authored(source))
        self.make_pdf()
        self.assertFalse(registry.source_is_current(self.state(), source))
        result, updated = self.source()
        self.assertEqual(updated["basis_kind"], "fulltext")
        self.assertFalse(result["reused"])

    def test_empty_scanned_pages_cannot_be_called_fulltext_read(self):
        self.make_pdf(blank=True)
        registry.sync(self.config)
        result, source = self.source()
        self.assertEqual(result["status"], "OCR_OR_VISUAL_REVIEW_REQUIRED")
        with self.assertRaisesRegex(ValueError, "incomplete"):
            self.save_card(self.authored(source))

    def test_published_dedup_mapping_can_prepare_missing_citation_repair(self):
        self.duplicate()
        create_docx(self.docx, title="An unrelated synthetic paper", record_id=2, doi="10.5555/other")
        # 第 2 条作者和年份与该合成文稿对齐；无真实科研资料。
        self.sql("UPDATE refs SET author='Example, A',year='2024' WHERE id=2")
        registry.sync(self.config)
        plan = registry.plan_dedup(self.state())
        self.assertEqual(plan["mappings"][0]["old_id"], 1)
        after = self.root / "after.eni"
        shutil.copyfile(self.database, after)
        with closing(sqlite3.connect(after)) as conn, conn:
            conn.execute("UPDATE refs SET trash_state=1 WHERE id=1")
            conn.execute("UPDATE groups SET members=?", (bytes(4) + struct.pack("<III", 2, 2, 3),))
        receipt = {"plan_sha256": plan["plan_sha256"], "before_sha256": registry.digest(self.database),
                   "after_sha256": registry.digest(after), "native_trash": "PASS", "metadata_preservation": "PASS",
                   "attachment_bytes": "PASS", "fixture_only": "synthetic receipt, not native acceptance"}
        plan_path, receipt_path = self.root / "plan.json", self.root / "receipt.json"
        registry.write_json(plan_path, plan)
        registry.write_json(receipt_path, receipt)
        registry.record_dedup(self.config, plan_path, after, receipt_path)
        self.assertEqual(self.state()["dedup_history"][0]["publication"], "staged")
        shutil.copyfile(after, self.database)
        registry.sync(self.config)
        self.assertEqual(self.state()["dedup_history"][0]["publication"], "published")
        old_doc = create_docx(self.root / "unregistered-old.docx")
        original_sha = registry.digest(old_doc)
        findings = registry.diagnose(self.state(), {str(old_doc): registry.document_record(old_doc)})
        self.assertEqual(findings[0]["status"], "DEDUP_REPAIR_AVAILABLE")
        output = self.root / "repair.docx"
        result = registry.prepare_repair(self.config, old_doc, output)
        self.assertEqual(result["status"], "PREPARED_TEMPORARY_CITATIONS")
        self.assertEqual(result["delivery_stage"], "PREPARED_TEMPORARY_CITATIONS_REQUIRES_NATIVE_REFRESH")
        self.assertTrue(result["stale_reflist_retained"])
        self.assertEqual(len(result["repairs"]), 1)
        self.assertEqual(result["repairs"][0]["old_record_id"], 1)
        self.assertEqual(result["repairs"][0]["keeper_id"], 3)
        self.assertEqual(result["repairs"][0]["basis"], "published_dedup_history")
        self.assertEqual(len(result["repairs"][0]["dedup_provenance"]), 1)
        self.assertEqual(registry.digest(old_doc), original_sha)
        with ZipFile(output) as package:
            self.assertIn(b"#3}", package.read("word/document.xml"))

    @unittest.skipUnless(os.name == "nt", "Windows no-hardlink atomic rename")
    def test_write_json_succeeds_without_hardlink_on_windows(self):
        target = self.root / "restricted.json"
        with patch.object(registry.os, "link", side_effect=PermissionError("hardlink denied")):
            registry.write_json(target, {"ok": True})
        self.assertEqual(json.loads(target.read_text(encoding="utf-8")), {"ok": True})
        with self.assertRaises(FileExistsError):
            registry.write_json(target, {"ok": False})


class PdfPersistenceTests(unittest.TestCase):
    def test_stable_ids_rename_duplicate_and_partial_catalog(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            papers = root / "papers"
            papers.mkdir()
            def pdf(path, title):
                with fitz.open() as doc:
                    page = doc.new_page()
                    page.insert_text((72, 72), title)
                    doc.save(path)
            pdf(papers / "b.pdf", "Synthetic paper for persistent identity")
            catalog = root / "catalog.json"
            args = index_pdf_folder.build_parser().parse_args(["index", "--pdf-dir", str(papers), "--work-dir", str(root / "cache"), "--output", str(catalog), "--overwrite"])
            with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
                index_pdf_folder.cmd_index(args)
                first = json.loads(catalog.read_text(encoding="utf-8"))
                (papers / "b.pdf").rename(papers / "z.pdf")
                pdf(papers / "a.pdf", "Another synthetic paper that sorts first")
                index_pdf_folder.cmd_index(args)
                second = json.loads(catalog.read_text(encoding="utf-8"))
                self.assertEqual(next(i["pdf_id"] for i in second["items"] if i["relative_path"] == "z.pdf"), first["items"][0]["pdf_id"])
                self.assertEqual(second["cache_hits"], 1)
                legacy = copy.deepcopy(second)
                duplicate = dict(legacy["items"][0], pdf_id="P007", relative_path="copy.pdf")
                legacy["items"].append(duplicate)
                catalog.write_text(json.dumps(legacy), encoding="utf-8")
                index_pdf_folder.cmd_index(args)
                migrated = json.loads(catalog.read_text(encoding="utf-8"))
                self.assertEqual(migrated["legacy_pdf_id_aliases"]["P007"]["canonical_pdf_id"], legacy["items"][0]["pdf_id"])
                before = registry.digest(catalog)
                (papers / "broken.pdf").write_bytes(b"invalid synthetic PDF")
                index_pdf_folder.cmd_index(args)
                self.assertEqual(registry.digest(catalog), before)
                partial = list(root.glob("catalog.partial-*.json"))
                self.assertEqual(json.loads(partial[0].read_text(encoding="utf-8"))["status"], "REVIEW")


if __name__ == "__main__":
    unittest.main()
