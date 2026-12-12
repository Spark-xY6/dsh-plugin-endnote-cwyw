"""Small offline fixtures; no requests to a service, native apps or real libraries."""
from contextlib import redirect_stderr
import copy
import io
import json
from pathlib import Path
import shutil
import sys
import tempfile
import unittest
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "skills/endnote-cwyw/scripts"))
import bibliography_batch as batch
import library_registry as registry
from test_handoff import create_library, create_docx, TITLE


def nbib(pmid="12345678", doi="10.5555/test-bibliography", title="A sufficiently descriptive synthetic bibliography workflow"):
    return (f"PMID- {pmid}\nTI  - {title}\n      with a continuation.\nDP  - 2024 Jan\n"
            f"LID - {doi} [doi]\nFAU - Example, Alice\nAU  - Example A\n"
            "CN  - Synthetic Consortium\nAB  - Full abstract sentence.\n      Continued abstract.\n"
            "JT  - Synthetic Journal\nTA  - Synth J\nPT  - Journal Article\n\n")


class BatchTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.enl = create_library(self.root, write_pdf=False)
        self.docx = create_docx(self.root / "protected.docx")
        self.config_path = self.root / "project.json"
        self.config_path.write_text(json.dumps({"schema": "endnote-project/1", "canonical_enl": str(self.enl),
            "index_dir": str(self.root / "index"), "protected_docx": [str(self.docx)]}), encoding="utf-8")
        self.config = registry.load_config(self.config_path)
        mock = patch.object(registry, "list_process_pids", return_value=[])
        mock.start()
        self.addCleanup(mock.stop)
        self.client = batch.MetadataClient(self.root / "cache", offline=True)

    def collect(self, content, suffix=".nbib"):
        source = self.root / ("input" + suffix)
        source.write_text(content, encoding="utf-8")
        with redirect_stderr(io.StringIO()):
            return batch.collect(self.config, source, self.root / "batch", self.client)

    def test_nbib_multiline_unicode_and_author_order(self):
        record = batch.parse_nbib(nbib().replace("Alice", "Alïcë"))[0]
        self.assertEqual(record["doi"], "10.5555/test-bibliography")
        self.assertEqual(record["authors"], ["Example, Alïcë", "Synthetic Consortium,"])
        self.assertIn("with a continuation.", record["title"])
        self.assertEqual(record["abstract"], "Full abstract sentence. Continued abstract.")
        self.assertIn("CN  - Synthetic Consortium", record["_nbib"])

    def test_bad_nbib_and_conflicting_identifier_are_rejected(self):
        for raw in ("<html>error</html>", nbib() + "broken\n", nbib() + "AID - 10.5555/other [doi]\n"):
            with self.assertRaises(batch.Review):
                batch.parse_nbib(raw)

    def test_full_abstract_is_not_truncated_or_tag_injected(self):
        record = batch.parse_nbib(nbib())[0]
        record["abstract"] = "Evidence. " * 1000 + "\n%0 Book"
        self.assertIn(batch.clean(record["abstract"]), batch.format_enw(record))
        self.assertEqual(batch.format_enw(record).count("\r\n%0"), 0)
        self.assertIn(batch.clean(record["abstract"]), batch.format_ris(record))

    def test_input_identifiers_and_constraints(self):
        self.assertEqual(batch.parse_spec("PMID: 12345678"), {"pmid": "12345678"})
        self.assertEqual(batch.parse_spec("https://doi.org/10.5555/DEMO")["doi"], "10.5555/demo")
        record = batch.parse_nbib(nbib())[0]
        self.assertFalse(batch.matches({"pmid": "11111111"}, record))
        self.assertFalse(batch.matches({"doi": record["doi"], "year": "2020"}, record))

    def test_offline_miss_does_not_start_network(self):
        with patch.object(batch, "build_opener", side_effect=AssertionError("network")):
            with self.assertRaises(batch.RetrievalError):
                self.client.get("https://example.invalid/")

    def test_cache_has_integrity_and_can_be_reused(self):
        url = "https://example.invalid/metadata"
        key = batch.hashlib.sha256(url.encode()).hexdigest()
        path = self.client.cache / (key + ".json")
        value = batch.seal({"url": url, "body": "cached", "body_sha256": batch.hashlib.sha256(b"cached").hexdigest(), "retrieved_at": "fixture", "transport": "fixture"})
        registry.write_json(path, value)
        self.assertEqual(self.client.get(url)[0], "cached")
        value["body"] = "modified"
        path.write_text(json.dumps(value), encoding="utf-8")
        with self.assertRaises(ValueError):
            self.client.get(url)

    def test_unique_exports_and_all_input_rows_accounted(self):
        result = self.collect(nbib() + nbib())
        self.assertEqual((result["requested_count"], result["resolved_count"], result["unique_count"]), (2, 2, 1))
        self.assertEqual(result["status"], "READY")
        manifest = self.root / "batch/manifest.json"
        _, manifest_sha256 = batch.read_manifest(manifest, return_sha256=True)
        self.assertEqual(manifest_sha256, batch.hashlib.sha256(manifest.read_bytes()).hexdigest())
        self.assertEqual((manifest.parent / "pubmed.nbib").read_text(encoding="utf-8").count("PMID-"), 1)
        self.assertTrue(list((Path(self.config["index_dir"]) / "bibliography-history").glob("*.json")))

    def test_one_unresolved_prevents_partial_import_exports(self):
        result = self.collect('["12345678", "short"]', ".json")
        self.assertEqual(result["requested_count"], 2)
        self.assertEqual(result["status"], "REVIEW")
        self.assertNotIn("references.enw", result["artifacts"])
        with self.assertRaises(ValueError):
            batch.read_manifest(self.root / "batch/manifest.json")

    def test_changed_export_prevents_import(self):
        self.collect(nbib())
        (self.root / "batch/references.enw").write_text("changed", encoding="utf-8")
        with self.assertRaises(ValueError):
            batch.read_manifest(self.root / "batch/manifest.json")

    def test_import_plan_uses_existing_cited_id_without_source_mutation(self):
        raw = nbib(doi="10.5555/handoff-demo", title=TITLE).replace("\n      with a continuation.", "")
        self.collect(raw)
        registry.sync(self.config)
        before = registry.closed_source(self.config)
        plan, _, preferred = batch.import_plan(self.config, self.root / "batch/manifest.json")
        self.assertEqual(plan["manifest_sha256"], batch.hashlib.sha256((self.root / "batch/manifest.json").read_bytes()).hexdigest())
        self.assertEqual(preferred, {1})
        self.assertEqual(plan["existing"], {"ref-00001": 1})
        self.assertEqual(plan["new_unique_count"], 0)
        self.assertEqual(before, registry.closed_source(self.config))

    def test_import_plan_stops_for_changed_protected_doc(self):
        self.collect(nbib())
        registry.sync(self.config)
        self.docx.write_bytes(self.docx.read_bytes() + b"changed")
        with self.assertRaises(ValueError):
            batch.import_plan(self.config, self.root / "batch/manifest.json")

    def test_doi_pubmed_wrong_result_does_not_silently_win(self):
        record = batch.parse_nbib(nbib())[0]
        with patch.object(self.client, "records", return_value=([record], {})):
            with self.assertRaises(batch.Review):
                self.client.resolve({"pmid": "22222222"})

    def test_ambiguous_title_is_not_first_result_selection(self):
        record = batch.parse_nbib(nbib())[0]
        second = copy.deepcopy(record)
        second.update(pmid="33333333", doi="10.5555/other")
        with patch.object(self.client, "pubmed", return_value=(json.dumps({"esearchresult": {"count": "2", "idlist": ["12345678", "33333333"]}}), {})), \
             patch.object(self.client, "records", return_value=([record, second], {})):
            with self.assertRaises(batch.Review):
                self.client.resolve({"title": record["title"]})

    def test_crossref_doi_fallback_retains_no_invented_pmid(self):
        message = {"DOI": "10.5555/fallback", "type": "journal-article", "title": ["A descriptive synthetic crossref fallback paper"],
                   "author": [{"family": "Example", "given": "Alice"}], "container-title": ["Synthetic Journal"],
                   "published": {"date-parts": [[2024]]}, "abstract": "<jats:p>Full abstract.</jats:p>"}
        with patch.object(self.client, "pubmed", side_effect=batch.RetrievalError("offline PubMed")), \
             patch.object(self.client, "get", return_value=(json.dumps({"message": message}), {})):
            record, sources = self.client.resolve({"doi": "10.5555/fallback"})
        self.assertEqual(record["pmid"], "")
        self.assertNotIn("_nbib", record)
        self.assertEqual(record["abstract"], "Full abstract.")
        self.assertTrue(sources[0]["error"])

    def test_unsupported_type_and_retraction_require_review(self):
        record = batch.parse_nbib(nbib())[0]
        for flag in ("unsupported_type", "is_retracted"):
            changed = dict(record, **{flag: True})
            with self.assertRaises(batch.Review):
                batch.format_enw(changed)

    def test_au_only_and_mixed_fau_au_cn_keep_every_author(self):
        raw = nbib().replace("FAU - Example, Alice\n", "")
        self.assertEqual(batch.parse_nbib(raw)[0]["authors"], ["Example, A", "Synthetic Consortium,"])
        raw = nbib().replace("CN  -", "AU  - Other B\nCN  -")
        self.assertEqual(batch.parse_nbib(raw)[0]["authors"], ["Example, Alice", "Other, B", "Synthetic Consortium,"])
        with self.assertRaises(batch.Review):
            batch.parse_nbib(nbib().replace("AU  - Example A", "AU  - Different A"))

    def test_duplicate_missing_abstract_is_filled_before_native_import(self):
        short = nbib().replace("AB  - Full abstract sentence.\n      Continued abstract.\n", "")
        result = self.collect(short + nbib())
        self.assertEqual(result["status"], "READY")
        self.assertEqual(result["canonical_items"][0]["abstract"], "Full abstract sentence. Continued abstract.")
        self.assertEqual(result["merged_missing_fields"][0]["field"], "abstract")
        batch.read_manifest(self.root / "batch/manifest.json")

    def test_conflicting_duplicate_abstracts_block_before_native_import(self):
        result = self.collect(nbib() + nbib().replace("Full abstract sentence.", "Different meaning."))
        self.assertEqual(result["status"], "REVIEW")
        self.assertIn("abstract", result["dedup_error"])
        self.assertNotIn("references.enw", result["artifacts"])

    def test_full_metadata_audit_rejects_lost_author_pmid_and_pages(self):
        expected = dict(batch.parse_nbib(nbib())[0], pdf_id="ref-00001", pages="1-9")
        actual = dict(expected, raw={"author": "\r".join(expected["authors"])})
        batch.verify_imported_metadata(expected, actual)
        for key in ("pmid", "doi", "pages", "journal", "year", "title", "abstract"):
            with self.assertRaises(RuntimeError, msg=key):
                batch.verify_imported_metadata(expected, dict(actual, **{key: ""}))
        with self.assertRaises(RuntimeError):
            batch.verify_imported_metadata(expected, dict(actual, raw={"author": expected["authors"][0]}))

    def test_existing_raw_rows_and_trash_must_survive_native_import(self):
        before = {"library_id": "library", "records": {
            "1": {"raw": {"id": 1, "title": "active", "notes": "keep"}},
            "2": {"raw": {"id": 2, "title": "trash", "trash_state": 1}},
        }}
        after = copy.deepcopy(before)
        after["records"]["3"] = {"raw": {"id": 3, "title": "new"}}
        batch.verify_preserved_raw_records(before, after, {3})
        changed = copy.deepcopy(after)
        changed["records"]["1"]["raw"]["notes"] = "mutated"
        with self.assertRaisesRegex(RuntimeError, "raw record #1"):
            batch.verify_preserved_raw_records(before, changed, {3})
        changed = copy.deepcopy(after)
        del changed["records"]["2"]
        with self.assertRaisesRegex(RuntimeError, "raw record #2"):
            batch.verify_preserved_raw_records(before, changed, {3})
        changed = copy.deepcopy(after)
        changed["records"]["4"] = {"raw": {"id": 4, "title": "unexpected Trash"}}
        with self.assertRaisesRegex(RuntimeError, "unexpected active or Trash"):
            batch.verify_preserved_raw_records(before, changed, {3})

    def test_candidate_bridge_passes_real_source_keys_and_preserves_master(self):
        raw = nbib(doi="10.5555/handoff-demo", title=TITLE).replace("\n      with a continuation.", "")
        self.collect(raw)
        registry.sync(self.config)
        before = registry.closed_source(self.config)
        def fake_import(source, candidate, items, work, preferred, expected_signature, import_formatter, import_timeout,
                        expected_data_tree_sha256, expected_delta_enw_sha256):
            self.assertEqual(expected_signature, (before["enl_sha256"].upper(), before["database_sha256"].upper()))
            self.assertIs(import_formatter, batch.format_enw)
            self.assertEqual(import_timeout, 40.0)
            self.assertEqual(expected_data_tree_sha256, batch.tree_digest(self.enl.with_suffix(".Data")))
            self.assertEqual(expected_delta_enw_sha256, batch.hashlib.sha256(b"").hexdigest())
            shutil.copy2(before["database"], work / "before.eni")
            candidate_database = candidate / "reuse.Data/sdb/sdb.eni"
            candidate_database.parent.mkdir(parents=True)
            candidate_enl = candidate / "reuse.enl"
            shutil.copy2(self.enl, candidate_enl)
            shutil.copy2(before["database"], candidate_database)
            readback_sha256 = registry.digest(work / "before.eni")
            return {"status": "PASS", "new_record_ids": [], "by_pdf_id": {"ref-00001": {"record_id": 1}},
                    "enl_path": str(candidate_enl), "readback_snapshot_path": str(work / "before.eni"),
                    "readback_snapshot_sha256": readback_sha256, "candidate_database_sha256": readback_sha256,
                    "before_snapshot_path": str(work / "before.eni"), "before_snapshot_sha256": before["database_sha256"],
                    "delta_enw_path": None, "delta_enw_sha256": None}
        with patch.object(batch, "sync_candidate", side_effect=fake_import):
            result = batch.import_candidate(self.config, self.root / "batch/manifest.json", self.root / "candidate")
        self.assertFalse(result["master_published"])
        self.assertEqual(result["input_to_record_id"], {"ref-00001": 1})
        self.assertEqual(before, registry.closed_source(self.config))

    def test_xml_retains_unicode_names_and_original_medline(self):
        records = batch.parse_nbib(nbib().replace("Example, Alice", "Wuthrich, Simone").replace("Example A", "Wuthrich S"))
        xml = f'''<PubmedArticleSet><PubmedArticle><MedlineCitation><PMID>12345678</PMID><Article>
          <ArticleTitle>{records[0]['title']}</ArticleTitle><AuthorList CompleteYN="Y">
          <Author><LastName>Wüthrich</LastName><ForeName>Simone</ForeName></Author>
          <Author><CollectiveName>Synthetic Consortium</CollectiveName></Author></AuthorList>
          <Abstract><AbstractText>Full abstract sentence. Continued abstract.</AbstractText></Abstract></Article></MedlineCitation>
          <PubmedData><ArticleIdList><ArticleId IdType="doi">10.5555/test-bibliography</ArticleId></ArticleIdList></PubmedData>
          </PubmedArticle></PubmedArticleSet>'''
        result = batch.enrich_pubmed_xml(records, xml)[0]
        self.assertEqual(result["authors"][0], "Wüthrich, Simone")
        self.assertIn("FAU - Wuthrich, Simone", result["_nbib"])
        with self.assertRaises(batch.Review):
            batch.enrich_pubmed_xml(records, xml.replace("Simone", "Another"))
        with self.assertRaises(batch.Review):
            batch.enrich_pubmed_xml(records, xml.replace('CompleteYN="Y"', 'CompleteYN="N"'))
        with self.assertRaises(batch.Review):
            batch.enrich_pubmed_xml(records, xml.replace("Full abstract sentence. Continued abstract.", ""))
        with self.assertRaises(batch.Review):
            batch.enrich_pubmed_xml(records, xml.replace("Continued abstract.", ""))

    def test_title_crossref_hit_hydrates_its_confirmed_doi(self):
        message = {"DOI": "10.5555/hydrate", "type": "journal-article", "title": ["A descriptive synthetic title requiring DOI hydration"],
                   "author": [{"family": "Example", "given": "Alice"}], "container-title": ["Synthetic Journal"],
                   "published": {"date-parts": [[2024]]}}
        resolved = batch.parse_nbib(nbib(doi=message["DOI"], title=message["title"][0]).replace("\n      with a continuation.", ""))[0]
        responses = [(json.dumps({"esearchresult": {"count": "0", "idlist": []}}), {}),
                     (json.dumps({"esearchresult": {"count": "1", "idlist": ["12345678"]}}), {})]
        with patch.object(self.client, "pubmed", side_effect=responses), \
             patch.object(self.client, "get", return_value=(json.dumps({"message": {"items": [message]}}), {})), \
             patch.object(self.client, "records", return_value=([resolved], {})):
            result, _ = self.client.resolve({"title": message["title"][0]})
        self.assertEqual(result["pmid"], "12345678")

    def test_title_hydration_does_not_drop_crossref_warning(self):
        message = {"DOI": "10.5555/hydrate", "type": "journal-article", "title": ["A descriptive synthetic title requiring DOI hydration"],
                   "author": [{"family": "Example", "given": "Alice"}], "container-title": ["Synthetic Journal"],
                   "published": {"date-parts": [[2024]]}, "update-to": [{"type": "retraction"}]}
        with patch.object(self.client, "pubmed", return_value=(json.dumps({"esearchresult": {"count": "0", "idlist": []}}), {})), \
             patch.object(self.client, "get", return_value=(json.dumps({"message": {"items": [message]}}), {})), \
             patch.object(self.client, "records", side_effect=AssertionError("risk was dropped")):
            with self.assertRaises(batch.Review):
                self.client.resolve({"title": message["title"][0]})


if __name__ == "__main__":
    unittest.main()
