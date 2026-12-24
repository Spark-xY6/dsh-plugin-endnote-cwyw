"""Synthetic closed libraries and Word fields; never starts Word or EndNote."""

from contextlib import closing, redirect_stderr, redirect_stdout
import io
import json
from pathlib import Path
import shutil
import sqlite3
import struct
import sys
import tempfile
import unittest
from unittest.mock import patch
from xml.sax.saxutils import escape, quoteattr
from zipfile import ZipFile

SCRIPTS = Path(__file__).resolve().parents[1] / "skills" / "endnote-cwyw" / "scripts"
sys.path.insert(0, str(SCRIPTS))
import audit_handoff as handoff
from quickstart import _demo_pdf

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
LIBRARY_ID = "synthetic-library-1234"
TITLE = "Preserving the transformation history of a demonstration workflow"
PDF = _demo_pdf()


def create_library(root, name="Library", links=((1, "folder/paper.pdf"),), write_pdf=True):
    enl = root / f"{name}.enl"
    enl.write_bytes(b"Synthetic ENL marker")
    sdb = enl.with_suffix(".Data") / "sdb" / "sdb.eni"
    sdb.parent.mkdir(parents=True)
    with closing(sqlite3.connect(sdb)) as connection, connection:
        connection.execute("CREATE TABLE refs (id INTEGER PRIMARY KEY, author TEXT, year TEXT, title TEXT, "
                           "electronic_resource_number TEXT, trash_state INTEGER, notes TEXT)")
        connection.executemany("INSERT INTO refs VALUES (?,?,?,?,?,?,?)", [
            (1, "Example, A", "2024", TITLE, "10.5555/handoff-demo", 0, "Protected notes"),
            (2, "Other, B", "2025", "An unrelated synthetic paper", "10.5555/other", 0, "")])
        connection.execute("CREATE TABLE misc (code INTEGER, subcode INTEGER, value TEXT)")
        connection.execute("INSERT INTO misc VALUES (14,0,?)", (LIBRARY_ID,))
        connection.execute("CREATE TABLE groups (group_id INTEGER, spec TEXT, members BLOB)")
        members = bytes(4) + struct.pack("<III", 2, 1, 2)
        connection.execute("INSERT INTO groups VALUES (1,'<group><name>Project</name></group>',?)", (members,))
        connection.execute("CREATE TABLE file_res (refs_id INTEGER, file_path TEXT, file_type INTEGER, file_pos INTEGER)")
        connection.executemany("INSERT INTO file_res VALUES (?,?,1,0)", links)
    if write_pdf:
        target = enl.with_suffix(".Data") / "PDF" / "folder" / "paper.pdf"
        target.parent.mkdir(parents=True)
        target.write_bytes(PDF)
    return enl


def create_docx(path, title=TITLE, library_id=LIBRARY_ID, doi="10.5555/handoff-demo", record_id=1):
    record = (f'<EndNote><Cite><Author>Example</Author><Year>2024</Year><RecNum>{record_id}</RecNum>'
              f'<record><rec-number>{record_id}</rec-number><foreign-keys><key app="EN" db-id="{library_id}">{record_id}</key></foreign-keys>'
              f'<ref-type name="Journal Article">17</ref-type><contributors><authors><author>Example, A</author></authors></contributors>'
              f'<titles><title>{escape(title)}</title></titles><dates><year>2024</year></dates>'
              f'<electronic-resource-num>{escape(doi)}</electronic-resource-num></record></Cite></EndNote>')
    field = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve">'
             + escape("ADDIN EN.CITE " + record) + '</w:instrText></w:r>'
             '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/>'
             '</w:rPr><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>')
    document = (f'<w:document xmlns:w="{W}"><w:body><w:p><w:r><w:t>A synthetic claim.</w:t></w:r>{field}</w:p>'
                '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>ADDIN EN.REFLIST</w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Example 2024. Synthetic bibliography.</w:t></w:r>'
                '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:body></w:document>')
    settings = (f'<w:settings xmlns:w="{W}"><w:docVars><w:docVar w:name="EN.Layout" w:val='
                + quoteattr('<Style>Nature</Style>') + '/><w:docVar w:name="EN.Libraries" w:val='
                + quoteattr(f'<Libraries><item>{record_id}</item></Libraries>') + '/></w:docVars></w:settings>')
    with ZipFile(path, "w") as package:
        package.writestr("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                         '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                         '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                         '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
                         '</Types>')
        package.writestr("_rels/.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                         '<Relationship Id="rDoc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
                         '</Relationships>')
        package.writestr("word/_rels/document.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                         '<Relationship Id="rSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>'
                         '</Relationships>')
        package.writestr("word/document.xml", document)
        package.writestr("word/settings.xml", settings)
    return path


class HandoffTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name).resolve()
        self.enl = create_library(self.root)
        self.docx = create_docx(self.root / "manuscript.docx")
        self.source = self.root / "independent.pdf"
        self.source.write_bytes(PDF)

    def test_clean_identity_and_source_bytes_with_native_unverified(self):
        before = handoff.digest(self.docx), handoff.digest(handoff.sdb_path_for_enl(self.enl))
        result = handoff.audit_handoff(self.docx, self.enl, source_pdfs={1: [self.source]}, require_cited_pdf=True)
        self.assertEqual(result["status"], "PASS")
        self.assertEqual(result["source_pdf_verification"], "PASS")
        self.assertEqual(result["native_delete_refresh_reinsert"], "UNVERIFIED")
        self.assertEqual(result["attachments"]["links"][0]["source_match"], "MATCH")
        self.assertEqual(before, (handoff.digest(self.docx), handoff.digest(handoff.sdb_path_for_enl(self.enl))))

    def test_same_record_number_wrong_paper_fails(self):
        create_docx(self.docx, title="An unrelated synthetic paper", doi="10.5555/wrong")
        result = handoff.audit_handoff(self.docx, self.enl)
        self.assertEqual(result["status"], "FAIL")
        self.assertFalse(result["required_checks"]["document_structure_and_identity"])

    def test_trashed_citation_fails(self):
        with closing(sqlite3.connect(handoff.sdb_path_for_enl(self.enl))) as connection, connection:
            connection.execute("UPDATE refs SET trash_state=1 WHERE id=1")
        self.assertEqual(handoff.audit_handoff(self.docx, self.enl)["status"], "FAIL")

    def test_identical_broken_files_do_not_pass_strict_handoff(self):
        attachment = self.enl.with_suffix(".Data") / "PDF" / "folder" / "paper.pdf"
        for content, reason in ((b"", "EMPTY_PDF"), (b"download failed", "INVALID_PDF"),
                                (b"%PDF-1.4\n%%EOF", "SUSPECT_PDF")):
            with self.subTest(reason=reason):
                attachment.write_bytes(content)
                self.source.write_bytes(content)
                result = handoff.audit_handoff(self.docx, self.enl, source_pdfs={1: [self.source]}, require_cited_pdf=True)
                self.assertEqual(result["status"], "FAIL")
                self.assertEqual(result["attachments"]["links"][0]["presence"], reason)
                self.assertEqual(result["attachments"]["cited_records_without_internal_pdf"], [1])
                self.assertEqual(result["source_pdf_verification"], "FAIL")
                self.assertEqual(result["attachments"]["source_pdf_checks"][0]["mismatch_reason"], "UNUSABLE_INTERNAL_PDF")

    def test_wrong_source_or_attachment_bytes_fail(self):
        self.source.write_bytes(PDF + b"different")
        result = handoff.audit_handoff(self.docx, self.enl, source_pdfs={1: [self.source]})
        self.assertEqual(result["status"], "FAIL")
        self.assertEqual(result["source_pdf_verification"], "FAIL")
        pdf_check = result["attachments"]["source_pdf_checks"][0]
        self.assertEqual(pdf_check["paper_identity_status"], "PASS")
        self.assertEqual(pdf_check["mismatch_reason"], "ATTACHMENT_BYTES_DIFFER_SAME_PAPER_IDENTITY")
        self.assertTrue(any("bibliographic identity matches" in w for w in result["warnings"]))

    def test_existing_missing_uncited_pdf_needs_review_not_universal_failure(self):
        with closing(sqlite3.connect(handoff.sdb_path_for_enl(self.enl))) as connection, connection:
            connection.execute("INSERT INTO file_res VALUES (2,'missing.pdf',1,0)")
        result = handoff.audit_handoff(self.docx, self.enl, require_cited_pdf=True)
        self.assertEqual(result["status"], "REVIEW")
        self.assertTrue(all(result["required_checks"].values()))
        self.assertEqual(result["attachments"]["presence_counts"]["MISSING"], 1)

    def test_missing_cited_pdf_is_optional_but_required_mode_fails(self):
        (self.enl.with_suffix(".Data") / "PDF" / "folder" / "paper.pdf").unlink()
        self.assertEqual(handoff.audit_handoff(self.docx, self.enl)["status"], "REVIEW")
        result = handoff.audit_handoff(self.docx, self.enl, require_cited_pdf=True)
        self.assertEqual(result["status"], "FAIL")
        self.assertEqual(result["attachments"]["cited_records_without_internal_pdf"], [1])

    def test_external_and_traversal_links_are_reported_without_following(self):
        with closing(sqlite3.connect(handoff.sdb_path_for_enl(self.enl))) as connection, connection:
            connection.execute("DELETE FROM file_res")
            connection.executemany("INSERT INTO file_res VALUES (1,?,1,0)",
                                   [(str(self.source),), ("../independent.pdf",), ("https://example.invalid/paper.pdf",)])
        result = handoff.audit_handoff(self.docx, self.enl, require_cited_pdf=True)
        self.assertEqual(result["status"], "FAIL")
        counts = result["attachments"]["presence_counts"]
        self.assertEqual(counts["EXTERNAL_PATH"], 2)
        self.assertEqual(counts["UNSAFE_PATH"], 1)

    def test_orphan_pdf_has_no_inferred_owner(self):
        orphan = self.enl.with_suffix(".Data") / "PDF" / "orphan.pdf"
        orphan.write_bytes(PDF)
        result = handoff.audit_handoff(self.docx, self.enl)
        self.assertEqual(result["status"], "REVIEW")
        self.assertEqual(result["attachments"]["orphan_pdf_files"], ["orphan.pdf"])

    def test_unreadable_inventory_directory_is_an_explicit_error(self):
        unreadable = self.enl.with_suffix(".Data") / "PDF" / "restricted"
        actual_walk = handoff.os.walk
        def failed_walk(root, *args, **kwargs):
            if Path(root) == unreadable.parent:
                kwargs["onerror"](PermissionError(13, "Access denied", str(unreadable)))
                return iter(())
            return actual_walk(root, *args, **kwargs)
        with patch.object(handoff.os, "walk", side_effect=failed_walk):
            with self.assertRaises(OSError) as error:
                handoff.audit_handoff(self.docx, self.enl)
        self.assertIn("PDF inventory incomplete", str(error.exception))
        self.assertEqual(Path(error.exception.filename), unreadable)

    def test_relocated_complete_pair_remains_valid(self):
        destination = self.root / "relocated"
        destination.mkdir()
        copied = destination / self.enl.name
        shutil.copyfile(self.enl, copied)
        shutil.copytree(self.enl.with_suffix(".Data"), copied.with_suffix(".Data"))
        docx = destination / self.docx.name
        shutil.copyfile(self.docx, docx)
        result = handoff.audit_handoff(docx, copied, source_pdfs={1: [self.source]}, baseline_enl=self.enl)
        self.assertEqual(result["status"], "PASS")
        self.assertEqual(result["baseline_preservation"]["status"], "PASS")

    def project_candidate(self):
        candidate = self.root / "Candidate.enl"
        shutil.copyfile(self.enl, candidate)
        shutil.copytree(self.enl.with_suffix(".Data"), candidate.with_suffix(".Data"))
        config = self.root / "project.json"
        config.write_text(json.dumps({"schema": "endnote-project/1", "canonical_enl": self.enl.name,
                                      "protected_docx": [self.docx.name], "required_groups": ["Project"],
                                      "expected_style": "Nature"}), encoding="utf-8")
        return candidate, config

    def test_candidate_contract_checks_protected_records_groups_and_role(self):
        candidate, config = self.project_candidate()
        result = handoff.audit_handoff(self.docx, candidate, project_config=config, role="candidate")
        self.assertEqual(result["status"], "PASS")
        self.assertFalse(result["project_contract"]["publication_performed"])
        wrong_role = handoff.audit_handoff(self.docx, self.enl, project_config=config, role="candidate")
        self.assertEqual(wrong_role["status"], "FAIL")
        with closing(sqlite3.connect(handoff.sdb_path_for_enl(candidate))) as connection, connection:
            connection.execute("UPDATE refs SET notes='lost original note' WHERE id=1")
        changed = handoff.audit_handoff(self.docx, candidate, project_config=config, role="candidate")
        self.assertEqual(changed["status"], "FAIL")
        self.assertIn("Protected record #1 changed", changed["baseline_preservation"]["errors"][0])

    def test_baseline_trash_record_is_existing_and_cannot_silently_reappear(self):
        candidate, _ = self.project_candidate()
        with closing(sqlite3.connect(handoff.sdb_path_for_enl(self.enl))) as connection, connection:
            connection.execute("UPDATE refs SET trash_state=1 WHERE id=1")
        result = handoff.audit_handoff(self.docx, candidate, baseline_enl=self.enl)
        self.assertEqual(result["status"], "FAIL")
        scope = result["baseline_preservation"]["record_scope"]
        self.assertEqual(scope["baseline_inactive_ids"], [1])
        self.assertEqual(scope["new_current_document_ids"], [])
        self.assertEqual(result["baseline_preservation"]["protected_record_ids"], [1])

    def test_historical_protected_id_absent_from_baseline_has_no_preservation_proof(self):
        candidate, config = self.project_candidate()
        with closing(sqlite3.connect(handoff.sdb_path_for_enl(self.enl))) as connection, connection:
            connection.execute("DELETE FROM refs WHERE id=1")
        result = handoff.audit_handoff(self.docx, candidate, project_config=config, role="candidate")
        self.assertEqual(result["status"], "FAIL")
        self.assertEqual(result["baseline_preservation"]["record_scope"]["absent_historical_protected_ids"], [1])
        self.assertEqual(result["project_contract"]["protected_documents"][0]["absent_from_baseline"], [1])
        self.assertFalse(result["required_checks"]["project_contract"])

    def test_new_current_citation_is_allowed_separately_from_historical_protection(self):
        candidate, config = self.project_candidate()
        new_title = "An additional independently identified synthetic demonstration paper"
        with closing(sqlite3.connect(handoff.sdb_path_for_enl(candidate))) as connection, connection:
            connection.execute("INSERT INTO refs VALUES (3,'Example, A','2024',?,'10.5555/new',0,'')", (new_title,))
            connection.execute("INSERT INTO file_res VALUES (3,'folder/paper.pdf',1,1)")
        current = create_docx(self.root / "new-current.docx", title=new_title, doi="10.5555/new", record_id=3)
        result = handoff.audit_handoff(current, candidate, project_config=config, role="candidate")
        self.assertEqual(result["status"], "PASS")
        scope = result["baseline_preservation"]["record_scope"]
        self.assertEqual(scope["baseline_active_ids"], [1])
        self.assertEqual(scope["new_current_document_ids"], [3])
        self.assertEqual(scope["absent_historical_protected_ids"], [])

    def test_missing_required_group_and_changed_link_fail_preservation(self):
        candidate, config = self.project_candidate()
        with closing(sqlite3.connect(handoff.sdb_path_for_enl(candidate))) as connection, connection:
            connection.execute("DELETE FROM groups")
            connection.execute("DELETE FROM file_res")
        result = handoff.audit_handoff(self.docx, candidate, project_config=config, role="candidate")
        self.assertEqual(result["status"], "FAIL")
        self.assertEqual(result["project_contract"]["missing_groups"], ["Project"])
        self.assertEqual(len(result["baseline_preservation"]["removed_attachment_links"]), 1)

    def test_source_inside_library_is_not_independent(self):
        source = self.enl.with_suffix(".Data") / "PDF" / "folder" / "paper.pdf"
        with self.assertRaisesRegex(ValueError, "outside"):
            handoff.audit_handoff(self.docx, self.enl, source_pdfs={1: [source]})

    def test_pending_journal_refuses_unstable_snapshot(self):
        database = handoff.sdb_path_for_enl(self.enl)
        database.with_name(database.name + "-wal").write_bytes(b"pending")
        with self.assertRaisesRegex(RuntimeError, "Close EndNote"):
            handoff.audit_handoff(self.docx, self.enl)

    def test_cli_reports_to_new_file_and_refuses_overwrite_or_data_output(self):
        report = self.root / "report.json"
        args = ["--docx", str(self.docx), "--enl", str(self.enl), "--report", str(report)]
        with redirect_stdout(io.StringIO()):
            self.assertEqual(handoff.main(args), 0)
        before = report.read_bytes()
        with redirect_stderr(io.StringIO()):
            self.assertEqual(handoff.main(args), 2)
            inside = self.enl.with_suffix(".Data") / "report.json"
            self.assertEqual(handoff.main([*args[:-1], str(inside)]), 2)
        self.assertEqual(report.read_bytes(), before)


if __name__ == "__main__":
    unittest.main()
