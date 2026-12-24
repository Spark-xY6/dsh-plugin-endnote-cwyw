"""Stdlib-compatible tests for zero-setup quickstart trial and one-page triage."""

from __future__ import annotations

from contextlib import closing, redirect_stderr, redirect_stdout
import io
import json
from pathlib import Path
import re
import sqlite3
import sys
import tempfile
import unittest
from unittest.mock import patch
from zipfile import BadZipFile, ZipFile

SCRIPTS = Path(__file__).resolve().parents[1] / "skills" / "endnote-cwyw" / "scripts"
sys.path.insert(0, str(SCRIPTS))

import audit_cwyw_docx
import quickstart
import audit_handoff
import pdf_check
from test_handoff import LIBRARY_ID, create_docx, create_library


def add_body_paragraph(docx_path: Path, inner_xml: str) -> None:
    with ZipFile(docx_path, "r") as archive:
        members = {name: archive.read(name) for name in archive.namelist()}
    doc_xml = members["word/document.xml"].decode("utf-8")
    members["word/document.xml"] = doc_xml.replace("<w:body>", f"<w:body>{inner_xml}", 1).encode("utf-8")
    with ZipFile(docx_path, "w") as archive:
        for name, data in members.items():
            archive.writestr(name, data)


class QuickstartTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name).resolve()

    def _run_cli(self, *args: str) -> tuple[int, dict, str]:
        out = io.StringIO()
        err = io.StringIO()
        with redirect_stdout(out), redirect_stderr(err):
            code = quickstart.main(list(args))
        payload = json.loads(out.getvalue()) if out.getvalue().strip() else {}
        return code, payload, err.getvalue()

    def test_release_version_matches_both_distributions(self):
        root = SCRIPTS.parents[2]
        version = json.loads((root / "package.json").read_text(encoding="utf-8"))["version"]
        lock = json.loads((root / "package-lock.json").read_text(encoding="utf-8"))
        self.assertEqual(lock["version"], version)
        self.assertEqual(lock["packages"][""]["version"], version)
        self.assertEqual(quickstart.VERSION, version)
        for skill in ("endnote-cwyw", "cite-from-pdfs"):
            guide = (root / "skills" / skill / "SKILL.md").read_text(encoding="utf-8")
            self.assertIn(f"**v{version} ", guide)

    def test_windows_missing_addin_does_not_report_ready(self):
        with (
            patch.object(quickstart.sys, "platform", "win32"),
            patch.object(quickstart, "_reg_app_present", side_effect=[True, True, False]),
            patch.object(quickstart, "_pywin32_imports_ok", return_value=True),
            patch.object(quickstart.importlib.util, "find_spec", return_value=True),
        ):
            caps = quickstart.probe_capabilities()
        self.assertFalse(caps["native_formatting_ready"])
        self.assertEqual(caps["native_missing"], ["EndNote CWYW Word add-in"])

    def test_output_collision_preserves_other_writer_and_rolls_back(self):
        publish = quickstart._publish_report
        out = self.root / "race"

        def race(source, target):
            if target.name == "report.html":
                target.write_text("other", encoding="utf-8")
            publish(source, target)

        with patch.object(quickstart, "_publish_report", side_effect=race):
            with self.assertRaises(FileExistsError):
                quickstart._write_reports_atomic(out, {"report.md": "first", "report.html": "second"})
        self.assertEqual(list(out.iterdir()), [out / "report.html"])
        self.assertEqual((out / "report.html").read_text(encoding="utf-8"), "other")

    def test_standalone_output_can_sit_next_to_extracted_skills(self):
        folders = (self.root / "unpacked" / "endnote-cwyw", self.root / "unpacked" / "cite-from-pdfs")
        with patch.object(quickstart, "PLUGIN_ROOT", None), patch.object(quickstart, "SKILL_ROOTS", folders):
            self.assertEqual(quickstart.validate_out_dir(self.root / "out"), self.root / "out")
            for folder in folders:
                with self.assertRaises(ValueError):
                    quickstart.validate_out_dir(folder / "out")

    def test_demo_end_to_end_stdlib_and_offline_html(self):
        out_dir = self.root / "demo-out"
        with patch.object(quickstart, "is_endnote_running", return_value=True):
            code, summary, stderr = self._run_cli("--demo", "--out-dir", str(out_dir))
        self.assertEqual(code, 0, stderr)
        self.assertEqual(summary["status"], "REVIEW")
        self.assertEqual(summary["mode"], "demo")

        demo_audit = audit_cwyw_docx.audit(out_dir / "demo-inputs" / "collaborator-draft.docx")
        self.assertEqual(demo_audit["checks"]["relationships"], True)
        self.assertEqual(demo_audit["checks"]["opc_structure"], True)
        self.assertEqual(demo_audit["fields"]["bibliography_entry_count"], 2)

        report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
        self.assertEqual(report["schema"], "endnote-quickstart-triage/1")
        self.assertEqual(report["version"], quickstart.VERSION)
        self.assertTrue(report["inputs_unchanged"])
        self.assertEqual(report["library_check"]["state"], "VERIFIED_CLOSED")
        self.assertEqual(report["counts"]["missing_internal_pdfs"], 1)

        rows = report["citation_rows"]
        typed = [r for r in rows if r["kind"] == "typed_candidate"]
        self.assertEqual([r["display"] for r in typed], ["[99]"])
        self.assertEqual(typed[0]["record_ids"], [])
        self.assertIn("不绑定", typed[0]["paper_summary"])

        temp = [r for r in rows if r["kind"] == "temporary"]
        self.assertEqual([r["display"] for r in temp], ["{Pending, 2025 #2}"])

        live = [r for r in rows if r["kind"] == "live"]
        self.assertEqual(len(live), 2)
        self.assertTrue(all(r["display_changed"] for r in live))
        self.assertEqual(live[0]["previous_display"], "(Wiegrebe, 2008)")
        self.assertEqual(live[0]["display"], "1")
        self.assertEqual(live[0]["status"], "REVIEW")
        self.assertEqual(live[1]["previous_display"], "(Sandve et al., 2013)")
        self.assertEqual(live[1]["display"], "2")
        self.assertEqual(live[1]["status"], "PASS")

        html_text = (out_dir / "report.html").read_text(encoding="utf-8")
        md_text = (out_dir / "report.md").read_text(encoding="utf-8")
        self.assertIn("内置 30 秒体验样例", html_text)
        self.assertIn("内置 30 秒体验样例", md_text)
        self.assertIn("## 二、文献库识别与核对状态", md_text)
        self.assertIn("document.execCommand('copy') === true", html_text)
        self.assertIn("复制失败，请手动复制", html_text)
        self.assertIn("ta.readOnly = true", html_text)
        self.assertIsNone(re.search(r"<(?:script|link|img|iframe)\b[^>]+(?:src|href)\s*=\s*['\"]https?://", html_text, re.I))
        self.assertIsNone(re.search(r"url\(\s*['\"]?https?://", html_text, re.I))
        self.assertNotIn("95% CI [1, 2]", [r["display"] for r in typed])
        self.assertNotIn("values[3]", [r["display"] for r in typed])

    def test_word_only_with_auto_and_explicit_library_discovery_and_enlx(self):
        project = self.root / "paper-workspace"
        libs = project / "libs"
        libs.mkdir(parents=True)
        docx = create_docx(project / "draft.docx")
        create_library(libs, name="LabMain")
        before_bytes = docx.read_bytes()

        out_auto = self.root / "out-auto"
        code, summary, stderr = self._run_cli("--docx", str(docx), "--out-dir", str(out_auto))
        self.assertEqual(code, 0, stderr)
        self.assertEqual(summary["mode"], "word_only")
        self.assertEqual(summary["status"], "REVIEW")
        report_auto = json.loads((out_auto / "report.json").read_text(encoding="utf-8"))
        self.assertEqual(len(report_auto["discovered_libraries"]["candidates"]), 1)
        self.assertEqual(report_auto["discovered_libraries"]["candidates"][0]["name"], "LabMain")
        self.assertTrue(report_auto["inputs_unchanged"])
        self.assertEqual(before_bytes, docx.read_bytes())

        extra_root = self.root / "shared-libs"
        extra_root.mkdir()
        (extra_root / "PackedArchive.enlx").write_bytes(b"zip")
        out_explicit = self.root / "out-explicit"
        code2, _, stderr2 = self._run_cli(
            "--docx", str(docx),
            "--search-root", str(extra_root),
            "--out-dir", str(out_explicit),
        )
        self.assertEqual(code2, 0, stderr2)
        report_explicit = json.loads((out_explicit / "report.json").read_text(encoding="utf-8"))
        self.assertEqual(report_explicit["discovered_libraries"]["candidates"][0]["state"], "COMPRESSED_LIBRARY")
        md_exp = (out_explicit / "report.md").read_text(encoding="utf-8")
        self.assertIn("PackedArchive.enlx", md_exp)

        drive_root = Path(self.root.anchor)
        code_root, _, err_root = self._run_cli(
            "--docx", str(docx), "--search-root", str(drive_root), "--out-dir", str(self.root / "out-root"),
        )
        self.assertEqual(code_root, 2)
        self.assertIn("roots are not allowed", err_root)

    def test_mixed_draft_with_closed_enl_and_order_independent_pdf_precedence(self):
        enl = create_library(self.root, name="TargetLib", links=((1, "folder/paper.pdf"), (1, r"C:\external\secret.pdf")))
        docx = create_docx(self.root / "mixed.docx")
        # EndNote 21 may store the same library identifier as a BLOB or TEXT.
        sdb = enl.with_suffix(".Data") / "sdb" / "sdb.eni"
        self.assertEqual(quickstart._load_library_summary_stdlib(sdb)[0], LIBRARY_ID)
        with closing(sqlite3.connect(sdb)) as db, db:
            db.execute("UPDATE misc SET value=CAST(value AS BLOB) WHERE code=14 AND subcode=0")
        add_body_paragraph(
            docx,
            '<w:p><w:r><w:t>Drafting note {Temp, 2025 #2} and typed [99].</w:t></w:r></w:p>',
        )
        out_dir = self.root / "out-mixed-ok"
        report = quickstart.run_quickstart(docx=docx, enl=enl, out_dir=out_dir, _endnote_running=False)
        self.assertEqual(report["status"], "REVIEW")
        self.assertEqual(report["library_check"]["state"], "VERIFIED_CLOSED")
        self.assertEqual(report["library_check"]["attachments_by_record"]["1"]["status"], "EXTERNAL_PATH")
        self.assertEqual(report["library_check"]["library_id"], LIBRARY_ID)
        self.assertEqual(report["counts"]["temporary_markers"], 1)
        self.assertEqual(report["counts"]["typed_candidates"], 1)

        # Wrong-paper collision at the same record ID must still FAIL (exit 1).
        wrong_docx = create_docx(
            self.root / "collision.docx",
            title="Wrong paper at #1",
            doi="10.5555/wrong-paper",
        )
        add_body_paragraph(wrong_docx, '<w:p><w:r><w:t>{Temp, 2025 #2}</w:t></w:r></w:p>')
        out_fail = self.root / "out-mixed-fail"
        with patch.object(quickstart, "is_endnote_running", return_value=False):
            code, summary, _ = self._run_cli("--docx", str(wrong_docx), "--enl", str(enl), "--out-dir", str(out_fail))
        self.assertEqual(code, 1)
        self.assertEqual(summary["status"], "FAIL")

    def test_open_endnote_never_hashes_or_reads_live_sdb(self):
        enl = create_library(self.root, name="OpenLib")
        docx = create_docx(self.root / "open.docx")
        sdb = enl.with_suffix(".Data") / "sdb" / "sdb.eni"

        orig_sha = quickstart.sha256_file

        def tracked_sha(path: Path) -> str:
            if path.resolve() == sdb.resolve():
                raise AssertionError("Live sdb.eni must not be hashed while EndNote is running")
            return orig_sha(path)

        out_dir = self.root / "out-deferred"
        with patch.object(quickstart, "sha256_file", side_effect=tracked_sha):
            report = quickstart.run_quickstart(docx=docx, enl=enl, out_dir=out_dir, _endnote_running=True)
        self.assertEqual(report["status"], "REVIEW")
        self.assertEqual(report["library_check"]["state"], "DEFERRED_ENDNOTE_OPEN")
        self.assertTrue(report["inputs_unchanged"])
        self.assertEqual(report["action_items"][0]["category"], "endnote_open")
        self.assertIn("保存并关闭 EndNote", report["window_rule_zh"])

    def test_plain_zero_citation_draft_returns_review_not_pass(self):
        plain = self.root / "author_year_plain.docx"
        with ZipFile(plain, "w") as archive:
            archive.writestr(
                "[Content_Types].xml",
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
                "</Types>",
            )
            archive.writestr(
                "_rels/.rels",
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
                "</Relationships>",
            )
            archive.writestr(
                "word/_rels/document.xml.rels",
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="r2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>'
                "</Relationships>",
            )
            archive.writestr(
                "word/document.xml",
                '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                "<w:body><w:p><w:r><w:t>Plain text claim (Smith, 2020).</w:t></w:r></w:p></w:body></w:document>",
            )
            archive.writestr(
                "word/settings.xml",
                '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>',
            )
        report = quickstart.run_quickstart(docx=plain, auto_discover=False, out_dir=self.root / "out-plain", _endnote_running=False)
        self.assertEqual(report["status"], "REVIEW")
        self.assertEqual([a["id"] for a in report["action_items"]], ["ACT-NO-CWYW-FIELDS"])

        enl = create_library(self.root, name="PlainPairedLib")
        report_paired = quickstart.run_quickstart(
            docx=plain, enl=enl, auto_discover=False, out_dir=self.root / "out-plain-enl", _endnote_running=False,
        )
        self.assertEqual(report_paired["status"], "REVIEW")
        self.assertEqual([a["id"] for a in report_paired["action_items"]], ["ACT-NO-CWYW-FIELDS"])
        self.assertEqual(report_paired["library_check"]["state"], "VERIFIED_CLOSED")

    def test_structure_media_db_errors_and_xss_md_escaping(self):
        not_zip = self.root / "not_zip.docx"
        not_zip.write_bytes(b"not a zip archive")
        with self.assertRaises(BadZipFile):
            quickstart.run_quickstart(docx=not_zip, auto_discover=False, out_dir=self.root / "out-notzip", _endnote_running=False)

        # Malformed word/document.xml returns structured FAIL action card (not empty action list).
        bad_xml = create_docx(self.root / "bad_xml.docx")
        with ZipFile(bad_xml, "r") as src:
            members = {n: src.read(n) for n in src.namelist()}
        members["word/document.xml"] = b"<w:document><broken"
        with ZipFile(bad_xml, "w") as dst:
            for n, d in members.items():
                dst.writestr(n, d)
        rep_xml = quickstart.run_quickstart(docx=bad_xml, auto_discover=False, out_dir=self.root / "out-badxml", _endnote_running=False)
        self.assertEqual(rep_xml["status"], "FAIL")
        self.assertTrue(any(a["id"] == "ACT-PKG-STRUCTURE" for a in rep_xml["action_items"]))

        # Broken relationship target (dict items in missing_relationship_targets) must emit FAIL without TypeError.
        bad_rels = create_docx(self.root / "bad_rels.docx")
        with ZipFile(bad_rels, "r") as src:
            members = {n: src.read(n) for n in src.namelist()}
        members["word/_rels/document.xml.rels"] = (
            members["word/_rels/document.xml.rels"].decode("utf-8").replace(
                "</Relationships>",
                '<Relationship Id="rMissing" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="missing-styles.xml"/></Relationships>',
            ).encode("utf-8")
        )
        with ZipFile(bad_rels, "w") as dst:
            for n, d in members.items():
                dst.writestr(n, d)
        rep_rels = quickstart.run_quickstart(docx=bad_rels, auto_discover=False, out_dir=self.root / "out-badrels", _endnote_running=False)
        self.assertEqual(rep_rels["status"], "FAIL")
        self.assertTrue(any(a["id"] == "ACT-PKG-STRUCTURE" and "missing-styles.xml" in a["context"] for a in rep_rels["action_items"]))

        # Media loss between base and current returns ACT-BASE-MEDIA FAIL.
        base_media = create_docx(self.root / "base_media.docx")
        cur_no_media = create_docx(self.root / "cur_no_media.docx")
        with ZipFile(base_media, "a") as zf:
            zf.writestr("word/media/image1.png", b"PNG")
        rep_media = quickstart.run_quickstart(
            docx=cur_no_media, base=base_media, auto_discover=False, out_dir=self.root / "out-media", _endnote_running=False,
        )
        self.assertEqual(rep_media["status"], "FAIL")
        self.assertTrue(any(a["id"] == "ACT-BASE-MEDIA" for a in rep_media["action_items"]))

        # Corrupt SQLite schema missing misc table triggers BLOCKED structured FAIL while keeping XSS/MD sanitization intact.
        enl = create_library(self.root, name="SchemaBadLib")
        sdb = enl.with_suffix(".Data") / "sdb" / "sdb.eni"
        with closing(sqlite3.connect(sdb)) as conn, conn:
            conn.execute("DROP TABLE misc")
        docx = create_docx(self.root / "good_word.docx", title='Pipe | Title <script>alert(1)</script>\nLine2')
        out_db = self.root / "out-dbbad"
        rep_db = quickstart.run_quickstart(docx=docx, enl=enl, out_dir=out_db, _endnote_running=False)
        self.assertEqual(rep_db["status"], "FAIL")
        self.assertEqual(rep_db["library_check"]["state"], "BLOCKED")
        self.assertTrue(any(a["id"] == "ACT-LIB-BLOCKED" for a in rep_db["action_items"]))
        self.assertEqual(rep_db["citation_rows"][0]["status"], "REVIEW")

        html_text = (out_db / "report.html").read_text(encoding="utf-8")
        md_text = (out_db / "report.md").read_text(encoding="utf-8")
        self.assertNotIn("<script>alert(1)</script>", html_text)
        self.assertIn("&lt;script&gt;alert(1)&lt;/script&gt;", html_text)
        self.assertIn("Pipe \\| Title", md_text)

    def test_pdf_detection_and_handoff_on_same_synthetic_library(self):
        _, doc, enl = quickstart.create_demo_sandbox(self.root)
        attach = enl.with_suffix(".Data") / "PDF" / quickstart.DEMO_RECORDS[60]["pdf_rel"]
        attach.parent.mkdir()
        for index, (value, expected) in enumerate([
            (b"", "EMPTY_PDF"), (b"download failed", "INVALID_PDF"),
            (b"<html>Error 403</html>", "INVALID_PDF"),
            (quickstart._demo_pdf()[:-8], "SUSPECT_PDF"), (quickstart._demo_pdf(), "PRESENT"),
        ]):
            with self.subTest(index=index):
                attach.write_bytes(value)
                dest = self.root / f"probe-{index}"
                r = quickstart.run_quickstart(docx=doc, enl=enl, out_dir=dest, _endnote_running=False)
                a = r["library_check"]["attachments_by_record"]["60"]
                self.assertEqual(a["status"], expected)
                self.assertEqual(r["status"], "PASS" if expected == "PRESENT" else "REVIEW")
                self.assertEqual(a["checks"][0]["content_match"], "UNVERIFIED")
                self.assertEqual(a["checks"][0]["bytes"], len(value))
                self.assertEqual(attach.read_bytes(), value)
                self.assertNotIn("附件完好", r["headline_zh"])
                for name in ("report.md", "report.html"):
                    self.assertIn(a["label_zh"], (dest / name).read_text(encoding="utf8"))
                h = audit_handoff.audit_handoff(doc, enl, require_cited_pdf=True)
                self.assertEqual(h["required_checks"]["all_cited_records_have_internal_pdf"], expected == "PRESENT")
                self.assertEqual(h["attachments"]["presence_counts"][expected], 2 if expected == "PRESENT" else 1)

    def test_tight_citation_needs_review_even_with_a_verified_library(self):
        doc = create_docx(self.root / "english.docx")
        add_body_paragraph(doc, "<w:p><w:r><w:t>We reused the published data[3].</w:t></w:r></w:p>")
        r = quickstart.run_quickstart(docx=doc, enl=create_library(self.root),
                                     out_dir=self.root / "review", _endnote_running=False)
        self.assertEqual(r["status"], "REVIEW")
        self.assertEqual(r["counts"]["typed_candidates"], 1)
        row = next(x for x in r["citation_rows"] if x["kind"] == "typed_candidate")
        self.assertEqual(row["record_ids"], [])
        self.assertIn("数组下标", row["kind_zh"])

    def test_parser_absent_and_mixed_attachments(self):
        enl = create_library(self.root, links=((1, "bad.pdf"), (1, "folder/paper.pdf")))
        root = enl.with_suffix(".Data") / "PDF"
        (root / "bad.pdf").write_bytes(b"")
        with patch.object(pdf_check, "_parser", return_value=None):
            r = quickstart.run_quickstart(docx=create_docx(self.root / "test.docx"), enl=enl,
                                          out_dir=self.root / "check", _endnote_running=False)
        item = r["library_check"]["attachments_by_record"]["1"]
        self.assertEqual(r["status"], "REVIEW")
        self.assertEqual(item["status"], "PRESENT")
        self.assertIn("尚未验证能否打开", item["label_zh"])
        self.assertIn("空附件", item["label_zh"])
        self.assertEqual(r["counts"]["missing_internal_pdfs"], 0)
        self.assertEqual([i["open_check"] for i in item["checks"]], ["UNVERIFIED", "UNVERIFIED"])

    def test_optional_pdf_parser_first_page_and_locked(self):
        parser = pdf_check._parser()
        if parser is None:
            self.skipTest("Optional PyMuPDF unavailable")
        path = self.root / "document.pdf"
        path.write_bytes(quickstart._demo_pdf())
        self.assertEqual(pdf_check.check_pdf(path)["open_check"], "PASS")
        with parser.open(path) as document:
            self.assertIn("Demo attachment", document[0].get_text())
            locked = self.root / "locked.pdf"
            document.save(locked, encryption=parser.PDF_ENCRYPT_AES_256, user_pw="test", owner_pw="demo")
        self.assertEqual(pdf_check.check_pdf(locked)["status"], "LOCKED_PDF")

    def test_missing_pdf_not_pdf_and_unsafe_paths(self):
        enl = create_library(
            self.root,
            name="NoPdfDirLib",
            links=((1, "missing_folder/ghost.pdf"), (1, "../escape.pdf")),
            write_pdf=False,
        )
        docx = create_docx(self.root / "pdf_check.docx")
        report = quickstart.run_quickstart(docx=docx, enl=enl, out_dir=self.root / "out-nopdf", _endnote_running=False)
        self.assertEqual(report["status"], "REVIEW")
        self.assertEqual(report["library_check"]["attachments_by_record"]["1"]["status"], "UNSAFE_PATH")

        enl2 = create_library(self.root, name="NotPdfLib", links=((1, "notes/readme.txt"),), write_pdf=False)
        note = enl2.with_suffix(".Data") / "PDF" / "notes" / "readme.txt"
        note.parent.mkdir(parents=True)
        note.write_text("not a pdf", encoding="utf-8")
        report2 = quickstart.run_quickstart(docx=docx, enl=enl2, out_dir=self.root / "out-notpdf", _endnote_running=False)
        self.assertEqual(report2["library_check"]["attachments_by_record"]["1"]["status"], "NOT_PDF")

    def test_refuses_overwrite_unsafe_output_dirs_and_strict_review_and_cli_flags(self):
        enl = create_library(self.root, name="SafeLib")
        docx = create_docx(self.root / "sample.docx")
        add_body_paragraph(docx, '<w:p><w:r><w:t>Needs review [12].</w:t></w:r></w:p>')

        unsafe_data = enl.with_suffix(".Data") / "triage-out"
        code_bad, _, err_bad = self._run_cli("--docx", str(docx), "--out-dir", str(unsafe_data))
        self.assertEqual(code_bad, 2)
        self.assertIn(".Data", err_bad)
        self.assertIn(str(self.root / "endnote-review"), err_bad)
        self.assertFalse((self.root / "endnote-review").exists())

        unsafe_skills = Path(__file__).resolve().parents[1] / "skills" / "tmp-out"
        code_repo, _, _ = self._run_cli("--docx", str(docx), "--out-dir", str(unsafe_skills))
        self.assertEqual(code_repo, 2)

        code_mix, _, _ = self._run_cli("--demo", "--docx", str(docx), "--out-dir", str(self.root / "mix-out"))
        self.assertEqual(code_mix, 2)

        strict_out = self.root / "strict-out"
        code_strict, summary_strict, _ = self._run_cli(
            "--docx", str(docx), "--out-dir", str(strict_out), "--strict-review", "--no-auto-discover",
        )
        self.assertEqual(code_strict, 2)
        self.assertEqual(summary_strict["status"], "REVIEW")

        code_dup, _, err_dup = self._run_cli("--docx", str(docx), "--out-dir", str(strict_out))
        self.assertEqual(code_dup, 2)
        self.assertIn("overwrite", err_dup.lower())

        if sys.platform == "win32":
            self.assertIsInstance(quickstart.is_endnote_running(), bool)

    def test_quickstart_tilde_ranges_dimensional_intervals_and_pywin32_check(self):
        docx = create_docx(self.root / "mixed_tilde.docx")
        add_body_paragraph(
            docx,
            '<w:p><w:r><w:t>参见文献[22~25]和[22～25]。风速区间为 [2, 5] m/s。</w:t></w:r></w:p>',
        )
        out_dir = self.root / "out-tilde"
        report = quickstart.run_quickstart(docx=docx, auto_discover=False, out_dir=out_dir, _endnote_running=False)
        self.assertEqual(report["status"], "REVIEW")
        self.assertEqual(report["counts"]["typed_candidates"], 2)
        self.assertEqual(report["counts"]["low_confidence_intervals"], 1)
        self.assertEqual(report["low_confidence_items"][0]["unit"], "m/s")
        typed = [r for r in report["citation_rows"] if r["kind"] == "typed_candidate"]
        self.assertEqual([r["display"] for r in typed], ["[22~25]", "[22～25]"])
        intervals = [r for r in report["citation_rows"] if r["kind"] == "dimensional_interval"]
        self.assertEqual([(r["display"], r["status"]) for r in intervals], [("[2, 5]", "LOW_CONFIDENCE")])

        html_text = (out_dir / "report.html").read_text(encoding="utf-8")
        md_text = (out_dir / "report.md").read_text(encoding="utf-8")
        self.assertIn("低置信度提示 · 带量纲数值区间", html_text)
        self.assertIn('data-filter="dimensional_interval"', html_text)
        self.assertIn("低置信度提示：带量纲数值区间", md_text)

        real_import = quickstart.importlib.import_module

        def fail_win32file(name, *args, **kwargs):
            if name == "win32file":
                raise ImportError("simulated missing win32file DLL")
            return real_import(name, *args, **kwargs)

        with patch.object(quickstart.sys, "platform", "win32"), \
             patch.object(quickstart.importlib, "import_module", side_effect=fail_win32file):
            self.assertFalse(quickstart._pywin32_imports_ok())

    def test_quickstart_rebound_intermediate_stage_and_source_target_mapping(self):
        base = create_docx(self.root / "base_17.docx", library_id="source-X", record_id=17)
        rebound = create_docx(self.root / "rebound_827.docx", library_id="source-X", record_id=17)
        with ZipFile(rebound, "r") as src:
            members = {n: src.read(n) for n in src.namelist()}
        doc_xml = members["word/document.xml"].decode("utf-8")
        start = doc_xml.index('<w:r><w:fldChar w:fldCharType="begin"/></w:r>')
        end = doc_xml.index('<w:r><w:fldChar w:fldCharType="end"/></w:r>') + len('<w:r><w:fldChar w:fldCharType="end"/></w:r>')
        members["word/document.xml"] = (
            doc_xml[:start] + '<w:r><w:t>{Example, 2024 #827}</w:t></w:r>' + doc_xml[end:]
        ).encode("utf-8")
        with ZipFile(rebound, "w") as dst:
            for n, d in members.items():
                dst.writestr(n, d)

        out_dir = self.root / "out-rebound"
        report = quickstart.run_quickstart(
            docx=rebound, base=base, auto_discover=False, out_dir=out_dir, _endnote_running=False,
        )
        self.assertEqual(report["status"], "REVIEW")
        action_ids = {a["id"]: a for a in report["action_items"]}
        self.assertIn("ACT-STAGE-STALE-REFLIST", action_ids)
        self.assertIn("源 #17 → 目标 #827", action_ids["ACT-TEMP-1"]["title_zh"])
        temp_row = next(r for r in report["citation_rows"] if r["kind"] == "temporary")
        self.assertEqual(temp_row["previous_display"], "1")
        self.assertTrue(temp_row["display_changed"])
        self.assertIn("源 #17 → 目标 #827", temp_row["paper_summary"])


if __name__ == "__main__":
    unittest.main()
