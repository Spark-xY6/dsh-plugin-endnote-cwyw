"""Synthetic Word examples. No desktop applications or private documents."""
from contextlib import redirect_stderr, redirect_stdout
import io
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from test_handoff import W, create_docx, create_library
from audit_cwyw_docx import audit, main
from audit_handoff import audit_handoff


def run(text, properties=""):
    return f"<w:r>{properties}<w:t>{text}</w:t></w:r>"


def paragraph(text):
    return "<w:p>" + run(text) + "</w:p>"


def raised(text):
    return run(text, '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>')


class CitationReviewTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name).resolve()
        self.original = create_docx(self.root / "original.docx")
        self.current = self.root / "current.docx"

    def draft(self, prefix="", *, styles=None, transform=None):
        with ZipFile(self.original) as package:
            members = {name: package.read(name) for name in package.namelist()}
        doc = members["word/document.xml"].decode()
        if transform:
            doc = transform(doc)
        members["word/document.xml"] = doc.replace("<w:body>", "<w:body>" + prefix)
        if styles:
            members["word/styles.xml"] = f'<w:styles xmlns:w="{W}">{styles}</w:styles>'
        with ZipFile(self.current, "w") as package:
            for name, data in members.items():
                package.writestr(name, data)
        return audit(self.current)["verification"]["citation_review"]

    def cli(self, *args):
        out = io.StringIO()
        with patch.object(sys, "argv", ["audit_cwyw_docx.py", "--docx", str(self.current), *args]), redirect_stdout(out):
            code = main()
        return code, json.loads(out.getvalue())

    def test_handoff_detects_manual_number_with_all_required_checks_passing(self):
        library = create_library(self.root)
        self.draft(paragraph("Another report [99]."))
        before = self.current.read_bytes()
        result = audit_handoff(self.current, library)
        self.assertTrue(all(result["required_checks"].values()))
        self.assertEqual(result["status"], "REVIEW")
        self.assertIn("citation_review", result["warnings"][0])
        code, full = self.cli("--base", str(self.original))
        self.assertEqual((code, full["status"], full["static_status"]), (2, "REVIEW", "PASS"))
        data = full["verification"]["citation_review"]
        self.assertEqual([x["marker"] for x in data["candidates"]], ["[99]"])
        self.assertEqual(data["candidates"][0]["paragraph"], 1)
        self.assertNotIn("record_id", data["candidates"][0])
        self.assertEqual(data["live"][0]["records"][0]["original_id"], 1)
        self.assertEqual(data["comparison"]["previous_candidates"], [])
        self.assertFalse(data["comparison"]["pairs"][0]["display_changed"])
        self.assertEqual(before, self.current.read_bytes())

    def test_split_runs_tables_ranges_and_static_bibliography(self):
        prefix = ("<w:p>" + run("文献[") + run("1–3") + run("][4]") + "</w:p>"
                  "<w:tbl><w:tr><w:tc>" + paragraph("文献［５，６］【7】") + "</w:tc></w:tr></w:tbl>"
                  + paragraph("参考文献") + paragraph("[1] Example") + paragraph("[2] Another")
                  + paragraph("附录") + paragraph("补充[8]"))
        data = self.draft(prefix)
        self.assertEqual([r["marker"] for r in data["candidates"]], ["[1–3]", "[4]", "［５，６］", "【7】", "[8]"])
        row = data["candidates"][2]
        self.assertEqual((row["paragraph"], row["table"], row["row"], row["cell"]), (2, 1, 1, 1))
        self.assertEqual(data["skipped_numbered_bibliography_rows"], 2)

    def test_style_inheritance_local_override_and_unicode(self):
        styles = ('<w:style w:styleId="Base"><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>'
                  '<w:style w:styleId="Child"><w:basedOn w:val="Base"/></w:style>')
        char = '<w:rStyle w:val="Child"/>'
        prefix = ("<w:p>" + run("结论。") + run("3", "<w:rPr>" + char + "</w:rPr>")
                  + run("证据") + raised("4") + run("。更多⁵。")
                  + run("6", '<w:rPr>' + char + '<w:vertAlign w:val="baseline"/></w:rPr>') + "</w:p>")
        rows = self.draft(prefix, styles=styles)["candidates"]
        self.assertEqual([(r["marker"], r["format_sources"]) for r in rows],
                         [("3", ["character_style"]), ("4", ["direct"]), ("⁵", [])])

    def test_ordinary_numbers_page_fields_and_field_boundaries(self):
        prefix = ("<w:p>" + run("values[3] 95% CI [1, 2] x² 10") + raised("3") + run(" cm")
                  + raised("2") + run(" [") + '<w:fldSimple w:instr=" PAGE ">' + raised("8")
                  + run("[9]") + "</w:fldSimple>" + run("7]") + "</w:p>"
                  '<w:p><w:r><w:fldChar w:fldCharType="begin"/><w:instrText>PAGE</w:instrText>'
                  '<w:fldChar w:fldCharType="separate"/></w:r>' + raised("7") + run("[3]")
                  + '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')
        data = self.draft(prefix)
        self.assertEqual((data["status"], data["candidates"]), ("NO_CANDIDATES", []))
        self.assertEqual(self.cli()[0], 0)

    def test_tight_prose_preserves_ambiguous_numbers_but_not_explicit_indexes(self):
        data = self.draft(
            paragraph("We reused the published data[3].")
            + paragraph("We reused the published data [3].")
            + "<w:p>" + run("Previous data") + run("[4") + run("–5].") + "</w:p>"
            + paragraph("The array access was values[3].")
            + paragraph("The array access was data[3].")
            + paragraph("x[8] and df.data[3] and data[1][2] and data[2] = 1.")
            + paragraph("数组 data[3]。据文献[4]。")
            + paragraph("The reported values[12] were higher.")
            + paragraph("References") + paragraph("[3] Example."))
        self.assertEqual([(x["paragraph"], x["marker"]) for x in data["candidates"]],
                         [(1, "[3]"), (2, "[3]"), (3, "[4–5]"), (7, "[4]"), (8, "[12]")])
        self.assertEqual(data["candidates"][0]["ambiguity"], "citation_or_index")
        self.assertNotIn("ambiguity", data["candidates"][1])
        self.assertEqual(data["skipped_numbered_bibliography_rows"], 1)

    def test_interval_and_citation_in_one_paragraph(self):
        data = self.draft(paragraph("95% CI [1, 2]。另见文献[1, 2]。"))
        self.assertEqual([r["marker"] for r in data["candidates"]], ["[1, 2]"])

    def test_track_changes_and_text_box_exclusion(self):
        prefix = ("<w:p><w:del>" + run("[9]") + "</w:del><w:ins>" + run("修订[4]")
                  + "</w:ins><w:r><w:drawing><w:txbxContent>" + paragraph("框[7]")
                  + "</w:txbxContent></w:drawing></w:r></w:p>")
        rows = self.draft(prefix)["candidates"]
        self.assertEqual([(row["marker"], row["tracked_insertion"]) for row in rows], [("[4]", True)])

    def test_temporary_never_becomes_a_numeric_candidate_or_masks_failure(self):
        data = self.draft(paragraph("{Example [3], 2024 #1} and [99]"))
        self.assertEqual([r["marker"] for r in data["candidates"]], ["[99]"])
        self.assertEqual(len(data["temporary"]), 1)
        self.assertEqual(self.cli()[0], 1)
        self.assertEqual(self.cli("--review-only")[0], 2)

    def test_word_only_draft_and_no_overwrite(self):
        self.draft(paragraph("Evidence [7]."), transform=lambda doc:
                   doc[:doc.index("<w:p>")] + doc[doc.index("</w:body>"):])
        report = self.root / "review.json"
        code, data = self.cli("--review-only", "--report", str(report))
        self.assertEqual((code, data["status"], data["live"]), (2, "REVIEW", []))
        self.assertEqual(json.loads(report.read_text(encoding="utf-8")), data)
        with self.assertRaises(FileExistsError):
            self.cli("--review-only", "--report", str(self.current))
        with redirect_stderr(io.StringIO()), self.assertRaises(SystemExit):
            self.cli("--review-only", "--expect-main", "0")

    def test_duplicate_occurrences_are_never_paired_by_order(self):
        def twice(doc):
            live = doc[doc.index("<w:p>"):doc.index("</w:p>") + 6]
            return doc.replace(live, live + live)
        self.draft(transform=twice)
        data = self.cli("--review-only", "--base", str(self.original))[1]
        self.assertEqual(len(data["live"]), 2)
        self.assertEqual((data["status"], data["marker_status"]), ("REVIEW", "NO_CANDIDATES"))
        self.assertEqual(data["comparison"]["pairs"], [])
        self.assertEqual(data["comparison"]["unpaired"][0]["after_field_indexes"], [1, 2])

    def test_changed_display_same_identity_and_same_number_different_library(self):
        self.draft(transform=lambda doc: doc.replace("<w:t>1</w:t>", "<w:t>[8]</w:t>"))
        data = self.cli("--review-only", "--base", str(self.original))[1]
        self.assertEqual(data["candidates"], [])
        self.assertTrue(data["comparison"]["pairs"][0]["display_changed"])
        create_docx(self.current, library_id="independent-library")
        data = self.cli("--review-only", "--base", str(self.original))[1]
        self.assertEqual(data["comparison"]["pairs"], [])
        self.assertEqual(len(data["comparison"]["unpaired"]), 2)

    def test_unbalanced_fields_never_report_clean(self):
        self.draft(transform=lambda doc: doc.replace('w:fldCharType="end"', 'w:fldCharType="begin"', 1))
        self.assertEqual(self.cli("--review-only")[1]["status"], "UNVERIFIED")
        self.assertEqual(self.cli()[0], 1)

    def test_unreadable_baseline_does_not_clear_review(self):
        self.draft()
        invalid = self.root / "broken.docx"
        with ZipFile(invalid, "x") as package:
            package.writestr("word/document.xml", "<broken>")
        code, data = self.cli("--review-only", "--base", str(invalid))
        self.assertEqual((code, data["status"], data["marker_status"]), (1, "UNVERIFIED", "NO_CANDIDATES"))
        self.assertEqual(self.cli("--base", str(invalid))[1]["status"], "REVIEW")

    def test_multiline_dynamic_bibliography_does_not_generate_alerts(self):
        data = self.draft(transform=lambda doc: doc.replace("Example 2024. Synthetic bibliography.",
                          "[1] Example.</w:t></w:r></w:p><w:p><w:r><w:t>[2] Example."))
        self.assertEqual(data["candidates"], [])
        self.assertEqual(data["status"], "NO_CANDIDATES")

    def test_tilde_ranges_table_and_dimensional_interval_separation(self):
        # Empty original body so XML paragraph numbers start cleanly at 1..12.
        prefix = (
            paragraph("参见文献[22–25]。")
            + paragraph("参见文献[22~25]。")
            + paragraph("参见文献[22～25]。")
            + paragraph("参见文献[22—25]。")
            + paragraph("参见文献[22、25]。")
            + paragraph("参见文献[22，25]。")
            + paragraph("参见文献【22】。")
            + paragraph("风速区间为 [2, 5] m/s。")
            + paragraph("数组 x[8]。")
            + paragraph("温度单位为 °C。")
            + paragraph("参见文献[99]。")
            + "<w:tbl><w:tr><w:tc>" + paragraph("表格引文[42]。") + "</w:tc></w:tr></w:tbl>"
        )
        data = self.draft(prefix, transform=lambda doc: doc[:doc.index("<w:p>")] + doc[doc.index("</w:body>"):])
        self.assertEqual(
            [r["marker"] for r in data["candidates"]],
            ["[22–25]", "[22~25]", "[22～25]", "[22—25]", "[22、25]", "[22，25]", "【22】", "[99]", "[42]"],
        )
        table_row = data["candidates"][-1]
        self.assertEqual((table_row["paragraph"], table_row["table"], table_row["row"], table_row["cell"]), (12, 1, 1, 1))
        self.assertEqual(len(data["low_confidence_candidates"]), 1)
        unit_row = data["low_confidence_candidates"][0]
        self.assertEqual(
            (unit_row["paragraph"], unit_row["marker"], unit_row["kind"], unit_row["confidence"], unit_row["unit"]),
            (8, "[2, 5]", "dimensional_interval", "low", "m/s"),
        )
        self.assertIn("低置信度提示 1 处", data["summary_zh"])

    def test_clean_cwyw_with_unit_intervals_stays_no_candidates_and_respects_cues(self):
        clean_prefix = (
            paragraph("风速区间为 [2, 5] m/s，温度在 [15~25] °C，浓度范围 [10, 20] mg/L，长度范围为 [2, 5] m。")
        )
        clean = self.draft(clean_prefix)
        self.assertEqual(clean["status"], "NO_CANDIDATES")
        self.assertEqual(clean["candidates"], [])
        self.assertEqual(
            [(r["marker"], r["unit"]) for r in clean["low_confidence_candidates"]],
            [("[2, 5]", "m/s"), ("[15~25]", "°C"), ("[10, 20]", "mg/L"), ("[2, 5]", "m")],
        )
        self.assertEqual(self.cli("--review-only")[0], 0)

        cue_prefix = paragraph("文献[2, 5] m/s。See [2, 5] and/or [7]。See [2, 5] a decrease and [12] min.")
        cued = self.draft(cue_prefix)
        self.assertEqual([r["marker"] for r in cued["candidates"]], ["[2, 5]", "[2, 5]", "[7]", "[2, 5]", "[12]"])
        self.assertEqual(cued["low_confidence_candidates"], [])
