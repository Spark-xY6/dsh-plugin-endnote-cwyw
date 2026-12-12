"""Offline Mac adapter tests. No Apple events or real libraries are needed."""
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import Mock, patch
from xml.etree import ElementTree as ET

SCRIPTS = Path(__file__).resolve().parents[1] / "skills/endnote-cwyw/scripts"
sys.path.insert(0, str(SCRIPTS))
import macos_import as mi
import macos_word as mw
from sync_to_endnote import format_enw_entry
from bibliography_batch import format_enw


class NativeWorkflows(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name).resolve()
        self.library = Mock(path=self.root / "Demo-CWYW-0123456789.enl", timeout=20)
        self.library.path.touch()
        self.library.path.with_suffix(".Data").mkdir()
        self.doc = self.root / "test.docx"
        self.doc.write_bytes(b"test")
        self.apa = "<layout><Style>APA 7th</Style><Other>keep</Other></layout>"
        self.nature = self.apa.replace("APA 7th", "Nature")
        self.item = {"title": "Controlled Test <sample> & 例", "authors": ["Example, A", "Test, B"],
                     "first_author_family": "Example", "journal": "Example Journal", "year": "2026", "volume": "4", "issue": "5",
                     "pages": "10-20", "pmid": "12345678", "doi": "10.5555/test", "abstract": "Test & verify."}

    def test_bootstrap_and_change_keep_other_settings(self):
        with patch.object(mw, "apple", side_effect=["NO_LAYOUT", self.apa, self.nature, self.nature, self.nature]) as send:
            result = mw._word(self.library, self.doc, "Nature")
        self.assertEqual([c.args[3] for c in send.call_args_list], ["open", "refresh", "refresh", "save", "reopen"])
        self.assertEqual(send.call_args_list[2].args[4:], (self.nature, self.apa))
        self.assertTrue(result["native_layout_created"])
        self.assertTrue(result["changed_style"])

    def test_wrong_style_or_timeout_never_resends(self):
        for outcome in (self.apa, TimeoutError()):
            with patch.object(mw, "apple", side_effect=[self.apa, outcome]) as send:
                with self.assertRaises((TimeoutError, RuntimeError)):
                    mw._word(self.library, self.doc, "Nature")
                self.assertEqual(send.call_count, 2)

    def test_changed_file_on_reopen_is_rejected(self):
        def mutate(script, library, doc, op, *args, **kwargs):
            if op == "reopen":
                doc.write_bytes(b"different")
            return self.apa

        with patch.object(mw, "apple", side_effect=mutate):
            with self.assertRaisesRegex(RuntimeError, "reopen"):
                mw._word(self.library, self.doc, "APA 7th")

    def test_multiple_layout_styles_rejected(self):
        with patch.object(mw, "apple", return_value=self.apa + self.nature) as send:
            with self.assertRaises(ValueError):
                mw._word(self.library, self.doc, "Nature")
            self.assertEqual(send.call_count, 1)

    def test_both_emitters_keep_journal_article_data(self):
        for emit in (format_enw_entry, format_enw):
            [(record, path)] = list(mi._records(emit(self.item).encode()))
            self.assertIsNone(path)
            root = ET.fromstring(ET.tostring(record))
            self.assertEqual(root.findtext("titles/title"), self.item["title"])
            self.assertEqual([a.text for a in root.findall(".//author")], self.item["authors"])
            self.assertEqual(root.findtext("periodical/full-title"), self.item["journal"])
            for tag, key in (("number", "issue"), ("electronic-resource-num", "doi"), ("abstract", "abstract")):
                self.assertEqual(root.findtext(tag), self.item[key])
            self.assertEqual(root.findtext("accession-num"), "PMID: 12345678")

    def test_attachment_is_internal_and_portable(self):
        fixture = self.root / "示例 #1.pdf"
        fixture.write_bytes(b"fixture")
        delta = format_enw_entry({**self.item, "pdf_path": str(fixture)}).encode()
        [(root, pdf)] = list(mi._records(delta))
        mi._stage_pdf(self.library.path, root, pdf)
        url = root.findtext("./urls/pdf-urls/url")
        self.assertRegex(url, r"^internal-pdf://[0-9]{10}/article\.pdf$")
        copy = self.library.path.with_suffix(".Data") / "PDF" / url.split("//")[1]
        self.assertEqual(copy.read_bytes(), fixture.read_bytes())
        self.assertNotIn(str(fixture), ET.tostring(root, encoding="unicode"))

    def test_unknown_duplicate_or_external_tag_rejected_before_open(self):
        for line in ("%T Another title", "%K lost tag", "%> https://example.invalid/article.pdf"):
            data = format_enw_entry(self.item).strip() + "\r\n" + line + "\r\n\r\n"
            delta = self.root / "delta.enw"
            delta.write_bytes(data.encode())
            with patch.object(mi, "Library") as lib, self.assertRaises(ValueError):
                mi.import_mac(self.library.path, delta, 10, data.encode())
            lib.assert_not_called()

    def test_changed_delta_or_non_candidate_never_dispatched(self):
        path = self.root / "frozen.enw"
        data = format_enw_entry(self.item).encode()
        path.write_bytes(data)
        with patch.object(mi, "apple") as dispatch:
            for frozen in (data + b" ", data):
                other = self.root / "original.enl"
                other.touch()
                with self.assertRaises(ValueError):
                    mi.import_mac(other, path, 15, frozen)
            dispatch.assert_not_called()

    def test_unexpected_record_count_stops_before_next_record(self):
        data = format_enw_entry(self.item).encode() * 2
        path = self.root / "delta.enw"
        path.write_bytes(data)
        self.library.open.return_value = 10
        with (patch.object(mi, "Library", return_value=self.library), patch.object(mi, "require_closed_pair"),
              patch.object(mi, "apple", return_value="12") as send, self.assertRaisesRegex(RuntimeError, "count")):
            mi.import_mac(self.library.path, path, 10, data)
        self.assertEqual(send.call_count, 1)
        self.library.close.assert_not_called()
        self.assertFalse(list(self.root.glob("mac-import-*")))
