"""Small, invented negative cases for static CWYW audit; no Office is started."""

import base64
from contextlib import closing
import sqlite3
import sys
import tempfile
import unittest
from pathlib import Path
from xml.sax.saxutils import escape, quoteattr
from zipfile import ZipFile, ZIP_DEFLATED

SCRIPTS = Path(__file__).resolve().parents[1] / "skills/endnote-cwyw/scripts"
sys.path.insert(0, str(SCRIPTS))
from audit_cwyw_docx import audit, parse_fields, restore_media_from_base

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/package/2006/relationships"
OFFICE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
CONTENT_TYPES = ('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                 '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                 '<Default Extension="xml" ContentType="application/xml"/>'
                 '<Default Extension="png" ContentType="image/png"/>'
                 '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                 '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
                 '</Types>')
LIBRARY = "synthetic-library-1234"
TITLE = "Archiving intermediate outputs in a small demonstration workflow"


def metadata(*, title=TITLE, year="2024", author="Example, A.", doi="10.5555/demo-a", library=LIBRARY):
    return (f'<EndNote><Cite><RecNum>7</RecNum><record><rec-number>7</rec-number>'
            f'<foreign-keys><key app="EN" db-id="{library}">7</key></foreign-keys>'
            f'<titles><title>{escape(title)}</title></titles><dates><year>{year}</year></dates>'
            f'<contributors><authors><author>{escape(author)}</author></authors></contributors>'
            f'<electronic-resource-num>{escape(doi)}</electronic-resource-num>'
            '</record></Cite></EndNote>')


def field(code, text, *, data=None):
    encoded = f'<w:fldData>{base64.b64encode(data.encode()).decode()}</w:fldData>' if data else ""
    return ('<w:p><w:r><w:fldChar w:fldCharType="begin">' + encoded + '</w:fldChar></w:r>'
            '<w:r><w:instrText>' + escape(code) + '</w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r>'
            '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>' + escape(text) + '</w:t></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')


def document(path, *, embedded=None, image=b"synthetic-red-image", extra=None, encoded=False):
    payload = metadata() if embedded is None else embedded
    citation = field("ADDIN EN.CITE" if encoded else "ADDIN EN.CITE " + payload,
                     "1", data=payload if encoded else None)
    members = {
        "[Content_Types].xml": CONTENT_TYPES.encode(),
        "_rels/.rels": (f'<Relationships xmlns="{R}"><Relationship Id="rDoc" '
                        f'Type="{OFFICE_REL}officeDocument" Target="word/document.xml"/></Relationships>').encode(),
        "word/document.xml": ('<w:document xmlns:w="' + W + '"><w:body>' + citation
                              + field("ADDIN EN.REFLIST", "1. An invented bibliography entry.")
                              + '</w:body></w:document>').encode(),
        "word/settings.xml": ('<w:settings xmlns:w="' + W + '"><w:docVars>'
                              '<w:docVar w:name="EN.Layout" w:val=' + quoteattr('<Style>Nature</Style>')
                              + '/><w:docVar w:name="EN.Libraries" w:val='
                              + quoteattr('<Libraries><item>7</item></Libraries>')
                              + '/></w:docVars></w:settings>').encode(),
        "word/_rels/document.xml.rels": ('<Relationships xmlns="' + R + '">'
                                           f'<Relationship Id="rSettings" Type="{OFFICE_REL}settings" Target="settings.xml"/>'
                                           '</Relationships>').encode(),
    }
    if image is not None:
        members["word/media/pixel.png"] = image
    members.update(extra or {})
    with ZipFile(path, "x", ZIP_DEFLATED) as package:
        for name, value in members.items():
            package.writestr(name, value)
    return path


def database(path, *, library=LIBRARY, trash=0, title=TITLE, doi="10.5555/demo-a"):
    with closing(sqlite3.connect(path)) as connection:
        connection.executescript('''CREATE TABLE refs
            (id INTEGER, author TEXT, year TEXT, title TEXT, electronic_resource_number TEXT, trash_state INTEGER);
            CREATE TABLE misc (code INTEGER, subcode INTEGER, value TEXT);''')
        connection.execute("INSERT INTO refs VALUES (7, 'Example, A.', '2024', ?, ?, ?)", (title, doi, trash))
        connection.execute("INSERT INTO misc VALUES (14, 0, ?)", (library,))
        connection.commit()
    return path


class AuditTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name).resolve()
        self.source = document(self.root / "source.docx")

    def test_structure_does_not_claim_identity_or_native_acceptance(self):
        result = audit(self.source, base=self.source)
        self.assertEqual(result["status"], "PASS")
        self.assertEqual(result["status_scope"], "requested_static_checks_only")
        for name in ("reference_identity", "native_format", "native_reopen", "native_roundtrip", "visual_qa", "package_changes"):
            self.assertEqual(result["verification"][name]["status"], "UNVERIFIED")

    def test_empty_record_and_malformed_embedded_xml_fail(self):
        for index, payload in enumerate((
            "<EndNote><Cite><RecNum>7</RecNum><record></record></Cite></EndNote>",
            "<EndNote><Cite><RecNum>7</RecNum><record></Cite></EndNote>",
            metadata().replace("<rec-number>7</rec-number>", "<rec-number>8</rec-number>"),
        )):
            with self.subTest(payload=payload):
                result = audit(document(self.root / f"empty-{index}.docx", embedded=payload))
                self.assertEqual(result["status"], "FAIL")
                self.assertFalse(result["checks"]["all_main_fields_have_metadata"])

    def test_valid_base64_metadata_is_parsed(self):
        result = audit(document(self.root / "encoded.docx", encoded=True))
        self.assertEqual(result["status"], "PASS")

    def test_media_change_addition_and_removal_fail_symmetrically(self):
        cases = (("changed", b"synthetic-blue-image", {}),
                 ("removed", None, {}),
                 ("added", b"synthetic-red-image", {"word/media/added.png": b"new-image"}))
        for name, image, extra in cases:
            with self.subTest(name=name):
                candidate = document(self.root / f"{name}.docx", image=image, extra=extra)
                result = audit(candidate, base=self.source)
                self.assertEqual(result["status"], "FAIL")
                self.assertFalse(result["checks"]["media_preserved"])
                self.assertEqual(result["verification"]["media_preservation"]["status"], "FAIL")
                # An allowed package name cannot waive mandatory media protection.
                policy = audit(candidate, base=self.source, allowed_changed_members=["word/media/pixel.png", "word/media/added.png"])
                self.assertEqual(policy["status"], "FAIL")

    def test_member_policy_is_explicit_and_does_not_mask_other_changes(self):
        candidate = document(self.root / "member-change.docx", embedded=metadata(title=TITLE + ": example"),
                             extra={"word/header1.xml": '<header/>'})
        result = audit(candidate, base=self.source, allowed_changed_members=["word/document.xml"])
        self.assertEqual(result["status"], "FAIL")
        self.assertEqual(result["verification"]["package_changes"]["unexpected_members"], ["word/header1.xml"])
        result = audit(candidate, base=self.source, allowed_changed_members=["word/document.xml", "word/header1.xml"])
        self.assertEqual(result["status"], "PASS")
        self.assertIn("member_level_only", result["verification"]["package_changes"]["scope"])

    def test_frozen_database_proves_identity_and_does_not_change(self):
        frozen = database(self.root / "snapshot.eni")
        before = frozen.read_bytes()
        result = audit(self.source, database=frozen)
        self.assertEqual(result["status"], "PASS")
        self.assertEqual(result["verification"]["reference_identity"]["checked_citations"], 1)
        self.assertEqual(frozen.read_bytes(), before)

    def test_annotated_requires_distinct_visible_records_not_paragraphs(self):
        citation = field("ADDIN EN.CITE", "Example", data=metadata())
        def count(lines):
            entries = field("ADDIN EN.REFLIST", "References").replace(
                'References</w:t>', 'References</w:t>' +
                ''.join('</w:r></w:p><w:p><w:r><w:t>' + escape(line) + '</w:t>' for line in lines))
            xml = f'<w:document xmlns:w="{W}"><w:body>{citation * 2}{entries}</w:body></w:document>'
            return parse_fields(xml.encode(), style="Annotated")

        entry = f'Example, A. (2024). "{TITLE}." Journal.'
        info = count([entry, "First abstract paragraph.", "Continued."])
        self.assertEqual(info["bibliography_entry_count"], 1)
        self.assertEqual(info["bibliography_paragraph_count"], 3)
        self.assertIsNone(count(["Unrelated text"])["bibliography_entry_count"])
        self.assertIsNone(count([entry, entry])["bibliography_entry_count"])
        self.assertIsNone(count([entry, "Other (2024). Uncited title."])["bibliography_entry_count"])

    def test_same_id_other_identity_foreign_library_and_trash_fail(self):
        cases = (
            ("other-work", {"title": "A different work on historical pottery", "doi": "10.5555/demo-b"}),
            ("foreign-library", {"library": "different-library-5678"}),
            ("trashed", {"trash": 1}),
        )
        for label, changes in cases:
            with self.subTest(label=label):
                result = audit(self.source, database=database(self.root / f"{label}.eni", **changes))
                self.assertEqual(result["status"], "FAIL")
                self.assertFalse(result["checks"]["reference_identity"])

    def test_missing_foreign_key_cannot_pass_target_binding(self):
        payload = metadata().replace(f'<foreign-keys><key app="EN" db-id="{LIBRARY}">7</key></foreign-keys>', "")
        candidate = document(self.root / "no-key.docx", embedded=payload)
        result = audit(candidate, database=database(self.root / "snapshot.eni"))
        self.assertEqual(result["status"], "FAIL")

    def test_live_database_path_and_pending_journal_are_refused(self):
        folder = self.root / "Library.Data" / "sdb"
        folder.mkdir(parents=True)
        live = database(folder / "sdb.eni")
        self.assertEqual(audit(self.source, database=live)["status"], "FAIL")
        snapshot = database(self.root / "snapshot.eni")
        snapshot.with_name("snapshot.eni-journal").write_bytes(b"pending")
        self.assertEqual(audit(self.source, database=snapshot)["status"], "FAIL")

    def test_restore_only_same_media_set_and_reaudit(self):
        candidate = document(self.root / "changed.docx", image=b"synthetic-blue-image")
        restored = self.root / "restored.docx"
        self.assertEqual(restore_media_from_base(candidate, self.source, restored), ["word/media/pixel.png"])
        self.assertEqual(audit(restored, base=self.source)["status"], "PASS")
        removed = document(self.root / "removed.docx", image=None)
        with self.assertRaisesRegex(RuntimeError, "added or removed"):
            restore_media_from_base(removed, self.source, self.root / "not-restored.docx")
        self.assertFalse((self.root / "not-restored.docx").exists())

    def test_invalid_document_xml_is_a_failed_report(self):
        candidate = document(self.root / "malformed.docx", extra={"word/document.xml": "<broken>"})
        self.assertEqual(audit(candidate)["status"], "FAIL")

    def test_missing_opc_parts_never_pass_as_a_word_package(self):
        for index, missing in enumerate(("[Content_Types].xml", "_rels/.rels", "word/_rels/document.xml.rels")):
            target = self.root / f"missing-opc-{index}.docx"
            with ZipFile(self.source) as original, ZipFile(target, "x") as package:
                for info in original.infolist():
                    if info.filename != missing:
                        package.writestr(info, original.read(info.filename))
            with self.subTest(missing=missing):
                result = audit(target)
                self.assertEqual(result["status"], "FAIL")
                self.assertEqual(result["verification"]["package_structure"]["status"], "FAIL")
                self.assertIn(missing, result["missing_required_members"])

    def test_wrong_root_settings_relationship_and_content_types_fail(self):
        wrong_root = f'<Relationships xmlns="{R}"><Relationship Id="rDoc" Type="{OFFICE_REL}officeDocument" Target="word/settings.xml"/></Relationships>'
        external_root = f'<Relationships xmlns="{R}"><Relationship Id="rDoc" Type="{OFFICE_REL}officeDocument" Target="word/document.xml" TargetMode="External"/></Relationships>'
        wrong_settings = f'<Relationships xmlns="{R}"><Relationship Id="rSettings" Type="{OFFICE_REL}settings" Target="document.xml"/></Relationships>'
        wrong_type = CONTENT_TYPES.replace("wordprocessingml.document.main+xml", "wordprocessingml.template.main+xml")
        no_image_mapping = CONTENT_TYPES.replace('<Default Extension="png" ContentType="image/png"/>', "")
        no_settings_override = CONTENT_TYPES.replace('<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>', "")
        cases = (("_rels/.rels", wrong_root), ("_rels/.rels", external_root),
                 ("word/_rels/document.xml.rels", wrong_settings),
                 ("[Content_Types].xml", wrong_type), ("[Content_Types].xml", no_image_mapping),
                 ("[Content_Types].xml", no_settings_override))
        for index, (member, content) in enumerate(cases):
            with self.subTest(index=index):
                result = audit(document(self.root / f"bad-opc-{index}.docx", extra={member: content}))
                self.assertEqual(result["status"], "FAIL")
                self.assertFalse(result["checks"]["opc_structure"])

    def test_regular_page_field_is_not_an_endnote_citation(self):
        xml = ('<w:document xmlns:w="' + W + '"><w:body>'
               + field("ADDIN EN.CITE " + metadata(), "1")
               + field("PAGE", "1")
               + field("ADDIN EN.REFLIST", "1. An invented bibliography entry.")
               + '</w:body></w:document>').encode()
        result = parse_fields(xml)
        self.assertTrue(result["balanced_field_stack"])
        self.assertEqual(result["ordinary_word_field_codes"], ["PAGE"])
        self.assertEqual(result["main_citation_fields"], 1)
        self.assertEqual(result["reference_list_fields"], 1)
        self.assertEqual(result["record_ids_from_fields"], [7])
        footer = ('<w:ftr xmlns:w="' + W + '">' + field("PAGE \\* MERGEFORMAT", "1") + '</w:ftr>').encode()
        content_types = CONTENT_TYPES.replace("</Types>", '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>')
        relationships = ('<Relationships xmlns="' + R + '">'
                         f'<Relationship Id="rSettings" Type="{OFFICE_REL}settings" Target="settings.xml"/>'
                         f'<Relationship Id="rFooter" Type="{OFFICE_REL}footer" Target="footer1.xml"/>'
                         '</Relationships>')
        packaged = audit(document(self.root / "page-footer.docx", extra={
            "word/footer1.xml": footer,
            "[Content_Types].xml": content_types.encode(),
            "word/_rels/document.xml.rels": relationships.encode(),
        }))
        self.assertEqual(packaged["status"], "PASS")
        self.assertEqual(packaged["ordinary_word_fields"], [{"part": "word/footer1.xml", "code": "PAGE \\* MERGEFORMAT", "result": "1"}])
        self.assertEqual(packaged["fields"]["main_citation_fields"], 1)

    def test_unmatched_field_end_is_not_balanced(self):
        xml = ('<w:document xmlns:w="' + W + '"><w:p><w:r>'
               '<w:fldChar w:fldCharType="end"/></w:r></w:p></w:document>').encode()
        self.assertFalse(parse_fields(xml)["balanced_field_stack"])


if __name__ == "__main__":
    unittest.main()
