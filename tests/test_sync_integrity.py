"""Shared sync_candidate integrity regressions on synthetic SQLite libraries.

No Word, EndNote, network or user library is touched: the native importer is a
test double that edits only the candidate copy, exactly where real corruption
would otherwise be silently accepted.
"""
from contextlib import closing, nullcontext
import json
from pathlib import Path
import sqlite3
import sys
import tempfile
import unittest
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "skills/cite-from-pdfs/scripts"))
sys.path.insert(0, str(ROOT / "skills/endnote-cwyw/scripts"))
import sync_to_endnote as sync
from test_handoff import create_library

NEW_TITLE = "A new synthetic paper for raw protection"
NEW_DOI = "10.5555/new-raw-protection"


def item():
    return {
        "pdf_id": "ref-new", "title": NEW_TITLE, "authors": ["New, C"],
        "first_author_family": "New", "year": "2026", "doi": NEW_DOI,
        "pmid": "", "journal": "Synthetic Journal", "volume": "1", "issue": "1",
        "pages": "1-2", "abstract": "Synthetic abstract.",
    }


class SharedSyncIntegrityTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name).resolve()
        self.enl = create_library(self.root)
        database = self.enl.with_suffix(".Data") / "sdb/sdb.eni"
        with closing(sqlite3.connect(database)) as connection, connection:
            # A Trash row with no group or attachment link: invisible to the
            # active-record and attachment checks, but never disposable.
            connection.execute("INSERT INTO refs VALUES (90,'Trash, T','2020','Trashed synthetic paper','10.5555/trash',1,'original trash')")
        self.closed = patch.object(sync, "require_closed_endnote")
        self.closed.start()
        self.addCleanup(self.closed.stop)

    def run_case(self, mutation, *, restore_as_new=False):
        candidate = self.root / "candidate"
        work = self.root / "audit"
        work.mkdir()

        def fake_import(candidate_enl, enw, timeout, *, frozen_delta):
            database = candidate_enl.with_suffix(".Data") / "sdb/sdb.eni"
            with closing(sqlite3.connect(database)) as connection, connection:
                if restore_as_new:
                    connection.execute("UPDATE refs SET trash_state=0, title=?, author='New, C', year='2026', electronic_resource_number=? WHERE id=90",
                                       (NEW_TITLE, NEW_DOI))
                else:
                    connection.execute("INSERT INTO refs VALUES (3,'New, C','2026',?,?,0,'')", (NEW_TITLE, NEW_DOI))
                    if mutation == "trash_notes":
                        connection.execute("UPDATE refs SET notes='tampered trash' WHERE id=90")
                    elif mutation == "trash_delete":
                        connection.execute("DELETE FROM refs WHERE id=90")
            return {"cleanly_closed": True, "method": "synthetic-double"}

        with patch.object(sync, "run_endnote_import", side_effect=fake_import):
            return sync.sync_candidate(self.enl, candidate, [item()], work)

    def test_clean_native_import_still_passes_shared_checks(self):
        result = self.run_case(None)
        self.assertEqual(result["status"], "PASS")
        self.assertEqual(result["new_record_ids"], [3])
        self.assertEqual(result["before_active_count"], 2)
        self.assertEqual(result["after_active_count"], 3)
        self.assertEqual(result["delta_enw_sha256"], sync.sha256_file(Path(result["delta_enw_path"])).casefold())
        self.assertEqual(result["before_snapshot_sha256"], sync.sha256_file(self.enl.with_suffix(".Data") / "sdb/sdb.eni"))

    def test_trash_notes_change_is_rejected_by_shared_path(self):
        with self.assertRaisesRegex(RuntimeError, "raw record #90"):
            self.run_case("trash_notes")

    def test_unlinked_trash_delete_is_rejected_by_shared_path(self):
        with self.assertRaisesRegex(RuntimeError, "raw record #90|unexpected active/Trash"):
            self.run_case("trash_delete")

    def test_restored_trash_cannot_masquerade_as_a_new_record(self):
        with self.assertRaisesRegex(RuntimeError, "raw record #90|unexpected active/Trash"):
            self.run_case(None, restore_as_new=True)

    def test_enw_tampering_inside_native_call_is_detected(self):
        candidate = self.root / "candidate"
        work = self.root / "audit"
        work.mkdir()

        def tamper(candidate_enl, enw, timeout, *, frozen_delta):
            enw.write_bytes(b"tampered native input")
            return {"cleanly_closed": True, "method": "synthetic-double"}

        # Bypass only the OS lease so the post-read hash check itself is tested.
        with patch.object(sync, "import_file_read_lease", lambda path: nullcontext()), \
             patch.object(sync, "run_endnote_import", side_effect=tamper):
            with self.assertRaisesRegex(RuntimeError, "Delta ENW changed during native import"):
                sync.sync_candidate(self.enl, candidate, [item()], work)

    @unittest.skipUnless(sync.os.name == "nt", "Windows read-share lease")
    def test_windows_lease_denies_write_and_delete_sharing(self):
        enw = self.root / "frozen.enw"
        enw.write_bytes(b"frozen")
        with sync.import_file_read_lease(enw):
            with self.assertRaises(PermissionError):
                enw.write_bytes(b"tampered")
            with self.assertRaises(PermissionError):
                enw.unlink()
        self.assertEqual(enw.read_bytes(), b"frozen")


if __name__ == "__main__":
    unittest.main()
