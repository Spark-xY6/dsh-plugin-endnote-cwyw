"""Synthetic filesystem tests; no native EndNote or personal libraries are opened."""
import importlib.util
import json
from pathlib import Path
import subprocess
import sys
import stat
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import patch

SCRIPT = Path(__file__).resolve().parents[1] / 'skills/endnote-cwyw/scripts/discover_library.py'
SPEC = importlib.util.spec_from_file_location('discovery', SCRIPT)
discovery = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(discovery)


class DiscoveryTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)

    def pair(self, name='Research'):
        enl = self.root / (name+'.enl')
        enl.parent.mkdir(parents=True, exist_ok=True)
        enl.write_bytes(b'synthetic enl fixture')
        database = enl.with_suffix('.Data') / 'sdb/sdb.eni'
        database.parent.mkdir(parents=True)
        database.write_bytes(b'synthetic path-only fixture; not a database')
        return enl

    def config(self, name):
        file = self.root / 'project.json'
        file.write_text(json.dumps({'schema':'endnote-project/1','canonical_enl':name}), encoding='utf-8')
        return file

    def test_pair_is_discovered_once_and_not_selected(self):
        self.pair('文献 长期库')
        report = discovery.discover([self.root, self.root])
        self.assertEqual(len(report['candidates']), 1)
        self.assertEqual(report['candidates'][0]['state'], 'PATHS_PRESENT')
        self.assertEqual(report['candidates'][0]['content_and_identity'], 'NOT_INSPECTED')
        self.assertFalse(report['selected_new_master'])

    def test_two_copies_require_choice_even_if_one_is_newer(self):
        self.pair('Project'); self.pair('backup/Project')
        self.assertEqual(len(discovery.discover([self.root])['candidates']), 2)

    def test_registered_path_prevents_searching_other_copies(self):
        self.pair('Project'); self.pair('backup/Project')
        report = discovery.discover([self.root], self.config('Project.enl'))
        self.assertEqual(report['status'], 'REGISTERED_PATHS_PRESENT')
        self.assertEqual(report['entries_visited'], 0)
        self.assertEqual(len(report['candidates']), 1)

    def test_stale_registered_path_is_not_replaced(self):
        self.pair('Other')
        report = discovery.discover([self.root], self.config('Missing.enl'))
        self.assertEqual(report['status'], 'REGISTERED_NEEDS_REPAIR')
        self.assertEqual(report['candidates'][0]['name'], 'Missing')

    def test_missing_data_and_orphan_data_are_visible(self):
        (self.root/'Only.enl').write_bytes(b'fixture')
        (self.root/'Orphan.Data').mkdir()
        report = discovery.discover([self.root])
        self.assertEqual(len(report['candidates']), 2)
        self.assertTrue(all(c['state']=='INCOMPLETE_OR_UNAVAILABLE' for c in report['candidates']))

    def test_compressed_library_is_not_a_ready_pair(self):
        (self.root/'Archived.enlx').write_bytes(b'synthetic compressed marker')
        self.assertEqual(discovery.discover([self.root])['candidates'][0]['state'], 'COMPRESSED_LIBRARY')

    def test_entry_budget_reports_incomplete(self):
        for i in range(5): (self.root/f'file{i}.txt').write_text('fixture')
        report = discovery.discover([self.root], max_entries=2)
        self.assertEqual(report['status'], 'SEARCH_INCOMPLETE')
        self.assertEqual(report['entries_visited'], 2)

    def test_depth_budget_reports_incomplete(self):
        self.pair('deep/Project')
        self.assertEqual(discovery.discover([self.root], max_depth=0)['status'], 'SEARCH_INCOMPLETE')

    def test_missing_root_is_not_no_libraries(self):
        self.assertEqual(discovery.discover([self.root/'missing'])['status'], 'SEARCH_INCOMPLETE')

    def test_links_are_skipped(self):
        self.pair()
        with patch.object(discovery, 'is_link', return_value=True):
            report = discovery.discover([self.root])
        self.assertEqual(report['candidates'], [])
        self.assertEqual(report['status'], 'SEARCH_INCOMPLETE')

    def test_invalid_schema_and_drive_root_refused(self):
        file=self.config('Project.enl'); file.write_text('{}')
        with self.assertRaises(ValueError): discovery.discover([], file)
        with self.assertRaises(ValueError): discovery.discover([Path(self.root.anchor)])

    def test_no_scope_and_bad_limits_refused(self):
        with self.assertRaises(ValueError): discovery.discover([])
        with self.assertRaises(ValueError): discovery.discover([self.root], max_entries=0)

    def test_dotdot_drive_root_refused(self):
        with self.assertRaises(ValueError):
            discovery.discover([Path(self.root.anchor)/'bounded'/'..'])

    def test_linked_ancestor_blocks_scan_and_output(self):
        linked=self.root/'linked'
        (linked/'child').mkdir(parents=True)
        with patch.object(discovery, 'is_link', side_effect=lambda p: p == linked):
            report=discovery.discover([linked/'child'])
            self.assertEqual(report['status'], 'SEARCH_INCOMPLETE')
            with self.assertRaises(ValueError): discovery.save_report(linked/'child/receipt.json','{}')
            with self.assertRaises(ValueError): discovery.checked_path(linked/'../receipt.json')

    def test_normalized_output_cannot_write_data_or_code(self):
        for output in [self.root/'unused/../Library.Data/receipt.json', self.root/'unused/../scripts/receipt.json', self.root/'codings/receipt.json', SCRIPT.parents[3]/'receipt.json']:
            with self.assertRaises(ValueError): discovery.save_report(output,'{}')

    def test_linked_database_ancestor_is_not_a_ready_library(self):
        enl=self.pair()
        sdb=enl.with_suffix('.Data')/'sdb'
        with patch.object(discovery, 'is_link', side_effect=lambda p: p == sdb):
            item=discovery.candidate(enl,'test')
        self.assertEqual(item['state'], 'INCOMPLETE_OR_UNAVAILABLE')

    def test_offline_and_recall_flags_block_paths(self):
        for flag in [0x1000,0x40000,0x400000]:
            with patch.object(Path,'lstat',return_value=SimpleNamespace(st_mode=stat.S_IFREG,st_file_attributes=flag)):
                self.assertTrue(discovery.is_link(self.root))

    def test_cli_incomplete_uses_exit_one(self):
        result=subprocess.run([sys.executable,'-B',str(SCRIPT),'--root',str(self.root/'missing')], capture_output=True,text=True,encoding='utf-8')
        self.assertEqual(result.returncode,1)
        self.assertEqual(json.loads(result.stdout)['status'],'SEARCH_INCOMPLETE')

    def test_cli_output_does_not_overwrite(self):
        self.pair('文献 长期库')
        out=self.root/'receipt.json'
        cmd=[sys.executable,'-B',str(SCRIPT),'--root',str(self.root),'--output',str(out)]
        first=subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8')
        self.assertEqual(first.returncode,0,first.stderr)
        before=out.read_bytes()
        second=subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8')
        self.assertEqual(second.returncode,2)
        self.assertEqual(out.read_bytes(),before)


if __name__ == '__main__':
    unittest.main()
