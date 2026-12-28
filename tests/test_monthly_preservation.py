import json
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
import market_report as m


class PreservationTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.output = self.root / 'Output'
        self.stage = self.root / 'stage'
        self.archive_stage = self.root / 'archive-stage'
        self.archive = self.root / 'Archive/2026-11-01'
        self.previous = self.root / 'Archive/_previous_output'
        self.archive.parent.mkdir()
        self.archive_stage.mkdir()
        self.original = {}
        for relative in sorted(m.MONTHLY_OUTPUT_PATHS):
            old, new = self.output / relative, self.stage / relative
            old.parent.mkdir(parents=True, exist_ok=True)
            new.parent.mkdir(parents=True, exist_ok=True)
            old.write_bytes(('old:' + relative).encode())
            new.write_bytes(('new:' + relative).encode())
            self.original[relative] = old.read_bytes()
        import shutil
        shutil.copytree(self.stage, self.archive_stage, dirs_exist_ok=True)
        (self.archive_stage / 'source_exports').mkdir()
        for relative in m.ARCHIVE_SOURCE_PATHS:
            (self.archive_stage / relative).write_bytes(b'source fixture')

    def run_transaction(self, **kwargs):
        m.publish_reports(self.stage, self.archive_stage, self.output, self.archive, **kwargs)

    def unchanged(self):
        self.assertEqual(self.original, {p: (self.output / p).read_bytes() for p in self.original})

    def snapshots(self):
        return list(self.previous.glob('preserved_*'))

    def test_exact_23_paths(self):
        slugs = {'carillon','carillon-club','shorewood-glen','carillon-lakes','grand-haven',
                 'lincoln-prairie','lago-vista','teerling-lakes-landings','liberty-green','ashwood-crossing'}
        expected = {'market_summary.xlsx','listing_review.csv','run_info.json'}
        expected |= {folder + '/' + slug + '.json' for folder in ('communities','audit/communities') for slug in slugs}
        self.assertEqual(m.MONTHLY_OUTPUT_PATHS, expected)
        self.assertEqual(len(expected), 23)

    def test_snapshot_manifest_and_hashes(self):
        snapshot, manifest = m.verified_snapshot(self.output, self.previous)
        self.assertEqual(len(manifest['files']), 23)
        self.assertEqual(manifest['absent'], [])
        for entry in manifest['files']:
            self.assertEqual((snapshot / entry['path']).read_bytes(), self.original[entry['path']])
            self.assertEqual(m.file_hash(snapshot / entry['path']), entry['sha256'])
            self.assertEqual((snapshot / entry['path']).stat().st_size, entry['size'])
        self.assertEqual(json.loads((snapshot / 'preservation_manifest.json').read_text()), manifest)
        self.unchanged()

    def test_absent_audits_recorded(self):
        missing = 'audit/communities/liberty-green.json'
        (self.output / missing).unlink()
        snapshot, manifest = m.verified_snapshot(self.output, self.previous)
        self.assertEqual(manifest['absent'], [missing])
        self.assertFalse((snapshot / missing).exists())

    def test_recovery_and_unrelated_never_opened(self):
        protected = self.output / 'communities/carillon-old.json'
        unrelated = self.output / 'unrelated.txt'
        protected.write_text('untouched'); unrelated.write_text('untouched')
        original_open = Path.open
        def guarded(path, *args, **kwargs):
            if path in (protected, unrelated):
                raise AssertionError('Protected content accessed')
            return original_open(path, *args, **kwargs)
        with patch.object(Path, 'open', guarded):
            self.run_transaction()
        self.assertEqual(protected.read_text(), 'untouched')
        self.assertEqual(unrelated.read_text(), 'untouched')
        self.assertFalse((self.snapshots()[0] / 'communities/carillon-old.json').exists())

    def test_extra_staged_file_blocks(self):
        (self.stage / 'unexpected.txt').write_text('bad')
        with self.assertRaises(m.ReportError): self.run_transaction()
        self.unchanged()
        self.assertFalse(self.previous.exists())

    def test_copy_failure_before_writes(self):
        with patch.object(m.shutil, 'copyfileobj', side_effect=OSError('copy failed')):
            with self.assertRaises(OSError): self.run_transaction()
        self.unchanged()
        self.assertEqual(json.loads((self.snapshots()[0] / 'transaction.json').read_text())['status'], 'snapshot_failed')

    def test_hash_failure_before_writes(self):
        original = m.file_hash
        def corrupt(path):
            return 'bad' if self.previous in path.parents and path.suffix != '.json' else original(path)
        with patch.object(m, 'file_hash', side_effect=corrupt):
            with self.assertRaisesRegex(m.ReportError, 'hash mismatch'): self.run_transaction()
        self.unchanged()

    def test_source_change_blocks_before_install(self):
        original = m.verify_snapshot
        target = self.output / 'run_info.json'
        def changed(snapshot, manifest):
            original(snapshot, manifest)
            target.write_bytes(b'concurrent external edit')
        with patch.object(m, 'verify_snapshot', side_effect=changed), patch.object(m, 'install_monthly_file') as install:
            with self.assertRaisesRegex(m.ReportError, 'changed during preservation'): self.run_transaction()
            install.assert_not_called()
        self.assertEqual(target.read_bytes(), b'concurrent external edit')

    def test_success_installs_and_never_renames_output(self):
        rename, replace = Path.rename, Path.replace
        def guard_rename(path, target):
            self.assertNotEqual(path, self.output); self.assertNotEqual(Path(target), self.output)
            return rename(path, target)
        def guard_replace(path, target):
            self.assertNotEqual(path, self.output); self.assertNotEqual(Path(target), self.output)
            return replace(path, target)
        with patch.object(Path, 'rename', guard_rename), patch.object(Path, 'replace', guard_replace): self.run_transaction()
        for relative in m.MONTHLY_OUTPUT_PATHS:
            self.assertEqual((self.output / relative).read_bytes(), (self.stage / relative).read_bytes())
        self.assertEqual(json.loads((self.snapshots()[0] / 'transaction.json').read_text())['status'], 'complete')

    def test_partial_install_restores_and_retains_snapshot(self):
        install = m.install_monthly_file
        calls = 0
        def fail(source, target):
            nonlocal calls
            calls += 1
            if calls == 4: raise OSError('install failed')
            return install(source, target)
        with patch.object(m, 'install_monthly_file', side_effect=fail):
            with self.assertRaises(OSError): self.run_transaction()
        self.unchanged()
        snapshot = self.snapshots()[0]
        m.verify_snapshot(snapshot, json.loads((snapshot / 'preservation_manifest.json').read_text()))
        self.assertEqual(json.loads((snapshot / 'transaction.json').read_text())['status'], 'restored')

    def test_rollback_removes_only_new_managed_files(self):
        missing = 'audit/communities/ashwood-crossing.json'
        (self.output / missing).unlink(); del self.original[missing]
        sentinel = self.output / 'keep.txt'; sentinel.write_text('keep')
        with patch.object(m, 'commit_history', side_effect=OSError('history locked')):
            with self.assertRaisesRegex(m.ReportError, 'Completed archive retained'): self.run_transaction(history_stage=self.root / 'history-stage')
        self.unchanged(); self.assertFalse((self.output / missing).exists())
        self.assertEqual(sentinel.read_text(), 'keep'); self.assertTrue(self.archive.exists())
        with self.assertRaisesRegex(m.ReportError, 'Unresolved'): m.check_monthly_transactions(self.previous)

    def test_restoration_verification_detects_wrong_bytes(self):
        install = m.install_monthly_file
        def bad_restore(source, target):
            if self.previous in source.parents:
                target.write_bytes(b'bad restoration')
            else: install(source, target)
        with patch.object(m, 'install_monthly_file', side_effect=bad_restore), patch.object(m, 'commit_history', side_effect=OSError('history locked')):
            with self.assertRaisesRegex(m.ReportError, 'Recovery requires review'):
                self.run_transaction(history_stage=self.root / 'history-stage')
        with self.assertRaisesRegex(m.ReportError, 'Unresolved'): m.check_monthly_transactions(self.previous)

    def test_corrupt_snapshot_refuses_restoration(self):
        snapshot, manifest = m.verified_snapshot(self.output, self.previous)
        (snapshot / 'run_info.json').write_text('corrupt')
        with self.assertRaisesRegex(m.ReportError, 'hash mismatch'):
            m.restore_monthly_output(self.output, snapshot, manifest, ['run_info.json'])
        self.unchanged()

    def test_interrupted_transaction_blocks(self):
        snapshot, _ = m.verified_snapshot(self.output, self.previous)
        with self.assertRaisesRegex(m.ReportError, 'Unresolved'): self.run_transaction()
        self.unchanged(); self.assertTrue(snapshot.exists())

    def test_prior_archive_preserved(self):
        prior = self.archive.parent / '2026-10-01';prior.mkdir()
        file = prior / 'keep.txt';file.write_text('historical')
        self.run_transaction()
        self.assertEqual(file.read_text(), 'historical')

    def test_duplicate_archive_blocks_before_snapshot(self):
        self.archive.mkdir()
        with self.assertRaisesRegex(m.ReportError, 'already exists'): self.run_transaction()
        self.unchanged();self.assertFalse(self.previous.exists())

    def test_inheritance_failure_before_production_writes(self):
        with patch.object(m, 'verify_inherited_permissions', side_effect=m.ReportError('inheritance mismatch')):
            with self.assertRaisesRegex(m.ReportError, 'inheritance'): self.run_transaction()
        self.unchanged()

    def test_snapshot_objects_inherit_without_acl_mutation(self):
        snapshot, _ = m.verified_snapshot(self.output, self.previous)
        # Native Windows inspection is exercised on Windows; no ACL setters are used.
        for p in [snapshot, *snapshot.rglob('*')]: m.verify_inherited_permissions(p)
        self.unchanged()

    def test_manifest_path_escape_rejected(self):
        snapshot, manifest = m.verified_snapshot(self.output, self.previous)
        manifest['files'][0]['path'] = '../escape'
        with self.assertRaisesRegex(m.ReportError, 'allowlist'): m.verify_snapshot(snapshot, manifest)

    def test_history_concurrency_failure_restores_output(self):
        history = self.archive.parent / 'market_history.xlsx';history.write_bytes(b'external update')
        staged = self.root / 'history-stage';staged.write_bytes(b'new history')
        with self.assertRaisesRegex(m.ReportError, 'History changed'):
            self.run_transaction(history_stage=staged, history_hash='old hash')
        self.unchanged();self.assertEqual(history.read_bytes(), b'external update')

    def test_completion_journal_failure_does_not_undo_committed_history(self):
        write = m.transaction_json
        def fail(path, data):
            if data.get('status') == 'complete': raise OSError('receipt locked')
            write(path, data)
        with patch.object(m, 'transaction_json', side_effect=fail):
            with self.assertRaisesRegex(m.ReportError, 'History committed'): self.run_transaction()
        self.assertTrue(self.archive.exists())
        with self.assertRaisesRegex(m.ReportError, 'Unresolved'): m.check_monthly_transactions(self.previous)

    def test_snapshot_without_journal_blocks(self):
        folder = self.previous / 'preserved_20261101_123000_123456_abcdef12'
        folder.mkdir(parents=True)
        with self.assertRaisesRegex(m.ReportError, 'without journal'): self.run_transaction()
        self.unchanged()

    def test_absent_path_appearing_during_snapshot_blocks(self):
        missing = self.output / 'audit/communities/liberty-green.json'
        missing.unlink()
        verify = m.verify_snapshot
        def appeared(snapshot, manifest):
            verify(snapshot, manifest)
            missing.write_bytes(b'external addition')
        with patch.object(m, 'verify_snapshot', side_effect=appeared), patch.object(m, 'install_monthly_file') as install:
            with self.assertRaisesRegex(m.ReportError, 'appeared during preservation'): self.run_transaction()
            install.assert_not_called()

    def test_creation_failure_before_output_changes(self):
        mkdir = Path.mkdir
        def fail(path, *args, **kwargs):
            if path == self.previous: raise PermissionError('creation denied')
            return mkdir(path, *args, **kwargs)
        with patch.object(Path, 'mkdir', fail):
            with self.assertRaises(PermissionError): self.run_transaction()
        self.unchanged()

    def test_restore_skips_correct_bytes_but_checks_permissions(self):
        snapshot, manifest = m.verified_snapshot(self.output, self.previous)
        with patch.object(m, 'install_monthly_file') as install, patch.object(m, 'verify_inherited_permissions', wraps=m.verify_inherited_permissions) as access:
            m.restore_monthly_output(self.output, snapshot, manifest, sorted(m.MONTHLY_OUTPUT_PATHS))
            install.assert_not_called()
            for relative in m.MONTHLY_OUTPUT_PATHS:
                self.assertIn(unittest.mock.call(self.output / relative), access.call_args_list)
        self.unchanged()

    def test_restore_checks_unattempted_paths_and_absence(self):
        absent = 'audit/communities/liberty-green.json'
        (self.output / absent).unlink()
        snapshot, manifest = m.verified_snapshot(self.output, self.previous)
        (self.output / absent).write_bytes(b'outside change')
        with self.assertRaisesRegex(m.ReportError, 'appeared during preservation'):
            m.restore_monthly_output(self.output, snapshot, manifest, [])

    def test_restore_checks_access_even_when_bytes_match(self):
        snapshot, manifest = m.verified_snapshot(self.output, self.previous)
        with patch.object(m, 'verify_inherited_permissions', side_effect=m.ReportError('Insufficient effective read access')):
            with self.assertRaisesRegex(m.ReportError, 'effective read'):
                m.restore_monthly_output(self.output, snapshot, manifest, ['run_info.json'])
        self.unchanged()

    def test_final_file_access_checked_after_replacement(self):
        source, target = self.stage / 'run_info.json', self.output / 'run_info.json'
        calls = []
        def verify(path):
            calls.append(path)
            if path == target:
                self.assertEqual(target.read_bytes(), source.read_bytes())
                raise m.ReportError('final access denied')
        with patch.object(m, 'verify_inherited_permissions', side_effect=verify):
            with self.assertRaisesRegex(m.ReportError, 'final access denied'):
                m.install_monthly_file(source, target)
        self.assertEqual(calls[-1], target)
        self.assertEqual(len(calls), 2)


class InheritanceSemanticsTests(unittest.TestCase):
    def ace(self, flags=3, mask=0x1f01ff, sid='S-1-5-21-1001', kind=0):
        return dict(flags=flags, mask=mask, sid=sid, type=kind)

    def descriptor(self, aces, protected=False, access=None):
        return dict(aces=aces, protected=protected, owner='S-1-5-21-1001',
                    group='S-1-5-21-513', access=access or {'read': True, 'modify': True})

    def check(self, parent, child, directory=False):
        m.semantic_inheritance(self.descriptor(parent), self.descriptor(child), directory, Path('fixture'))

    def test_duplicate_explicit_and_inherited_parent_grants_consolidate(self):
        self.check([self.ace(), self.ace(flags=19)], [self.ace(flags=16)])

    def test_reordered_equivalent_aces(self):
        a=self.ace(); b=self.ace(sid='S-1-5-18')
        self.check([a,b], [dict(b,flags=16),dict(a,flags=16)])

    def test_file_ignores_container_only_parent_deny(self):
        self.check([self.ace(),self.ace(flags=2,mask=64,kind=1,sid='S-1-1-0')], [self.ace(flags=16)])

    def test_directory_inherits_object_only_as_inherit_only(self):
        self.check([self.ace(flags=1)], [self.ace(flags=25)], True)

    def test_directory_container_inherit_applies_to_directory(self):
        self.check([self.ace(flags=11)], [self.ace(flags=19)], True)

    def test_no_propagate_directory_rights_do_not_propagate_again(self):
        self.check([self.ace(flags=7)], [self.ace(flags=16)], True)

    def test_creator_owner_file_resolves_to_child_owner(self):
        self.check([self.ace(sid='S-1-3-0')], [self.ace(flags=16)])

    def test_creator_owner_directory_effective_and_propagation_split(self):
        self.check([self.ace(sid='S-1-3-0')],
                   [self.ace(flags=16),self.ace(flags=27,sid='S-1-3-0')],True)

    def test_generic_rights_map_to_specific(self):
        self.check([self.ace(mask=0x10000000)], [self.ace(flags=16,mask=0x1f01ff)])

    def test_split_masks_are_semantically_equivalent(self):
        self.check([self.ace(mask=3)], [self.ace(flags=16,mask=1),self.ace(flags=16,mask=2)])

    def test_missing_grants_report_sid_and_mask(self):
        with self.assertRaisesRegex(m.ReportError, 'Allow SID=.*missing=0x2'):
            self.check([self.ace(mask=3)], [self.ace(flags=16,mask=1)])

    def test_unexpected_inherited_grant_rejected(self):
        with self.assertRaisesRegex(m.ReportError, 'unexpected=0x2'):
            self.check([self.ace(mask=1)], [self.ace(flags=16,mask=3)])

    def test_allow_deny_not_interchangeable(self):
        with self.assertRaisesRegex(m.ReportError, 'Deny'):
            self.check([self.ace()], [self.ace(flags=16,kind=1)])

    def test_disabled_inheritance_rejected(self):
        with self.assertRaisesRegex(m.ReportError, 'Inheritance disabled'):
            m.semantic_inheritance(self.descriptor([self.ace()]),self.descriptor([self.ace(flags=16)],True),False,Path('fixture'))

    def test_explicit_child_grant_rejected_even_if_same_rights(self):
        with self.assertRaisesRegex(m.ReportError, 'Unexpected explicit child ACE'):
            self.check([self.ace()], [self.ace(flags=0)])

    def test_effective_deny_stops_verification(self):
        with tempfile.TemporaryDirectory() as directory:
            path=Path(directory)/'fixture';path.write_text('data')
            parent=self.descriptor([self.ace(), self.ace(kind=1,mask=1)])
            child=self.descriptor([self.ace(flags=16),self.ace(flags=16,kind=1,mask=1)], access={'read':False,'modify':False})
            with patch.object(m, 'windows_security', side_effect=[child,parent]), patch.object(m.os, 'name', 'nt'):
                with self.assertRaisesRegex(m.ReportError, 'Insufficient effective read access'):
                    m.verify_inherited_permissions(path)

    def test_insufficient_modify_stops_verification(self):
        with tempfile.TemporaryDirectory() as directory:
            path=Path(directory)/'fixture';path.write_text('data')
            parent=self.descriptor([self.ace()]);child=self.descriptor([self.ace(flags=16)],access={'read':True,'modify':False})
            with patch.object(m, 'windows_security', side_effect=[child,parent]), patch.object(m.os, 'name', 'nt'):
                with self.assertRaisesRegex(m.ReportError, 'Insufficient effective modify'):
                    m.verify_inherited_permissions(path)

    def test_unreadable_or_null_descriptor_fail_closed(self):
        for reason in ('Unreadable security descriptor','Missing/null DACL'):
            with self.subTest(reason=reason), patch.object(m, 'windows_security', side_effect=m.ReportError(reason)), patch.object(m.os, 'name', 'nt'):
                with self.assertRaisesRegex(m.ReportError, reason):
                    m.verify_inherited_permissions(Path('fixture'))

    def test_read_open_failure_is_distinct(self):
        with tempfile.TemporaryDirectory() as directory:
            path=Path(directory)/'fixture';path.write_text('data')
            parent=self.descriptor([self.ace()]);child=self.descriptor([self.ace(flags=16)])
            with patch.object(m, 'windows_security', side_effect=[child,parent]), patch.object(Path, 'open', side_effect=PermissionError('locked')), patch.object(m.os, 'name', 'nt'):
                with self.assertRaisesRegex(m.ReportError, 'Read-only open denied'):
                    m.verify_inherited_permissions(path)
