import ast
import inspect
import json
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
import market_report as m


class ArchiveTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.stage = self.root / 'stage'; self.stage.mkdir()
        self.archive = self.root / 'Archive/2026-11-01'; self.archive.parent.mkdir()
        for relative in m.ARCHIVE_PAYLOAD_PATHS:
            p=self.stage/relative;p.parent.mkdir(parents=True,exist_ok=True);p.write_bytes(relative.encode())
        self.entries=m.archive_plan(self.stage);self.context={}

    def finalize(self):
        m.finalize_archive(self.stage,self.archive,self.entries,'transaction-test',self.context)

    def test_exact_25_payload_allowlist(self):
        self.assertEqual(len(m.ARCHIVE_PAYLOAD_PATHS),25)
        self.assertEqual(m.ARCHIVE_PAYLOAD_PATHS-m.MONTHLY_OUTPUT_PATHS,
          {'source_exports/MRED MLS Active Pending Data.xlsx','source_exports/MRED Closed Data - Past 12 Mths.xlsx'})
        self.assertNotIn('archive_manifest.json',m.ARCHIVE_PAYLOAD_PATHS)

    def test_direct_creation_complete_manifest_hashes_permissions(self):
        with patch.object(Path,'rename',side_effect=AssertionError('Directory rename forbidden')):
            self.finalize()
        marker=m.validate_completed_archive(self.archive)
        self.assertEqual(marker['status'],'complete')
        self.assertEqual(len(marker['files']),25)
        for entry in marker['files']:
            target=self.archive/entry['path']
            self.assertEqual(target.read_bytes(),(self.stage/entry['path']).read_bytes())
            m.verify_inherited_permissions(target)
        m.verify_inherited_permissions(self.archive)

    def test_directory_permission_failure_precedes_payloads(self):
        original=m.verify_inherited_permissions
        def fail(path):
            if path==self.archive:raise m.ReportError('directory access denied')
            original(path)
        with patch.object(m,'verify_inherited_permissions',side_effect=fail):
            with self.assertRaisesRegex(m.ReportError,'directory access'):self.finalize()
        self.assertEqual(list(self.archive.iterdir()),[])
        m.cleanup_incomplete_archive(self.context)
        self.assertFalse(self.archive.exists())

    def test_unexpected_staging_file_rejected(self):
        (self.stage/'extra').write_text('bad')
        with self.assertRaisesRegex(m.ReportError,'allowlist'):m.archive_plan(self.stage)

    def test_missing_staging_file_rejected(self):
        (self.stage/'run_info.json').unlink()
        with self.assertRaisesRegex(m.ReportError,'allowlist'):m.archive_plan(self.stage)

    def test_staging_change_during_install_rejected(self):
        (self.stage/'run_info.json').write_text('changed')
        with self.assertRaisesRegex(m.ReportError,'staging changed'):self.finalize()
        self.assertEqual(json.loads((self.archive/'archive_manifest.json').read_text())['status'],'incomplete')
        m.cleanup_incomplete_archive(self.context)
        self.assertFalse(self.archive.exists())

    def test_payload_permission_failure_safe_cleanup(self):
        original=m.verify_inherited_permissions
        def fail(path):
            if path==self.archive/'run_info.json':raise m.ReportError('payload access denied')
            original(path)
        with patch.object(m,'verify_inherited_permissions',side_effect=fail):
            with self.assertRaisesRegex(m.ReportError,'payload access'):self.finalize()
        m.cleanup_incomplete_archive(self.context)
        self.assertFalse(self.archive.exists())

    def test_partial_copy_unknown_bytes_retained(self):
        def fail(reader,writer):
            writer.write(b'partial');raise OSError('copy interrupted')
        with patch.object(m.shutil,'copyfileobj',side_effect=fail):
            with self.assertRaises(OSError):self.finalize()
        with self.assertRaisesRegex(m.ReportError,'Unproven'):m.cleanup_incomplete_archive(self.context)
        self.assertTrue(self.archive.exists())
        with self.assertRaisesRegex(m.ReportError,'incomplete'):m.validate_completed_archive(self.archive)

    def test_unexpected_object_prevents_cleanup(self):
        with patch.object(m,'archive_marker',side_effect=OSError('marker failed')):
            with self.assertRaises(OSError):self.finalize()
        (self.archive/'foreign').write_text('keep')
        with self.assertRaisesRegex(m.ReportError,'Unproven'):m.cleanup_incomplete_archive(self.context)
        self.assertEqual((self.archive/'foreign').read_text(),'keep')

    def test_changed_owned_file_prevents_cleanup(self):
        original=m.verify_inherited_permissions
        def fail(path):
            if path==self.archive/'run_info.json':raise m.ReportError('fail')
            original(path)
        with patch.object(m,'verify_inherited_permissions',side_effect=fail):
            with self.assertRaises(m.ReportError):self.finalize()
        (self.archive/'run_info.json').write_bytes(b'external edit')
        with self.assertRaisesRegex(m.ReportError,'changed'):m.cleanup_incomplete_archive(self.context)

    def test_preexisting_archive_never_touched(self):
        self.archive.mkdir();p=self.archive/'sentinel';p.write_text('keep')
        with self.assertRaises(FileExistsError):self.finalize()
        m.cleanup_incomplete_archive(self.context)
        self.assertEqual(p.read_text(),'keep')

    def test_completed_archive_never_automatically_deleted(self):
        self.finalize()
        with self.assertRaisesRegex(m.ReportError,'Completed archive retained'):m.cleanup_incomplete_archive(self.context)
        m.validate_completed_archive(self.archive)

    def test_corrupted_completed_file_rejected(self):
        self.finalize();(self.archive/'run_info.json').write_bytes(b'corrupt')
        with self.assertRaisesRegex(m.ReportError,'hash mismatch'):m.validate_completed_archive(self.archive)

    def test_unexpected_completed_file_rejected(self):
        self.finalize();(self.archive/'extra').write_text('bad')
        with self.assertRaisesRegex(m.ReportError,'allowlist'):m.validate_completed_archive(self.archive)

    def test_missing_marker_and_incomplete_marker_rejected(self):
        self.archive.mkdir()
        with self.assertRaisesRegex(m.ReportError,'manifest missing'):m.validate_completed_archive(self.archive)
        (self.archive/'archive_manifest.json').write_text(json.dumps({'version':1,'transaction_id':'test','report_date':'2026-11-01','status':'incomplete','files':self.entries}))
        with self.assertRaisesRegex(m.ReportError,'incomplete'):m.validate_completed_archive(self.archive)
        with self.assertRaisesRegex(m.ReportError,'incomplete'):m.import_archive_history(self.archive)

    def test_legacy_exception_exact_project_archive_path_only(self):
        legacy=self.root/'Archive/2026-10-01';legacy.mkdir()
        for rel in m.ARCHIVE_PAYLOAD_PATHS:
            target=legacy/rel;target.parent.mkdir(parents=True,exist_ok=True);target.write_bytes(b'legacy')
        metadata={'report_date':'2026-10-01','original_list_price_validation':{'field':'Orig List Pr','unusable_records':[],'fallback_used':False},
          'sources':[{'file':Path(rel).name,'sha256':m.file_hash(legacy/rel)} for rel in m.ARCHIVE_SOURCE_PATHS],
          'settings':{'communities':[{'slug':slug} for slug in m.MONTHLY_SLUGS]}}
        (legacy/'run_info.json').write_text(json.dumps(metadata))
        with patch.object(m,'BASE',self.root):
            self.assertEqual(m.validate_completed_archive(legacy)['status'],'legacy-approved')
            elsewhere=self.root/'Other/2026-10-01';elsewhere.mkdir(parents=True)
            with self.assertRaisesRegex(m.ReportError,'manifest missing'):m.validate_completed_archive(elsewhere)
            self.archive.mkdir()
            with self.assertRaisesRegex(m.ReportError,'manifest missing'):m.validate_completed_archive(self.archive)
        with self.assertRaisesRegex(m.ReportError,'manifest missing'):m.validate_completed_archive(legacy)

    def transaction_fixture(self):
        output=self.root/'Output';reports=self.root/'reports';reports.mkdir()
        for rel in m.MONTHLY_OUTPUT_PATHS:
            old=output/rel;new=reports/rel
            old.parent.mkdir(parents=True,exist_ok=True);new.parent.mkdir(parents=True,exist_ok=True)
            old.write_bytes(b'old');new.write_bytes((self.stage/rel).read_bytes())
        return output,reports

    def test_history_only_after_complete_archive(self):
        output,reports=self.transaction_fixture()
        def history(*args):
            self.assertEqual(m.validate_completed_archive(self.archive)['status'],'complete')
        with patch.object(m,'commit_history',side_effect=history) as commit:
            m.publish_reports(reports,self.stage,output,self.archive,self.root/'history-stage')
        commit.assert_called_once()

    def test_archive_failure_rolls_back_output_and_never_commits_history(self):
        output,reports=self.transaction_fixture()
        with patch.object(m,'finalize_archive',side_effect=OSError('archive failed')),patch.object(m,'commit_history') as commit:
            with self.assertRaises(OSError):m.publish_reports(reports,self.stage,output,self.archive,self.root/'history-stage')
        commit.assert_not_called()
        for rel in m.MONTHLY_OUTPUT_PATHS:self.assertEqual((output/rel).read_bytes(),b'old')

    def test_interrupted_archive_blocks_new_run(self):
        output,reports=self.transaction_fixture()
        with patch.object(m,'archive_marker',side_effect=KeyboardInterrupt):
            with self.assertRaises(KeyboardInterrupt):m.publish_reports(reports,self.stage,output,self.archive)
        with self.assertRaisesRegex(m.ReportError,'Unresolved'):m.check_monthly_transactions(self.root/'Archive/_previous_output')
        with self.assertRaisesRegex(m.ReportError,'already exists'):m.publish_reports(reports,self.stage,output,self.archive)

    def test_monthly_production_has_no_directory_rename_or_move(self):
        tree=ast.parse(inspect.getsource(m))
        calls=[n for n in ast.walk(tree) if isinstance(n,ast.Call) and isinstance(n.func,ast.Attribute) and n.func.attr in ('rename','move')]
        self.assertEqual(calls,[])
        output,reports=self.transaction_fixture()
        original=Path.replace
        def file_replace(path,target):
            self.assertFalse(path.is_dir());self.assertFalse(Path(target).is_dir())
            return original(path,target)
        with patch.object(Path,'rename',side_effect=AssertionError('rename forbidden')),patch.object(Path,'replace',file_replace):
            m.publish_reports(reports,self.stage,output,self.archive)
