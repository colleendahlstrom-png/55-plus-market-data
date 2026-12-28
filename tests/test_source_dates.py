from datetime import date
import json
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

import market_report as engine
import github_publisher as publisher
import inventory_update


class SourceDateTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        from test_market_report import ReportingTests
        helper = ReportingTests()
        helper.setUp()
        self.settings = helper.settings
        self.inputs = helper.make_exports(self.root)
        self.config = self.root / 'settings.json'
        self.config.write_text(json.dumps(self.settings))
        self.output, self.metadata = engine.run(self.inputs, self.root / 'Output', self.config,
                                               date(2026, 10, 1), inventory_date=date(2026, 10, 1))

    def public(self):
        return {p.name: json.loads(p.read_text()) for p in (self.output / 'communities').glob('*.json')}

    def test_daily_updates_date_preserves_all_other_fields_and_protected_files(self):
        before = self.public()
        files = [p for folder in ('Input', 'Archive', 'Output') for p in (self.root / folder).rglob('*')
                 if p.is_file() and p.parent != self.output / 'communities']
        hashes = {p: engine.file_hash(p) for p in files}
        real_load = engine.load_rows
        def inventory_only(path, columns):
            self.assertEqual(path.name, self.settings['input_files']['inventory'])
            return real_load(path, columns)
        with patch.object(engine, 'load_rows', side_effect=inventory_only), \
             patch.object(publisher, 'GitHubCLI', side_effect=AssertionError('No GitHub access')):
            inventory_update.run_inventory_update(self.root, date(2026, 10, 6))
        for name, row in self.public().items():
            self.assertEqual(len(row), 23)
            self.assertEqual(row['inventory_updated'], '2026-10-06')
            self.assertEqual(row['closed_sales_through'], '2026-09-30')
            self.assertEqual({k: v for k, v in row.items() if k != 'inventory_updated'},
                             {k: v for k, v in before[name].items() if k != 'inventory_updated'})
        self.assertEqual(hashes, {p: engine.file_hash(p) for p in files})

    def test_daily_ract_updates_active_metrics_and_preserves_pending_and_sold(self):
        before = self.public()
        from test_market_report import ReportingTests
        helper = ReportingTests()
        rows = [dict(helper.row('active', status='ACTV'), list_price=200000, dom=10),
                dict(helper.row('reactivated', status='RACT'), list_price=600000, dom=50),
                helper.row('pending', status='HC72')]
        with patch.object(engine, 'load_rows', return_value=(rows, [])):
            inventory_update.run_inventory_update(self.root, date(2026, 11, 3))
        for name, row in self.public().items():
            expected = dict(before[name])
            expected.update(active_listings=0, median_active_list_price=None,
                            average_active_dom=None, pending_contingent_fin_listings=0,
                            inventory_updated='2026-11-03')
            if name == 'carillon.json':
                expected.update(active_listings=2, median_active_list_price=400000,
                                average_active_dom=30, pending_contingent_fin_listings=1)
            self.assertEqual(row, expected)

    def test_daily_hs72_changes_pending_only(self):
        self.check_daily_contingency('HS72')

    def test_daily_hc72_changes_pending_only(self):
        self.check_daily_contingency('HC72')

    def test_daily_hs24_changes_pending_only(self):
        self.check_daily_contingency('HS24')

    def test_daily_ctgo_changes_pending_only(self):
        self.check_daily_contingency('CTGO')

    def check_daily_contingency(self, status):
        before = self.public()
        from test_market_report import ReportingTests
        contingent = ReportingTests().row('contingency-regression', status=status)
        contingent.update(list_price=9000000, dom=900)
        real_load = engine.load_rows
        def with_contingency(path, columns):
            rows, headers = real_load(path, columns)
            return rows + [contingent], headers
        with patch.object(engine, 'load_rows', side_effect=with_contingency):
            inventory_update.run_inventory_update(self.root, date(2026, 10, 11))
        for name, row in self.public().items():
            expected = dict(before[name])
            expected['inventory_updated'] = '2026-10-11'
            if name == 'carillon.json':
                expected['pending_contingent_fin_listings'] += 1
            self.assertEqual(row, expected)

    def test_monthly_reused_inventory_preserves_refresh_date(self):
        engine.run(self.inputs, self.output, self.config, date(2026, 11, 1))
        for row in self.public().values():
            self.assertEqual(row['inventory_updated'], '2026-10-01')
            self.assertEqual(row['closed_sales_through'], '2026-10-31')

    def test_monthly_explicit_inventory_snapshot_is_independent_of_report_date(self):
        engine.run(self.inputs, self.output, self.config, date(2026, 11, 1), inventory_date=date(2026, 10, 30))
        for row in self.public().values():
            self.assertEqual(row['inventory_updated'], '2026-10-30')
            self.assertEqual(row['closed_sales_through'], '2026-10-31')

    def test_monthly_new_inventory_defaults_to_processing_date(self):
        # Harmless XLSX ZIP trailing bytes change the source fingerprint.
        path = self.inputs / self.settings['input_files']['inventory']
        path.write_bytes(path.read_bytes() + b'new snapshot')
        engine.run(self.inputs, self.output, self.config, date(2026, 11, 1))
        for row in self.public().values():
            self.assertEqual(row['inventory_updated'], date.today().isoformat())
            self.assertEqual(row['closed_sales_through'], '2026-10-31')

    def test_bad_dates_block_publication_before_network(self):
        path = self.output / 'communities' / 'carillon.json'
        original = path.read_text()
        for field in ('inventory_updated', 'closed_sales_through'):
            for value in (None, '', '20261006', '2026-10-6', '2026-02-30', '2026-10-06T00:00:00', True, 123):
                with self.subTest(field=field, value=value):
                    row = json.loads(original)
                    row[field] = value
                    path.write_text(json.dumps(row))
                    with self.assertRaises(publisher.PublicationError):
                        publisher.validate_public_json(self.root, self.output, self.metadata)
        row = json.loads(original)
        row['closed_sales_through'] = '2026-09-29'
        path.write_text(json.dumps(row))
        with self.assertRaises(publisher.PublicationError):
            publisher.validate_public_json(self.root, self.output, self.metadata)
        for field in ('inventory_updated', 'closed_sales_through'):
            row = json.loads(original)
            del row[field]
            path.write_text(json.dumps(row))
            with self.assertRaises(publisher.PublicationError):
                publisher.validate_public_json(self.root, self.output, self.metadata)

    def test_daily_updates_all_ten_with_only_five_fields(self):
        before = self.public()
        self.assertEqual(len(before), 10)
        self.assertEqual(set(before), set(publisher.COMMUNITIES))
        from test_market_report import ReportingTests
        helper = ReportingTests()
        rows = []
        for i,c in enumerate(self.settings['communities']):
            rows.append(dict(helper.row('new-active'+str(i), 'ACTV', c['subdivisions'][0], c['city']), list_price=456789, dom=12))
            rows.append(helper.row('new-pending'+str(i), 'CTGO', c['subdivisions'][0], c['city']))
        with patch.object(engine, 'load_rows', return_value=(rows, {})):
            inventory_update.run_inventory_update(self.root, date(2026, 10, 29))
        for name,row in self.public().items():
            self.assertEqual(len(row), 23)
            self.assertEqual([row[k] for k in inventory_update.INVENTORY_FIELDS], [1,456789,12,1,'2026-10-29'])
            self.assertEqual({k:v for k,v in row.items() if k not in inventory_update.INVENTORY_FIELDS},
                             {k:v for k,v in before[name].items() if k not in inventory_update.INVENTORY_FIELDS})

    def test_daily_older_date_rejected_without_changes(self):
        before = self.public()
        with self.assertRaisesRegex(engine.ReportError, 'cannot precede'):
            inventory_update.run_inventory_update(self.root, date(2026, 9, 30))
        self.assertEqual(self.public(), before)

    def test_daily_never_reads_archive_audit_closed_source_or_run_info(self):
        before = self.public()
        real_open = Path.open
        blocked = [self.root / 'Archive', self.output / 'audit']
        closed = self.inputs / self.settings['input_files']['closed']
        def guarded_open(path, *args, **kwargs):
            if path == closed or path == self.output / 'run_info.json' or any(path.is_relative_to(p) for p in blocked):
                raise AssertionError('Protected file accessed: ' + str(path))
            return real_open(path, *args, **kwargs)
        # An inaccessible old recovery file must not be read, changed or published.
        old = self.output / 'communities' / 'carillon-old.json'
        old.write_text('protected old copy')
        with patch.object(Path, 'open', guarded_open), \
             patch.object(engine, 'run', side_effect=AssertionError('Monthly workflow forbidden')):
            inventory_update.run_inventory_update(self.root, date(2026, 10, 6))
        self.assertEqual(old.read_text(), 'protected old copy')
        for name in before:
            row = json.loads((self.output / 'communities' / name).read_text())
            self.assertEqual({k: v for k, v in row.items() if k not in inventory_update.INVENTORY_FIELDS},
                             {k: v for k, v in before[name].items() if k not in inventory_update.INVENTORY_FIELDS})

    def test_daily_blocks_writes_outside_ten_files(self):
        original_load = engine.load_rows
        targets = [self.root / 'Archive' / 'market_history.xlsx', self.inputs / self.settings['input_files']['closed'],
                   self.output / 'audit' / 'communities' / 'carillon.json', self.root / 'settings.json',
                   self.output / 'communities' / 'unexpected.json']
        before = self.public()
        for target in targets:
            previous = target.read_bytes() if target.exists() else None
            def attempt(path, columns):
                target.write_bytes(b'forbidden')
                return original_load(path, columns)
            with self.subTest(target=target), patch.object(engine, 'load_rows', side_effect=attempt):
                with self.assertRaises(engine.ReportError):
                    inventory_update.run_inventory_update(self.root, date(2026, 10, 6))
            self.assertEqual(target.read_bytes() if target.exists() else None, previous)
            self.assertEqual(self.public(), before)

    def test_daily_rejects_hardlinked_target(self):
        import os
        target = self.output / 'communities' / 'carillon.json'
        os.link(target, self.root / 'linked.json')
        with self.assertRaises(engine.ReportError):
            inventory_update.run_inventory_update(self.root, date(2026, 10, 6))

    def test_daily_blocks_nested_metric_mutation_before_writing(self):
        before = self.public()
        real_preserved = inventory_update._preserved
        def corrupt(old, new):
            new['monthly_history'][0]['closed_sales'] = 999
            return real_preserved(old, new)
        with patch.object(inventory_update, '_preserved', side_effect=corrupt):
            with self.assertRaisesRegex(engine.ReportError, 'protected field'):
                inventory_update.run_inventory_update(self.root, date(2026, 10, 6))
        self.assertEqual(self.public(), before)

    def test_daily_failed_write_rolls_back_only_attempted_json(self):
        before = self.public()
        real_write = Path.write_bytes
        attempts = []
        def fail_once(path, data):
            attempts.append(path)
            if len(attempts) == 2:
                raise OSError('Simulated write failure')
            return real_write(path, data)
        with patch.object(Path, 'write_bytes', fail_once):
            with self.assertRaisesRegex(OSError, 'Simulated'):
                inventory_update.run_inventory_update(self.root, date(2026, 10, 6))
        self.assertEqual(self.public(), before)
        self.assertTrue(all(p.parent == self.output / 'communities' for p in attempts))

    def test_daily_blocks_rename_and_delete(self):
        target = self.output / 'communities' / 'carillon.json'
        before = target.read_bytes()
        for operation in (lambda: target.unlink(), lambda: target.rename(self.root / 'moved.json')):
            def attempt(path, columns):
                operation()
            with patch.object(engine, 'load_rows', side_effect=attempt), self.assertRaises(engine.ReportError):
                inventory_update.run_inventory_update(self.root, date(2026, 10, 6))
            self.assertEqual(target.read_bytes(), before)
            self.assertFalse((self.root / 'moved.json').exists())

    def test_daily_rejects_unapproved_configured_filename(self):
        self.settings['communities'][0]['slug'] = '../../Archive/market_history'
        self.config.write_text(json.dumps(self.settings))
        before = self.public()
        with self.assertRaisesRegex(engine.ReportError, 'ten approved'):
            inventory_update.run_inventory_update(self.root, date(2026, 10, 6))
        self.assertEqual(self.public(), before)


if __name__ == '__main__':
    unittest.main()
