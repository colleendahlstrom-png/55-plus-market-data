from contextlib import redirect_stdout
from datetime import date
import io
import json
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch
import daily_inventory as daily
import github_publisher as pub
import market_report as engine


def good_tests(root):
    return {'run':73,'ids':[str(i) for i in range(73)],'failures':0,'errors':0,
            'skipped':0,'unexpected_successes':0,'expected_failures':0,'exit_code':0}


class DailyWorkflowTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.addCleanup(self.tmp.cleanup)
        self.root=Path(self.tmp.name)/'project';self.root.mkdir()
        self.state=Path(self.tmp.name)/'state'
        from test_market_report import ReportingTests
        helper=ReportingTests();helper.setUp()
        inputs=helper.make_exports(self.root)
        (self.root/'settings.json').write_text(json.dumps(helper.settings))
        (self.root/'publishing.json').write_text('{"enabled":false}')
        engine.run(inputs,self.root/'Output',self.root/'settings.json',date(2026,10,1),inventory_date=date(2026,10,30))
        daily.inventory.run_inventory_update(self.root,date(2026,10,30))
        self.before=daily.public_files(self.root)
        self.client=Mock()
        self.head=daily.BASELINE
        self.remote=dict(self.before)
        self.client.head.side_effect=lambda:self.head
        self.client.files.side_effect=lambda sha:dict(self.remote)
        self.client.raw.side_effect=lambda n,sha:self.remote[n]
        def commit(base,payloads,day):
            self.head='a'*40;self.remote=dict(payloads);return self.head
        self.client.commit.side_effect=commit
        self.client.detail.side_effect=lambda sha:{'parents':[{'sha':daily.BASELINE}],
            'files':[{'filename':'data/'+n,'status':'modified'} for n in pub.COMMUNITIES]}
        self.network=patch('daily_inventory.DailyGitHub',side_effect=AssertionError('Real GitHub prohibited'))
        self.network.start();self.addCleanup(self.network.stop)
        result=self.run_day(initialize=True)
        self.assertEqual(result['status'],'initialized')

    def run_day(self,day='2026-10-31',initialize=False,tester=good_tests):
        with redirect_stdout(io.StringIO()):
            return daily.execute(self.root,self.state,day,initialize,self.client,tester)

    def test_success_ten_files_receipt_and_state(self):
        result=self.run_day()
        self.assertEqual(result['status'],'success')
        self.assertEqual(len(result['changed_files']),10)
        self.assertEqual(result['verification'],'passed')
        self.assertEqual(json.loads((self.state/'state.json').read_text())['sha'],'a'*40)
        self.assertEqual(len(list(self.state.glob('run-*.json'))),2)
        self.assertEqual(json.loads((self.root/'publishing.json').read_text()),{'enabled':False})

    def test_guarded_rental_exclusion_and_private_count(self):
        real = engine.load_rows
        def mixed(path,cols):
            rows,meta = real(path,cols)
            rows[0]['property_type'] = 'AT'
            for status,price in [('ACTV',None),('NEW',2000),('PEND',2500)]:
                rows.append(dict(rows[0],property_type=' rn ',mls='rental-'+status,status=status,list_price=price,dom=900))
            return rows,meta
        with patch.object(engine,'load_rows',side_effect=mixed):
            result=self.run_day()
        self.assertEqual(result['status'],'success')
        self.assertEqual(result['excluded_rentals'],3)
        self.assertNotIn('rental-ACTV',json.dumps(result))
        for name,content in self.remote.items():
            expected=json.loads(self.before[name])
            expected['inventory_updated']='2026-10-31'
            self.assertEqual(json.loads(content),expected)

    def test_unknown_property_type_blocks_before_writes(self):
        real=engine.load_rows
        def altered(path,cols):
            rows,meta=real(path,cols)
            rows[0]['property_type']='UNKNOWN'
            return rows,meta
        with patch.object(engine,'load_rows',side_effect=altered):
            self.assertEqual(self.run_day()['status'],'blocked')
        self.client.commit.assert_not_called()
        self.assertEqual(daily.public_files(self.root),self.before)

    def test_missing_date_stops_and_receipt(self):
        result=self.run_day(None)
        self.assertEqual(result['status'],'blocked');self.client.commit.assert_not_called()
        self.assertEqual(daily.public_files(self.root),self.before)

    def test_older_date_stops(self):
        result=self.run_day('2026-10-29')
        self.assertEqual(result['status'],'blocked');self.client.commit.assert_not_called()

    def test_unreadable_workbook_stops(self):
        with patch.object(engine,'load_rows',side_effect=PermissionError('locked')):
            result=self.run_day()
        self.assertEqual(result['status'],'blocked');self.client.commit.assert_not_called()

    def test_unknown_status_prints_details_without_receipt_records(self):
        real=engine.load_rows
        def altered(path,cols):
            rows,meta=real(path,cols);rows[0]['status']='UNAPPROVED';return rows,meta
        with patch.object(engine,'load_rows',side_effect=altered):result=self.run_day()
        self.assertEqual(result['status'],'blocked');self.client.commit.assert_not_called()
        self.assertNotIn('UNAPPROVED',json.dumps(result))
        self.assertEqual(daily.public_files(self.root),self.before)

    def test_configuration_change_stops(self):
        p=self.root/'settings.json';p.write_text(p.read_text()+' ')
        self.assertEqual(self.run_day()['status'],'blocked');self.client.commit.assert_not_called()

    def test_remote_change_stops(self):
        self.head='b'*40
        self.assertEqual(self.run_day()['status'],'blocked');self.client.commit.assert_not_called()

    def test_failed_tests_retain_local_update_no_publication(self):
        def fail(root):
            r=good_tests(root);r['errors']=1;return r
        result=self.run_day(tester=fail)
        self.assertEqual(result['status'],'blocked');self.assertEqual(len(result['changed_files']),10)
        self.client.commit.assert_not_called()

    def test_missing_test_blocks(self):
        def fail(root):
            r=good_tests(root);r['ids']=r['ids'][:-1];return r
        self.assertEqual(self.run_day(tester=fail)['status'],'blocked');self.client.commit.assert_not_called()

    def test_skipped_test_blocks(self):
        def fail(root):
            r=good_tests(root);r['skipped']=1;return r
        self.assertEqual(self.run_day(tester=fail)['status'],'blocked');self.client.commit.assert_not_called()

    def test_noop_does_not_commit(self):
        result=self.run_day('2026-10-30')
        self.assertEqual(result['status'],'no_op');self.client.commit.assert_not_called()

    def test_auth_failure_blocks(self):
        self.client.authenticate.side_effect=pub.PublicationError('Authentication failed')
        self.assertEqual(self.run_day()['status'],'blocked');self.client.commit.assert_not_called()

    def test_raw_failure_marks_published_and_blocks_retry(self):
        self.client.raw.side_effect=lambda n,s:b'bad'
        result=self.run_day()
        self.assertEqual(result['status'],'published_verification_failed')
        self.assertTrue(json.loads((self.state/'state.json').read_text())['pending'])
        self.assertEqual(self.run_day()['status'],'blocked')
        self.assertEqual(self.client.commit.call_count,1)

    def test_timeout_is_unknown_and_not_retried(self):
        self.client.commit.side_effect=TimeoutError()
        result=self.run_day()
        self.assertEqual(result['publication'],'unknown')
        self.assertEqual(self.run_day()['status'],'blocked')
        self.assertEqual(self.client.commit.call_count,1)

    def test_accepted_timeout_is_identified(self):
        original=self.client.commit.side_effect
        def timeout(*args):original(*args);raise TimeoutError()
        self.client.commit.side_effect=timeout
        result=self.run_day()
        self.assertEqual(result['status'],'published_verification_failed')
        self.assertEqual(result['ending_sha'],'a'*40)

    def test_lock_conflict_receipt(self):
        (self.state/'run.lock').write_text('held')
        self.assertEqual(self.run_day()['status'],'blocked');self.client.commit.assert_not_called()

    def test_protected_nested_change_rejected(self):
        after=dict(self.before);row=json.loads(after['carillon.json']);row['monthly_history'][0]['closed_sales']=99
        after['carillon.json']=json.dumps(row).encode()
        with self.assertRaises((engine.ReportError,pub.PublicationError)):
            daily.check_delta(self.before,after,date(2026,10,30))

    def test_guard_denies_archive_recovery_and_project_writes(self):
        with daily.boundary(self.root):
            for path,mode in [(self.root/'Archive'/'market_history.xlsx','rb'),
                              (self.root/'Output'/'communities'/'carillon-old.json','rb'),
                              (self.root/'README.md','w')]:
                with self.assertRaises(pub.PublicationError):
                    with path.open(mode):pass

    def test_human_failure_messages(self):
        for result,phrase in [({'status':'blocked','publication':'not_attempted'},'NOTHING PUBLISHED'),
                              ({'status':'published_verification_failed','publication':'accepted'},'VERIFICATION FAILED'),
                              ({'status':'blocked','publication':'unknown'},'OUTCOME UNKNOWN')]:
            result.update(changed_files=[],verification='failed')
            out=io.StringIO()
            with redirect_stdout(out):daily.print_report(result)
            self.assertIn(phrase,out.getvalue())

    def test_source_changes_during_tests_blocks(self):
        def change(root):
            path=root/'Input'/'MRED MLS Active Pending Data.xlsx'
            # Simulate external interference without using the guarded workflow's writer.
            token=daily.POLICY.set(None)
            try:
                with path.open('ab') as f:f.write(b'changed')
            finally:daily.POLICY.reset(token)
            return good_tests(root)
        self.assertEqual(self.run_day(tester=change)['status'],'blocked');self.client.commit.assert_not_called()

    def test_remote_changes_during_tests_blocks(self):
        def change(root):self.head='b'*40;return good_tests(root)
        self.assertEqual(self.run_day(tester=change)['status'],'blocked');self.client.commit.assert_not_called()

    def test_partial_same_date_changes_block(self):
        original=daily.inventory.run_inventory_update
        def partial(root,day):
            result=original(root,day)
            path=root/'Output'/'communities'/'carillon.json'
            row=json.loads(path.read_text());row['active_listings']+=1;path.write_text(json.dumps(row))
            return result
        with patch.object(daily.inventory,'run_inventory_update',side_effect=partial):
            result=self.run_day('2026-10-30')
        self.assertEqual(result['status'],'blocked');self.client.commit.assert_not_called()

    def test_invalid_schema_stops_before_network(self):
        path=self.root/'Output'/'communities'/'carillon.json'
        row=json.loads(path.read_text());row['private']='bad';path.write_text(json.dumps(row))
        self.client.authenticate.reset_mock()
        self.assertEqual(self.run_day()['status'],'blocked');self.client.authenticate.assert_not_called()

    def test_state_not_advanced_when_commit_file_list_wrong(self):
        self.client.detail.side_effect=lambda sha:{'parents':[{'sha':daily.BASELINE}], 'files':[]}
        result=self.run_day()
        self.assertEqual(result['status'],'published_verification_failed')
        self.assertEqual(json.loads((self.state/'state.json').read_text())['sha'],daily.BASELINE)

    def test_second_initialization_never_overwrites_state(self):
        before=(self.state/'state.json').read_bytes()
        self.assertEqual(self.run_day(initialize=True)['status'],'blocked')
        self.assertEqual((self.state/'state.json').read_bytes(),before)

    def test_sanitized_github_failure_details_preserved_in_receipt(self):
        diagnostic=pub.sanitized_github_diagnostic(
            'Field refName is not defined on CommittableBranch SECRET_TOKEN',operation='GraphQL')
        self.client.commit.side_effect=pub.GitHubRequestError(diagnostic)
        result=self.run_day()
        self.assertEqual(result['publication'],'unknown')
        self.assertEqual(result['github_error'],diagnostic)
        self.assertNotIn('SECRET_TOKEN',json.dumps(result))
        receipts=[json.loads(p.read_text()) for p in self.state.glob('run-*.json')]
        self.assertTrue(any(r.get('github_error')==diagnostic for r in receipts))
