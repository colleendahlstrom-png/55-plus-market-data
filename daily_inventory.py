"""Guarded, explicitly dated daily inventory publication; monthly publishing stays off."""
import argparse
from contextlib import contextmanager
from contextvars import ContextVar
from datetime import date, datetime, timezone
import hashlib
import io
import json
import os
from pathlib import Path
import subprocess
import sys
import unittest
import uuid

import market_report as engine
import inventory_update as inventory
import github_publisher as pub
from daily_inventory_publisher import DailyGitHub, verify_commit, verify_live

BASELINE = '3243333b9cd812017d4f686a825cf215d81ed598'
POLICY = ContextVar('daily_guard', default=None)


def require(ok, reason):
    if not ok:
        raise pub.PublicationError(reason)


def digest(content):
    return hashlib.sha256(content).hexdigest()


def public_files(root):
    paths = {root / 'Output' / 'communities' / n for n in pub.COMMUNITIES}
    for path in paths:
        inventory._checked_target(path, paths)
    return {n: (root / 'Output' / 'communities' / n).read_bytes() for n in pub.COMMUNITIES}


def validate_payloads(payloads):
    text = {n: b.decode('utf-8') for n, b in payloads.items()}
    day = pub.strict_json(text['carillon.json'])['report_date']
    return pub.validate_public_payloads(text, {'report_date': day})[1]


def check_delta(before, after, day):
    old, new = validate_payloads(before), validate_payloads(after)
    for n in pub.COMMUNITIES:
        inventory._preserved(old[n], new[n])
        require(new[n]['inventory_updated'] == day.isoformat(), 'Incorrect inventory date: ' + n)
    return {n: {k: {'before': old[n][k], 'after': new[n][k]}
                for k in inventory.INVENTORY_FIELDS} for n in pub.COMMUNITIES}


def manifest(root):
    # Deliberately shallow: never enumerate Archive, Input, Output or recovery files.
    files = list(root.glob('*.py')) + list(root.glob('*.json'))
    files += list(root.glob('*.md')) + list(root.glob('*.cmd')) + list(root.glob('*.ps1'))
    files += list((root / 'tests').glob('*.py')) + list((root / 'docs').glob('*.md'))
    return {str(p.relative_to(root)): digest(p.read_bytes()) for p in sorted(set(files))}


def _audit(event, args):
    policy = POLICY.get()
    if policy is None:
        return
    root, writable, writes = policy
    def project_path(value):
        if not isinstance(value, (str, bytes, os.PathLike)):
            return None
        p = Path(os.fsdecode(value)).absolute()
        return p if p.is_relative_to(root) else None
    if event == 'open':
        p = project_path(args[0])
        if p:
            rel = p.relative_to(root)
            forbidden = rel.parts[0] == 'Archive' or p.name.endswith('-old.json')
            forbidden |= rel.parts[:2] == ('Output', 'audit')
            forbidden |= rel.parts[0] == 'Input' and p.name != 'MRED MLS Active Pending Data.xlsx'
            require(not forbidden, 'Protected project read blocked.')
            if args[2] & (os.O_WRONLY | os.O_RDWR | os.O_CREAT | os.O_TRUNC | os.O_APPEND):
                require(p in writable, 'Unexpected project write blocked.')
                writes.add(p)
    elif event in ('os.listdir', 'os.scandir'):
        p = project_path(args[0])
        if p:
            rel = p.relative_to(root)
            require(not rel.parts or rel.parts[0] not in ('Archive', 'Output', 'Input'),
                    'Protected directory enumeration blocked.')
    elif event in ('os.remove', 'os.rename', 'os.mkdir', 'os.rmdir', 'os.chmod', 'os.chown',
                   'os.utime', 'os.link', 'os.symlink', 'os.truncate', 'shutil.copyfile'):
        require(not any(project_path(v) for v in args[:2]), 'Unexpected project mutation blocked.')


sys.addaudithook(_audit)


@contextmanager
def boundary(root, writable=()):
    writes = set()
    token = POLICY.set((root, set(writable), writes))
    try:
        yield writes
    finally:
        POLICY.reset(token)


def test_worker(root):
    with boundary(root):
        suite = unittest.defaultTestLoader.discover(str(root / 'tests'))
        def ids(item):
            if isinstance(item, unittest.TestSuite):
                return [n for child in item for n in ids(child)]
            return [item.id()]
        names = sorted(ids(suite))
        output = io.StringIO()
        result = unittest.TextTestRunner(stream=output, verbosity=1).run(suite)
        summary = {'run': result.testsRun, 'failures': len(result.failures),
                   'errors': len(result.errors), 'skipped': len(result.skipped),
                   'unexpected_successes': len(result.unexpectedSuccesses),
                   'expected_failures': len(result.expectedFailures), 'ids': names}
        print(json.dumps(summary))
        if not result.wasSuccessful():
            print(output.getvalue(), file=sys.stderr)
        return 0 if result.wasSuccessful() and not result.skipped else 1


def run_tests(root):
    result = subprocess.run([sys.executable, '-B', str(root / 'daily_inventory.py'), '--test-worker'],
                            cwd=root, capture_output=True, text=True, encoding='utf-8', timeout=300,
                            creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
    try:
        summary = json.loads(result.stdout)
    except ValueError:
        raise pub.PublicationError('Test runner did not return a complete result; run the suite manually for details.') from None
    summary['exit_code'] = result.returncode
    return summary


def check_tests(tests, expected=None):
    require(tests.get('exit_code', 0) == 0 and tests['run'] == len(tests['ids']) and tests['run'] >= 73
            and not any(tests[k] for k in ('failures', 'errors', 'skipped', 'unexpected_successes', 'expected_failures')),
            'Complete test suite did not pass without failures, errors or skips.')
    if expected is not None:
        require(tests['ids'] == expected, 'Approved test inventory changed; review required.')


def write_json(path, data):
    temp = path.with_name(path.name + '.' + uuid.uuid4().hex + '.tmp')
    with temp.open('x', encoding='utf-8') as f:
        json.dump(data, f, indent=2, allow_nan=False)
        f.flush()
        os.fsync(f.fileno())
    os.replace(temp, path)


@contextmanager
def lock(directory):
    path = directory / 'run.lock'
    try:
        f = path.open('x')
    except FileExistsError:
        raise pub.PublicationError('Another run or an interrupted run holds the lock. Review before retrying.') from None
    try:
        f.write(str(os.getpid())); f.close()
        yield
    finally:
        path.unlink()


def preflight(root, day):
    settings = pub.strict_json((root / 'settings.json').read_text(encoding='utf-8'))
    require(pub.strict_json((root / 'publishing.json').read_text()) == {'enabled': False},
            'publishing.json must remain disabled.')
    rows, _ = engine.load_rows(root / 'Input' / settings['input_files']['inventory'], settings['columns'])
    approved = {engine.normalize(s) for group in ('active', 'pending') for s in settings['statuses'][group]}
    bad = [r for r in rows if engine.normalize(r['status']) not in approved]
    for r in bad:
        # Console diagnostics only. Never put listing records in operational receipts.
        print(f"Unapproved status {r['status']!r}; Excel row {r['row']}; {r['community']}; {r['city']}; "
              f"MLS {r['mls']}; {engine.property_address(r)}; List Price {r['list_price']}; MT {r['dom']}")
    require(not bad, 'Unapproved MLS status. Review the listing details above; no classification was guessed.')
    _, review = engine.classify({'inventory': rows}, settings, day)
    return sum(r['disposition'] == 'rental excluded (Prop Type RN)' for r in review)


def execute(root, directory, date_text=None, initialize=False, client=None, tester=run_tests):
    root, directory = Path(root).resolve(), Path(directory).resolve()
    require(not directory.is_relative_to(root), 'Operational state must be outside the project.')
    directory.mkdir(parents=True, exist_ok=True)
    receipt_path = directory / ('run-' + datetime.now(timezone.utc).strftime('%Y%m%dT%H%M%S') + '-' + uuid.uuid4().hex + '.json')
    receipt = {'time_utc': datetime.now(timezone.utc).isoformat(), 'inventory_date': date_text,
               'source_fingerprint': None, 'starting_sha': None, 'ending_sha': None,
               'stages': {}, 'tests': None, 'publication': 'not_attempted', 'verification': 'not_run',
               'changed_files': [], 'status': 'running'}
    state_path = directory / 'state.json'
    before = None
    def save():
        write_json(receipt_path, receipt)
    stage = 'startup'
    try:
        save()  # Refuse to start if receipts cannot be persisted.
        with lock(directory), boundary(root, {root / 'Output' / 'communities' / n for n in pub.COMMUNITIES}):
            stage = 'date'
            day = None if initialize else date.fromisoformat(date_text or '')
            if day:
                require(day.isoformat() == date_text, 'Enter the snapshot date as YYYY-MM-DD.')
            stage = 'installation'
            current_manifest = manifest(root)
            require(pub.strict_json((root / 'publishing.json').read_text()) == {'enabled': False}, 'Monthly publication must remain disabled.')
            before = public_files(root)
            validate_payloads(before)
            if initialize:
                require(not state_path.exists(), 'Baseline already exists; automatic replacement is prohibited.')
                state = {'sha': BASELINE, 'manifest': current_manifest, 'pending': None}
            else:
                state = pub.strict_json(state_path.read_text())
                require(not state.get('pending'), 'An earlier publication needs review; automatic retry is blocked.')
                require(state['manifest'] == current_manifest, 'Code, configuration, documentation or tests changed since baseline approval.')
                require(state['payload_hashes'] == {n: digest(b) for n, b in before.items()}, 'Local JSON differs from the last verified publication; review required.')
            receipt['starting_sha'] = state['sha']
            stage = 'remote_baseline'
            client = client or DailyGitHub()
            client.authenticate()
            require(client.head() == state['sha'], 'Remote main changed from the verified publication base.')
            require(client.files(state['sha']) == before, 'Remote baseline files differ from local current JSON.')
            receipt['stages'][stage] = 'passed'; save()
            if not initialize:
                stage = 'source_validation'
                source = root / 'Input' / 'MRED MLS Active Pending Data.xlsx'
                source_hash = engine.file_hash(source)
                receipt['source_fingerprint'] = source_hash
                receipt['excluded_rentals'] = preflight(root, day)
                receipt['stages'][stage] = 'passed'; save()
                stage = 'inventory_update'
                inventory.run_inventory_update(root, day)
            after = public_files(root)
            if not initialize:
                receipt['comparison'] = check_delta(before, after, day)
                receipt['changed_files'] = ['Output/communities/' + n for n in before if before[n] != after[n]]
            receipt['stages'][stage] = 'passed'; save()
            stage = 'tests'
            tests = tester(root); receipt['tests'] = tests; save()
            check_tests(tests, None if initialize else state['test_ids'])
            receipt['stages'][stage] = 'passed'
            stage = 'prepublication_recheck'
            require(manifest(root) == current_manifest, 'Read-only project files changed during the run.')
            require(public_files(root) == after, 'Public JSON changed during the run.')
            if not initialize:
                require(engine.file_hash(source) == source_hash, 'Inventory workbook changed during the run.')
            require(client.head() == state['sha'], 'Remote main changed during the run.')
            if initialize or before == after:
                verify_live(client, state['sha'], after)
                receipt.update(status='initialized' if initialize else 'no_op', verification='passed', ending_sha=state['sha'])
                state.update(manifest=current_manifest, test_ids=tests['ids'], payload_hashes={n: digest(b) for n,b in after.items()})
                write_json(state_path, state); save()
                return receipt
            require(len(receipt['changed_files']) == 10, 'Publication must change exactly ten files; same-date partial correction requires review.')
            stage = 'publication'
            state['pending'] = {'receipt': receipt_path.name, 'date': date_text, 'base': state['sha'],
                                'payload_hashes': {n: digest(b) for n,b in after.items()}}
            write_json(state_path, state)
            receipt['publication'] = 'attempting'; save()
            sha = client.commit(state['sha'], after, date_text)
            receipt.update(publication='accepted', ending_sha=sha); save()
            stage = 'postpublication_verification'
            verify_commit(client, sha, state['sha'], after)
            verify_live(client, sha, after)
            require(public_files(root) == after and manifest(root) == current_manifest, 'Local files changed during publication.')
            receipt.update(status='success', verification='passed')
            # Persist verified receipt first. A crash before state advancement remains fail-closed.
            save()
            state.update(sha=sha, pending=None, payload_hashes={n:digest(b) for n,b in after.items()})
            write_json(state_path, state)
    except Exception as error:
        receipt['stages'][stage] = 'failed'
        receipt['status'] = 'blocked'
        if receipt['publication'] == 'attempting':
            receipt['publication'] = 'unknown'
            try:
                head = client.head()
                receipt['ending_sha'] = head
                if head != receipt['starting_sha']:
                    verify_commit(client, head, receipt['starting_sha'], after)
                    receipt['publication'] = 'accepted'
            except Exception:
                pass
        if receipt['publication'] == 'accepted':
            receipt.update(status='published_verification_failed', verification='failed')
        # Do not store exception text: validation errors may contain private listing data.
        receipt['reason'] = f'{stage}: {type(error).__name__}; see console for details.'
        if isinstance(error, pub.GitHubRequestError):
            receipt['github_error'] = error.diagnostic
        if before is not None:
            try:
                receipt['changed_files'] = ['Output/communities/' + n for n,b in public_files(root).items() if b != before[n]]
            except Exception:
                receipt['local_change_verification'] = 'unavailable; review required'
        if isinstance(error, (pub.PublicationError, engine.ReportError)):
            print(str(error))
        elif isinstance(error, OSError):
            print(f'File/network access failed: {error.filename or "service or operational state"} ({type(error).__name__}).')
        else:
            print(f'{stage} could not complete ({type(error).__name__}). Check the date and request review.')
        save()
    return receipt


def print_report(receipt):
    status = receipt['status']
    if status == 'published_verification_failed':
        print('PUBLISHED — VERIFICATION FAILED — REVIEW REQUIRED')
    elif receipt['publication'] == 'unknown':
        print('PUBLICATION OUTCOME UNKNOWN — REVIEW REQUIRED — DO NOT RETRY')
    elif status == 'blocked':
        print('DAILY INVENTORY STOPPED — NOTHING PUBLISHED')
    else:
        print('DAILY INVENTORY ' + status.upper())
    if status in ('blocked', 'published_verification_failed'):
        print('Resolve the reported issue and request review. No automatic repair or rollback was performed.')
    if receipt.get('ending_sha'):
        print('GitHub SHA:', receipt['ending_sha'])
    tests = receipt.get('tests')
    if tests:
        print(f"Tests: {tests['run']} run; {tests['failures']} failures; {tests['errors']} errors; {tests['skipped']} skipped.")
    print('Community | Active | Median active price | Average DOM | Pending/Contingent/FIN | Inventory date')
    for n, fields in receipt.get('comparison', {}).items():
        print(pub.COMMUNITIES[n][0] + ' | ' + ' | '.join(f"{v['before']} -> {v['after']}" for v in fields.values()))
        for key in ('active_listings', 'median_active_list_price', 'average_active_dom'):
            a,b=fields[key]['before'],fields[key]['after']
            if a is not None and b is not None and a != b and (a == 0 or abs(b-a)/abs(a) >= .20):
                print('  REVIEW: material change in', key)
        if fields['active_listings']['after'] in (1,2):
            print('  REVIEW: small active sample; price/DOM reflect one or two listings.')
    print('Changed local files:', ', '.join(receipt['changed_files']) or 'none')
    print('Live verification:', receipt['verification'])
    print('Monthly publishing remains disabled.')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--inventory-date')
    parser.add_argument('--initialize', action='store_true')
    parser.add_argument('--test-worker', action='store_true', help=argparse.SUPPRESS)
    args = parser.parse_args()
    root = Path(__file__).resolve().parent
    if args.test_worker:
        return test_worker(root)
    directory = Path(os.environ['LOCALAPPDATA']) / '55-Plus-Market-Data' / 'daily-inventory'
    try:
        receipt = execute(root, directory, args.inventory_date, args.initialize)
        print_report(receipt)
        print('Operational receipts:', directory)
        return 0 if receipt['status'] in ('success', 'no_op', 'initialized') else 1
    except Exception:
        print('DAILY INVENTORY STOPPED — REVIEW REQUIRED')
        print('Operational receipt/state could not be saved. Do not retry publication until the state directory and remote main are reviewed.')
        return 1


if __name__ == '__main__':
    raise SystemExit(main())
