import base64
import json
import subprocess
import unittest
from unittest.mock import Mock, patch
import github_publisher as pub
from daily_inventory_publisher import DailyGitHub, verify_commit, verify_live


class DailyPublisherTests(unittest.TestCase):
    def setUp(self):
        self.payloads = {n: b'{}\n' for n in pub.COMMUNITIES}
        self.client = Mock()
        self.client.head.return_value = 'new'
        self.client.files.return_value = self.payloads
        self.client.raw.side_effect = lambda n,s: self.payloads[n]
        self.client.detail.return_value = {'parents': [{'sha': 'base'}],
            'files': [{'filename': 'data/'+n, 'status': 'modified'} for n in self.payloads]}

    def test_exact_commit_and_live_bytes(self):
        verify_commit(self.client, 'new', 'base', self.payloads)
        verify_live(self.client, 'new', self.payloads)
        self.assertEqual(self.client.raw.call_count, 10)

    def test_extra_commit_file_rejected(self):
        self.client.detail.return_value['files'].append({'filename':'README.md','status':'modified'})
        with self.assertRaises(pub.PublicationError): verify_commit(self.client,'new','base',self.payloads)

    def test_wrong_parent_rejected(self):
        self.client.detail.return_value['parents']=[{'sha':'other'}]
        with self.assertRaises(pub.PublicationError): verify_commit(self.client,'new','base',self.payloads)

    def test_commit_bytes_rejected(self):
        self.client.files.return_value={}
        with self.assertRaises(pub.PublicationError): verify_commit(self.client,'new','base',self.payloads)

    def test_live_bytes_rejected(self):
        self.client.raw.side_effect=lambda n,s:b'bad'
        with self.assertRaises(pub.PublicationError): verify_live(self.client,'new',self.payloads)

    def test_remote_moves_after_raw_verification(self):
        self.client.head.side_effect=['new','other']
        with self.assertRaises(pub.PublicationError): verify_live(self.client,'new',self.payloads)

    def transport(self):
        client=DailyGitHub.__new__(DailyGitHub)
        client.cli=Mock();client.prefix=f'repos/{pub.REPOSITORY}/'
        client.cli.api.return_value={'object':{'sha':'base'}}
        client.cli.command.return_value={'data':{'createCommitOnBranch':{'commit':{'oid':'new'}}}}
        return client

    def test_atomic_expected_head_fixed_destination_ten_only(self):
        client=self.transport()
        self.assertEqual(client.commit('base',self.payloads,'2026-10-31'),'new')
        args,data=client.cli.command.call_args.args
        value=data['variables']['input']
        self.assertEqual(value['expectedHeadOid'],'base')
        self.assertEqual(value['branch'],{'repositoryNameWithOwner':pub.REPOSITORY,'branchName':'main'})
        self.assertNotIn('refName',value['branch'])
        self.assertEqual(value['message']['headline'],'Update current inventory 2026-10-31')
        self.assertEqual(set(value['fileChanges']),{'additions'})
        self.assertEqual({f['path'] for f in value['fileChanges']['additions']},{'data/'+n for n in self.payloads})
        for item in value['fileChanges']['additions']:
            self.assertEqual(base64.b64decode(item['contents']),self.payloads[item['path'][5:]])
        self.assertNotIn('force',str(value))

    def test_precommit_race_never_mutates(self):
        client=self.transport();client.cli.api.return_value={'object':{'sha':'other'}}
        with self.assertRaises(pub.PublicationError): client.commit('base',self.payloads,'2026-10-31')
        client.cli.command.assert_not_called()

    def test_extra_payload_never_mutates(self):
        client=self.transport()
        with self.assertRaises(pub.PublicationError): client.commit('base',{**self.payloads,'README.md':b'bad'},'2026-10-31')
        client.cli.command.assert_not_called()

    def test_graphql_rejection_is_failure(self):
        client=self.transport();client.cli.command.return_value={'errors':[{'message':'rejected'}]}
        with self.assertRaises(pub.PublicationError): client.commit('base',self.payloads,'2026-10-31')

    def test_cli_preserves_schema_details_without_secrets(self):
        client=pub.GitHubCLI.__new__(pub.GitHubCLI)
        client.executable='gh';client.env={}
        raw=json.dumps({'errors':[{'message':'Field refName is not defined on CommittableBranch; Authorization: Bearer PRIVATE_SECRET'}]})
        failed=subprocess.CompletedProcess([],1,raw,'ghp_PRIVATE_TOKEN HTTP 400')
        with patch('subprocess.run',return_value=failed):
            with self.assertRaises(pub.GitHubRequestError) as caught:client.command(['api','graphql'])
        error=caught.exception.diagnostic
        self.assertEqual(error['category'],'request_schema_validation')
        self.assertEqual(error['http_status'],400)
        self.assertIn('refName',error['schema_fields'])
        self.assertIn('CommittableBranch',error['schema_fields'])
        self.assertNotIn('PRIVATE',json.dumps(error))
        self.assertNotIn('Authorization',json.dumps(error))

    def test_graphql_error_body_is_sanitized_even_with_success_exit(self):
        client=self.transport()
        client.cli.command.return_value={'errors':[{'message':'Field refName is not defined on CommittableBranch secret-value'}]}
        with self.assertRaises(pub.GitHubRequestError) as caught:client.commit('base',self.payloads,'2026-11-01')
        self.assertEqual(caught.exception.diagnostic['category'],'request_schema_validation')
        self.assertNotIn('secret-value',str(caught.exception))

    def test_unknown_error_text_is_never_preserved(self):
        error=pub.sanitized_github_diagnostic('password=secret MLS private address','token arbitrary-secret',1)
        self.assertEqual(error['category'],'unclassified_request_failure')
        self.assertNotIn('secret',json.dumps(error))
        self.assertNotIn('private address',json.dumps(error))
