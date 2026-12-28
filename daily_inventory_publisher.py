"""Daily-only GitHub transport. No monthly activation or workspace staging."""
import base64
import urllib.request
import github_publisher as pub


class DailyGitHub:
    def __init__(self):
        self.cli = pub.GitHubCLI()
        self.prefix = f'repos/{pub.REPOSITORY}/'

    def authenticate(self):
        self.cli.authenticate()

    def head(self):
        return self.cli.api('GET', self.prefix + 'git/ref/heads/main')['object']['sha']

    def files(self, sha):
        result = {}
        for name in pub.COMMUNITIES:
            item = self.cli.api('GET', self.prefix + 'contents/data/' + name + '?ref=' + sha)
            if item.get('type') != 'file' or item.get('encoding') != 'base64':
                raise pub.PublicationError('Remote public file is not a regular encoded file.')
            result[name] = base64.b64decode(item['content'])
        return result

    def commit(self, base, payloads, day):
        if set(payloads) != set(pub.COMMUNITIES):
            raise pub.PublicationError('Daily publication requires exactly ten approved filenames.')
        if self.head() != base:
            raise pub.PublicationError('Remote main changed; review required.')
        mutation = '''mutation($input: CreateCommitOnBranchInput!) {
          createCommitOnBranch(input: $input) { commit { oid } }
        }'''
        result = self.cli.command(['api', 'graphql', '--hostname', 'github.com', '--input', '-'], {
            'query': mutation,
            'variables': {'input': {
                'branch': {'repositoryNameWithOwner': pub.REPOSITORY, 'branchName': 'main'},
                'expectedHeadOid': base,
                'message': {'headline': f'Update current inventory {day}'},
                'fileChanges': {'additions': [
                    {'path': 'data/' + name, 'contents': base64.b64encode(payloads[name]).decode('ascii')}
                    for name in pub.COMMUNITIES]}
            }}
        })
        if result.get('errors'):
            import json
            raise pub.GitHubRequestError(pub.sanitized_github_diagnostic(
                json.dumps(result['errors']), operation='GraphQL'))
        return result['data']['createCommitOnBranch']['commit']['oid']

    def detail(self, sha):
        return self.cli.api('GET', self.prefix + 'commits/' + sha + '?per_page=100')

    def raw(self, name, sha):
        if name not in pub.COMMUNITIES:
            raise pub.PublicationError('Unapproved raw JSON filename.')
        url = f'https://raw.githubusercontent.com/{pub.REPOSITORY}/main/data/{name}?verify={sha}'
        request = urllib.request.Request(url, headers={'Cache-Control': 'no-cache',
                                                       'User-Agent': 'GuardedDailyInventory'})
        with urllib.request.urlopen(request, timeout=30) as response:
            return response.read(16385)


def verify_commit(client, sha, base, payloads):
    detail = client.detail(sha)
    if [p['sha'] for p in detail['parents']] != [base]:
        raise pub.PublicationError('Published commit parent differs from the verified base.')
    files = detail.get('files', [])
    expected = {'data/' + n for n in pub.COMMUNITIES}
    if (len(files) != 10 or {f['filename'] for f in files} != expected
            or any(f['status'] != 'modified' for f in files)):
        raise pub.PublicationError('Published commit does not contain exactly ten modified public JSON files.')
    if client.files(sha) != payloads:
        raise pub.PublicationError('Committed JSON bytes differ from the validated payload.')


def verify_live(client, sha, payloads):
    if client.head() != sha:
        raise pub.PublicationError('Remote main changed during verification.')
    for name, content in payloads.items():
        if client.raw(name, sha) != content:
            raise pub.PublicationError('Live raw JSON does not match: ' + name)
    if client.head() != sha:
        raise pub.PublicationError('Remote main changed after live verification.')
