"""Raise, update and clear a GitHub issue about the OneDrive token's health.

Run after every pipeline run. It keeps at most one open issue, identified by a
marker in the body, and retitles it as the countdown changes so a glance at the
issues list is enough. It closes the issue by itself once a new token is in
place, so a cleared alarm does not need tidying up by hand.

Needs GH_TOKEN with issues:write. No other credentials.
"""

import json
import os
import subprocess
import sys

import token_status

MARKER = '<!-- carta-onedrive-token-alert -->'
REPO = os.environ.get('GITHUB_REPOSITORY', '')
RUN_URL = '%s/%s/actions/runs/%s' % (
    os.environ.get('GITHUB_SERVER_URL', 'https://github.com'),
    REPO, os.environ.get('GITHUB_RUN_ID', ''),
)


def gh(args, check=True):
    result = subprocess.run(
        ['gh'] + args, capture_output=True, text=True,
        encoding='utf-8', errors='replace',
    )
    if check and result.returncode != 0:
        print('[X] gh %s failed: %s' % (' '.join(args), result.stderr.strip()))
    return result


def find_open_issue():
    result = gh([
        'issue', 'list', '--repo', REPO, '--state', 'open',
        '--search', 'carta-onedrive-token-alert in:body',
        '--json', 'number,title', '--limit', '5',
    ])
    if result.returncode != 0:
        return None
    try:
        issues = json.loads(result.stdout or '[]')
    except ValueError:
        return None
    return issues[0] if issues else None


def body_for(status):
    state = status.get('state')
    lines = [MARKER, '']

    if state in ('expired', 'failed'):
        lines += [
            'The nightly OneDrive download is failing, so every figure on '
            'cartafrica.org is frozen at the last successful build.',
            '',
            '**Reason:** %s' % status.get('reason', 'unknown'),
        ]
        if status.get('issued'):
            lines.append('**Token was minted:** %s' % status['issued'])
        lines += [
            '',
            '### What to do',
            '',
            'Mint a new refresh token and paste it into the `REFRESH_TOKEN` secret. '
            'The steps are in [TOKEN_RENEWAL.md](../blob/master/TOKEN_RENEWAL.md); '
            'it takes about two minutes and needs no administrator.',
            '',
            'This issue closes itself on the next successful run.',
        ]
    else:
        lines += [
            'The OneDrive refresh token reaches its 90-day limit on '
            '**%s**, in **%s day(s)**.' % (
                status.get('expires'), status.get('days_remaining')),
            '',
            'Entra fixes this deadline when the token is minted. Using the token '
            'nightly does not extend it, so the pipeline will stop on that date '
            'unless the token is replaced first.',
            '',
            '### What to do',
            '',
            'Mint a new refresh token and paste it into the `REFRESH_TOKEN` secret, '
            'following [TOKEN_RENEWAL.md](../blob/master/TOKEN_RENEWAL.md). '
            'Doing it early costs nothing: the new token simply starts its own 90 days.',
            '',
            'This issue closes itself once the new token is in place.',
        ]

    if status.get('issued_is_estimate'):
        lines += [
            '',
            '> The mint date is estimated from when this pipeline first saw the '
            'current token. Set the `TOKEN_ISSUED` repository variable to the real '
            'date (`YYYY-MM-DD`) to make the countdown exact.',
        ]

    lines += ['', '---', '', 'Raised by [this run](%s).' % RUN_URL]
    return '\n'.join(lines)


def title_for(status):
    if status.get('state') in ('expired', 'failed'):
        return 'CARTA data pipeline is down: OneDrive token needs renewing'
    return 'CARTA OneDrive token expires in %s day(s), on %s' % (
        status.get('days_remaining'), status.get('expires'))


def main():
    if not REPO:
        print('[X] GITHUB_REPOSITORY is not set; nothing to do.')
        return 0

    status = token_status.load()
    if not status:
        print('[*] No token status recorded yet, nothing to report.')
        return 0

    print('[*] %s' % token_status.describe(status))
    existing = find_open_issue()
    healthy = status.get('state') == 'ok'

    if healthy:
        if existing:
            gh(['issue', 'comment', str(existing['number']), '--repo', REPO,
                '--body', 'Resolved: the token is working again and expires on %s, '
                          '%s day(s) from now.' % (status.get('expires'),
                                                   status.get('days_remaining'))])
            gh(['issue', 'close', str(existing['number']), '--repo', REPO])
            print('[+] Closed issue #%s, the token is healthy.' % existing['number'])
        else:
            print('[+] Token is healthy and no alert is open.')
        return 0

    title, body = title_for(status), body_for(status)

    if existing:
        # Retitle rather than comment, so a countdown does not generate a
        # notification every single night.
        if existing['title'] != title:
            gh(['issue', 'edit', str(existing['number']), '--repo', REPO,
                '--title', title, '--body', body])
            print('[+] Updated issue #%s: %s' % (existing['number'], title))
        else:
            print('[*] Issue #%s is already current.' % existing['number'])
        return 0

    result = gh(['issue', 'create', '--repo', REPO, '--title', title, '--body', body])
    if result.returncode == 0:
        print('[+] Opened %s' % result.stdout.strip())
    return 0


if __name__ == '__main__':
    sys.exit(main())
