"""Mint a new delegated refresh token for the CARTA data pipeline.

Run this on your own machine, not in CI. It opens a browser, you sign in as
yourself, and it stores the resulting refresh token straight into the
REFRESH_TOKEN repository secret so the value never has to be copied by hand.

    python get_refresh_token.py

Sign in as the account that OWNS the workbooks and set this pipeline up
originally, not as yourself. Entra records consent per account: signing in as a
colleague who has never consented to this app lands on "Need admin approval",
even though the app is already working for someone else. Use --account to be
sure.

Requires: pip install requests, and the GitHub CLI (gh) if you want the secret
written for you.
"""

import argparse
import getpass
import json
import os
import subprocess
import sys
import threading
import urllib.parse
import webbrowser
from datetime import date, timedelta
from http.server import BaseHTTPRequestHandler, HTTPServer

import requests

SCOPE = 'https://graph.microsoft.com/Files.Read.All offline_access'

# Must match a redirect URI registered on the app, exactly, including the
# absence of a trailing path. 8080 is what the original CARTA-Token-Refresh
# helper used, so it is the one already registered.
PORT = 8080
REDIRECT_URI = 'http://localhost:%d' % PORT
DEFAULT_REPO = 'kgideon781/Download-Excel-File-to-OneDrive'
LIFETIME_DAYS = 90

PAGE = """<!doctype html><meta charset="utf-8"><title>CARTA</title>
<body style="font:16px/1.5 system-ui;margin:4rem auto;max-width:34rem;color:#222">
<h2 style="color:#008752">%s</h2><p>%s</p></body>"""

_captured = {}


class Handler(BaseHTTPRequestHandler):
    def do_GET(self):
        query = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query)
        _captured.update({k: v[0] for k, v in query.items()})
        ok = 'code' in _captured
        self.send_response(200)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self.end_headers()
        if ok:
            page = PAGE % ('Signed in', 'You can close this tab and return to the terminal.')
        else:
            page = PAGE % ('Sign-in failed',
                           _captured.get('error_description', 'No authorization code was returned.'))
        self.wfile.write(page.encode('utf-8'))

    def log_message(self, *args):
        pass  # keep the terminal clean


def capture_code(auth_url):
    """Serve one request on localhost and return the authorization code."""
    try:
        server = HTTPServer(('127.0.0.1', PORT), Handler)
    except OSError as exc:
        print('[X] Could not listen on port %d: %s' % (PORT, exc))
        return manual_code(auth_url)

    print('[*] Opening your browser. Sign in as the account that can see the workbooks.')
    print('[*] If nothing opens, paste this into a browser:\n\n%s\n' % auth_url)
    threading.Thread(target=webbrowser.open, args=(auth_url,), daemon=True).start()

    server.timeout = 300
    server.handle_request()
    server.server_close()

    if 'code' in _captured:
        return _captured['code']
    if 'error' in _captured:
        print('[X] Entra returned an error: %s' % _captured.get('error_description', _captured['error']))
        return None
    print('[X] Timed out waiting for the browser.')
    return manual_code(auth_url)


def manual_code(auth_url):
    print('\n[*] Falling back to manual mode.')
    print('[*] Open this URL, sign in, then copy the whole address bar afterwards:\n\n%s\n' % auth_url)
    pasted = input('Paste the full redirect URL here: ').strip()
    query = urllib.parse.parse_qs(urllib.parse.urlparse(pasted).query)
    if 'code' not in query:
        print('[X] That URL has no ?code= in it.')
        return None
    return query['code'][0]


def store(repo, name, value, kind='secret'):
    """Write a secret or variable through gh, without it touching the shell."""
    try:
        result = subprocess.run(
            ['gh', kind, 'set', name, '--repo', repo, '--body-file', '-'],
            input=value, capture_output=True, text=True, encoding='utf-8',
        )
    except FileNotFoundError:
        print('[!] The GitHub CLI (gh) is not installed, so %s was not written.' % name)
        return False
    if result.returncode != 0:
        print('[X] gh %s set %s failed: %s' % (kind, name, result.stderr.strip()))
        return False
    print('[+] %s %s updated on %s' % (kind.capitalize(), name, repo))
    return True


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--repo', default=DEFAULT_REPO,
                        help='repository whose REFRESH_TOKEN secret to update')
    parser.add_argument('--print-token', action='store_true',
                        help='print the token instead of storing it (avoid: it ends up in scrollback)')
    parser.add_argument('--account', default='',
                        help='sign in as this account, e.g. someone@aphrc.org. Consent in '
                             'Entra is recorded per account, so this must be the account that '
                             'owns the workbooks and has already consented to this app.')
    args = parser.parse_args()

    tenant = (os.environ.get('TENANT_ID') or input('Tenant ID: ')).strip()
    client = (os.environ.get('CLIENT_ID') or input('Client ID: ')).strip()
    # Consent lives on a specific app registration. Authorizing against a
    # different one of the organisation's apps produces "Need admin approval"
    # even though the pipeline has been running happily for years. This must be
    # the same value as the CLIENT_ID repository secret.
    print('[*] Using client %s...%s. This MUST match the CLIENT_ID secret.'
          % (client[:8], client[-4:]) if len(client) > 12 else '[*] Using the client id given.')
    secret = (os.environ.get('CLIENT_SECRET') or getpass.getpass('Client secret (hidden): ')).strip()
    if not (tenant and client and secret):
        print('[X] Tenant ID, client ID and client secret are all required.')
        return 1

    base = 'https://login.microsoftonline.com/%s/oauth2/v2.0' % tenant
    params = {
        'client_id': client,
        'response_type': 'code',
        'redirect_uri': REDIRECT_URI,
        'response_mode': 'query',
        'scope': SCOPE,
        'prompt': 'select_account',
    }
    if args.account:
        # Entra records consent per account. Signing in as the wrong colleague
        # lands on "Need admin approval" even when the app is already consented
        # to by the account that owns the files.
        params['login_hint'] = args.account
        print('[*] Signing in as %s.' % args.account)
    auth_url = base + '/authorize?' + urllib.parse.urlencode(params)

    code = capture_code(auth_url)
    if not code:
        print('\n[!] Two things commonly go wrong here.')
        print('    "Need admin approval": consent is recorded per account, and the')
        print('    account you signed in as has none. Re-run with --account set to')
        print('    the colleague who owns the workbooks and set this up originally.')
        print('    "Redirect URI does not match": add %s' % REDIRECT_URI)
        print('    to the app registration under Authentication, '
              'Mobile and desktop applications.')
        return 1

    print('[*] Exchanging the authorization code for tokens...')
    response = requests.post(base + '/token', timeout=30, data={
        'grant_type': 'authorization_code',
        'client_id': client,
        'client_secret': secret,
        'code': code,
        'redirect_uri': REDIRECT_URI,
        'scope': SCOPE,
    })

    if response.status_code != 200:
        detail = ''
        try:
            detail = response.json().get('error_description', '')
        except ValueError:
            detail = response.text
        print('[X] Token exchange failed (%s): %s' % (response.status_code, detail.split(' Trace ID:')[0]))
        return 1

    payload = response.json()
    token = payload.get('refresh_token')
    if not token:
        print('[X] No refresh token came back. Check that offline_access is in the scope.')
        return 1

    minted = date.today()
    expires = minted + timedelta(days=LIFETIME_DAYS)
    print('\n[+] New refresh token minted on %s.' % minted.isoformat())
    print('[+] It will stop working on %s. Using it nightly does NOT extend that.' % expires.isoformat())

    if args.print_token:
        print('\n%s\n' % token)
        print('[!] Paste that into the REFRESH_TOKEN secret, then clear your scrollback.')
    else:
        if not store(args.repo, 'REFRESH_TOKEN', token):
            print('\n[!] Re-run with --print-token to copy it across by hand.')
            return 1
        store(args.repo, 'TOKEN_ISSUED', minted.isoformat(), kind='variable')
        print('\n[+] Done. Run the workflow now to confirm:')
        print('    gh workflow run download-excel.yml --repo %s' % args.repo)

    return 0


if __name__ == '__main__':
    sys.exit(main())
