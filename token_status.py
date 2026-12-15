"""Shared helpers for tracking the age of the delegated refresh token.

Entra kills a work-account refresh token 90 days after it is ISSUED. Redeeming
it does not extend that deadline: the extension goes to the new refresh token
returned in the response, which this pipeline discards. So the expiry date is
fixed the moment the token is minted, and can be predicted exactly.

The expiry date is derived from, in order of preference:
  1. The TOKEN_ISSUED repository variable (YYYY-MM-DD), set when the token is
     pasted into the REFRESH_TOKEN secret. Exact.
  2. The date this pipeline first saw the current token value. Accurate as long
     as the token is put into the secret soon after it is minted.

The token value itself is never stored or printed. Only a short, salted-by-length
SHA-256 prefix is kept, so a changed token can be detected without the file
revealing anything about it.
"""

import hashlib
import json
import os
from datetime import date, datetime, timedelta, timezone

STATUS_PATH = os.path.join('data', 'token_status.json')

# Entra's maximum inactive/absolute lifetime for a work-account refresh token.
LIFETIME_DAYS = 90

# Start warning this many days before the token dies.
WARN_WITHIN_DAYS = 21


def fingerprint(token):
    """A short, non-reversible marker for a token value."""
    digest = hashlib.sha256(token.encode('utf-8')).hexdigest()
    return digest[:12]


def _today():
    return datetime.now(timezone.utc).date()


def _parse_date(value):
    try:
        return date.fromisoformat(str(value)[:10])
    except (TypeError, ValueError):
        return None


def load():
    try:
        with open(STATUS_PATH, 'r', encoding='utf-8') as handle:
            return json.load(handle)
    except (OSError, ValueError):
        return {}


def save(status):
    os.makedirs(os.path.dirname(STATUS_PATH), exist_ok=True)
    with open(STATUS_PATH, 'w', encoding='utf-8') as handle:
        json.dump(status, handle, indent=2, sort_keys=True)
        handle.write('\n')


def record_success(token):
    """Update the status file after a successful token redemption."""
    today = _today()
    previous = load()
    marker = fingerprint(token)

    rotated = previous.get('fingerprint') not in (None, marker)
    first_seen = _parse_date(previous.get('first_seen'))
    if rotated or first_seen is None:
        first_seen = today

    # An explicit mint date always wins over the first-seen estimate.
    declared = _parse_date(os.environ.get('TOKEN_ISSUED', '').strip())
    issued = declared or first_seen
    expires = issued + timedelta(days=LIFETIME_DAYS)
    remaining = (expires - today).days

    status = {
        'state': 'warning' if remaining <= WARN_WITHIN_DAYS else 'ok',
        'fingerprint': marker,
        'first_seen': first_seen.isoformat(),
        'issued': issued.isoformat(),
        'issued_is_estimate': declared is None,
        'expires': expires.isoformat(),
        'days_remaining': remaining,
        'last_success': today.isoformat(),
        'last_checked': today.isoformat(),
        'rotated_since_last_run': rotated,
    }
    save(status)
    return status


def record_failure(reason, issued_hint=None):
    """Update the status file after a failed token redemption."""
    today = _today()
    status = load()
    issued = _parse_date(issued_hint) or _parse_date(status.get('issued'))

    status.pop('rotated_since_last_run', None)
    status.update({
        'state': 'expired' if issued_hint else 'failed',
        'reason': reason,
        'last_checked': today.isoformat(),
        'days_remaining': 0,
    })
    if issued:
        status['issued'] = issued.isoformat()
        status['issued_is_estimate'] = False
        status['expires'] = (issued + timedelta(days=LIFETIME_DAYS)).isoformat()
    save(status)
    return status


def describe(status):
    """A one-line human summary, safe to print anywhere."""
    state = status.get('state')
    if state in ('expired', 'failed'):
        return 'Token is not working: %s' % status.get('reason', 'unknown reason')
    remaining = status.get('days_remaining')
    qualifier = ' (estimated)' if status.get('issued_is_estimate') else ''
    return 'Token expires %s, %s day(s) from now%s' % (
        status.get('expires'), remaining, qualifier,
    )
