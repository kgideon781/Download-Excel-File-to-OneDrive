# Renewing the OneDrive refresh token

The nightly job signs in as a person using a delegated refresh token. Entra
gives that token **90 days from the moment it is minted**, and nothing extends
it. Using it every night does not help: each run gets a brand new refresh token
back in the response, and that is the one whose clock restarts. This pipeline
discards it, so the token sitting in the `REFRESH_TOKEN` secret dies exactly 90
days after it was created, whatever happens in between.

This is why the pipeline stopped on 24 November 2026. The token was minted on
26 August, the job used it successfully every night until the 23rd, and then it
hit the 90-day wall.

So this has to be done roughly every three months until the app-only migration
lands. You will be reminded: a GitHub issue opens 21 days ahead and counts down.

## Doing it

You need the tenant ID, client ID and client secret of the app registration,
and you must sign in as **the account that owns the workbooks**, which is the
account that consented to this app when it was first set up.

That last part matters more than it looks. Entra records consent per account,
not per app. Signing in as a different colleague lands on "Need admin approval"
even though the pipeline has been working for years, because that person has
never consented to this app and APHRC restricts who may consent to unverified
apps. Pass `--account` so the right identity is used:

```
python get_refresh_token.py --account someone@aphrc.org
```

```
git clone https://github.com/kgideon781/Download-Excel-File-to-OneDrive.git
cd Download-Excel-File-to-OneDrive
pip install requests
python get_refresh_token.py
```

It asks for the three values, opens a browser, and you sign in as the account
that can see the six workbooks. It then writes the new token straight into the
`REFRESH_TOKEN` secret through the GitHub CLI, so the token itself never has to
be copied, pasted or left in your scrollback. It also sets the `TOKEN_ISSUED`
repository variable to today, which makes the countdown exact instead of
estimated.

Then confirm:

```
gh workflow run download-excel.yml --repo kgideon781/Download-Excel-File-to-OneDrive
```

A successful run closes the open token issue by itself.

## If the browser step fails

**"The redirect URI specified in the request does not match"** means the app
registration does not list the loopback address. In Entra, open the app
registration, go to Authentication, add a platform of **Mobile and desktop
applications**, and add:

```
http://localhost:8400/callback
```

An owner of the app registration can do this. It does not need an administrator.

**"Need admin approval"**, or **"AADSTS65001: The user or administrator has not
consented"**, means the account you signed in as has no consent on record for
this app. Microsoft's own default for delegated `Files.Read.All` is that no
admin consent is needed, but a tenant can override that, and APHRC does: the app
registration is an unverified publisher, and user consent is restricted.

Sign in as the account that set the pipeline up and the existing consent
applies, with no administrator involved. If that account no longer works, then
consent itself has gone, and an administrator has to grant it. At that point ask
them for app-only instead (pull request #1), because it removes this renewal
entirely rather than making you repeat it every 90 days.

## If gh is not installed

```
python get_refresh_token.py --print-token
```

That prints the token so you can paste it into the secret at
Settings, Secrets and variables, Actions, `REFRESH_TOKEN`. Clear your terminal
scrollback afterwards, and set the `TOKEN_ISSUED` variable to today's date in
`YYYY-MM-DD` form so the countdown stays accurate.

## Why this keeps happening

Delegated auth is the wrong shape for an unattended job: it borrows a person's
identity, and Microsoft deliberately makes borrowed identities expire. The
permanent fix is app-only authentication, which has no refresh token and nothing
to renew. That work is written and waiting in pull request #1; it needs an
administrator to grant the application permission, and the workbooks to move out
of a personal OneDrive into a SharePoint library.
