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

You need the tenant ID, client ID and client secret of the app registration.

**The client ID must be the exact value in the `CLIENT_ID` repository secret.**
The organisation has more than one app registration, and the older renewal
notes circulating as a Word document list two different ones: the "Configuration
Details" block and Step 1 name a *different* app from the one every token
exchange in the same document uses. Consent is granted per app registration, so
authorizing against the wrong one produces **"Need admin approval"** on an app
described as *unverified*, even though the pipeline has been running happily for
years. That error nearly always means the wrong client ID, not a real permission
problem. Nothing about the account, and no administrator, is involved.

If you do need to pick a particular account at the sign-in prompt:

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

**"Need admin approval"**, on an app shown as *unverified*: check the client ID
first. Consent is recorded against one app registration, and the organisation
has more than one. Authorizing against an app nobody has ever consented to
produces exactly this screen. Use the value in the `CLIENT_ID` secret.

Only if that same client ID still fails has consent genuinely gone, and an
administrator has to grant it. At that point ask them for app-only instead
(pull request #1), because it removes this renewal entirely rather than making
you repeat it every 90 days.

**"Invalid redirect_uri"**: the app registers `http://localhost:8080`, with no
path after it, which is what this script uses. If it was changed, pass the
registered value or re-add that one under Authentication, Mobile and desktop
applications.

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
