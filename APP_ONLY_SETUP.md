# App-only auth setup

What the daily download needs in order to run. Roughly an hour, and most of it
needs a Microsoft 365 administrator.

## Why this changed

The previous script authenticated as a person using a refresh token held in a
GitHub secret. That failed every 90 days, because Microsoft issues a
*replacement* refresh token on every use and the script only printed the
replacement instead of saving it, so the original was replayed until its
inactivity window closed. It expired on 24 November 2026.

It also printed that replacement token, unmasked, into this repository's public
Actions log on every successful run. GitHub masks values registered as secrets;
a token minted mid-run is not one.

App-only has no refresh token. The app authenticates as itself and receives a
one-hour access token per run.

## 1. Put the workbooks in SharePoint

App-only access to a personal OneDrive requires `Files.Read.All` across the
whole tenant, which would let this job read every file belonging to every
person in the organisation. That is far more than it needs.

So the six workbooks move to a document library on a SharePoint site, and the
app is granted that one site. Then it can read that library and nothing else.

1. Create a site, for example **CARTA Dashboard Data**, or pick an existing one.
2. Move or sync these six into its document library:
   - Active fellows PhD status
   - CARTA Fellows Demographics
   - participant list for institutional staff trained
   - Postdoctoral awards to CARTA graduates
   - Fellows secured extra grants
   - Fellows promotions, Recognitions and awards
3. Give whoever maintains them edit access to that library.

This also removes a long-standing fragility: the files currently live in one
person's personal OneDrive, so the pipeline depends on that account continuing
to exist and continuing to share them.

## 2. Register the application

In **Entra ID → App registrations**, either reuse the existing registration or
create one.

1. **API permissions → Add → Microsoft Graph → Application permissions →
   `Sites.Selected`.** Application, not Delegated.
2. **Grant admin consent.**
3. Remove the old delegated `Files.Read.All` permission once this works.
4. **Certificates & secrets → New client secret.** Copy the *value* immediately;
   it is shown once.

Note the expiry you choose. Client secrets expire too, up to 24 months. Put the
date in a calendar. A certificate instead of a secret avoids this, and is worth
doing if you would rather not revisit it.

## 3. Grant the app that one site

`Sites.Selected` grants nothing by itself. An administrator grants each site
explicitly, in Graph Explorer or a script:

```http
GET https://graph.microsoft.com/v1.0/sites/{hostname}:/sites/{site-name}
```

Take the `id`, then:

```http
POST https://graph.microsoft.com/v1.0/sites/{site-id}/permissions
Content-Type: application/json

{
  "roles": ["read"],
  "grantedToIdentities": [
    { "application": { "id": "{client-id}", "displayName": "CARTA Dashboard Downloader" } }
  ]
}
```

`read` is deliberate. The job only reads.

## 4. Configure this repository

**Settings → Secrets and variables → Actions.**

Secrets:

| Name | Value |
| --- | --- |
| `TENANT_ID` | Directory (tenant) ID |
| `CLIENT_ID` | Application (client) ID |
| `CLIENT_SECRET` | The secret value from step 2 |

Variables (not secrets, they are not sensitive and are easier to read in logs):

| Name | Example |
| --- | --- |
| `SHAREPOINT_HOSTNAME` | `aphrcorg.sharepoint.com` |
| `SHAREPOINT_SITE_PATH` | `/sites/CARTADashboard` |
| `SHAREPOINT_LIBRARY` | `Documents` (optional, this is the default) |
| `SHAREPOINT_FOLDER` | optional, to narrow the search to one folder |

**Delete the `REFRESH_TOKEN` secret.** Nothing uses it any more.

## 5. Clean up the exposure

The old token and its replacements sat in public logs.

1. In Entra ID, revoke the app's existing grants and sessions so every
   outstanding refresh token stops working.
2. Delete the old workflow runs, which is what holds the logs:

   ```bash
   gh run list --repo kgideon781/Download-Excel-File-to-OneDrive \
     --workflow download-excel.yml --limit 200 --json databaseId,conclusion \
     --jq '.[] | select(.conclusion=="success") | .databaseId' \
   | xargs -I{} gh run delete {} --repo kgideon781/Download-Excel-File-to-OneDrive
   ```

   Check what it would delete before running it. Deleting runs is permanent.

## 6. Run it

**Actions → Download Excel via App-Only Auth → Run workflow.**

A good run prints the site and library it resolved, then one line per workbook,
then `Downloaded 6 of 6 workbooks`.

If something is wrong it says which thing, and exits non-zero:

| Message | Meaning |
| --- | --- |
| `Authentication failed: 401 invalid_client` | Wrong or expired client secret |
| `Access denied to <site>` | Step 3 was not done, or was done for a different site |
| `Site not found` | `SHAREPOINT_SITE_PATH` is wrong |
| `Library '<name>' not found` | `SHAREPOINT_LIBRARY` is wrong; the message lists what exists |
| `MISSING: <workbook>` | That file is not in the library, or is named differently |

A missing workbook fails the whole run on purpose. Building the dashboard from
a partial set would leave some figures current and others frozen, with nothing
on the page to say which were which.

## A note on noticing

This outage ran for three weeks before anyone spotted it. The job was failing
loudly every night; nobody was watching. Worth adding a notification on failure,
whatever else changes here.
