# Power Tax on Azure

Power Tax for Meta Tax LLC / Daughenbaugh & Company: the web page (`app/`), the server (`api/`, Azure Functions, Node 20)
and the scripts that publish it (`scripts/`). Data is kept in Cosmos DB, files in Blob Storage, and sign-in is Microsoft 365
(Static Web Apps) and, on client sites, Power Firm.

| Folder | What it is |
|---|---|
| `app/index.html` | The whole Power Tax page (built from the page source; same page as the claude.ai version) |
| `app/staticwebapp.config.json` | Web site settings (the sign-in block is added by `update.sh` where needed) |
| `api/src/functions/` | Server: data, AI, Teams/SharePoint, files, backups, IRS forms, books import, Power Firm, nightly scan, lock |
| `api/src/lib/` | Sign-in and permissions, Cosmos store, Blob storage, Microsoft Graph, Power Firm portal, usage |
| `scripts/` | `update.sh`, `update-all-sites.sh`, `new-client-site.sh`, `setup-teams.sh`, `connect-books.sh` |
| `test/server.js` | Local stand-in for Azure with simulated Microsoft 365, Power Firm and AI (testing only) |

All commands run in **Azure Cloud Shell (Bash)** from this folder: `git clone https://github.com/mdaughe1/powertax-azure && cd powertax-azure`.

## Publish an update
* The firm's own site (`rg-powertax`): `bash scripts/update.sh`
* One client's site: `RG=rg-pt-<name> bash scripts/update.sh`
* Every site at once: `bash scripts/update-all-sites.sh`

## Client sites (one private site per Power Firm client account)
`bash scripts/new-client-site.sh <short-name> <power-firm-account-code>` creates a completely separate copy for that client:
its own resource group (`rg-pt-<name>`), Cosmos DB, storage (documents and backups), server and web address, and its own
Power Firm key (asked for without echoing; it is stored only in that site's settings). Nothing is shared with the firm's
site or with other clients. The AI key is copied from the firm's site so AI use is billed through Power Firm.

After it finishes, set the site's sign-in address in Power Firm to `https://<site>/api/portal/signin`.

### Power Firm connection (client sites)
Settings: `PORTAL_URL`, `PORTAL_KEY`, `PORTAL_ACCOUNT`, `PORTAL_APP` (default `tax`), `SESSION_SECRET`.
* **People and administrators are managed in Power Firm (People).** Whoever signs in, with their Microsoft 365 account
  or through Power Firm, must be a member of the site's account; their Power Tax user is created automatically:
  Power Firm *admin* → Administrator, *user* → Preparer (an administrator can change it in Power Tax), *customer* → Read-only.
  Access is re-checked with Power Firm every minute; removing someone in Power Firm removes their access.
* **Sign-in from Power Firm**: the portal opens `/api/portal/signin?pp_token=…`; the token is checked with the portal and a
  12-hour sign-in cookie is set.
* **Billing**: before each AI request the account's prepaid credits are checked (`/api/apps/credits`); after it, the tokens
  are reported (`/api/usage/ingest`, source `claude`). Data and file storage are reported every 6 hours
  (`data-storage`, `file-storage`). Only totals are sent – never client or tax data. Administrator › Firm › Power Firm usage
  shows what was reported.

## Nightly Teams scan and client listings
Timer `nightlyScan` (06:05 UTC ≈ just after midnight US Central; `NIGHTLY_SCHEDULE` to change):
1. New files anywhere in a client's channel Files (channel root, the Power Tax folder, a year folder or a section folder)
   are read by Claude, moved into the right `Power Tax › <year> › <section>` folder, added to the return's documents
   (Power Tax places the amounts on the return when the return is opened) and checked off against the organizer's
   document requests with a date stamp. `00 Permanent information` is never touched.
2. Every 4 days an updated listing (documents still needed, questions to answer, files received) is posted to the client's
   channel through its Teams Workflow link, until an administrator turns it off for that return or the year is locked.

Firm switches: Administrator › Firm › Nightly Teams scan & client listings. "Run nightly scan now" runs it on demand.

## Locking a tax year (Teams files read only)
Locking a year in Power Tax makes the return, organizer and documents read only and stops sync, the scan and listings.
The client's Teams files for that year are made read only with a Microsoft 365 **retention label** that marks items as a
locked record. One-time setup in **Microsoft Purview** (compliance.microsoft.com), by a Microsoft 365 administrator:
1. Records management (or Data lifecycle management) › **Retention labels** › Create a label named **Power Tax Locked**.
2. Retention settings: retain items for the period you keep tax files (for example 7 years); choose **Mark items as a record**.
3. **Publish** the label to SharePoint sites (all sites, or the sites behind the client Teams).
   Publishing can take up to a day before the label can be applied.
4. If you use another name, enter it in Administrator › Firm › "Retention label used to lock Teams files".

Unlocking removes the label. If Microsoft 365 refuses to remove a record label, a SharePoint site owner can remove it from
the file's details pane.

## Teams & SharePoint sync
`bash scripts/setup-teams.sh` (or `RG=rg-pt-<name> bash scripts/setup-teams.sh`, signed in to that client's Microsoft 365
tenant with `az login --tenant …`) creates the app registration, grants it Teams read and file read/write permissions with
admin consent, and stores its credentials in the site's Function App settings.

## Power Books / Power Audit
`bash scripts/connect-books.sh` creates the shared keys that let Power Tax read trial balances from Power Books and
engagement financials from Power Audit (read only).

## Testing locally
`cd api && npm ci && cd .. && FAKE_AI=1 FAKE_GRAPH=1 FAKE_PORTAL=1 PORT=4391 node test/server.js`, then open
http://localhost:4391 (sign in through the fake portal with `/api/portal/signin?pp_token=owner%40client.test`).
