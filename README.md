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

## Client replies in Teams
Every listing numbers the document requests (D1, D2 …) and questions (Q1, Q2 …) and tells the client to reply to the
post. Every hour (and in the nightly run) Power Tax reads replies to the listing, plus new channel messages that use the
numbers, and updates the organizer:
- `Q2 Yes – we sold the rental in June` → answer Yes with the explanation; `Q4 No`; `Q3 N/A`
- `D3 attached` (file attached to the reply) → checked off as received, the file filed and linked to the request
- `D5 don't have one this year` → marked N/A with the client's note; `D2 will send next week` → note only
Replies without numbers are read by Claude when AI is on. Everything is date stamped "from Teams" with the client's name,
the reply text is kept on the Organizer page (Replies from Teams), and a short thank-you is posted. Requests the firm
already checked off are not changed. Switches: Administrator › Firm (read replies, post thank-you).
Needs the Graph application permission **ChannelMessage.Read.All**: run `bash scripts/setup-teams.sh` again (it adds
the permission and keeps the existing secret). If Microsoft answers that the API is protected, the tenant administrator
must request access to Teams protected APIs for the app (Microsoft's "Protected APIs in Microsoft Teams" form).

## Client uploads and the Excel questionnaire

Each year folder in the client's Teams channel gets a **Client uploads** folder
(`Power Tax › <year> › Client uploads`). Clients drop all their tax documents there. On every sync (the Sync button
or the nightly scan) Claude reads each file, fills what it can on the return, checks off the matching D# request and
moves the file to the right section folder.

- **Permanent records** – driver's licenses, state IDs, passports, birth certificates, Social Security cards, voided
  checks and bank letters go to `00 Permanent information`. Birth dates, ID number / state / issue / expiry dates
  (Identity verification section) and the routing number, account number and account type for direct deposit are
  filled on the return. Values typed by hand are never overwritten – a difference shows as an alert instead (without
  the numbers). ID numbers and bank details are hidden from users without client-PII access.
- **Excel questionnaire** – `<year> Tax Questionnaire.xlsx` is placed in `10 From your preparer` with the first
  listing (and refreshed when new personal details arrive). It has Yes / No / N/A check boxes with an explanation
  column, the document checklist with a status drop-down, and a Personal info sheet pre-filled with everything already
  known. When the client uploads it back, the answers, document statuses and personal details are applied to the
  organizer and return, and the file is filed under Other support. The Organizer page also has Download, Put in
  client's Teams folder and Read completed… buttons.
- **Listings list only what is still outstanding** ("<year> tax documents – still needed"), with upload instructions.

## Client connection: Microsoft Teams, Dropbox, Google Drive or Zoho WorkDrive

Administrator › Firm › **Client connection** chooses where each client's shared folder lives. Clients already set up keep their
folders; new client folders go to the platform in use. Everything above (Client uploads, permanent records, the questionnaire,
outstanding-only listings, replies, the nightly scan, locking) works on all four.

| | Teams | Dropbox / Google Drive / Zoho WorkDrive |
|---|---|---|
| Client folder | The Files tab of the client's channel | `<firm folder>/<Client name>`, made and shared with the client's email from the Organizer (Client's … folder › Create & share folder) |
| Listing | Posted in the channel (Teams Workflow link) | Emailed from the client mailbox with step-by-step upload instructions and a link to Client uploads, the questionnaire attached (without personal details), and `<year> Still needed.txt` in 10 From your preparer |
| Client answers | Reply to the post | Reply to the email (attachments are saved to Client uploads), or type after "Your answer:" in the Still needed file and upload it |
| Lock | Retention label | Dropbox file locks (plans with file locking) · Google read-only restriction · Zoho: locked in Power Tax only |

Set up once per firm, in Azure Cloud Shell:

```bash
bash scripts/setup-teams.sh        # Microsoft 365 – also adds Mail.Send and Mail.Read for client email
bash scripts/connect-dropbox.sh    # Dropbox app (add sharing.read and sharing.write; Full Dropbox recommended)
bash scripts/connect-google.sh     # Google OAuth client with the Drive API
bash scripts/connect-zoho.sh       # Zoho API console "Server-based application"
```

Then in Administrator › Firm › Client connection: **Connect** the platform (sign in with the firm's account), enter the
**client mailbox** (e.g. tax@yourfirm.com), **Send test email**, and **Save**.

Limit the Power Tax app registration to that one mailbox (Exchange Online PowerShell, once):

```powershell
New-ApplicationAccessPolicy -AppId <GRAPH_CLIENT_ID> -PolicyScopeGroupId tax@yourfirm.com -AccessRight RestrictAccess -Description "Power Tax client mailbox"
```

Notes: Google Drive needs the full `drive` scope (clients upload into folders the firm owns); keep the OAuth consent screen
"Internal" for Google Workspace or add the firm account as a test user. Zoho WorkDrive's sharing role is `ZOHO_EDITOR_ROLE`
(default 3) – if clients can't upload, check the role id in Zoho's WorkDrive API documentation (Permissions) and set it in the
Function App settings. Word and PowerPoint files outside Microsoft 365 are read by name only (spreadsheets, PDFs, images and text
are read in full). Emails are matched to clients by the address they come from (client record, taxpayer and spouse email).

## Document review, filing and working papers

- **Nothing scanned goes on the return by itself.** Figures the AI reads from documents (in the browser or in the nightly scan, including ID and voided-check details in *00 Permanent information*) wait in **Documents & AI → To review**. Approve or reject each entry, everything from one document, the ticked entries, or all at once. If a preparer already typed a different amount, the entry is held until someone clicks **Replace**. **Undo** puts an approved entry back to review and recalculates the field from what is still approved. Approved ID and bank details are written into the client's questionnaire on the next nightly run.
- **Reclassify files.** Each document has a working-paper reference (A-1, B-2 … by section folder; P = permanent information, U = client uploads). Choose another folder from the file list to move it: the file is moved in Teams, Dropbox, Google Drive or Zoho WorkDrive, gets a new reference, and the move is recorded in the audit log.
- **PDF copies with notes.** Every document (PDF, image, Excel, CSV, text, Word converted by Microsoft 365) gets a PDF copy kept in Power Tax storage. The copy starts with a notes page listing what was taken from the document and where it is on the return, with links that open that field. The original file is attached inside the PDF, and each page is stamped with its W/P reference. Copies are made automatically after approval and rebuilt when entries or folders change.
- **Tags to the return.** Fields filled from documents show a chip (for example *📄 A-1 W-2*). Click it for the document's details; click *→ Section › Field* anywhere to jump to that entry on the return.
- **Working-paper binder.** **Build workpaper binder** makes one PDF: a cover, an index with page links, a return summary, lead sheets for each section (return value, source documents, and a check: *Agrees to source*, *Differs by $x*, *No source document* or *To review*), then every document copy. Working papers are internal and never placed in the client's shared folder.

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

## Power Books, Power Audit, Power Sales and Power Time
`bash scripts/connect-books.sh` creates the shared keys that let Power Tax
- read trial balances from Power Books and engagement financials from Power Audit (read only);
- look up Power Sales orders (budgeted hours and fee) for the time budget on a return — firm site only;
- send time recorded on a return to Power Time (Power Firm client apps, `mldc-power-apps`) for the firm's Power Firm account.
It asks for the firm's Power Firm account code if the site doesn't already have `PORTAL_ACCOUNT`. Keys are never printed.
Power Sales needs its `/api/integrations/power-tax/orders` route and Power Time its `/integrations/power-tax/time`
route (both in their own repositories).

## Terms of Service
Every administrator and user accepts the current terms (Circular 230, IRC §§7216/6713, the FTC Safeguards Rule and
Publication 4557, §6695(g), HIPAA business-associate terms, AI review, records) before seeing any client data. The server
stamps name, time, email and IP and writes an activity entry. Changing `TERMS_VERSION` (app setting and the page) asks
everyone again. Firm policies can be added in Administrator › Firm › Terms of Service.

## Engagement time and budget
Each return has Time & budget (client tax menu › Engagement, or the ⏱ Time chip in the header): a start/stop clock,
manual entries, and budgeted vs actual hours from the attached Power Sales order. Time is posted to Power Time
automatically unless turned off in Administrator › Firm › Time. Alerts warn at 80% and over budget.

## File storage: Azure or the firm's own Dropbox
Client documents are kept in the site's Azure storage unless an administrator chooses Dropbox (asked once at first
administrator sign-in, and any time in Administrator › Firm › File storage). Google Drive and Zoho WorkDrive are listed
as coming later.
1. Make a Dropbox app (dropbox.com/developers/apps → Scoped access → App folder; permissions files.metadata.read/write,
   files.content.read/write, account_info.read).
2. `bash scripts/connect-dropbox.sh` (or `RG=rg-pt-<name> …`): prints the Redirect URI to add to the Dropbox app and
   stores the app key and secret (typed hidden) in the Function App settings.
3. In Power Tax: Administrator › Firm › File storage › Dropbox › Connect Dropbox, sign in to Dropbox, then Save.
New documents go to `/Power Tax/<client>/<year> <form>/`. Earlier documents keep opening from Azure, or click
"Move … earlier documents to Dropbox". The Dropbox connection is kept encrypted on the server; documents in Dropbox are
not counted as Power Firm file storage. AI working files and IRS form templates always stay in Azure.

## Testing locally
`cd api && npm ci && cd .. && FAKE_AI=1 FAKE_GRAPH=1 FAKE_PORTAL=1 FAKE_SALES=1 FAKE_DROPBOX=1 PORT=4391 node test/server.js`, then open
http://localhost:4391 (sign in through the fake portal with `/api/portal/signin?pp_token=owner%40client.test`).
