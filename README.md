# Kurt's super cool nerd helper

A private, static web app that walks you through building **Power Automate cloud flows** for the
**DoD cloud** (make.powerautomate.appsplatform.us) using **standard connectors only**. Every step
links to Microsoft Learn.

- **Flow Wizard**: pick a recipe, build a sentence, or describe the flow in plain English. You get a
  realistic designer preview with every field called out (red = still needed, green = you filled it,
  sky blue = the tool filled it), optional dependency arrows, and an immersive Guided Build.
- **Plain-English drafts** can take pictures (whiteboard photos, screenshots) and documents (PDF, Word, Excel, PowerPoint, CSV). Documents are read in the browser and shown as editable text; pictures get black-box redaction and only go to the AI in Mode B after two confirmations.
- **Error Help**: Mode A matches pasted error text or attached documents (error text, flow code, run history CSV, PDF, Office files) offline. Mode B lets AI read a **redacted** screenshot and/or those documents.
- **Docs Library** ("Find docs for this file": scans a flow export .zip, Peek-code JSON, SOP or error log offline, links the matching Learn pages and flags premium connectors).
- **Office Toolkit** ("What can I automate with this file?": drop in a roster, tracker, training workbook or MTOE; it reads only headers and fills the matching recipe), **OneNote** (match your existing page: attach an exported page or paste its table, and the Training Plan Page flow copies its columns), **Line & Block** (SharePoint view JSON, a printable chart from a CSV/Excel/Word export, and an MTOE/TDA importer that builds the Positions rows; all kept in the browser tab), **Docs Library**.

**Training Calendar Sync** (v2, Dec 2026): the master training workbook is the only source *and* the log. Three flow-owned columns (Outlook meeting ID, sync status, fingerprint) replace the old SharePoint sync-log and audience-map lists. Each row gets one Decision (create / update / cancel / invalid / none); a row set to No cancels its meeting, deleting a row cancels nothing. Meetings can go on a shared mailbox calendar (e.g. a staff section mailbox) shared with you as Can edit. Attendees are typed as emails in the row. Optional Reminder_Minutes and Show_As columns set each meeting's reminder and free/busy (suspenses: Free, 1 day).

**Echelon Approval Chain** (Dec 2026, email version): a SharePoint list item (e.g. a FIS OML nomination from the list form) is routed FTS POC → Company CDR → BN CDR → MSC/BDE CDR by email. Each approver gets edit access to that one item (SharePoint REST: breakroleinheritance + addroleassignment, removed after they act), sets **Approver Decision** (Approve / Deny) with a required **Approver Comment**, and picks the next approver in the next person column. The flow checks who saved it, bounces bad edits with an email saying why, and emails everyone who touched the item plus a section mailbox. Deny returns it to the Soldier, who sets Resubmit. **Approval Chain Reminders** is a companion daily flow. SharePoint + Outlook only (the Teams card actions would not import in the Army DoD tenant). Built by `js/approval.js`.

**Training Week Ahead Digest**: every Monday, one email with the next 7 days from the same workbook plus any row the sync could not put on the calendar.

**Review & export extras**: *Upgrade my export* reads the Excel, calendar and OneNote IDs out of a flow you already exported (in the browser) so the package needs no re-picking; *Workbook template* downloads a blank master training workbook with the drop-downs, pop-up checks and colour rules; *One-page SOP* opens a print-ready SOP for the flow.

**Failure alerts** in every recipe: the flow is built inside a **Try** scope; a **Catch** scope (Run after: has failed / has timed out) uses `result('Try')` to email you the failed step, the error and a link to the run, then **Terminate** marks the run Failed. Microsoft's documented pattern, standard connectors only.

**Copy actions** (experimental, recipe Preview): copies a whole Scope of actions as the JSON the *new* designer uses for copy/paste, so you can paste it with **+ → Paste an action**. Every recipe has a Try box (the whole flow after the trigger, with your values filled in) and a Catch box. Operation IDs and parameter keys match Microsoft's connector reference. Connector cards may ask you to pick your connection after pasting; calendar, OneNote notebook/section and sometimes Excel file pickers must be re-picked from their dropdowns (the card lists which).

**Flow package** (experimental, recipe Preview): downloads the whole flow (Recurrence trigger + Try + Catch, your values filled in) as a .zip for **My flows → Import → Import Package (Legacy)**. The layout matches real exported packages. On import you choose Create as new or Update and pick your connections. Built in the browser tab; nothing is uploaded. Needs the Environment Maker role and isn't available if your admin forces new flows into Dataverse solutions.

**Pre-fill from attachments** (Plain-English drafts): attached documents are scanned in the browser for SharePoint links (site, list, library, folder, file path, including sharing links), document names, table column headers and key columns (DoD ID, IPPSA, GCSS, email). A "Found in your attachments" box shows what was found; fields in drafts **and** the built-in recipes offer these as suggestions, and draft fields with exactly one match are filled in. SSN columns are never offered. Personal OneDrive links are skipped.

**Move settings** (header link): export your recipe values to a small JSON file at home and import it on your work computer. Attachments and chart data are never included.

No build step. It's plain HTML/CSS/JS plus a tiny Cloudflare Worker for the AI endpoint.

## Deploy (one time, about 15 minutes)

### 1. Cloudflare account
1. Go to dash.cloudflare.com → **Sign up** (free plan).

### 2. Connect this repo (Cloudflare Workers)
1. Sidebar → **Compute → Workers & Pages → Create application → Import a repository** → pick **Humanvue/nerd-helper**.
2. Project name `nerd-helper`. Leave Build command **blank**. Deploy command `npx wrangler deploy` (default).
3. **Enable Preview builds: Off.** **Protect with Cloudflare Access: On.**
4. **Deploy**. `wrangler.jsonc` already sets up the site files, the `/api/ai` endpoint, and the Workers AI binding `AI`.

### 3. Who can log in (Cloudflare Access)
1. Sidebar → **Zero Trust → Access → Applications** → open the app created for `nerd-helper`.
2. Policy: Action **Allow**, Include → **Emails** → your email. Login method: **One-time PIN**.
3. To add another user later, add their email to that policy.

### 4. AI for Error Help Mode B
Already wired by `wrangler.jsonc`. Workers AI has a free daily allowance.

### 5. Use it from your AUDS computer
Open your `workers.dev` URL in Edge → enter your email → enter the PIN. If the site is blocked by
the network, that's a local policy. Don't try to work around it.

## Privacy rules built in
- Mode A never sends anything anywhere.
- Attachments are kept in memory only (never saved). Mode B images are redacted in your browser (black boxes are burned in) and only sent after two confirmations.
- SSN columns are never mapped or copied. Those files match by name and are flagged for review.
- Excel and CSV attachments on flow drafts are read as **column headers only** (no data rows, SSN/SSAN columns removed), so nothing from the rows can reach the AI in Mode B. Error Help keeps CSV rows (run history needs them) but removes SSN/SSAN columns.
- Don't put CUI/PII into the site. It only holds file paths, list names, and column headers.

## Files
| Path | What it is |
|---|---|
| `index.html`, `css/app.css` | Shell and styles |
| `js/app.js` | Pages, router, state (saved in your browser's localStorage) |
| `js/recipes.js` | Recipes: Roster Merge, Tasking Tracker, Suspense Reminders, Outlook Group Sync, Training Calendar Sync, Training Week Ahead Digest, Monthly Personnel Page, Monthly Training Plan Page, Living Line & Block |
| `js/catalog.js` | Connector/action catalog, DoD availability, Microsoft Learn links |
| `js/designer.js` | Fake Power Automate designer, callouts, dependency arrows |
| `js/builder.js` | Sentence builder and plain-English matcher |
| `js/errors.js` | Offline error library |
| `js/clip.js` | Copy actions (experimental): pasteable Scope JSON for the new designer |
| `js/prefill.js` | Pre-fill: SharePoint links, document names, headers and key columns found in attachments |
| `js/flowpkg.js` | Flow package (experimental): Import Package (Legacy) .zip, built and zipped in the browser |
| `js/wbtemplate.js` | Blank master training workbook (.xlsx) built in the browser |
| `js/sop.js` | One-page SOP generator |
| `js/attach.js` | In-browser text extraction for attachments (zip/Office XML, text PDFs) |
| `wrangler.jsonc`, `worker/index.js`, `.assetsignore` | Workers config and entry (serves the site and `/api/ai`) |
| `functions/api/ai.js` | Workers AI endpoint for Error Help Mode B and plain-English parsing |
| `_headers`, `robots.txt` | Security headers, no indexing |
