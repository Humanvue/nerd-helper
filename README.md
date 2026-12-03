# Kurt's super cool nerd helper

A private, static web app that walks you through building **Power Automate cloud flows** for the
**DoD cloud** (make.powerautomate.appsplatform.us) using **standard connectors only**. Every step
links to Microsoft Learn.

- **Flow Wizard**: pick a recipe, build a sentence, or describe the flow in plain English. You get a
  realistic designer preview with every field called out (red = still needed, green = you filled it,
  sky blue = the tool filled it), optional dependency arrows, and an immersive Guided Build.
- **Error Help**: Mode A matches pasted error text offline. Mode B lets AI read a **redacted** screenshot.
- **Office Toolkit**, **OneNote (v2 plan)**, **Docs Library**.

No build step. It's plain HTML/CSS/JS plus one Cloudflare Pages Function (`functions/api/ai.js`).

## Deploy (one time, about 15 minutes)

### 1. Cloudflare account
1. Go to dash.cloudflare.com → **Sign up** (free plan).

### 2. Connect this repo to Cloudflare Pages
1. Dashboard → **Workers & Pages** → **Create** → **Pages** tab → **Connect to Git**.
2. Authorize GitHub and pick **Humanvue/nerd-helper**.
3. Settings:
   - Production branch: `main`
   - Framework preset: **None**
   - Build command: *(leave empty)*
   - Build output directory: `/`
4. **Save and Deploy**. You get a URL like `https://nerd-helper.pages.dev`.

### 3. Lock it with Cloudflare Access (only you can log in)
1. Dashboard → **Zero Trust** (pick a team name and the **Free** plan; a card may be required but you won't be charged).
2. **Access → Applications → Add an application → Self-hosted**.
   - Name: `nerd-helper`
   - Domain: `nerd-helper.pages.dev`. Add a **second** entry for `*.nerd-helper.pages.dev` so preview builds are locked too.
3. Policy: Action **Allow**, Include → **Emails** → your email address.
4. Login method: **One-time PIN** (it emails you a code, so there's no password to manage).
5. **Adding another user later:** edit the policy and add their email. That's it.

> Tip: Pages also has a shortcut. Project → **Settings → General → Access policy → Enable**. Then edit the policy emails in Zero Trust.

### 4. Turn on AI for Error Help Mode B (optional)
1. Pages project → **Settings → Bindings → Add → Workers AI**.
2. Variable name: `AI` (exactly). Save, then **redeploy** (Deployments → ⋯ → Retry deployment).
3. Workers AI has a free daily allowance. Without the binding, Mode B shows a friendly "not set up" message and Mode A still works.

### 5. Use it from your AUDS computer
Open your `pages.dev` URL in Edge → enter your email → enter the PIN. If the site is blocked by
the network, that's a local policy. Don't try to work around it.

## Privacy rules built in
- Mode A never sends anything anywhere.
- Mode B images are redacted in your browser (black boxes are burned in) and only sent after two confirmations.
- SSN columns are never mapped or copied. Those files match by name and are flagged for review.
- Don't put CUI/PII into the site. It only holds file paths, list names, and column headers.

## Files
| Path | What it is |
|---|---|
| `index.html`, `css/app.css` | Shell and styles |
| `js/app.js` | Pages, router, state (saved in your browser's localStorage) |
| `js/recipes.js` | Roster Merge and Tasking Tracker recipes (nodes, fields, guided steps) |
| `js/catalog.js` | Connector/action catalog, DoD availability, Microsoft Learn links |
| `js/designer.js` | Fake Power Automate designer, callouts, dependency arrows |
| `js/builder.js` | Sentence builder and plain-English matcher |
| `js/errors.js` | Offline error library |
| `functions/api/ai.js` | Workers AI endpoint for Error Help Mode B and plain-English parsing |
| `_headers`, `robots.txt` | Security headers, no indexing |
