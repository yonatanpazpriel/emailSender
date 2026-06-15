# fakeYAMM

A free Google Apps Script mail-merge tool with a full web-app UI. Send personalized bulk emails from a Google Sheet — no external hosting, no paywall, no tracking. Built to unlock Google Workspace's native ~1,500 emails/day.

See [prd.txt](prd.txt) for the full product spec.

## Features

- Three-tab web app (Send / Templates / Contacts) — no need to touch the Sheet directly
- Reusable named templates with `{{ColumnHeader}}` merge tokens
- Per-row send status (`Sent ✓ [timestamp]` / `Error: …`) so re-runs never double-send
- CSV import (replace or append), inline add/delete, status reset (all or selected)
- Live remaining-quota and sender display

## Files

| File | Purpose |
|---|---|
| `Code.gs` | Merge engine, sheet init, quota/send info, preview |
| `Templates.gs` | Template CRUD |
| `Contacts.gs` | Contact CRUD, CSV import, status reset |
| `WebApp.gs` | `doGet()` + `include()` |
| `index.html` | App shell, shared CSS/JS, tab routing |
| `send.html` / `templates.html` / `contacts.html` | Tab UIs |
| `appsscript.json` | Manifest (scopes, web-app config) |

## Setup

Requires Node + [clasp](https://github.com/google/clasp).

1. Create a Google Sheet in the account you'll send from.
2. In the Sheet: **Extensions → Apps Script** (creates a bound script). Copy the script ID from the URL: `script.google.com/home/projects/<SCRIPT_ID>/edit`.
3. Enable the Apps Script API at [script.google.com/home/usersettings](https://script.google.com/home/usersettings).
4. Locally:
   ```bash
   npm install -g @google/clasp
   clasp login
   clasp clone <SCRIPT_ID>   # run in this repo root; creates .clasp.json (gitignored)
   ```
5. Push the code (overwrite clasp's default `Code.js` / `appsscript.json`):
   ```bash
   clasp push
   ```

The `Contacts` and `Templates` tabs are created automatically on first load.

## Deploy

1. Apps Script editor: **Deploy → New deployment → Web app**.
2. Execute as **Me**; Who has access **Only myself** (or "Anyone with the link" for a team).
3. Open the `/exec` URL.

After code changes: `clasp push`, then **Deploy → Manage deployments → New version** to keep the same URL.

## Usage

1. **Contacts** — upload a CSV (must include an `Email` column; other columns become merge fields) or add rows manually.
2. **Templates** — create a template; click merge-field chips to insert `{{tokens}}` into the subject/body.
3. **Send** — pick a template, preview the first unsent contact, send. Already-sent rows are skipped.

## Limits

| Account | Daily send limit |
|---|---|
| Google Workspace | ~1,500 |
| Personal Gmail | ~100 |

Apps Script has a 6-minute execution cap per run. If a large send hits it, sent rows are already marked `Sent ✓` — just run again to continue.
