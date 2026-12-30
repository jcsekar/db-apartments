# Google Sheets Setup (Unauthenticated Read & Write)

DB Apartments stores and retrieves its ledger from:
https://docs.google.com/spreadsheets/d/1SBu-S47bdMWRK-D9CcFccOI9yYCG54YnitMkDL1D770/edit?usp=sharing

Because browsers cannot directly **write** to Google Sheets without OAuth/login (even when a sheet is set to *Anyone with the link can edit*), a tiny **Google Apps Script Web App** acts as a free, zero-auth bridge for the PWA.

> **Direct reads work automatically** from the public sheet's `DBA_Store` tab via Google Visualization API (`gviz/tq`). Deploying this Web App enables **unauthenticated saves/publishes** directly from the app as well.

## One-Time Setup (~1 minute)

1. Open the Google Sheet:
   https://docs.google.com/spreadsheets/d/1SBu-S47bdMWRK-D9CcFccOI9yYCG54YnitMkDL1D770/edit?usp=sharing
2. Click **Extensions → Apps Script**.
3. Delete any starter code in `Code.gs`, paste the entire contents of [`google-apps-script/Code.gs`](./Code.gs), and press **Save** (`Ctrl+S` / `Cmd+S`).
4. Click **Deploy → New deployment**:
   - Select type: **Web app**
   - Description: `DB Apartments Sync`
   - **Execute as:** `Me`
   - **Who has access:** `Anyone`
   - Click **Deploy** (and authorize if prompted).
5. Copy the generated **Web app URL** (`https://script.google.com/macros/s/.../exec`).
6. Open the **DB Apartments** app → **Admin** → **Settings → Online Visibility & Google Sheets Sync**:
   - Paste the Web App URL into **Apps Script Web App URL**
   - Click **Save Sync Config** (and optionally **Test Connection**)
   - Click **Publish Online** to save your ledger to the Google Sheet!

## Tabs Created Automatically

When you first publish, the script automatically creates/updates:
- **`DBA_Store`** & **`DBA_Meta`** — Full chunked JSON ledger (including compressed bill photos; safely split into 45,000-character rows to stay below Google Sheets' 50,000-char cell limit).
- **`Flats`**, **`Collections`**, **`Expenses`**, **`Reimbursements`**, **`Heads`**, **`AdminHistory`** — Clean, human-readable mirror tabs you can view or share anytime.
