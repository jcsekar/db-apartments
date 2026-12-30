# DB Apartments — Maintenance & Trustee Ledger App

A modern, **mobile + desktop**, **online + offline** Progressive Web App (PWA) for managing **DB Apartments** (8 flats: `F1, F2, F3, S1, S2, S3, T1, T2`).

- **Live App URL (after Pages deploys):** https://jcsekar.github.io/db-apartments/
- **Zero-build, offline-first PWA:** Installs on Android, iOS, Windows, and macOS. Works completely offline using IndexedDB + Service Worker.
- **Offline Excel Export:** Multi-sheet `.xlsx` export powered by bundled SheetJS (`vendor/xlsx.full.min.js`).

---

## Features Covered

| Requirement | How It Works |
|---|---|
| **Apartment Name** | **DB Apartments** throughout the UI, manifest, and Excel workbook |
| **8 Flats, 8 Owners, 3 Tenants** | Flats `F1, F2, F3, S1, S2, S3, T1, T2`, with **Owner** and **Tenant** columns everywhere (`F3`, `S2`, `T2` seeded as Tenant-occupied; editable by Admin) |
| **Fixed Monthly Collection (₹2,500/-)** | Stored in a rate history table; Admin can change the fixed monthly rate anytime with an effective month (historical months keep their old rate!) |
| **Capital Expenditure (Owners Only)** | Any expense can be marked as **Capital Expenditure** — automatically split across Owners only (never Tenants), defaulting to all 8 owners |
| **Owner Reimbursement Tracking** | If an owner pays a CapEx out-of-pocket, tracks gross paid, optional own-share offset, net reimbursable, payout log with receipt photos, and pending reimbursement balance |
| **Editable Expense Heads** | Full CRUD (add, rename, change type Maintenance/Capital, pick color, delete unused heads) |
| **Collections with Date of Receipt** | Tracks Flat, Type (Maintenance / CapEx Share), Month/CapEx, Amount, **Date of Receipt**, Paid By (Owner/Tenant), Mode (`UPI / GPay`, `Bank Transfer`, `Cash`, `Cheque`), Reference & Remarks |
| **Trustee Balance on Home Page** | Hero card shows **Available Balance with Trustee** with transparent reconciliation (`Opening Balance + Collections − Trustee Expenses − Reimbursements Paid`), plus Pending Reimbursements & Net Free Balance |
| **Pending Amounts Visible** | Flat Status Strip on Home, Flat Summary with unpaid months & WhatsApp reminder copy button, and Month-by-Month Matrix |
| **Head-wise Total Expenses** | View both **This Month** AND any **Specified Period** (presets + custom From/To date range), with donut chart & drill-down to bills |
| **Collection Details for Period** | Filter collections by custom receipt date range, flat, and type, with payment mode split |
| **Bill Image Upload (Visible to All)** | Camera/file upload with client-side JPEG compression; everyone can view full-size receipts in a zoomable Lightbox |
| **Public Read-Only + Admin Edit** | Opens in Read-Only Resident View. Admin unlocks via PIN (default first-time PIN: `2026` — change immediately in Settings!) |
| **6-Month Admin Rotation** | Built-in **Admin / Trustee Rotation** tracker with countdown banner, Handover Admin workflow, and past admin tenure history |
| **Excel Download (`.xlsx`)** | Exports 8 formatted sheets: Summary, Flats & Pending, Collections, Expenses, Head-wise Summary, CapEx & Reimbursements, Pending Matrix, and Admin History |
| **Online & Offline Sync** | Stores and retrieves the full ledger (including compressed bill photos) from a shared unauthenticated Google Sheet (`DBA_Store` + readable mirror tabs) via Google Apps Script Web App (`google-apps-script/Code.gs`) with direct public sheet read fallback (`gviz/tq`) |

---

## First-Time Setup & Going Live for All Residents

1. Open the app on Mobile or Desktop and tap **Admin** (top-right).
2. Enter the default first-time PIN: **`2026`**.
3. Go to **Settings**:
   - **Change Admin PIN** immediately.
   - Click **Start Fresh (Clear Sample Data)** when you're ready to enter real numbers.
   - Update **Opening Trustee Balance** and **Accounting Start Month**.
4. Go to **Flats** and enter the real Owner & Tenant names and phone numbers for `F1`–`T2`.
5. To let the app **store & retrieve directly from the Google Sheet** (`1SBu-S47bdMWRK-D9CcFccOI9yYCG54YnitMkDL1D770`) with no login or GitHub token required:
   - Open the Google Sheet → **Extensions → Apps Script**, paste [`google-apps-script/Code.gs`](./google-apps-script/Code.gs), and deploy as a **Web app** (**Execute as: Me**, **Who has access: Anyone**).
   - Paste the deployed Web App URL in **Settings → Online Visibility & Google Sheets Sync → Apps Script Web App URL**.
   - Click **Save Sync Config**, optionally **Test Connection**, and click **Publish** in the top bar!
   - Full step-by-step instructions are in [`google-apps-script/SETUP.md`](./google-apps-script/SETUP.md).

---

## 6-Month Admin Handover Procedure

1. Outgoing Admin opens **Settings → Admin / Trustee → Change / Handover Admin**.
2. Selects the incoming Owner flat, enters their name, phone, start date, new PIN, and handover note (current Trustee balance is pre-filled).
3. Publishes the update online (`Publish`).
4. Shares the app URL and current Apps Script Web App URL (if not already saved in the sheet) with the incoming Admin.

---

## Local Development / Running Offline

No build step is needed! Serve the folder with any static server, e.g.:

```bash
python -m http.server 8080
```

Then open `http://localhost:8080` in Chrome/Edge/Safari. You can also click **"Install App"** (or Safari **Share → Add to Home Screen**) to use DB Apartments like a native mobile/desktop app online and offline.
