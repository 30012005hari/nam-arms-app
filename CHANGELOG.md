# NAM-ARMS Changelog

## v1.2.0 — 2026-12-30
- **Receivables Aging Buckets on Dashboard:** `Current`, `1–30 Days`, `31–60 Days`, `61–90 Days`, and `90+ Days` overdue using actual Due Date (or Invoice Date + client credit terms) — click any bucket or **`Copy All Overdue`** to copy a Sales follow-up list.
- **1-Click `Chase` button** on every uncollected company row in **Company Breakdown** (ready-to-send Viber/Messenger follow-up message).
- **Real Partial Payment Tracking:** Added optional **`Amount Paid (₱)`** field in **Log Payment** (blank = full payment); automatically updates remaining balances in **SI# Lookup**, **Company Breakdown**, and **Aging Buckets** and logs the exact balance in Remarks.
- **Smart Accuracy Warnings:**
  - Shows each client's **last 3 encoded invoices' VAT status** right under the VAT toggle (great for mixed clients like MyBrush).
  - Warns on **duplicate PO Number** (checks Queue + History) and **duplicate CR Number** (checks Payments Queue).
  - Flags **amount mismatches (> ₱1)** inside `Import Web System CSV` preview when an SI# differs from its saved amount.
- **Instant 5-second `Undo` button** in the toast whenever deleting a queued invoice or payment.

## v1.1.0 — 2026-12-30
- **Live Google Sheet Sync (Company Laptop, Home Laptop & Phone):**
  - Added PIN-protected `doGet` / `doPost` endpoints and `Set / Change Sync PIN` menu item inside `NAM-ARMS_AppsScript.gs` (100% inside Ally's own Google account, zero third-party servers, uses `LockService` to prevent row collisions and skips duplicate SI#s).
  - Added **Google Sheet Live Sync** card inside **Defaults & Backup** (Test & Save, Pull from Sheet, Push Queued Invoices, Push Queued Payments, Disconnect) + compact **`Sync Sheet` / `Synced`** status button on the Dashboard.
  - Auto-pulls fresh Invoices (Paid & Unpaid) and Customers in the background on app load once connected, and merges into History so older entries stay intact.
  - Sync URL & PIN stay stored strictly per-device (`localStorage`) and are excluded from JSON backups.
  - Hosted clean `NAM-ARMS_AppsScript.gs` directly on the Downloads page (`download.html`).

## v1.0.2 — 2026-12-30
- **Check Invoice (Payment Entry) SI# lookup** at the top of the **Payments** tab (plus quick **`Check SI#`** button on Dashboard). Searches all encoded invoices (Paid & Unpaid) by SI# (ignoring leading zeros), shows full tax breakdown & balance, lists partial matches, highlights **`Last SI`**, and offers 1-click **`Log Payment`** or **`+ Encode SI`** when missing.
- **Persistent History (`fullLedger` merge):**
  - Loading a newer Invoices CSV now **merges** into history by SI# instead of overwriting older entries.
  - Clearing the **Queued Invoices** or **Queued Payments** paste queue automatically archives those entries/statuses into local History so older invoices stay searchable in SI# Lookup and Company Breakdown.
  - **`Clear CSV`** renamed to **`Clear History`** with a confirmation prompt so older records are never wiped accidentally.
- Upgraded `Log Payment → Invoice No` inline lookup to flag already-paid invoices immediately.
- Added `Due Date` detection when importing Invoices CSVs.

## v1.0.1 — 2026-12-30
- **Smart & Headerless CSV Auto-Mapping:** Detects header rows in rows `0–5`; when a CSV has no header row, keeps Row 1 as real data, labels columns `Col A, Col B...` with sample values, and saves **both** header names and column positions (+ checkboxes) for future imports. Added **Auto-Detect** button.
- **Customers paste (`Import from Sheet`)** now auto-skips header rows.
- **Visible Tax Breakdown (`Before VAT`, `VAT 12%`, `Withholding / EWT`):** Added 4-card strip on Dashboard, turned **Live Tax Math** on by default inside New Invoice, and added tax columns to Queued Invoices table.
- **Dashboard Company Breakdown:** Total Invoiced, Collected, and Uncollected per company with clickable stacked bar chart, search/sort, `Load Invoices CSV`, and `Copy Summary` (click any company to jump into Payment Matcher filtered to it).
- Fixed stretched text spacing inside `.warn-box` banners.

## v1.0.0 — 2026-12-29
- Initial public web hosting on GitHub Pages (`https://30012005hari.github.io/nam-arms-app/`) and downloads page (`download.html`) with no GitHub account required.
- Standalone Windows launcher (`NAM-ARMS.exe`), optional Windows batch scripts (`NAM-ARMS-Windows.zip`), and offline Android APK (`NAM-ARMS.apk`, zero `INTERNET` permission, fixed WebView tap highlight).
- Core features: Dashboard bento layout, Booklet Tally, Invoices Queue (safe B–F / L–M paste + 25-col A–Y CSV export), Multi-Invoice Payment Matcher (0% / 1% EWT subset-sum), Customers autocomplete, Settings & JSON backup/restore.
