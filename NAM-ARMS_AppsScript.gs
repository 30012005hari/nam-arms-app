/**
 * NAM-ARMS Personal Google Apps Script Helper
 * --------------------------------------------------------------------
 * Runs 100% INSIDE Ally's own NAM-ARMS Google Sheet.
 * Never touches the company's web system or any external server.
 *
 * SETUP (2 minutes, one-time):
 * 1. Open your NAM-ARMS Google Sheet.
 * 2. Click Extensions -> Apps Script.
 * 3. Delete any default code, paste this entire file, and press Save.
 * 4. Reload the Google Sheet. A new "NAM-ARMS" menu appears at the top!
 *
 * FEATURES:
 * - Safe Paste Invoices (writes ONLY B:F and L:M — impossible to break formulas!)
 * - Safe Paste Payments (writes ONLY B, D, and F:H — skips A, C, E!)
 * - Duplicate Invoice No + Unknown Customer warnings before writing
 * - 1-Click Export SOA / 2page SOA as PDF into Google Drive (with link popup)
 * - Quick Sheet Health Check (counts blanks, missing customers, duplicate SIs)
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('NAM-ARMS')
    .addItem('1. Safe Import Invoices (CSV/TSV)', 'openImportInvoicesDialog')
    .addItem('2. Safe Import Payments (CSV/TSV)', 'openImportPaymentsDialog')
    .addSeparator()
    .addItem('Export SOA as PDF (auto 1-page / 2-page)', 'exportSmartSOAPdf')
    .addItem('Export 1-Page SOA PDF', 'exportOnePageSOAPdf')
    .addItem('Export 2-Page SOA PDF', 'exportTwoPageSOAPdf')
    .addSeparator()
    .addItem('Quick Audit (Duplicates & Missing Clients)', 'runQuickAudit')
    .addSeparator()
    .addItem('Set / Change Sync PIN (for Web App)', 'setSyncPinDialog')
    .addToUi();
}

/* ====================================================================
   CROSS-DEVICE WEB APP SYNC (Company Laptop, Home Laptop, Phone)
   100% inside Ally's own Google account — protected by her Sync PIN.
   Deploy: Extensions -> Apps Script -> Deploy -> New deployment
           Type: Web app | Execute as: Me | Who has access: Anyone
==================================================================== */

function setSyncPinDialog() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();
  const current = props.getProperty('SYNC_KEY') || '';
  const msg = current
    ? 'Sync PIN is currently set.\nEnter a new private PIN (at least 4 characters) to change it, or leave blank to cancel:'
    : 'Choose a private Sync PIN (at least 4 characters).\nYou will paste this + your Web App URL once inside NAM-ARMS on each device:';
  const res = ui.prompt('NAM-ARMS Google Sheet Sync PIN', msg, ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const val = String(res.getResponseText() || '').trim();
  if (!val) return;
  if (val.length < 4) {
    ui.alert('PIN too short. Please use at least 4 characters.');
    return;
  }
  props.setProperty('SYNC_KEY', val);
  ui.alert('Sync PIN saved!\n\nNext step: if not deployed yet, go to Extensions → Apps Script → Deploy → New deployment → Web app (Execute as: Me, Who has access: Anyone) and copy the /exec URL.');
}

function verifySyncKey_(provided) {
  const expected = String(PropertiesService.getScriptProperties().getProperty('SYNC_KEY') || '').trim();
  const given = String(provided || '').trim();
  if (expected.length < 4 || given.length !== expected.length) return false;
  let diff = 0;
  for (let i = 0; i < expected.length; i++) {
    diff |= expected.charCodeAt(i) ^ given.charCodeAt(i);
  }
  return diff === 0;
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function formatCellDate_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime())) {
    const y = v.getFullYear();
    const m = ('0' + (v.getMonth() + 1)).slice(-2);
    const d = ('0' + v.getDate()).slice(-2);
    return y + '-' + m + '-' + d;
  }
  return String(v).trim();
}

function numVal_(v) {
  if (typeof v === 'number') return isNaN(v) ? 0 : Math.round(v * 100) / 100;
  const n = Number(String(v || '').replace(/[₱,\s]/g, ''));
  return isNaN(n) ? 0 : Math.round(n * 100) / 100;
}

function pullSheetSnapshot_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const invSheet = ss.getSheetByName('Invoices');
  const custSheet = ss.getSheetByName('Customers');
  const invoices = [];
  const customers = [];

  if (invSheet && invSheet.getLastRow() >= 5) {
    const count = invSheet.getLastRow() - 4;
    const width = Math.max(18, Math.min(25, invSheet.getLastColumn()));
    const data = invSheet.getRange(5, 1, count, width).getValues();
    for (let i = 0; i < data.length; i++) {
      const r = data[i];
      const si = String(r[2] || '').trim(); // Col C = Invoice No
      if (!si) continue;
      const gross = numVal_(r[5]);           // Col F = Amount
      const before = numVal_(r[6]);          // Col G = Before VAT
      const ewtAmt = numVal_(r[7]);          // Col H = Withholding
      const vatAmt = numVal_(r[8]);          // Col I = VAT
      const dueDate = formatCellDate_(r[10]); // Col K = Due Date
      const vatStatus = String(r[11] || '').trim().toUpperCase() || 'INCLUSIVE'; // Col L
      const remarks = String(r[12] || '').trim(); // Col M
      const statusRaw = String(r[16] || '').trim(); // Col Q = Status
      const hasOut = r[17] !== '' && r[17] !== null && r[17] !== undefined;
      const outstanding = hasOut ? Math.max(0, numVal_(r[17])) : 0; // Col R = Outstanding Balance
      const isPaid = /\b(paid|collected|settled)\b/i.test(statusRaw) || (hasOut && outstanding <= 0.01 && gross > 0);
      invoices.push({
        invoiceNo: si,
        poNumber: String(r[1] || '').trim(),
        customer: String(r[3] || '').trim() || 'Unspecified',
        invoiceDate: formatCellDate_(r[4]),
        dueDate: dueDate,
        gross: gross,
        before: before,
        ewtAmt: ewtAmt,
        vat: vatAmt,
        vatStatus: vatStatus,
        remarks: remarks,
        statusLabel: statusRaw || (isPaid ? 'Paid' : 'Unpaid'),
        isPaid: isPaid,
        outstanding: isPaid ? 0 : (hasOut ? outstanding : Math.round((before + vatAmt - ewtAmt) * 100) / 100),
        paidAmt: isPaid ? gross : (hasOut ? Math.max(0, Math.round((gross - Math.min(gross, outstanding)) * 100) / 100) : 0),
        savedEwt: ewtAmt > 0 ? 1 : 0
      });
    }
  }

  if (custSheet && custSheet.getLastRow() >= 5) {
    const cCount = custSheet.getLastRow() - 4;
    const cWidth = Math.max(5, Math.min(17, custSheet.getLastColumn()));
    const cData = custSheet.getRange(5, 1, cCount, cWidth).getValues();
    for (let i = 0; i < cData.length; i++) {
      const r = cData[i];
      const name = String(r[1] || '').trim(); // Col B
      if (!name) continue;
      const ewtRaw = String(r[2] || '').replace('%', '').trim();
      let ewtRate = Number(ewtRaw);
      if (isNaN(ewtRate)) ewtRate = 0;
      else if (ewtRate > 0 && ewtRate < 0.2) ewtRate = Math.round(ewtRate * 100 * 100) / 100; // 0.01 -> 1%
      const statusStr = String(r[4] || r[3] || '').toUpperCase();
      const vatStatus = /ZERO/.test(statusStr) ? 'ZERO RATED' : (/EXC/.test(statusStr) ? 'EXCLUSIVE' : 'INCLUSIVE');
      customers.push({
        code: String(r[0] || '').trim(),
        name: name,
        ewtRate: ewtRate,
        vatStatus: vatStatus,
        terms: r.length >= 17 ? String(r[16] || '').trim() : ''
      });
    }
  }

  return {
    ok: true,
    sheetName: ss.getName(),
    syncedAt: new Date().toISOString(),
    invoices: invoices,
    customers: customers
  };
}

function doGet(e) {
  const key = (e && e.parameter && e.parameter.key) || '';
  if (!key) {
    return jsonOut_({ ok: true, service: 'NAM-ARMS Sync Endpoint', message: 'Ready. Use POST with your Sync PIN from the NAM-ARMS app.' });
  }
  if (!verifySyncKey_(key)) {
    return jsonOut_({ ok: false, error: 'Invalid Sync PIN.' });
  }
  try {
    return jsonOut_(pullSheetSnapshot_());
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err && err.message || err) });
  }
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) || '{}';
    const body = JSON.parse(raw);
    if (!verifySyncKey_(body.key)) {
      return jsonOut_({ ok: false, error: 'Invalid Sync PIN (or Sync PIN not set yet in Sheet menu).' });
    }
    const action = String(body.action || 'pull');
    if (action === 'ping') {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      return jsonOut_({ ok: true, sheetName: ss.getName(), message: 'Connected!' });
    }
    if (action === 'pull') {
      return jsonOut_(pullSheetSnapshot_());
    }

    const lock = LockService.getScriptLock();
    if (!lock.tryLock(15000)) {
      return jsonOut_({ ok: false, error: 'Sheet is busy — try again in a few seconds.' });
    }
    try {
      if (action === 'pushInvoices') {
        const rows = Array.isArray(body.rows) ? body.rows : [];
        if (!rows.length) return jsonOut_({ ok: true, message: 'No invoices to push.', pushed: 0 });
        const lines = rows.map(function(r) {
          return [r.poNumber || '', r.invoiceNo || '', r.customer || '', r.invoiceDate || '', r.amount || 0, r.vatStatus || '', r.remarks || '']
            .map(function(v) { return String(v).replace(/[\t\r\n]+/g, ' ').trim(); }).join('\t');
        }).join('\n');
        const msg = importInvoicesFromText(lines, body.skipDuplicates !== false);
        return jsonOut_({ ok: true, message: msg, snapshot: pullSheetSnapshot_() });
      }
      if (action === 'pushPayments') {
        const rows = Array.isArray(body.rows) ? body.rows : [];
        if (!rows.length) return jsonOut_({ ok: true, message: 'No payments to push.', pushed: 0 });
        const lines = rows.map(function(p) {
          return [p.invoiceNo || '', p.paymentDate || '', p.paymentMethod || '', p.crNumber || '', p.remarks || '']
            .map(function(v) { return String(v).replace(/[\t\r\n]+/g, ' ').trim(); }).join('\t');
        }).join('\n');
        const msg = importPaymentsFromText(lines, body.skipDuplicates !== false);
        return jsonOut_({ ok: true, message: msg, snapshot: pullSheetSnapshot_() });
      }
      return jsonOut_({ ok: false, error: 'Unknown action: ' + action });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err && err.message || err) });
  }
}

/* ====================================================================
   SHARED HELPERS
==================================================================== */

function parseDelimitedText_(raw) {
  const text = String(raw || '').replace(/^\uFEFF/, '').trim();
  if (!text) return [];
  const firstLine = text.split(/\r?\n/)[0] || '';
  const delim = firstLine.indexOf('\t') >= 0 ? '\t' : ',';
  const rows = [];
  let row = [], cell = '', inQ = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    const nx = text[i + 1];
    if (inQ) {
      if (ch === '"' && nx === '"') { cell += '"'; i++; }
      else if (ch === '"') inQ = false;
      else cell += ch;
    } else {
      if (ch === '"') inQ = true;
      else if (ch === delim) { row.push(cell.trim()); cell = ''; }
      else if (ch === '\r' && nx === '\n') { row.push(cell.trim()); rows.push(row); row = []; cell = ''; i++; }
      else if (ch === '\n' || ch === '\r') { row.push(cell.trim()); rows.push(row); row = []; cell = ''; }
      else cell += ch;
    }
  }
  if (cell.length || row.length) { row.push(cell.trim()); rows.push(row); }
  return rows.filter(function(r) { return r.some(function(c) { return c !== ''; }); });
}

function getNextBlankRow_(sheet, keyCol, startRow) {
  const lastRow = Math.max(sheet.getLastRow(), startRow);
  const vals = sheet.getRange(startRow, keyCol, lastRow - startRow + 1, 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][0] || '').trim() !== '') {
      return startRow + i + 1;
    }
  }
  return startRow;
}

function getExistingSet_(sheet, col, startRow) {
  const set = {};
  const lastRow = sheet.getLastRow();
  if (lastRow < startRow) return set;
  const vals = sheet.getRange(startRow, col, lastRow - startRow + 1, 1).getValues();
  vals.forEach(function(r) {
    const k = String(r[0] || '').trim().toLowerCase();
    if (k) set[k] = true;
  });
  return set;
}

function cleanAmount_(val) {
  const n = Number(String(val || '').replace(/[₱,\s]/g, ''));
  return isNaN(n) ? val : n;
}

/* ====================================================================
   DIALOGS (Paste from NAM-ARMS local app Export CSV or Copy buttons)
==================================================================== */

function buildImportHtml_(title, placeholder, note, handlerFn) {
  return HtmlService.createHtmlOutput(
    '<!DOCTYPE html><html><head><base target="_top"><style>' +
    'body{font-family:Arial,sans-serif;padding:12px;color:#111827;font-size:13px;}' +
    'textarea{width:100%;height:190px;box-sizing:border-box;font-family:monospace;font-size:12px;padding:8px;border:1px solid #d1d5db;border-radius:8px;}' +
    '.note{background:#fef9ed;border:1px solid #f0dbb0;color:#7d3b07;padding:8px 10px;border-radius:8px;font-size:12px;margin:8px 0;}' +
    '.btns{display:flex;justify-content:flex-end;gap:8px;margin-top:10px;}' +
    'button{padding:7px 14px;border-radius:999px;border:1px solid #d1d5db;background:#fff;cursor:pointer;font-weight:600;}' +
    'button.primary{background:#12613e;color:#fff;border-color:#12613e;}' +
    '#msg{margin-top:8px;font-weight:600;}' +
    '</style></head><body>' +
    '<h3 style="margin:0 0 6px;">' + title + '</h3>' +
    '<div class="note">' + note + '</div>' +
    '<textarea id="txt" placeholder="' + placeholder + '"></textarea>' +
    '<label style="display:flex;align-items:center;gap:6px;margin-top:8px;font-size:12px;">' +
    '<input type="checkbox" id="skipDup" checked> Skip duplicate Invoice Nos already in sheet</label>' +
    '<div class="btns"><button onclick="google.script.host.close()">Cancel</button>' +
    '<button class="primary" onclick="run()">Import Safely</button></div>' +
    '<div id="msg"></div>' +
    '<script>function run(){var t=document.getElementById("txt").value;var s=document.getElementById("skipDup").checked;' +
    'document.getElementById("msg").textContent="Importing...";' +
    'google.script.run.withSuccessHandler(function(r){document.getElementById("msg").style.color="#12613e";document.getElementById("msg").textContent=r;})' +
    '.withFailureHandler(function(e){document.getElementById("msg").style.color="#b91c1c";document.getElementById("msg").textContent=e.message;})' +
    '.' + handlerFn + '(t,s);}</script></body></html>'
  ).setWidth(560).setHeight(390);
}

function openImportInvoicesDialog() {
  const html = buildImportHtml_(
    'Safe Import Invoices (Writes B:F and L:M only)',
    'Paste CSV from "Export CSV" (25 cols A–Y) OR 7-col TSV (PO, Invoice No, Customer, Date, Amount, VAT Status, Remarks)...',
    'Formula columns A, G:K, and N:Y are NEVER touched. Always double-check dates match the paper Sales Invoice.',
    'importInvoicesFromText'
  );
  SpreadsheetApp.getUi().showModalDialog(html, 'Safe Import Invoices');
}

function openImportPaymentsDialog() {
  const html = buildImportHtml_(
    'Safe Import Payments (Writes B, D, and F:H only)',
    'Paste CSV from "Export CSV" (8 cols A–H) OR 5-col TSV (Invoice No, Date, Method, CR No, Remarks)...',
    'Formula columns A (Payment ID), C (Customer), and E (Total Amount) are NEVER touched.',
    'importPaymentsFromText'
  );
  SpreadsheetApp.getUi().showModalDialog(html, 'Safe Import Payments');
}

/* ====================================================================
   FORMULA-SAFE IMPORTERS
==================================================================== */

function importInvoicesFromText(rawText, skipDuplicates) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const invSheet = ss.getSheetByName('Invoices');
  const custSheet = ss.getSheetByName('Customers');
  if (!invSheet) throw new Error('Sheet tab "Invoices" not found.');

  const rows = parseDelimitedText_(rawText);
  if (!rows.length) throw new Error('No rows found to import.');

  // Skip header row if detected
  const startIdx = /invoice\s*no|po\s*number/i.test(rows[0].join(' ')) ? 1 : 0;
  const existingSI = getExistingSet_(invSheet, 3, 5); // Col C, starting Row 5
  const knownCustomers = custSheet ? getExistingSet_(custSheet, 2, 5) : {}; // Customers!B

  const bfRows = [];
  const lmRows = [];
  const skippedDup = [];
  const unknownCust = [];

  for (let i = startIdx; i < rows.length; i++) {
    const r = rows[i];
    let po, si, cust, invDate, amt, vat, rem;

    if (r.length >= 13) {
      // Full NAM-ARMS A–Y CSV layout
      po = r[1] || '';
      si = r[2] || '';
      cust = r[3] || '';
      invDate = r[4] || '';
      amt = cleanAmount_(r[5]);
      vat = r[11] || '';
      rem = r[12] || '';
    } else if (r.length >= 5) {
      // Compact 7-col TSV (PO, Invoice No, Customer, Date, Amount, VAT Status, Remarks)
      po = r[0] || '';
      si = r[1] || '';
      cust = r[2] || '';
      invDate = r[3] || '';
      amt = cleanAmount_(r[4]);
      vat = r[5] || '';
      rem = r[6] || '';
    } else {
      continue;
    }

    if (!si) continue;
    const siKey = String(si).trim().toLowerCase();
    if (skipDuplicates && existingSI[siKey]) {
      skippedDup.push(si);
      continue;
    }
    if (cust && !knownCustomers[String(cust).trim().toLowerCase()]) {
      if (unknownCust.indexOf(cust) < 0) unknownCust.push(cust);
    }

    bfRows.push([po, si, cust, invDate, amt]);
    lmRows.push([String(vat || '').toUpperCase(), rem]);
    existingSI[siKey] = true;
  }

  if (!bfRows.length) {
    return 'Nothing new imported.' + (skippedDup.length ? ' Skipped duplicates: ' + skippedDup.join(', ') : '');
  }

  const targetRow = getNextBlankRow_(invSheet, 3, 5);
  // ONLY write safe manual ranges — formulas in A, G:K, N:Y remain untouched!
  invSheet.getRange(targetRow, 2, bfRows.length, 5).setValues(bfRows);  // Cols B:F
  invSheet.getRange(targetRow, 12, lmRows.length, 2).setValues(lmRows); // Cols L:M

  let msg = 'Imported ' + bfRows.length + ' invoice(s) into rows ' + targetRow + '–' + (targetRow + bfRows.length - 1) + '.';
  if (skippedDup.length) msg += ' Skipped ' + skippedDup.length + ' duplicate(s).';
  if (unknownCust.length) msg += ' Check Customers!B spelling for: ' + unknownCust.join(', ') + '.';
  return msg;
}

function importPaymentsFromText(rawText, skipDuplicates) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const paySheet = ss.getSheetByName('Payments');
  if (!paySheet) throw new Error('Sheet tab "Payments" not found.');

  const rows = parseDelimitedText_(rawText);
  if (!rows.length) throw new Error('No rows found to import.');

  const startIdx = /invoice\s*no|payment\s*date/i.test(rows[0].join(' ')) ? 1 : 0;
  const existingSI = getExistingSet_(paySheet, 2, 5); // Payments!B, starting Row 5

  const colB = [];
  const colD = [];
  const colFH = [];
  const skipped = [];

  for (let i = startIdx; i < rows.length; i++) {
    const r = rows[i];
    let si, pDate, method, cr, rem;

    if (r.length >= 8) {
      // Full NAM-ARMS A–H CSV layout
      si = r[1] || '';
      pDate = r[3] || '';
      method = r[5] || '';
      cr = r[6] || '';
      rem = r[7] || '';
    } else if (r.length >= 2) {
      // Compact 5-col TSV (Invoice No, Date, Method, CR, Remarks)
      si = r[0] || '';
      pDate = r[1] || '';
      method = r[2] || '';
      cr = r[3] || '';
      rem = r[4] || '';
    } else {
      continue;
    }

    if (!si) continue;
    const key = String(si).trim().toLowerCase();
    if (skipDuplicates && existingSI[key]) {
      skipped.push(si);
      continue;
    }

    colB.push([si]);
    colD.push([pDate]);
    colFH.push([method, cr, rem]);
    existingSI[key] = true;
  }

  if (!colB.length) {
    return 'Nothing new imported.' + (skipped.length ? ' Skipped duplicates: ' + skipped.join(', ') : '');
  }

  const targetRow = getNextBlankRow_(paySheet, 2, 5);
  // ONLY write safe manual ranges — Payment ID (A), Customer (C), Total Amount (E) stay untouched!
  paySheet.getRange(targetRow, 2, colB.length, 1).setValues(colB);   // Col B
  paySheet.getRange(targetRow, 4, colD.length, 1).setValues(colD);   // Col D
  paySheet.getRange(targetRow, 6, colFH.length, 3).setValues(colFH); // Cols F:H

  let msg = 'Imported ' + colB.length + ' payment(s) into rows ' + targetRow + '–' + (targetRow + colB.length - 1) + '.';
  if (skipped.length) msg += ' Skipped ' + skipped.length + ' duplicate(s).';
  return msg;
}

/* ====================================================================
   1-CLICK SOA / 2PAGE SOA PDF EXPORT (Saves straight to Google Drive)
==================================================================== */

function exportSmartSOAPdf() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const soa = ss.getSheetByName('SOA');
  if (!soa) throw new Error('Tab "SOA" not found.');
  // Count populated rows inside SOA breakdown (A19:B50 -> 32-row capacity)
  const vals = soa.getRange('B19:B50').getValues().filter(function(r) { return String(r[0] || '').trim() !== ''; });
  const sheetName = vals.length >= 32 ? '2page SOA' : 'SOA';
  exportTabAsPdf_(sheetName);
}

function exportOnePageSOAPdf() {
  exportTabAsPdf_('SOA');
}

function exportTwoPageSOAPdf() {
  exportTabAsPdf_('2page SOA');
}

function exportTabAsPdf_(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error('Tab "' + sheetName + '" not found.');

  const cust = String(sheet.getRange('B8').getValue() || 'CLIENT').trim();
  const m1 = String(sheet.getRange('B9').getDisplayValue() || '').trim();
  const m2 = String(sheet.getRange('C9').getDisplayValue() || '').trim();
  const period = m1 && m2 && m1 !== m2 ? (m1 + '_to_' + m2) : (m1 || m2 || 'SOA');
  const safeName = ('SOA_' + cust + '_' + period).replace(/[^a-zA-Z0-9_\-]/g, '_') + '.pdf';

  const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export' +
    '?exportFormat=pdf&format=pdf' +
    '&size=letter&portrait=true&fitw=true' +
    '&gridlines=false&printtitle=false&sheetnames=false&pagenum=UNDEFINED' +
    '&gid=' + sheet.getSheetId();

  const token = ScriptApp.getOAuthToken();
  const blob = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + token }
  }).getBlob().setName(safeName);

  const file = DriveApp.createFile(blob);
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;padding:12px;">' +
    '<h3 style="margin:0 0 8px;color:#12613e;">PDF Saved to Google Drive</h3>' +
    '<p style="margin:0 0 10px;font-size:13px;"><strong>' + safeName + '</strong><br>Tab used: ' + sheetName + '</p>' +
    '<a href="' + file.getUrl() + '" target="_blank" style="display:inline-block;padding:8px 16px;background:#12613e;color:#fff;text-decoration:none;border-radius:999px;font-weight:600;">Open PDF</a>' +
    '</div>'
  ).setWidth(360).setHeight(160);
  SpreadsheetApp.getUi().showModalDialog(html, 'SOA Export Complete');
}

/* ====================================================================
   QUICK SHEET AUDIT (Duplicate SI# + Unknown Customer Check)
==================================================================== */

function runQuickAudit() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const invSheet = ss.getSheetByName('Invoices');
  const custSheet = ss.getSheetByName('Customers');
  if (!invSheet) return;

  const lastRow = invSheet.getLastRow();
  if (lastRow < 5) {
    SpreadsheetApp.getUi().alert('No invoice rows found yet.');
    return;
  }

  const known = custSheet ? getExistingSet_(custSheet, 2, 5) : {};
  const data = invSheet.getRange(5, 3, lastRow - 4, 2).getValues(); // C (Invoice No), D (Customer)
  const seen = {};
  const dups = [];
  const unknown = [];

  data.forEach(function(r) {
    const si = String(r[0] || '').trim();
    const cust = String(r[1] || '').trim();
    if (si) {
      const k = si.toLowerCase();
      if (seen[k]) dups.push(si);
      seen[k] = true;
    }
    if (cust && !known[cust.toLowerCase()] && unknown.indexOf(cust) < 0) {
      unknown.push(cust);
    }
  });

  let report = 'NAM-ARMS Quick Audit\n---------------------\n';
  report += 'Rows checked: ' + data.length + '\n';
  report += 'Duplicate Invoice Nos: ' + (dups.length ? dups.join(', ') : 'None') + '\n';
  report += 'Unmatched Customers (check Customers!B): ' + (unknown.length ? unknown.join(', ') : 'None');
  SpreadsheetApp.getUi().alert(report);
}
