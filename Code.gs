/**
 * Family Function Expense & Bill Tracker — server code (Google Apps Script, V8 runtime)
 *
 * Project files:  Code.gs (this file), Index.html (owner app), Report.html (family view), appsscript.json
 * First run:      select `setup` in the editor toolbar and click Run (approve permissions).
 * Then:           Deploy → New deployment → Web app → Execute as: Me → Who has access: Anyone with Google account.
 *
 * Data lives in a Google Sheet + Google Drive folder that setup() creates in YOUR Drive,
 * so everything keeps working when your laptop is off.
 */

// ---------------------------------------------------------------- configuration
var APP = {
  NAME: 'Family Function Expenses',
  TZ: 'Asia/Kolkata',
  KEEP_BACKUPS: 30,                 // daily backups kept; older ones go to Drive trash (recoverable 30 days)
  MAX_RECEIPT_MB: 15,
  SHARE_RECEIPTS_BY_LINK: true,     // family can open receipts from the report without a Google login
  ALLOWED_MIME: ['image/jpeg', 'image/png', 'application/pdf'],
  STATUSES: ['Pending Review', 'Verified', 'Receipt Missing', 'Needs Correction'],
  MONEY_FORMAT: '[$₹]#,##0.00',
  DEFAULT_LISTS: {
    Categories: ['Groceries', 'Vegetables', 'Fruits', 'Decorations', 'Clothes', 'Catering', 'Transport',
      'Venue', 'Flowers', 'Pooja items', 'Gifts', 'Printing', 'Miscellaneous'],
    Units: ['kg', 'grams', 'litres', 'ml', 'pieces', 'packets', 'dozen', 'boxes', 'bags', 'metres', 'sets', 'service'],
    PaymentMethods: ['Cash', 'UPI', 'Debit card', 'Credit card', 'Bank transfer', 'Cheque'],
    Payers: []
  }
};

var SHEET = { PURCHASES: 'Purchases', ITEMS: 'Items', RAW: 'Submissions', AUDIT: 'AuditLog', LISTS: 'Lists', DASH: 'Dashboard' };

var HEADERS = {
  Purchases: ['PurchaseID', 'SubmissionID', 'PurchaseDate', 'PurchaseDateTime', 'Category', 'Seller', 'PaidBy',
    'PaymentMethod', 'Notes', 'ItemCount', 'BillTotal', 'ReceiptFileId', 'ReceiptUrl', 'ReceiptName',
    'VerificationStatus', 'VerificationNotes', 'Voided', 'VoidReason', 'CreatedAt', 'UpdatedAt', 'Version', 'ItemsVersion'],
  Items: ['ItemID', 'PurchaseID', 'BillVersion', 'LineNo', 'Product', 'Quantity', 'Unit', 'UnitPrice', 'LineTotal'],
  Submissions: ['SubmissionID', 'ReceivedAt', 'Action', 'PurchaseID', 'Status', 'Attempts', 'Error',
    'ReceiptFileId', 'PayloadJSON', 'UpdatedAt'],
  AuditLog: ['Timestamp', 'User', 'Action', 'PurchaseID', 'Details'],
  Lists: ['Categories', 'Units', 'PaymentMethods', 'Payers']
};

// Columns that hold numbers/booleans; every other column is formatted as plain text so Sheets
// never auto-converts seller names, dates or IDs.
var NON_TEXT = {
  Purchases: ['ItemCount', 'BillTotal', 'Voided', 'Version', 'ItemsVersion'],
  Items: ['BillVersion', 'LineNo', 'Quantity', 'UnitPrice', 'LineTotal'],
  Submissions: ['Attempts'],
  AuditLog: [],
  Lists: []
};

// ---------------------------------------------------------------- one-time setup (run from editor)
function setup() {
  var p = props_();
  var me = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  if (!me) throw new Error('Could not read your Google account email. Run setup() again from the editor.');
  if (!p.getProperty('OWNER_EMAIL')) p.setProperty('OWNER_EMAIL', me);

  var root = folderFromProp_('ROOT_FOLDER_ID', function () { return DriveApp.createFolder(APP.NAME); });
  folderFromProp_('RECEIPTS_FOLDER_ID', function () { return root.createFolder('Receipts'); });
  folderFromProp_('BACKUP_FOLDER_ID', function () { return root.createFolder('Backups'); });

  var ss = null, ssId = p.getProperty('SPREADSHEET_ID');
  if (ssId) { try { ss = SpreadsheetApp.openById(ssId); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create(APP.NAME + ' – Data');
    try { DriveApp.getFileById(ss.getId()).moveTo(root); } catch (e) { /* stays in My Drive root */ }
    p.setProperty('SPREADSHEET_ID', ss.getId());
  }
  _ss = ss;
  ss.setSpreadsheetTimeZone(APP.TZ);

  [SHEET.PURCHASES, SHEET.ITEMS, SHEET.RAW, SHEET.AUDIT, SHEET.LISTS].forEach(function (name) {
    ensureSheet_(ss, name);
  });
  var listSheet = ss.getSheetByName(SHEET.LISTS);
  if (listSheet.getLastRow() < 2) {
    HEADERS.Lists.forEach(function (key, c) {
      var vals = APP.DEFAULT_LISTS[key];
      if (vals.length) listSheet.getRange(2, c + 1, vals.length, 1).setValues(vals.map(function (v) { return [v]; }));
    });
  }
  buildDashboardSheet_(ss);
  var blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);

  if (!p.getProperty('REPORT_KEY')) p.setProperty('REPORT_KEY', randomKey_());
  if (!p.getProperty('NEXT_BILL_NO')) p.setProperty('NEXT_BILL_NO', '1');
  if (!p.getProperty('FUNCTION_NAME')) p.setProperty('FUNCTION_NAME', APP.NAME);
  ensureBackupTrigger_();

  Logger.log('Setup complete.\nOwner: %s\nSpreadsheet: %s\nDrive folder: %s',
    p.getProperty('OWNER_EMAIL'), ss.getUrl(), root.getUrl ? root.getUrl() : root.getId());
  return { ok: true, spreadsheetUrl: ss.getUrl() };
}

function ensureSheet_(ss, name) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  var h = HEADERS[name];
  var existing = sh.getLastRow() >= 1 ? sh.getRange(1, 1, 1, h.length).getValues()[0] : [];
  if (!existing.join('')) {
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold');
    sh.setFrozenRows(1);
  } else if (existing.join('|') !== h.join('|')) {
    throw new Error('Sheet "' + name + '" has unexpected headers. Do not rename or reorder columns.');
  }
  var max = sh.getMaxRows();
  h.forEach(function (col, i) {
    var r = sh.getRange(2, i + 1, Math.max(max - 1, 1), 1);
    if (NON_TEXT[name].indexOf(col) === -1) r.setNumberFormat('@');
    else if (['BillTotal', 'UnitPrice', 'LineTotal'].indexOf(col) > -1) r.setNumberFormat(APP.MONEY_FORMAT);
    else if (col === 'Quantity') r.setNumberFormat('0.###');
  });
  protect_(sh);
  return sh;
}

function protect_(sh) {
  if (sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).length) return;
  var pr = sh.protect().setDescription('Records are edited only through the app');
  var me = Session.getEffectiveUser();
  pr.addEditor(me);
  var others = pr.getEditors().filter(function (u) { return u.getEmail() !== me.getEmail(); });
  if (others.length) pr.removeEditors(others);
  if (pr.canDomainEdit()) pr.setDomainEdit(false);
}

function buildDashboardSheet_(ss) {
  var sh = ss.getSheetByName(SHEET.DASH) || ss.insertSheet(SHEET.DASH, 0);
  sh.clear();
  var L = function (h) { return colLetter_(HEADERS.Purchases.indexOf(h) + 1); };
  var col = function (h) { return 'Purchases!' + L(h) + ':' + L(h); };
  var V = col('Voided'), T = col('BillTotal'), IC = col('ItemCount'), R = col('ReceiptFileId'), ST = col('VerificationStatus');
  var rows = [
    ['Family Function Expenses — live dashboard', ''],
    ['Updates automatically. Amounts in ₹. Voided bills are excluded.', ''],
    ['', ''],
    ['Total spent', '=SUMIFS(' + T + ',' + V + ',FALSE)'],
    ['Number of bills', '=COUNTIFS(' + V + ',FALSE)'],
    ['Products purchased (line items)', '=SUMIFS(' + IC + ',' + V + ',FALSE)'],
    ['Bills with receipt', '=COUNTIFS(' + V + ',FALSE,' + R + ',"<>")'],
    ['Bills without receipt', '=B5-B7'],
    ['Pending Review', '=COUNTIFS(' + V + ',FALSE,' + ST + ',"Pending Review")'],
    ['Verified', '=COUNTIFS(' + V + ',FALSE,' + ST + ',"Verified")'],
    ['Receipt Missing', '=COUNTIFS(' + V + ',FALSE,' + ST + ',"Receipt Missing")'],
    ['Needs Correction', '=COUNTIFS(' + V + ',FALSE,' + ST + ',"Needs Correction")']
  ];
  sh.getRange(1, 1, rows.length, 2).setValues(rows);
  sh.getRange(1, 1).setFontWeight('bold').setFontSize(14);
  sh.getRange(4, 2).setNumberFormat(APP.MONEY_FORMAT).setFontWeight('bold');

  var range = 'Purchases!A1:' + colLetter_(HEADERS.Purchases.length);
  var q = function (cell, field, label, order) {
    var f = L(field), t = L('BillTotal'), v = L('Voided');
    var query = 'select ' + f + ', count(A), sum(' + t + ') where ' + v + ' = false group by ' + f +
      ' order by ' + (order || ('sum(' + t + ') desc')) +
      " label " + f + " '" + label + "', count(A) 'Bills', sum(" + t + ") 'Total (₹)'";
    sh.getRange(cell.row, cell.col).setValue('=QUERY(' + range + ',"' + query + '",1)');
    sh.getRange(cell.row + 1, cell.col + 2, 200, 1).setNumberFormat(APP.MONEY_FORMAT);
  };
  q({ row: 1, col: 4 }, 'Category', 'By category');
  q({ row: 1, col: 8 }, 'PurchaseDate', 'By date', L('PurchaseDate') + ' asc');
  q({ row: 1, col: 12 }, 'PaymentMethod', 'By payment method');
  q({ row: 1, col: 16 }, 'PaidBy', 'By person who paid');
  protect_(sh);
}

// ---------------------------------------------------------------- web app entry
function doGet(e) {
  var params = (e && e.parameter) || {};
  if (!prop_('SPREADSHEET_ID')) {
    return HtmlService.createHtmlOutput('<p style="font-family:sans-serif">Not set up yet. Open the Apps Script editor and run <b>setup</b>.</p>');
  }
  var owner = isOwner_();
  var page;
  if (params.view === 'report' || !owner) {
    page = HtmlService.createTemplateFromFile('Report');
    page.reportKey = String(params.key || '');
    page.isOwner = owner;
  } else {
    page = HtmlService.createTemplateFromFile('Index');
  }
  return page.evaluate()
    .setTitle(prop_('FUNCTION_NAME') || APP.NAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1');
}

// ---------------------------------------------------------------- API called from the pages
function api_bootstrap() {
  return guard_(function () {
    assertOwner_();
    return {
      ok: true,
      lists: readLists_(),
      statuses: APP.STATUSES,
      functionName: prop_('FUNCTION_NAME') || APP.NAME,
      reportUrl: reportUrl_(),
      spreadsheetUrl: ss_().getUrl(),
      maxReceiptMb: APP.MAX_RECEIPT_MB
    };
  });
}

function api_listPurchases() {
  return guard_(function () {
    assertOwner_();
    var list = loadAll_();
    return { ok: true, purchases: list, dashboard: dashboard_(list) };
  });
}

function api_savePurchase(payload) {
  return guard_(function () { assertOwner_(); return savePurchase_(payload); });
}

function api_updatePurchase(purchaseId, payload, expectedVersion, confirmReplaceReceipt) {
  return guard_(function () { assertOwner_(); return updatePurchase_(purchaseId, payload, expectedVersion, !!confirmReplaceReceipt); });
}

function api_setVerification(purchaseId, status, notes, expectedVersion) {
  return guard_(function () {
    assertOwner_();
    if (APP.STATUSES.indexOf(status) === -1) throw userErr_('Unknown status: ' + status);
    return withLock_(function () {
      var cur = currentPurchaseRow_(purchaseId, expectedVersion);
      if (status === 'Verified' && !cur.ReceiptFileId) throw userErr_('Attach the receipt before marking this bill Verified.');
      if (status === 'Needs Correction' && !String(notes || '').trim()) throw userErr_('Please describe what needs correction in the notes.');
      var before = cur.VerificationStatus;
      cur.VerificationStatus = status;
      cur.VerificationNotes = cleanText_(notes, 1000);
      bump_(cur);
      updateObject_(SHEET.PURCHASES, cur._row, cur);
      audit_('VERIFY', purchaseId, before + ' → ' + status + (cur.VerificationNotes ? ' | ' + cur.VerificationNotes : ''));
      SpreadsheetApp.flush();
      return { ok: true, purchase: getPurchase_(purchaseId) };
    });
  });
}

function api_voidPurchase(purchaseId, reason, expectedVersion) {
  return guard_(function () {
    assertOwner_();
    var why = cleanText_(reason, 500);
    if (!why) throw userErr_('Please give a reason for voiding this bill.');
    return withLock_(function () {
      var cur = currentPurchaseRow_(purchaseId, expectedVersion);
      cur.Voided = true; cur.VoidReason = why; bump_(cur);
      updateObject_(SHEET.PURCHASES, cur._row, cur);
      audit_('VOID', purchaseId, why);
      SpreadsheetApp.flush();
      return { ok: true, purchase: getPurchase_(purchaseId) };
    });
  });
}

function api_restorePurchase(purchaseId, expectedVersion) {
  return guard_(function () {
    assertOwner_();
    return withLock_(function () {
      var cur = currentPurchaseRow_(purchaseId, expectedVersion, true);
      cur.Voided = false; cur.VoidReason = ''; bump_(cur);
      updateObject_(SHEET.PURCHASES, cur._row, cur);
      audit_('RESTORE', purchaseId, '');
      SpreadsheetApp.flush();
      return { ok: true, purchase: getPurchase_(purchaseId) };
    });
  });
}

/** Submissions that were saved but not fully processed (failed or interrupted). */
function api_listFailed() {
  return guard_(function () {
    assertOwner_();
    var cutoff = Utilities.formatDate(new Date(Date.now() - 5 * 60 * 1000), APP.TZ, 'yyyy-MM-dd HH:mm:ss');
    var rows = readTable_(SHEET.RAW).filter(function (r) {
      return r.Action === 'CREATE' && (r.Status === 'FAILED' || (r.Status !== 'DONE' && String(r.UpdatedAt) < cutoff));
    }).map(function (r) {
      var p = {};
      try { p = JSON.parse(r.PayloadJSON); } catch (e) { }
      return {
        submissionId: r.SubmissionID, purchaseId: r.PurchaseID, status: r.Status, attempts: Number(r.Attempts) || 0,
        error: r.Error, receivedAt: r.ReceivedAt, seller: p.seller || '', dateTime: p.purchaseDateTime || '',
        hasReceiptFile: !!r.ReceiptFileId
      };
    });
    return { ok: true, failed: rows };
  });
}

function api_retrySubmission(submissionId) {
  return guard_(function () { assertOwner_(); return retrySubmission_(submissionId); });
}

function api_setFunctionName(name) {
  return guard_(function () {
    assertOwner_();
    var n = cleanText_(name, 120);
    if (!n) throw userErr_('Name cannot be empty.');
    props_().setProperty('FUNCTION_NAME', n);
    return { ok: true, functionName: n };
  });
}

function api_rotateReportKey() {
  return guard_(function () {
    assertOwner_();
    props_().setProperty('REPORT_KEY', randomKey_());
    audit_('ROTATE_REPORT_LINK', '', 'Old family link disabled');
    return { ok: true, reportUrl: reportUrl_() };
  });
}

function api_backupNow() {
  return guard_(function () { assertOwner_(); return { ok: true, backup: backupNow_('manual') }; });
}

function api_listBackups() {
  return guard_(function () {
    assertOwner_();
    return { ok: true, backups: listBackups_().map(function (f) { return { name: f.getName(), url: f.getUrl(), id: f.getId() }; }) };
  });
}

/** Family report (read-only). Owner can open it without a key. */
function api_getReport(key) {
  return guard_(function () {
    checkReportAccess_(key);
    var list = loadAll_();
    var title = prop_('FUNCTION_NAME') || APP.NAME;
    return { ok: true, title: title, html: buildReportHtml_(title, list, dashboard_(list), false), generatedAt: now_() };
  });
}

/** Export: format = 'pdf' | 'xlsx' | 'csv'. Returns base64 file for download. */
function api_exportReport(key, format) {
  return guard_(function () {
    checkReportAccess_(key);
    var list = loadAll_(), dash = dashboard_(list);
    var title = prop_('FUNCTION_NAME') || APP.NAME;
    var base = safeName_(title) + ' expense report ' + Utilities.formatDate(new Date(), APP.TZ, 'yyyy-MM-dd');
    var blob;
    if (format === 'pdf') {
      blob = Utilities.newBlob(buildReportHtml_(title, list, dash, true), 'text/html', base + '.html')
        .getAs('application/pdf').setName(base + '.pdf');
    } else if (format === 'xlsx') {
      blob = buildXlsx_(title, list, dash).setName(base + '.xlsx');
    } else if (format === 'csv') {
      blob = Utilities.newBlob('﻿' + buildCsv_(list), 'text/csv', base + '.csv');
    } else {
      throw userErr_('Unknown export format.');
    }
    return { ok: true, filename: blob.getName(), mimeType: blob.getContentType(), base64: Utilities.base64Encode(blob.getBytes()) };
  });
}

// ---------------------------------------------------------------- saving (create)
function savePurchase_(payload) {
  var subId = cleanId_(payload && payload.submissionId);
  if (!subId) throw userErr_('Missing submission ID — please reload the page.');
  var data = normalize_(payload);
  return withLock_(function () {
    var raw = findOne_(SHEET.RAW, 'SubmissionID', subId);
    if (raw && raw.Status === 'DONE') {
      return { ok: true, duplicate: true, purchase: getPurchase_(raw.PurchaseID) };
    }
    var payloadJson = JSON.stringify(withoutReceipt_(payload));
    if (!raw) {
      raw = {
        SubmissionID: subId, ReceivedAt: now_(), Action: 'CREATE', PurchaseID: nextBillId_(), Status: 'RECEIVED',
        Attempts: 0, Error: '', ReceiptFileId: '', PayloadJSON: payloadJson, UpdatedAt: now_()
      };
      raw._row = appendObjects_(SHEET.RAW, [raw]);
    } else {
      raw.PayloadJSON = payloadJson;   // user may have corrected the form before retrying
    }
    SpreadsheetApp.flush();            // original entry is now safely stored before any processing
    return process_(raw, data, payload.receipt || null);
  });
}

function retrySubmission_(submissionId) {
  return withLock_(function () {
    var raw = findOne_(SHEET.RAW, 'SubmissionID', cleanId_(submissionId));
    if (!raw) throw userErr_('Submission not found.');
    if (raw.Status === 'DONE') return { ok: true, duplicate: true, purchase: getPurchase_(raw.PurchaseID) };
    var payload;
    try { payload = JSON.parse(raw.PayloadJSON); } catch (e) { throw userErr_('Stored entry is unreadable: ' + e.message); }
    return process_(raw, normalize_(payload), null);
  });
}

function process_(raw, data, receiptInput) {
  raw.Attempts = (Number(raw.Attempts) || 0) + 1;
  raw.Status = 'PROCESSING'; raw.Error = ''; raw.UpdatedAt = now_();
  updateObject_(SHEET.RAW, raw._row, raw);
  try {
    var receipt = null;
    if (raw.ReceiptFileId) {
      receipt = fileInfo_(raw.ReceiptFileId);
    } else if (receiptInput) {
      receipt = storeReceipt_(raw.SubmissionID, receiptInput);
      raw.ReceiptFileId = receipt.id;
      updateObject_(SHEET.RAW, raw._row, raw);
    }
    writeNewPurchase_(raw.PurchaseID, raw.SubmissionID, data, receipt);
    raw.Status = 'DONE'; raw.UpdatedAt = now_();
    updateObject_(SHEET.RAW, raw._row, raw);
    SpreadsheetApp.flush();
    safely_(function () { addListValues_(data); });
    audit_('CREATE', raw.PurchaseID, data.seller + ' | ₹' + data.billTotal.toFixed(2) + ' | ' + data.items.length + ' item(s)' + (receipt ? '' : ' | no receipt'));
    var saved = getPurchase_(raw.PurchaseID);
    if (!saved || Math.abs(saved.total - data.billTotal) > 0.001 || saved.items.length !== data.items.length) {
      throw new Error('Verification after save did not match');
    }
    return { ok: true, purchase: saved };
  } catch (e) {
    raw.Status = 'FAILED'; raw.Error = String(e && e.message || e).slice(0, 500); raw.UpdatedAt = now_();
    safely_(function () { updateObject_(SHEET.RAW, raw._row, raw); SpreadsheetApp.flush(); });
    return {
      ok: false, retryable: true, submissionId: raw.SubmissionID,
      error: 'Your entry was stored safely, but processing failed (' + raw.Error + '). Tap Retry — it will not create a duplicate.'
    };
  }
}

function writeNewPurchase_(id, subId, data, receipt) {
  removePurchaseRows_(id);                      // clean up anything half-written by an earlier failed attempt
  var t = now_();
  appendObjects_(SHEET.ITEMS, itemRows_(id, 1, data.items));
  appendObjects_(SHEET.PURCHASES, [{
    PurchaseID: id, SubmissionID: subId, PurchaseDate: data.purchaseDateTime.slice(0, 10),
    PurchaseDateTime: data.purchaseDateTime, Category: data.category, Seller: data.seller, PaidBy: data.paidBy,
    PaymentMethod: data.paymentMethod, Notes: data.notes, ItemCount: data.items.length, BillTotal: data.billTotal,
    ReceiptFileId: receipt ? receipt.id : '', ReceiptUrl: receipt ? receipt.url : '', ReceiptName: receipt ? receipt.name : '',
    VerificationStatus: receipt ? 'Pending Review' : 'Receipt Missing', VerificationNotes: '',
    Voided: false, VoidReason: '', CreatedAt: t, UpdatedAt: t, Version: 1, ItemsVersion: 1
  }]);
}

// ---------------------------------------------------------------- editing
function updatePurchase_(id, payload, expectedVersion, confirmReplace) {
  var data = normalize_(payload);
  return withLock_(function () {
    var cur = currentPurchaseRow_(id, expectedVersion);
    if (payload.receipt && cur.ReceiptFileId && !confirmReplace) {
      return { ok: false, needsConfirm: true, error: 'This bill already has a receipt. Replace it with the new file? (The old file is kept in Drive, renamed “REPLACED”.)' };
    }
    var before = getPurchase_(id);
    var newVersion = Number(cur.Version) + 1;
    var curItemsV = Number(cur.ItemsVersion) || 1, newItemsV = curItemsV + 1;
    var receipt = null;
    if (payload.receipt) receipt = storeReceipt_(id + '__v' + newVersion, payload.receipt);

    // 1) remove leftovers of any interrupted edit, 2) write new item rows, 3) commit by updating the bill row,
    // 4) only then delete the old version's item rows. A failure at any step leaves the previous version intact.
    deleteItemRows_(id, function (it) { return Number(it.BillVersion) !== curItemsV; });
    appendObjects_(SHEET.ITEMS, itemRows_(id, newItemsV, data.items));

    var amountsChanged = Math.abs(Number(cur.BillTotal) - data.billTotal) > 0.001 ||
      itemsSig_(before.items) !== itemsSig_(data.items);
    var oldReceiptId = cur.ReceiptFileId;
    var oldStatus = cur.VerificationStatus;
    cur.PurchaseDate = data.purchaseDateTime.slice(0, 10);
    cur.PurchaseDateTime = data.purchaseDateTime;
    cur.Category = data.category; cur.Seller = data.seller; cur.PaidBy = data.paidBy;
    cur.PaymentMethod = data.paymentMethod; cur.Notes = data.notes;
    cur.ItemCount = data.items.length; cur.BillTotal = data.billTotal;
    if (receipt) { cur.ReceiptFileId = receipt.id; cur.ReceiptUrl = receipt.url; cur.ReceiptName = receipt.name; }
    if (!cur.ReceiptFileId) cur.VerificationStatus = 'Receipt Missing';
    else if (oldStatus === 'Receipt Missing') cur.VerificationStatus = 'Pending Review';
    else if (oldStatus === 'Verified' && (amountsChanged || receipt)) {
      cur.VerificationStatus = 'Pending Review';
      cur.VerificationNotes = 'Re-check needed: bill was edited after verification. ' + (cur.VerificationNotes || '');
    }
    cur.Version = newVersion; cur.ItemsVersion = newItemsV; cur.UpdatedAt = now_();
    updateObject_(SHEET.PURCHASES, cur._row, cur);
    SpreadsheetApp.flush();

    if (receipt && oldReceiptId) safely_(function () { archiveReceipt_(oldReceiptId); });
    deleteItemRows_(id, function (it) { return Number(it.BillVersion) !== newItemsV; });
    safely_(function () {
      appendObjects_(SHEET.RAW, [{
        SubmissionID: 'edit-' + id + '-v' + newVersion, ReceivedAt: now_(), Action: 'UPDATE', PurchaseID: id, Status: 'DONE',
        Attempts: 1, Error: '', ReceiptFileId: receipt ? receipt.id : '', PayloadJSON: JSON.stringify(withoutReceipt_(payload)), UpdatedAt: now_()
      }]);
    });
    safely_(function () { addListValues_(data); });
    audit_('EDIT', id, 'Before: ' + JSON.stringify(compact_(before)).slice(0, 40000));
    SpreadsheetApp.flush();
    return { ok: true, purchase: getPurchase_(id) };
  });
}

function currentPurchaseRow_(id, expectedVersion, allowVoided) {
  var cur = findOne_(SHEET.PURCHASES, 'PurchaseID', id);
  if (!cur) throw userErr_('Bill ' + id + ' was not found.');
  if (!allowVoided && isTrue_(cur.Voided)) throw userErr_('Bill ' + id + ' is voided. Restore it first.');
  if (expectedVersion !== undefined && expectedVersion !== null && Number(cur.Version) !== Number(expectedVersion)) {
    throw userErr_('Bill ' + id + ' was changed since you opened it. Refresh and try again.');
  }
  return cur;
}

function bump_(row) { row.Version = Number(row.Version) + 1; row.UpdatedAt = now_(); }

// ---------------------------------------------------------------- validation & calculation
function normalize_(p) {
  if (!p || typeof p !== 'object') throw userErr_('Nothing to save.');
  var errors = [];
  var dt = String(p.purchaseDateTime || '').trim().replace('T', ' ').slice(0, 16);
  if (!/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/.test(dt)) errors.push('Purchase date & time is required.');
  var out = {
    purchaseDateTime: dt,
    category: cleanText_(p.category, 80),
    seller: cleanText_(p.seller, 150),
    paidBy: cleanText_(p.paidBy, 80),
    paymentMethod: cleanText_(p.paymentMethod, 60),
    notes: cleanText_(p.notes, 2000),
    items: []
  };
  if (!out.category) errors.push('Category is required.');
  if (!out.seller) errors.push('Shop / seller name is required.');
  if (!out.paidBy) errors.push('“Paid by” is required.');
  if (!out.paymentMethod) errors.push('Payment method is required.');

  var rows = (Array.isArray(p.items) ? p.items : []).filter(function (it) {
    return it && (String(it.product || '').trim() || String(priceOf_(it) == null ? '' : priceOf_(it)).trim());
  });
  if (!rows.length) errors.push('Add at least one product.');
  if (rows.length > 200) errors.push('A single bill can have at most 200 products.');
  var totalPaise = 0;
  rows.forEach(function (it, i) {
    var n = 'Product ' + (i + 1) + ': ';
    var name = cleanText_(it.product, 150), price = toNum_(priceOf_(it));
    if (!name) errors.push(n + 'name is required.');
    if (isNaN(price) || !(price >= 0)) errors.push(n + 'price must be 0 or more.');
    if (price > 1e8) errors.push(n + 'price looks too large.');
    var linePaise = Math.round(price * 100 + 1e-7);
    totalPaise += linePaise;
    // Quantity/Unit columns are kept in the sheet (1 / blank) so older setups keep working.
    out.items.push({ product: name, quantity: 1, unit: '', unitPrice: linePaise / 100, lineTotal: linePaise / 100 });
  });
  if (errors.length) throw userErr_(errors.join('\n'));
  out.billTotal = totalPaise / 100;
  return out;
}

/** Each product has just a name and a price; Bill Total = sum of prices (rounded to the paisa). */
function priceOf_(it) { return it.price !== undefined && it.price !== null && it.price !== '' ? it.price : it.unitPrice; }
function round2_(x) { return Math.round(x * 100 + 1e-7) / 100; }

function toNum_(v) {
  if (typeof v === 'number') return v;
  var s = String(v == null ? '' : v).replace(/[,₹\s]/g, '');
  return s === '' ? NaN : Number(s);
}

function itemRows_(id, version, items) {
  return items.map(function (it, i) {
    return {
      ItemID: id + '-v' + version + '-' + (i + 1), PurchaseID: id, BillVersion: version, LineNo: i + 1,
      Product: it.product, Quantity: it.quantity, Unit: it.unit, UnitPrice: it.unitPrice, LineTotal: it.lineTotal
    };
  });
}

function itemsSig_(items) {
  return JSON.stringify((items || []).map(function (it) {
    return [String(it.product), Number(it.lineTotal)];
  }));
}

// ---------------------------------------------------------------- receipts (Google Drive)
function storeReceipt_(prefix, r) {
  if (!r || !r.base64) throw userErr_('Receipt file is empty.');
  var mime = String(r.mimeType || '').toLowerCase();
  if (mime === 'image/jpg') mime = 'image/jpeg';
  if (APP.ALLOWED_MIME.indexOf(mime) === -1) throw userErr_('Receipt must be JPG, PNG or PDF (got ' + (mime || 'unknown') + ').');
  var bytes = Utilities.base64Decode(String(r.base64));
  if (bytes.length > APP.MAX_RECEIPT_MB * 1024 * 1024) throw userErr_('Receipt is larger than ' + APP.MAX_RECEIPT_MB + ' MB.');
  var folder = DriveApp.getFolderById(prop_('RECEIPTS_FOLDER_ID'));
  var name = prefix + '__' + (safeName_(r.name) || 'receipt');
  var existing = folder.getFilesByName(name);                 // retry-safe: reuse the file from an earlier attempt
  var file = existing.hasNext() ? existing.next() : folder.createFile(Utilities.newBlob(bytes, mime, name));
  if (APP.SHARE_RECEIPTS_BY_LINK) {
    safely_(function () { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); });
  }
  return { id: file.getId(), url: file.getUrl(), name: file.getName() };
}

function fileInfo_(id) {
  var f = DriveApp.getFileById(id);
  return { id: f.getId(), url: f.getUrl(), name: f.getName() };
}

/** Never deletes: the replaced receipt stays in the Receipts folder with a REPLACED prefix. */
function archiveReceipt_(id) {
  var f = DriveApp.getFileById(id);
  if (f.getName().indexOf('REPLACED ') !== 0) f.setName('REPLACED ' + stamp_() + ' ' + f.getName());
}

// ---------------------------------------------------------------- reading
function loadAll_() {
  var byId = {}, order = [];
  readTable_(SHEET.PURCHASES).forEach(function (p) {
    var c = toClient_(p); byId[c.id] = c; order.push(c);
  });
  readTable_(SHEET.ITEMS).forEach(function (it) {
    var p = byId[it.PurchaseID];
    if (p && Number(it.BillVersion) === p._itemsVersion) {
      p.items.push({
        lineNo: Number(it.LineNo), product: String(it.Product), price: Number(it.LineTotal), lineTotal: Number(it.LineTotal)
      });
    }
  });
  order.forEach(function (p) { p.items.sort(function (a, b) { return a.lineNo - b.lineNo; }); delete p._itemsVersion; });
  order.sort(function (a, b) { return a.dateTime < b.dateTime ? 1 : a.dateTime > b.dateTime ? -1 : (a.id < b.id ? 1 : -1); });
  return order;
}

function getPurchase_(id) {
  var all = loadAll_();
  for (var i = 0; i < all.length; i++) if (all[i].id === id) return all[i];
  return null;
}

function toClient_(p) {
  return {
    id: String(p.PurchaseID), submissionId: String(p.SubmissionID), date: dateStr_(p.PurchaseDate, 'yyyy-MM-dd'),
    dateTime: dateStr_(p.PurchaseDateTime, 'yyyy-MM-dd HH:mm'), category: String(p.Category), seller: String(p.Seller),
    paidBy: String(p.PaidBy), paymentMethod: String(p.PaymentMethod), notes: String(p.Notes),
    itemCount: Number(p.ItemCount) || 0, total: Number(p.BillTotal) || 0,
    receipt: p.ReceiptFileId ? { id: String(p.ReceiptFileId), url: String(p.ReceiptUrl), name: String(p.ReceiptName) } : null,
    status: String(p.VerificationStatus), verificationNotes: String(p.VerificationNotes),
    voided: isTrue_(p.Voided), voidReason: String(p.VoidReason),
    createdAt: dateStr_(p.CreatedAt, 'yyyy-MM-dd HH:mm:ss'), updatedAt: dateStr_(p.UpdatedAt, 'yyyy-MM-dd HH:mm:ss'),
    version: Number(p.Version) || 1, _itemsVersion: Number(p.ItemsVersion) || 1, items: []
  };
}

function dashboard_(list) {
  var active = list.filter(function (p) { return !p.voided; });
  var d = {
    totalSpent: 0, bills: active.length, products: 0, withReceipt: 0, withoutReceipt: 0, voided: list.length - active.length,
    status: {}, byCategory: [], byDate: [], byPayment: [], byPayer: []
  };
  APP.STATUSES.forEach(function (s) { d.status[s] = 0; });
  var maps = { byCategory: {}, byDate: {}, byPayment: {}, byPayer: {} };
  var paise = 0;
  var add = function (m, key, p) {
    key = key || '(blank)';
    if (!m[key]) m[key] = { label: key, paise: 0, count: 0 };
    m[key].paise += Math.round(p.total * 100); m[key].count++;
  };
  active.forEach(function (p) {
    paise += Math.round(p.total * 100);
    d.products += p.itemCount;
    if (p.receipt) d.withReceipt++; else d.withoutReceipt++;
    d.status[p.status] = (d.status[p.status] || 0) + 1;
    add(maps.byCategory, p.category, p); add(maps.byDate, p.date, p);
    add(maps.byPayment, p.paymentMethod, p); add(maps.byPayer, p.paidBy, p);
  });
  d.totalSpent = paise / 100;
  Object.keys(maps).forEach(function (k) {
    var arr = Object.keys(maps[k]).map(function (key) {
      var o = maps[k][key]; return { label: o.label, total: o.paise / 100, count: o.count };
    });
    if (k === 'byDate') arr.sort(function (a, b) { return a.label < b.label ? -1 : 1; });
    else arr.sort(function (a, b) { return b.total - a.total; });
    d[k] = arr;
  });
  return d;
}

function readLists_() {
  var sh = sheet_(SHEET.LISTS), last = sh.getLastRow(), out = {};
  var vals = last >= 2 ? sh.getRange(2, 1, last - 1, HEADERS.Lists.length).getValues() : [];
  HEADERS.Lists.forEach(function (k, c) {
    out[k] = vals.map(function (r) { return String(r[c]).trim(); }).filter(String);
  });
  return out;
}

function addListValues_(data) {
  var lists = readLists_(), sh = sheet_(SHEET.LISTS);
  var wanted = { Categories: [data.category], PaymentMethods: [data.paymentMethod], Payers: [data.paidBy],
    Units: [] };
  HEADERS.Lists.forEach(function (k, c) {
    var have = lists[k].map(function (v) { return v.toLowerCase(); });
    wanted[k].forEach(function (v) {
      if (v && have.indexOf(v.toLowerCase()) === -1) {
        sh.getRange(lists[k].length + 2, c + 1).setValue(guardFormula_(v));
        lists[k].push(v); have.push(v.toLowerCase());
      }
    });
  });
}

// ---------------------------------------------------------------- reports
function buildReportHtml_(title, list, d, forPdf) {
  var active = list.filter(function (p) { return !p.voided; }).slice().sort(function (a, b) {
    return a.dateTime < b.dateTime ? -1 : a.dateTime > b.dateTime ? 1 : (a.id < b.id ? -1 : 1);
  });
  var voided = list.filter(function (p) { return p.voided; });
  var h = [];
  h.push('<style>',
    '.rp{font-family:Arial,Helvetica,sans-serif;color:#1f2933;font-size:13px;line-height:1.45}',
    '.rp h1{font-size:20px;margin:0 0 2px}.rp h2{font-size:15px;margin:22px 0 8px;border-bottom:2px solid #0f766e;padding-bottom:4px}',
    '.rp .muted{color:#667085;font-size:12px}.rp table{width:100%;border-collapse:collapse;margin:4px 0 10px}',
    '.rp th,.rp td{border-bottom:1px solid #e4e7ec;padding:5px 6px;text-align:left;vertical-align:top}',
    '.rp th{background:#f2f4f7;font-size:12px}.rp .num{text-align:right;white-space:nowrap}',
    '.rp .bill{border:1px solid #d0d5dd;border-radius:6px;padding:8px 10px;margin:10px 0;page-break-inside:avoid}',
    '.rp .bill-h{font-weight:bold}.rp .tag{display:inline-block;padding:1px 6px;border-radius:9px;font-size:11px;background:#eef2f6}',
    '.rp .ok{background:#dcfae6;color:#067647}.rp .warn{background:#fef0c7;color:#93370d}.rp .bad{background:#fee4e2;color:#b42318}',
    '.rp .grand{font-size:17px;font-weight:bold;background:#0f766e;color:#fff;padding:10px 12px;border-radius:6px;margin-top:16px}',
    '.rp a{color:#0f766e}',
    '</style><div class="rp">');
  h.push('<h1>' + esc_(title) + ' — Expense Report</h1>');
  h.push('<div class="muted">Generated ' + esc_(now_()) + ' (IST) · All amounts in Indian Rupees (₹)</div>');

  h.push('<h2>Summary</h2><table>');
  [['Total spent', inr_(d.totalSpent)], ['Number of bills', d.bills], ['Products purchased (line items)', d.products],
    ['Bills with receipt', d.withReceipt], ['Bills without receipt', d.withoutReceipt],
    ['Verified', d.status['Verified'] || 0], ['Pending Review', d.status['Pending Review'] || 0],
    ['Receipt Missing', d.status['Receipt Missing'] || 0], ['Needs Correction', d.status['Needs Correction'] || 0]]
    .forEach(function (r) { h.push('<tr><td>' + esc_(r[0]) + '</td><td class="num"><b>' + esc_(String(r[1])) + '</b></td></tr>'); });
  h.push('</table>');

  var breakdown = function (heading, rows) {
    h.push('<h2>' + esc_(heading) + '</h2><table><tr><th></th><th class="num">Bills</th><th class="num">Amount</th><th class="num">Share</th></tr>');
    rows.forEach(function (r) {
      var share = d.totalSpent ? (r.total / d.totalSpent * 100).toFixed(1) + '%' : '—';
      h.push('<tr><td>' + esc_(r.label) + '</td><td class="num">' + r.count + '</td><td class="num">' + inr_(r.total) + '</td><td class="num">' + share + '</td></tr>');
    });
    if (!rows.length) h.push('<tr><td colspan="4" class="muted">No bills yet</td></tr>');
    h.push('</table>');
  };
  breakdown('Category-wise breakdown', d.byCategory);
  breakdown('By person who paid', d.byPayer);
  breakdown('By payment method', d.byPayment);
  breakdown('By date', d.byDate.map(function (r) { return { label: prettyDate_(r.label), total: r.total, count: r.count }; }));

  h.push('<h2>Itemized bills</h2>');
  if (!active.length) h.push('<p class="muted">No bills recorded yet.</p>');
  active.forEach(function (p) {
    var cls = p.status === 'Verified' ? 'ok' : p.status === 'Needs Correction' ? 'bad' : 'warn';
    h.push('<div class="bill"><div class="bill-h">' + esc_(p.id) + ' · ' + esc_(p.seller) + ' <span style="float:right">' + inr_(p.total) + '</span></div>');
    h.push('<div class="muted">' + esc_(prettyDateTime_(p.dateTime)) + ' · ' + esc_(p.category) + ' · Paid by ' + esc_(p.paidBy) +
      ' via ' + esc_(p.paymentMethod) + '</div>');
    h.push('<div style="margin:4px 0"><span class="tag ' + cls + '">' + esc_(p.status) + '</span> ');
    h.push(p.receipt ? '<a href="' + escAttr_(p.receipt.url) + '" target="_blank" rel="noopener">View receipt ↗</a>' : '<span class="muted">No receipt attached</span>');
    h.push('</div><table><tr><th>Product</th><th class="num">Price</th></tr>');
    p.items.forEach(function (it) {
      h.push('<tr><td>' + esc_(it.product) + '</td><td class="num">' + inr_(it.lineTotal) + '</td></tr>');
    });
    h.push('<tr><td><b>Bill total</b></td><td class="num"><b>' + inr_(p.total) + '</b></td></tr></table>');
    if (p.notes) h.push('<div class="muted">Notes: ' + esc_(p.notes) + '</div>');
    if (p.verificationNotes) h.push('<div class="muted">Verification notes: ' + esc_(p.verificationNotes) + '</div>');
    h.push('</div>');
  });
  if (voided.length) {
    h.push('<h2>Voided bills (not counted)</h2><table><tr><th>Bill</th><th>Seller</th><th>Reason</th><th class="num">Amount</th></tr>');
    voided.forEach(function (p) {
      h.push('<tr><td>' + esc_(p.id) + '</td><td>' + esc_(p.seller) + '</td><td>' + esc_(p.voidReason) + '</td><td class="num">' + inr_(p.total) + '</td></tr>');
    });
    h.push('</table>');
  }
  h.push('<div class="grand">Total expenses: ' + inr_(d.totalSpent) + ' <span style="font-weight:normal;font-size:13px">(' + d.bills + ' bills)</span></div>');
  h.push('</div>');
  return h.join('');
}

function reportRows_(list) {
  var rows = [['Bill ID', 'Date', 'Time', 'Seller', 'Category', 'Paid by', 'Payment method', 'Product',
    'Price (₹)', 'Bill total (₹)', 'Verification status', 'Receipt link', 'Notes']];
  var total = 0;
  list.filter(function (p) { return !p.voided; }).slice().reverse().forEach(function (p) {
    total += Math.round(p.total * 100);
    p.items.forEach(function (it, i) {
      rows.push([p.id, p.date, p.dateTime.slice(11), p.seller, p.category, p.paidBy, p.paymentMethod, it.product,
        it.lineTotal, i === 0 ? p.total : '', p.status, p.receipt ? p.receipt.url : 'Receipt Missing',
        i === 0 ? p.notes : '']);
    });
  });
  rows.push(['TOTAL', '', '', '', '', '', '', '', '', total / 100, '', '', '']);
  return rows;
}

function buildCsv_(list) {
  return reportRows_(list).map(function (r) {
    return r.map(function (v) {
      var s = String(v == null ? '' : v);
      if (/^[=+\-@]/.test(s) && isNaN(Number(s))) s = "'" + s;   // stop spreadsheet formula injection
      return /[",\n\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
    }).join(',');
  }).join('\r\n');
}

function buildXlsx_(title, list, d) {
  var tmp = SpreadsheetApp.create('TEMP export ' + stamp_());
  var tmpFile = DriveApp.getFileById(tmp.getId());
  try {
    var s1 = tmp.getSheets()[0];
    s1.setName('Summary');
    var summary = [[title + ' — Expense Report', ''], ['Generated (IST)', now_()], ['', ''],
      ['Total spent (₹)', d.totalSpent], ['Number of bills', d.bills], ['Products purchased', d.products],
      ['Bills with receipt', d.withReceipt], ['Bills without receipt', d.withoutReceipt]];
    APP.STATUSES.forEach(function (s) { summary.push([s, d.status[s] || 0]); });
    summary.push(['', ''], ['Category', 'Amount (₹)']);
    d.byCategory.forEach(function (r) { summary.push([r.label, r.total]); });
    summary.push(['', ''], ['Paid by', 'Amount (₹)']);
    d.byPayer.forEach(function (r) { summary.push([r.label, r.total]); });
    summary.push(['', ''], ['Payment method', 'Amount (₹)']);
    d.byPayment.forEach(function (r) { summary.push([r.label, r.total]); });
    summary.push(['', ''], ['Date', 'Amount (₹)']);
    d.byDate.forEach(function (r) { summary.push([r.label, r.total]); });
    writeGrid_(s1, summary);

    var items = tmp.insertSheet('Itemized');
    var rows = reportRows_(list);
    writeGrid_(items, rows);
    items.getRange(1, 1, 1, rows[0].length).setFontWeight('bold');
    items.setFrozenRows(1);
    SpreadsheetApp.flush();

    var url = 'https://docs.google.com/spreadsheets/d/' + tmp.getId() + '/export?format=xlsx';
    var resp = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (resp.getResponseCode() !== 200) throw new Error('Excel export failed (HTTP ' + resp.getResponseCode() + ')');
    return resp.getBlob();
  } finally {
    safely_(function () { tmpFile.setTrashed(true); });   // temporary copy only
  }
}

function writeGrid_(sh, rows) {
  var w = rows.reduce(function (m, r) { return Math.max(m, r.length); }, 1);
  var grid = rows.map(function (r) { var c = r.map(guardFormula_); while (c.length < w) c.push(''); return c; });
  if (grid.length > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), grid.length - sh.getMaxRows());
  sh.getRange(1, 1, grid.length, w).setValues(grid);
}

// ---------------------------------------------------------------- backup & recovery
function dailyBackup() { backupNow_('auto'); }

function backupNow_(tag) {
  var file = DriveApp.getFileById(prop_('SPREADSHEET_ID'));
  var folder = DriveApp.getFolderById(prop_('BACKUP_FOLDER_ID'));
  var copy = file.makeCopy('Backup ' + stamp_() + ' (' + tag + ')', folder);
  var all = listBackups_();
  all.slice(APP.KEEP_BACKUPS).forEach(function (f) { safely_(function () { f.setTrashed(true); }); });
  audit_('BACKUP', '', copy.getName());
  return { name: copy.getName(), url: copy.getUrl(), id: copy.getId() };
}

function listBackups_() {
  var it = DriveApp.getFolderById(prop_('BACKUP_FOLDER_ID')).getFiles(), out = [];
  while (it.hasNext()) { var f = it.next(); if (!f.isTrashed()) out.push(f); }
  out.sort(function (a, b) { return b.getDateCreated().getTime() - a.getDateCreated().getTime(); });
  return out;
}

function ensureBackupTrigger_() {
  var exists = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'dailyBackup'; });
  if (!exists) ScriptApp.newTrigger('dailyBackup').timeBased().everyDays(1).atHour(23).create();
}

/**
 * RECOVERY: point the app at a backup copy (run from the editor).
 * Example: useSpreadsheet('1AbC...xyz')  — the current spreadsheet is NOT deleted; you can switch back any time.
 */
function useSpreadsheet(spreadsheetId) {
  var ss = SpreadsheetApp.openById(spreadsheetId);
  [SHEET.PURCHASES, SHEET.ITEMS, SHEET.RAW, SHEET.AUDIT, SHEET.LISTS].forEach(function (n) {
    if (!ss.getSheetByName(n)) throw new Error('That spreadsheet is missing the "' + n + '" sheet.');
  });
  var old = prop_('SPREADSHEET_ID');
  props_().setProperty('PREVIOUS_SPREADSHEET_ID', old || '');
  props_().setProperty('SPREADSHEET_ID', spreadsheetId);
  _ss = ss;
  // continue bill numbering after the highest bill in the restored copy
  var maxNo = readTable_(SHEET.PURCHASES).reduce(function (m, p) {
    var n = Number(String(p.PurchaseID).replace(/\D/g, '')); return n > m ? n : m;
  }, 0);
  var rawMax = readTable_(SHEET.RAW).reduce(function (m, r) {
    var n = Number(String(r.PurchaseID).replace(/\D/g, '')); return n > m ? n : m;
  }, 0);
  props_().setProperty('NEXT_BILL_NO', String(Math.max(Number(prop_('NEXT_BILL_NO')) || 1, Math.max(maxNo, rawMax) + 1)));
  audit_('RECOVERY', '', 'Switched data from ' + old + ' to ' + spreadsheetId);
  Logger.log('App now uses %s (previous: %s)', ss.getUrl(), old);
}

/** Run from the editor to see the family report link and data locations. */
function showLinks() {
  Logger.log('Owner app:     %s', ScriptApp.getService().getUrl());
  Logger.log('Family report: %s', reportUrl_());
  Logger.log('Spreadsheet:   %s', ss_().getUrl());
}

// ---------------------------------------------------------------- access control
function currentEmail_() {
  try { return String(Session.getActiveUser().getEmail() || '').toLowerCase(); } catch (e) { return ''; }
}
function isOwner_() { var o = prop_('OWNER_EMAIL'); return !!o && currentEmail_() === o; }
function assertOwner_() {
  if (!isOwner_()) throw userErr_('Only the owner can view or change records here. Please use the family report link.');
}
function checkReportAccess_(key) {
  if (isOwner_()) return;
  var k = prop_('REPORT_KEY');
  if (!k || String(key || '') !== k) throw userErr_('This report link is invalid or has been changed. Ask for the latest link.');
}
function reportUrl_() {
  var base = '';
  try { base = ScriptApp.getService().getUrl() || ''; } catch (e) { }
  return base ? base + '?view=report&key=' + encodeURIComponent(prop_('REPORT_KEY')) : '(deploy the web app first)';
}

// ---------------------------------------------------------------- sheet helpers
var _ss = null;
function props_() { return PropertiesService.getScriptProperties(); }
function prop_(k) { return props_().getProperty(k); }
function ss_() {
  if (_ss) return _ss;
  var id = prop_('SPREADSHEET_ID');
  if (!id) throw userErr_('Not set up yet. Run setup() from the Apps Script editor.');
  _ss = SpreadsheetApp.openById(id);
  return _ss;
}
function sheet_(name) {
  var sh = ss_().getSheetByName(name);
  if (!sh) throw new Error('Missing sheet "' + name + '". Run setup() again.');
  return sh;
}
function readTable_(name) {
  var sh = sheet_(name), h = HEADERS[name], last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, h.length).getValues().map(function (r, i) {
    var o = { _row: i + 2 };
    h.forEach(function (k, j) { o[k] = r[j]; });
    return o;
  });
}
function toRow_(name, o) {
  return HEADERS[name].map(function (k) {
    var v = o[k];
    return v === undefined || v === null ? '' : guardFormula_(v);
  });
}
/** Appends rows and returns the first row number written. */
function appendObjects_(name, objs) {
  if (!objs.length) return 0;
  var sh = sheet_(name), w = HEADERS[name].length;
  var start = sh.getLastRow() + 1, needed = start + objs.length - 1;
  if (needed > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), needed - sh.getMaxRows() + 200);
  sh.getRange(start, 1, objs.length, w).setValues(objs.map(function (o) { return toRow_(name, o); }));
  return start;
}
function updateObject_(name, row, o) {
  if (!row || row < 2) throw new Error('Invalid row for ' + name);
  sheet_(name).getRange(row, 1, 1, HEADERS[name].length).setValues([toRow_(name, o)]);
}
function findOne_(name, key, val) {
  var rows = readTable_(name);
  for (var i = 0; i < rows.length; i++) if (String(rows[i][key]) === String(val)) return rows[i];
  return null;
}
function deleteItemRows_(purchaseId, predicate) {
  var sh = sheet_(SHEET.ITEMS);
  readTable_(SHEET.ITEMS).filter(function (it) { return it.PurchaseID === purchaseId && predicate(it); })
    .map(function (it) { return it._row; }).sort(function (a, b) { return b - a; })
    .forEach(function (r) { sh.deleteRow(r); });
}
function removePurchaseRows_(purchaseId) {
  deleteItemRows_(purchaseId, function () { return true; });
  var sh = sheet_(SHEET.PURCHASES);
  readTable_(SHEET.PURCHASES).filter(function (p) { return p.PurchaseID === purchaseId; })
    .map(function (p) { return p._row; }).sort(function (a, b) { return b - a; })
    .forEach(function (r) { sh.deleteRow(r); });
}
function nextBillId_() {
  var n = Number(prop_('NEXT_BILL_NO')) || 1;
  props_().setProperty('NEXT_BILL_NO', String(n + 1));
  return 'B-' + (n < 10000 ? ('000' + n).slice(-4) : String(n));
}
function audit_(action, id, details) {
  safely_(function () {
    appendObjects_(SHEET.AUDIT, [{ Timestamp: now_(), User: currentEmail_() || 'system', Action: action, PurchaseID: id || '', Details: String(details || '').slice(0, 45000) }]);
  });
}

// ---------------------------------------------------------------- small utilities
function withLock_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) { var e = userErr_('The system is busy. Please try again in a moment.'); e.retryable = true; throw e; }
  try { return fn(); } finally { lock.releaseLock(); }
}
function guard_(fn) {
  try { return fn(); } catch (e) {
    console.error(e && e.stack || e);
    return { ok: false, error: e && e.userFacing ? e.message : 'Unexpected error: ' + (e && e.message || e), retryable: !!(e && (e.retryable || !e.userFacing)) };
  }
}
function safely_(fn) { try { fn(); } catch (e) { console.warn(e && e.message || e); } }
function userErr_(msg) { var e = new Error(msg); e.userFacing = true; return e; }
function now_() { return Utilities.formatDate(new Date(), APP.TZ, 'yyyy-MM-dd HH:mm:ss'); }
function stamp_() { return Utilities.formatDate(new Date(), APP.TZ, 'yyyy-MM-dd HHmmss'); }
function isTrue_(v) { return v === true || String(v).toUpperCase() === 'TRUE'; }
function cleanId_(v) { var s = String(v || '').trim(); return /^[A-Za-z0-9_-]{8,80}$/.test(s) ? s : ''; }
function cleanText_(v, max) { return String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B-\u001F]/g, '').replace(/\s+/g, ' ').trim().slice(0, max || 500); }
function guardFormula_(v) { return typeof v === 'string' && /^[=+\-@]/.test(v) ? "'" + v : v; }
function safeName_(s) { return String(s || '').replace(/[^\w.\- ]+/g, '_').replace(/_+/g, '_').slice(0, 80).trim(); }
function randomKey_() { return Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8); }
function withoutReceipt_(p) {
  var c = {}; Object.keys(p || {}).forEach(function (k) { if (k !== 'receipt') c[k] = p[k]; });
  if (p && p.receipt) c.receiptAttached = { name: p.receipt.name, mimeType: p.receipt.mimeType };
  return c;
}
function compact_(p) {
  return p && { dateTime: p.dateTime, category: p.category, seller: p.seller, paidBy: p.paidBy, paymentMethod: p.paymentMethod,
    notes: p.notes, total: p.total, receipt: p.receipt && p.receipt.id, status: p.status,
    items: p.items.map(function (i) { return [i.product, i.lineTotal]; }) };
}
function dateStr_(v, fmt) {
  if (v instanceof Date) return Utilities.formatDate(v, APP.TZ, fmt);
  return String(v == null ? '' : v);
}
function colLetter_(n) { var s = ''; while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
function folderFromProp_(key, create) {
  var id = prop_(key);
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { } }
  var f = create(); props_().setProperty(key, f.getId()); return f;
}
function inr_(n) {
  var neg = n < 0, x = Math.abs(Math.round(n * 100)) / 100;
  var parts = x.toFixed(2).split('.'), int = parts[0];
  var last3 = int.slice(-3), rest = int.slice(0, -3);
  if (rest) last3 = ',' + last3;
  var grouped = rest.replace(/\B(?=(\d{2})+(?!\d))/g, ',') + last3;   // Indian grouping: 1,23,456.00
  return (neg ? '-' : '') + '₹' + grouped + '.' + parts[1];
}
var MONTHS_ = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
function prettyDate_(ymd) {
  var m = /^(\d{4})-(\d{2})-(\d{2})/.exec(ymd || ''); return m ? Number(m[3]) + ' ' + MONTHS_[Number(m[2]) - 1] + ' ' + m[1] : String(ymd || '');
}
function prettyDateTime_(s) {
  var t = /(\d{2}):(\d{2})$/.exec(s || ''); if (!t) return prettyDate_(s);
  var h = Number(t[1]), ap = h >= 12 ? 'PM' : 'AM'; h = h % 12 || 12;
  return prettyDate_(s) + ', ' + h + ':' + t[2] + ' ' + ap;
}
function esc_(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; });
}
function escAttr_(url) { var u = String(url || ''); return /^https:\/\//.test(u) ? esc_(u) : '#'; }
