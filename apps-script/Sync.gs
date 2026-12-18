/**
 * Sync.gs — keeps Users and Saved bills of the "Claim Forms – SECL TA/DA/Other"
 * page in Google Sheets, so they show on every phone and browser.
 *
 * SETUP (once), in the "TA Bill Backend" Apps Script project:
 * 1. In Code.gs rename   function doPost(e)   to   function doPostBill_(e)
 * 2. In Code.gs doGet, add  sync: 1  to the returned object, e.g.
 *      return json_({ ok: true, sync: 1, message: "..." });
 * 3. Add this file (Files + > Script > "Sync"), paste, Save.
 * 4. Run > importOldBills  (once) to copy bills already in the "TA Bills" sheet.
 * 5. Project Settings > Script properties > add  SYNC_KEY = a secret word of your choice.
 * 6. Deploy > Manage deployments > Edit > Version: New version > Deploy (same link).
 *
 * Two sheet tabs are created automatically: "Users" and "BillsJSON".
 * Reading or changing them needs the SYNC_KEY, so the public page link alone
 * cannot read anyone's details.
 */

var SYNC_USERS_SHEET = "Users";
var SYNC_BILLS_SHEET = "BillsJSON";

function doPost(e) {
  var d = {};
  try { d = JSON.parse((e && e.postData && e.postData.contents) || "{}"); } catch (_) {}
  if (d && d.action) return syncJson_(syncAction_(d));
  var res = doPostBill_(e);                 // your existing bill-saving code
  try { if (d && d.billId) syncPut_(SYNC_BILLS_SHEET, [d], "billId"); } catch (_) {}
  return res;
}

function syncAction_(d) {
  var key = PropertiesService.getScriptProperties().getProperty("SYNC_KEY");
  if (!key) return { ok: false, error: "SYNC_KEY is not set in Script properties." };
  if (String(d.key || "") !== key) return { ok: false, error: "Wrong sync key." };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    switch (d.action) {
      case "ping":     return { ok: true };
      case "getAll":   return { ok: true, users: syncAll_(SYNC_USERS_SHEET), bills: syncAll_(SYNC_BILLS_SHEET) };
      case "putUsers": syncPut_(SYNC_USERS_SHEET, d.users || [], "id"); return { ok: true };
      case "delUser":  syncDel_(SYNC_USERS_SHEET, d.id); return { ok: true };
      case "putBills": syncPut_(SYNC_BILLS_SHEET, d.bills || [], "billId"); return { ok: true };
      case "delBill":  syncDel_(SYNC_BILLS_SHEET, d.billId); return { ok: true };
      default:         return { ok: false, error: "Unknown action." };
    }
  } catch (err) {
    return { ok: false, error: String(err && err.message || err) };
  } finally {
    lock.releaseLock();
  }
}

function syncBook_() {
  var id = PropertiesService.getScriptProperties().getProperty("SYNC_SHEET_ID") ||
           (typeof SHEET_ID !== "undefined" ? SHEET_ID : "");
  var ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("Sheet not found. Add SYNC_SHEET_ID in Script properties.");
  return ss;
}

function syncSheet_(name) {
  var ss = syncBook_(), sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(["key", "staffNo", "name", "updatedAt", "json"]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function syncAll_(name) {
  var sh = syncSheet_(name), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 5, n - 1, 1).getValues()
    .map(function (r) { try { return JSON.parse(r[0]); } catch (_) { return null; } })
    .filter(function (x) { return x; });
}

function syncPut_(name, items, idField) {
  var sh = syncSheet_(name), n = sh.getLastRow();
  var keys = n > 1 ? sh.getRange(2, 1, n - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
  items.forEach(function (it) {
    if (!it || !it[idField]) return;
    var clean = {};
    Object.keys(it).forEach(function (k) { if (k.charAt(0) !== "_") clean[k] = it[k]; });
    var f = clean.fields || clean;
    var json = JSON.stringify(clean);
    if (json.length > 49000) throw new Error("Item too large: " + it[idField]);
    var row = [String(it[idField]), String(f.staffNo || ""), String(f.name || ""), new Date(), json];
    var i = keys.indexOf(String(it[idField]));
    if (i >= 0) sh.getRange(i + 2, 1, 1, 5).setValues([row]);
    else { sh.appendRow(row); keys.push(String(it[idField])); }
  });
}

function syncDel_(name, id) {
  if (!id) return;
  var sh = syncSheet_(name), n = sh.getLastRow();
  if (n < 2) return;
  var keys = sh.getRange(2, 1, n - 1, 1).getValues();
  for (var i = keys.length - 1; i >= 0; i--) if (String(keys[i][0]) === String(id)) sh.deleteRow(i + 2);
}

/** Run once from the editor: copies bills already saved in the "TA Bills" sheet
 *  (its last column, "Full Data (JSON)") into BillsJSON, so they show in the Bills tab. */
function importOldBills() {
  var name = typeof SHEET_NAME !== "undefined" ? SHEET_NAME : "TA Bills";
  var sh = syncBook_().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) { Logger.log("No old bills found."); return; }
  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var col = head.indexOf("Full Data (JSON)") + 1;
  if (!col) { Logger.log("Column 'Full Data (JSON)' not found."); return; }
  var bills = sh.getRange(2, col, sh.getLastRow() - 1, 1).getValues()
    .map(function (r) { try { return JSON.parse(r[0]); } catch (_) { return null; } })
    .filter(function (b) { return b && b.billId; });
  syncPut_(SYNC_BILLS_SHEET, bills, "billId");
  Logger.log("Copied " + bills.length + " bill(s) into " + SYNC_BILLS_SHEET + ".");
}

function syncJson_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
