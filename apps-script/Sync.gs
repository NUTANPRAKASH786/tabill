/**
 * Sync.gs — keeps Users and Saved bills of the "Claim Forms – SECL TA/DA/Other"
 * page in Google Sheets, so they show on every phone and browser.
 *
 * SETUP (once):
 * 1. In your existing script, rename   function doPost(e)   to   function doPostBill_(e)
 *    (only the name; nothing else changes — your bill saving keeps working).
 * 2. Add this file: Files (+) > Script > name it "Sync" > paste this whole file > Save.
 * 3. Project Settings (gear) > Script properties > Add property:
 *      SYNC_KEY  = a secret word of your choice (you type the same word on the page once).
 *    If this script is NOT opened from inside the Google Sheet (Extensions > Apps Script),
 *    also add:  SYNC_SHEET_ID = the long ID from the Sheet's link.
 * 4. Deploy > Manage deployments > pencil (Edit) > Version: New version > Deploy.
 *    The web app link stays the same.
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

// Lets the page check that this sync code is installed before it sends anything.
// If your script already has a function doGet, merge the two (or ask for help).
function doGet(e) {
  return syncJson_({ ok: true, sync: 1 });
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
  var id = PropertiesService.getScriptProperties().getProperty("SYNC_SHEET_ID");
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

function syncJson_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
