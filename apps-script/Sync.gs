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
 * Reading or changing them needs Google sign-in (or the SYNC_KEY, which acts as the admin),
 * so the public page link alone cannot read anyone's details.
 * Sign-in setup: put the OAuth client ID in GOOGLE_CLIENT_ID below, then Run > authorizeSignIn once.
 */

var SYNC_USERS_SHEET = "Users";
var SYNC_BILLS_SHEET = "BillsJSON";

/* ---- Google Sign-in ----
 * The page sends the Google ID token of the signed-in person. It is checked with Google,
 * and every user/bill is stored with its owner's email. Each person sees only their own;
 * the admin sees everything. The sync key (if set) still works and acts as the admin. */
var ADMIN_EMAIL = "nutan.prakash786@gmail.com";
var GOOGLE_CLIENT_ID = "";   // the "Web application" OAuth client ID used by the page

function authUser_(d) {
  if (d && d.idToken && GOOGLE_CLIENT_ID) {
    var cache = CacheService.getScriptCache();
    var ck = "t_" + Utilities.base64EncodeWebSafe(
      Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(d.idToken))).slice(0, 43);
    var hit = cache.get(ck);
    if (hit) return JSON.parse(hit);
    var r = UrlFetchApp.fetch("https://oauth2.googleapis.com/tokeninfo?id_token=" + encodeURIComponent(d.idToken),
                              { muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) return null;
    var t = JSON.parse(r.getContentText());
    var issOk = t.iss === "accounts.google.com" || t.iss === "https://accounts.google.com";
    if (!issOk || t.aud !== GOOGLE_CLIENT_ID || String(t.email_verified) !== "true" || !t.email) return null;
    if (Number(t.exp) * 1000 < Date.now()) return null;
    var u = { email: String(t.email).toLowerCase(), name: t.name || "" };
    u.admin = u.email === ADMIN_EMAIL;
    var left = Math.max(1, Math.min(600, Math.floor(Number(t.exp) - Date.now() / 1000)));
    cache.put(ck, JSON.stringify(u), left);
    return u;
  }
  var key = PropertiesService.getScriptProperties().getProperty("SYNC_KEY");
  if (key && d && String(d.key || "") === key) return { email: ADMIN_EMAIL, admin: true, viaKey: true };
  return null;
}

function stripAuth_(d) {
  var c = {};
  Object.keys(d || {}).forEach(function (k) { if (k !== "idToken" && k !== "key") c[k] = d[k]; });
  return c;
}

function doPost(e) {
  var d = {};
  try { d = JSON.parse((e && e.postData && e.postData.contents) || "{}"); } catch (_) {}
  if (d && d.action) return syncJson_(syncAction_(d));
  // a bill from "Save to Sheet": only a signed-in person (or the sync key) may save
  var u = authUser_(d);
  if (!u && GOOGLE_CLIENT_ID) return syncJson_({ ok: false, auth: false, error: "Please sign in with Google again." });
  var bill = stripAuth_(d);
  var old = syncFind_(SYNC_BILLS_SHEET, bill.billId);
  if (old && u && !u.admin && old.owner && old.owner !== u.email)
    return syncJson_({ ok: false, error: "This bill belongs to someone else." });
  bill.owner = (old && old.owner) || (u ? u.email : "");
  delete bill.status;                        // saving to the Sheet makes it final, not a draft
  var res = doPostBill_({ postData: { contents: JSON.stringify(bill) } });   // your existing bill-saving code
  try { if (bill.billId) syncPut_(SYNC_BILLS_SHEET, [bill], "billId"); } catch (_) {}
  return res;
}

function syncAction_(d) {
  var u = authUser_(d);
  if (!u) {
    if (!GOOGLE_CLIENT_ID && !PropertiesService.getScriptProperties().getProperty("SYNC_KEY"))
      return { ok: false, error: "Sign-in is not set up yet." };
    return { ok: false, auth: false, error: d && d.idToken ? "Please sign in with Google again." : "Wrong sync key." };
  }
  var mine = function (x) { return u.admin || (x && x.owner === u.email); };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    switch (d.action) {
      case "ping":     return { ok: true, me: { email: u.email, admin: !!u.admin } };
      case "getAll":   return { ok: true, me: { email: u.email, admin: !!u.admin },
                                users: syncAll_(SYNC_USERS_SHEET).filter(mine), bills: syncAll_(SYNC_BILLS_SHEET).filter(mine) };
      case "putUsers": syncPutOwned_(SYNC_USERS_SHEET, d.users || [], "id", u); return { ok: true };
      case "delUser":  if (!mine(syncFind_(SYNC_USERS_SHEET, d.id))) return { ok: false, error: "Not yours." };
                       syncDel_(SYNC_USERS_SHEET, d.id); return { ok: true };
      case "putBills": syncPutOwned_(SYNC_BILLS_SHEET, d.bills || [], "billId", u); return { ok: true };
      case "delBill":  if (!mine(syncFind_(SYNC_BILLS_SHEET, d.billId))) return { ok: false, error: "Not yours." };
                       syncDel_(SYNC_BILLS_SHEET, d.billId); return { ok: true };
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

// saves items, each stamped with its owner; nobody but the admin can change someone else's item
function syncPutOwned_(name, items, idField, u) {
  var all = syncAll_(name), byId = {};
  all.forEach(function (x) { if (x && x[idField]) byId[x[idField]] = x; });
  var ok = [];
  items.forEach(function (it) {
    if (!it || !it[idField]) return;
    var old = byId[it[idField]];
    if (old && old.owner && old.owner !== u.email && !u.admin) return;
    var c = stripAuth_(it);
    c.owner = (old && old.owner) || (u.admin && it.owner) || u.email;
    ok.push(c);
  });
  syncPut_(name, ok, idField);
}

function syncFind_(name, id) {
  if (!id) return null;
  var sh = syncSheet_(name), n = sh.getLastRow();
  if (n < 2) return null;
  var rows = sh.getRange(2, 1, n - 1, 5).getValues();
  for (var i = 0; i < rows.length; i++) if (String(rows[i][0]) === String(id)) {
    try { return JSON.parse(rows[i][4]); } catch (_) { return {}; }
  }
  return null;
}

/** Run once from the editor after adding sign-in, so Google asks for the new permission
 *  (checking sign-in tokens needs "connect to an external service"). */
function authorizeSignIn() {
  UrlFetchApp.fetch("https://oauth2.googleapis.com/tokeninfo?id_token=x", { muteHttpExceptions: true });
  CacheService.getScriptCache().put("ok", "1", 10);
  Logger.log("Sign-in permission is ready.");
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
