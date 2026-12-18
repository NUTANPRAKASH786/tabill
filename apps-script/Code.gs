/**
 * T.A. Final Bill (Annexure-IV) — Google Sheet backend
 * Google Sheet > Extensions > Apps Script mein ye poora code paste karein,
 * phir Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 *
 * Dec 2026: dates are written as dd/mm/yyyy, and each hotel invoice
 * (no. and amount) is listed in the "Hotel Invoices" column (added at the end).
 */

const SHEET_ID = "1-vRzwyolf5mSTs0H_lPn4V1Ci3YYuvJ-kAQkqnKRsyU";  // "TA Bills - Annexure IV" Google Sheet
const SHEET_NAME = "TA Bills";

const HEADERS = [
  "Bill ID", "Saved At", "Bill No. & Date", "Name", "Staff No.", "Designation", "Deptt./Section",
  "Area/Sub Area", "Colliery/Unit", "Head Quarter", "Basic Pay", "Place of Visit", "Purpose of Journey",
  "Outstanding Advance Details",
  "Journey Total", "Taxi/Road Total", "DA Total", "Hotel Bill", "Other Expense", "Other Expense Detail",
  "Grand Total", "Grand Total (Words)",
  "TA Advance Date", "TA Advance From", "TA Advance Amt", "Other Deductions", "Net Amount", "Net (Words)",
  "M.R. No.", "M.R. Date",
  "Journey Rows", "Taxi Rows", "DA Rows", "Full Data (JSON)",
  "Hotel Invoices"
];

function doPostBill_(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const data = JSON.parse(e.postData.contents);
    const f = data.fields || {};
    const t = data.totals || {};
    const sh = getSheet_();

    const row = [
      data.billId, new Date(), f.billNo, f.name, f.staffNo, f.designation, f.dept,
      f.area, f.colliery, f.hq, f.basicPay, f.placeOfVisit, f.purpose,
      f.advanceDetails,
      t.journeyTotal, t.taxiTotal, t.daTotal, t.hotel, t.other, f.otherDesc,
      t.grandTotal, t.grandWords,
      dmy_(f.advDate), f.advFrom, num_(f.advAmt), num_(f.othersDed), t.net, t.netWords,
      f.mrNo, dmy_(f.mrDate),
      rowsText_(data.journey, r => [dmy_(r.depDate), r.from + " → " + r.to, r.mode, r.cls, r.km ? r.km + " km" : "", "Rs." + (r.amount || 0)]),
      rowsText_(data.taxi, r => [dmy_(r.date), r.from + " → " + r.to, r.km ? r.km + " km" : "", r.remarks, "Rs." + (r.amount || 0)]),
      rowsText_(data.da, r => [dmy_(r.depDate) + " " + (r.depTime || ""), "→ " + dmy_(r.arrDate) + " " + (r.arrTime || ""), (r.days || 0) + "d " + (r.hours || 0) + "h", "Rs." + (r.amount || 0)]),
      JSON.stringify(data),
      rowsText_(data.hotels, r => ["Inv. " + (r.invoice || "-"), "Rs." + (r.amount || 0)])
    ];

    // Same Bill ID dobara aaye to wahi row update hogi (duplicate nahi banegi)
    let updated = false;
    const last = sh.getLastRow();
    if (last > 1) {
      const ids = sh.getRange(2, 1, last - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) {
        if (String(ids[i][0]) === String(data.billId)) {
          sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
          updated = true;
          break;
        }
      }
    }
    if (!updated) sh.appendRow(row);

    return json_({ ok: true, billId: data.billId, updated: updated });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Browser mein Web App URL kholne par check ke liye
function doGet() {
  return json_({ ok: true, sync: 1, message: "TA Bill backend chal raha hai" });
}

function getSheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.getRange(1, 1, 1, HEADERS.length)
      .setFontWeight("bold").setBackground("#1e3a5f").setFontColor("#ffffff").setWrap(true);
    sh.setFrozenRows(1);
    sh.setColumnWidth(HEADERS.length - 1, 120);
  } else if (sh.getLastColumn() < HEADERS.length) {
    // sheet made before new columns were added: add the missing headers at the end
    const from = sh.getLastColumn() + 1, extra = HEADERS.slice(from - 1);
    sh.getRange(1, from, 1, extra.length).setValues([extra])
      .setFontWeight("bold").setBackground("#1e3a5f").setFontColor("#ffffff").setWrap(true);
  }
  return sh;
}

// "2026-11-05" -> "05/11/2026"; anything else is returned as it is
function dmy_(v) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(v || ""));
  return m ? m[3] + "/" + m[2] + "/" + m[1] : (v || "");
}

function rowsText_(rows, fn) {
  return (rows || []).map((r, i) => (i + 1) + ") " + fn(r).filter(x => x !== undefined && x !== null && String(x).trim() !== "").join(" | ")).join("\n");
}
function num_(v) { const n = parseFloat(String(v || "").replace(/[, ]/g, "")); return isFinite(n) ? n : 0; }
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ======================= DRIVE SETUP (ek baar chalayein) ======================= */
// Deploy ke baad mila Web app URL yahan daalein, phir Run > setupDrive
const WEBAPP_URL = "https://script.google.com/macros/s/AKfycbxkWLdZlNWZqJGM3JxvBY1JFFEWzryv_qQ60w5BoXab4YYYb8eos7wcovEWHzSu7XO-QQ/exec";
const FOLDER_NAME = "TA Bill Form - Annexure IV";

function setupDrive() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);

  // Sheet aur ye script folder mein
  DriveApp.getFileById(SHEET_ID).moveTo(folder);
  DriveApp.getFileById(ScriptApp.getScriptId()).moveTo(folder);

  // Form ki HTML file (Sheet link ke saath)
  let html = HtmlService.createHtmlOutputFromFile("FormHtml").getContent();
  if (WEBAPP_URL) html = html.replace('const SCRIPT_URL = "";', 'const SCRIPT_URL = "' + WEBAPP_URL + '";');
  putFile_(folder, "index.html", html, MimeType.HTML);

  putFile_(folder, "README.txt", [
    "T.A. Final Bill (Annexure-IV) - Online Form",
    "",
    "index.html  : form. Download karke browser mein kholein, ya GitHub Pages par daalein.",
    "TA Bills - Annexure IV (Sheet) : har 'Save to Sheet' yahan ek row banata hai.",
    "TA Bill Backend (Apps Script)  : Sheet ka backend. Web app URL: " + (WEBAPP_URL || "(abhi set nahi)"),
    "",
    "Code badla to: Deploy > Manage deployments > Edit > New version > Deploy (URL wahi rahega)."
  ].join("\n"), MimeType.PLAIN_TEXT);

  Logger.log("Folder: " + folder.getUrl());
}

function putFile_(folder, name, content, mime) {
  const old = folder.getFilesByName(name);
  while (old.hasNext()) old.next().setTrashed(true);
  return folder.createFile(name, content, mime);
}
