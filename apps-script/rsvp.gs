/**
 * RSVP & Ucapan backend for the Adibah & Hazman invitation (index.html).
 *
 * Paste this into the Google Sheet's Extensions → Apps Script. To update an existing deployment without changing
 * its URL: Deploy → Manage deployments → ✏️ Edit → Version: New version → Deploy.
 * (First time: Deploy → New deployment → Web app, Execute as: Me, Who has access: Anyone.)
 *
 * GET  → { hadir, tidak, ucapan: [{nama, ucapan}] }   (newest first; hadir counts people, tidak counts replies)
 * POST → body {id, nama, kehadiran: "Ya"|"Tidak", bilangan, ucapan, web} → { ok }
 *        A repeat POST with the same id updates that guest's row instead of adding a new one.
 *        "web" is a hidden honeypot field: bots fill it, people don't.
 *
 * Only names and wishes are ever returned; delete a row in the sheet to remove a wish.
 */

var HEADERS = ["Masa", "Nama", "Kehadiran", "Bilangan", "Ucapan", "ID"];
var CACHE_KEY = "rsvp-data";

function sheet_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  if (sh.getRange(1, 6).getValue() !== "ID") sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  return sh;
}

// Stop text like "=SUM(...)" from being stored as a formula.
function clean_(v, max) {
  var s = String(v == null ? "" : v).trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json_(o) {
  return ContentService.createTextOutput(typeof o === "string" ? o : JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get(CACHE_KEY);
  if (hit) return json_(hit);
  var rows = sheet_().getDataRange().getValues().slice(1);
  var out = { hadir: 0, tidak: 0, ucapan: [] };
  rows.forEach(function (r) {
    if (r[2] === "Ya") out.hadir += Number(r[3]) || 1;
    else if (r[2] === "Tidak") out.tidak += 1;
    var u = String(r[4]).replace(/^'/, "").trim();
    if (u) out.ucapan.push({ nama: String(r[1]).replace(/^'/, ""), ucapan: u });
  });
  out.ucapan = out.ucapan.reverse().slice(0, 300);
  var body = JSON.stringify(out);
  try { cache.put(CACHE_KEY, body, 90); } catch (e) {} // too large to cache is fine
  return json_(body);
}

function doPost(e) {
  var lock = LockService.getScriptLock(), locked = false;
  try {
    var d = JSON.parse(e.postData.contents);
    if (d.web) return json_({ ok: true }); // honeypot: pretend success, store nothing
    var nama = clean_(d.nama, 80);
    if (!nama) return json_({ ok: false });
    var k = d.kehadiran === "Tidak" ? "Tidak" : "Ya";
    var n = k === "Tidak" ? 1 : Math.max(1, Math.min(20, parseInt(d.bilangan, 10) || 1));
    var id = String(d.id || "").replace(/[^a-z0-9]/gi, "").slice(0, 40);
    var row = [new Date(), nama, k, n, clean_(d.ucapan, 500), id];

    lock.waitLock(10000); locked = true;
    var sh = sheet_(), last = sh.getLastRow(), found = false;
    if (id && last >= 2) {
      var ids = sh.getRange(2, 6, last - 1, 1).getValues();
      for (var i = ids.length - 1; i >= 0; i--) {
        if (String(ids[i][0]) === id) {
          if (!row[4]) row[4] = sh.getRange(i + 2, 5).getValue(); // keep an earlier wish if this update has none
          sh.getRange(i + 2, 1, 1, HEADERS.length).setValues([row]);
          found = true;
          break;
        }
      }
    }
    if (!found) sh.appendRow(row);
    CacheService.getScriptCache().remove(CACHE_KEY);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false });
  } finally {
    if (locked) lock.releaseLock();
  }
}
