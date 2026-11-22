/**
 * AQUABEST Attendance - Google Apps Script backend
 * Paste this whole file into: Google Sheet > Extensions > Apps Script.
 * Then: Deploy > New deployment > Web app > Execute as "Me" > Who has access "Anyone".
 */

// >>> CHANGE THIS to your own secret admin PIN <<<
const ADMIN_PIN = "CHANGE-THIS";

const KEYS = ["ami", "lo", "li", "po", "ot"];

function sheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let L = ss.getSheetByName("Logs");
  if (!L) {
    L = ss.insertSheet("Logs");
    L.getRange("A:F").setNumberFormat("@");
    L.appendRow(["ID", "Date", "Name", "Action", "Time", "Timestamp"]);
    L.setFrozenRows(1);
  }
  let S = ss.getSheetByName("Staff");
  if (!S) {
    S = ss.insertSheet("Staff");
    S.getRange("A:B").setNumberFormat("@");
    S.appendRow(["Name", "PIN"]);
    S.appendRow(["Sample Employee", "1234"]);
    S.setFrozenRows(1);
  }
  return { ss: ss, L: L, S: S };
}

function nd_(v, tz) { return v instanceof Date ? Utilities.formatDate(v, tz, "yyyy-MM-dd") : String(v); }
function nt_(v, tz) { return v instanceof Date ? Utilities.formatDate(v, tz, "HH:mm:ss") : String(v); }

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() { return out_({ ok: true, msg: "Attendance API is running" }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  let res;
  try {
    lock.waitLock(20000);
    res = route_(JSON.parse(e.postData.contents));
  } catch (err) {
    res = { ok: false, error: String(err) };
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
  return out_(res);
}

function route_(q) {
  const sh = sheets_(), L = sh.L, S = sh.S, tz = sh.ss.getSpreadsheetTimeZone();
  const staff = S.getDataRange().getValues().slice(1)
    .filter(function (r) { return String(r[0]).trim() !== ""; })
    .map(function (r) { return { n: String(r[0]).trim(), p: String(r[1]).trim() }; });
  const staffOk = function () {
    const pin = String(q.pin || "").trim();
    return pin !== "" && staff.some(function (s) { return s.n === q.name && s.p === pin; });
  };
  const adminOk = function () { return ADMIN_PIN !== "CHANGE-THIS" && String(q.adminPin || "") === ADMIN_PIN; };
  const rows = function () {
    return L.getDataRange().getValues().slice(1)
      .filter(function (r) { return String(r[0]) !== ""; })
      .map(function (r) {
        return { id: String(r[0]), d: nd_(r[1], tz), n: String(r[2]), k: String(r[3]), t: nt_(r[4], tz), ts: Number(r[5]) || 0 };
      });
  };
  const bad = { ok: false, error: "Wrong name or PIN" };

  switch (q.action) {
    case "staff":
      return { ok: true, names: staff.map(function (s) { return s.n; }) };

    case "login":
      return staffOk() ? { ok: true } : bad;

    case "mylogs":
      if (!staffOk()) return bad;
      return { ok: true, logs: rows().filter(function (x) { return x.n === q.name && (!q.month || x.d.indexOf(q.month) === 0); }) };

    case "log": {
      if (!staffOk()) return bad;
      if (KEYS.indexOf(q.key) < 0) return { ok: false, error: "Invalid action" };
      const now = new Date();
      const d = Utilities.formatDate(now, tz, "yyyy-MM-dd");
      const t = Utilities.formatDate(now, tz, "HH:mm:ss");
      const id = d + "|" + q.name + "|" + q.key;
      const vals = L.getDataRange().getValues();
      let found = -1;
      for (let i = 1; i < vals.length; i++) { if (String(vals[i][0]) === id) { found = i + 1; break; } }
      if (found > 0 && !q.replace) return { ok: false, dup: true, time: nt_(vals[found - 1][4], tz) };
      const row = [id, d, q.name, q.key, t, now.getTime()];
      if (found > 0) L.getRange(found, 1, 1, 6).setValues([row]);
      else L.appendRow(row);
      return { ok: true, time: t, date: d };
    }

    case "all":
      if (!adminOk()) return { ok: false, error: "Wrong admin PIN (or the PIN was never changed in the script)" };
      return { ok: true, logs: rows() };

    case "delete": {
      if (!adminOk()) return { ok: false, error: "Wrong admin PIN" };
      const vals = L.getDataRange().getValues();
      for (let i = 1; i < vals.length; i++) {
        if (String(vals[i][0]) === q.id) { L.deleteRow(i + 1); return { ok: true }; }
      }
      return { ok: false, error: "Log not found" };
    }
  }
  return { ok: false, error: "Unknown action" };
}
