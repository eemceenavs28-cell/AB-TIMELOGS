/**
 * AQUABEST Attendance - Google Apps Script backend
 * Paste this whole file into: Google Sheet > Extensions > Apps Script.
 * Then: Deploy > New deployment > Web app > Execute as "Me" > Who has access "Anyone".
 */

// >>> CHANGE THIS to your own secret admin PIN <<<
const ADMIN_PIN = "101621";

const KEYS = ["ami", "lo", "li", "po", "ot"];
const LABELS = { ami: "CLOCK IN - AM", lo: "CLOCK OUT - LUNCH", li: "CLOCK IN - LUNCH", po: "CLOCK OUT - PM", ot: "CLOCK OUT - OT" };

// Clock-ins before this date are refused. Use "" to turn the rule off.
const START_DATE = "2026-11-26";

function sheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let L = ss.getSheetByName("Logs");
  if (!L) {
    L = ss.insertSheet("Logs");
    L.getRange("A:F").setNumberFormat("@");
    L.appendRow(["ID", "Date", "Employee", "Action", "Time", "Timestamp", "Clock Type"]);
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
  let A = ss.getSheetByName("Activity");
  if (!A) {
    A = ss.insertSheet("Activity");
    A.getRange("A:F").setNumberFormat("@");
    A.appendRow(["Timestamp", "Date / Time", "Action", "Employee", "Details", "By"]);
    A.getRange("A1:F1").setBackground("#AD1457").setFontColor("#FFFFFF").setFontWeight("bold");
    A.setFrozenRows(1);
    A.setColumnWidth(2, 150); A.setColumnWidth(5, 420);
  }
  return { ss: ss, L: L, S: S, A: A };
}

function normTime_(t) {
  const m = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/.exec(String(t || "").trim());
  if (!m) return "";
  const h = +m[1], mi = +m[2], s = +(m[3] || 0);
  if (h > 23 || mi > 59 || s > 59) return "";
  const p = function (n) { return (n < 10 ? "0" : "") + n; };
  return p(h) + ":" + p(mi) + ":" + p(s);
}

// History trail: every admin edit/add/delete and every replaced punch is written to the Activity tab.
function logAct_(A, tz, action, emp, details, by) {
  A.appendRow([Date.now(), Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss"), action, emp, details, by]);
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
  const sh = sheets_(), L = sh.L, S = sh.S, A = sh.A, tz = sh.ss.getSpreadsheetTimeZone();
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
      if (START_DATE && d < START_DATE) return { ok: false, error: "Attendance logging starts on Nov 26, 2026." };
      const id = d + "|" + q.name + "|" + q.key;
      const vals = L.getDataRange().getValues();
      let found = -1;
      for (let i = 1; i < vals.length; i++) { if (String(vals[i][0]) === id) { found = i + 1; break; } }
      if (found > 0 && !q.replace) return { ok: false, dup: true, time: nt_(vals[found - 1][4], tz) };
      const row = [id, d, q.name, q.key, t, now.getTime(), LABELS[q.key]];
      if (found > 0) {
        logAct_(A, tz, "Replaced", q.name, (LABELS[q.key] || q.key) + " on " + d + ": " + nt_(vals[found - 1][4], tz) + " → " + t, "Employee");
        L.getRange(found, 1, 1, 7).setValues([row]);
      } else L.appendRow(row);
      return { ok: true, time: t, date: d };
    }

    case "all":
      if (!adminOk()) return { ok: false, error: "Wrong admin PIN (or the PIN was never changed in the script)" };
      return { ok: true, logs: rows() };

    case "delete": {
      if (!adminOk()) return { ok: false, error: "Wrong admin PIN" };
      const vals = L.getDataRange().getValues();
      for (let i = 1; i < vals.length; i++) {
        if (String(vals[i][0]) === q.id) {
          const r = vals[i];
          logAct_(A, tz, "Deleted", String(r[2]), (LABELS[String(r[3])] || r[3]) + " on " + nd_(r[1], tz) + " at " + nt_(r[4], tz), "Admin");
          L.deleteRow(i + 1);
          return { ok: true };
        }
      }
      return { ok: false, error: "Log not found" };
    }

    case "edit": {
      if (!adminOk()) return { ok: false, error: "Wrong admin PIN" };
      const nd = String(q.date || ""), nt = normTime_(q.time), nk = String(q.key || "");
      if (!/^\d{4}-\d{2}-\d{2}$/.test(nd) || !nt || KEYS.indexOf(nk) < 0) return { ok: false, error: "Please check the date, time and clock type." };
      const vals = L.getDataRange().getValues();
      let found = -1;
      for (let i = 1; i < vals.length; i++) { if (String(vals[i][0]) === q.id) { found = i + 1; break; } }
      if (found < 0) return { ok: false, error: "Log not found" };
      // moving a log to a date before the start date is not allowed; editing the time of an older log is fine
      if (START_DATE && nd < START_DATE && nd !== nd_(vals[found - 1][1], tz)) return { ok: false, error: "Dates before " + START_DATE + " are not allowed." };
      const name = String(vals[found - 1][2]), newId = nd + "|" + name + "|" + nk;
      if (newId !== q.id) {
        for (let i = 1; i < vals.length; i++) { if (String(vals[i][0]) === newId) return { ok: false, error: "This employee already has that clock type on that date." }; }
      }
      const oldD = nd_(vals[found - 1][1], tz), oldT = nt_(vals[found - 1][4], tz), oldK = String(vals[found - 1][3]);
      const ts = Utilities.parseDate(nd + " " + nt, tz, "yyyy-MM-dd HH:mm:ss").getTime();
      L.getRange(found, 1, 1, 7).setValues([[newId, nd, name, nk, nt, ts, LABELS[nk]]]);
      const ch = [];
      if (oldD !== nd) ch.push("Date " + oldD + " → " + nd);
      if (oldK !== nk) ch.push("Clock type " + (LABELS[oldK] || oldK) + " → " + LABELS[nk]);
      if (oldT !== nt) ch.push("Time " + oldT + " → " + nt);
      logAct_(A, tz, "Edited", name, (LABELS[oldK] || oldK) + " on " + oldD + ": " + (ch.join("; ") || "no changes"), "Admin");
      return { ok: true };
    }

    case "add": {
      if (!adminOk()) return { ok: false, error: "Wrong admin PIN" };
      const name = String(q.name || "").trim(), nd = String(q.date || ""), nt = normTime_(q.time), nk = String(q.key || "");
      if (!staff.some(function (s) { return s.n === name; })) return { ok: false, error: "Employee not found in the Staff tab." };
      if (!/^\d{4}-\d{2}-\d{2}$/.test(nd) || !nt || KEYS.indexOf(nk) < 0) return { ok: false, error: "Please check the date, time and clock type." };
      if (START_DATE && nd < START_DATE) return { ok: false, error: "Dates before " + START_DATE + " are not allowed." };
      const id = nd + "|" + name + "|" + nk, vals = L.getDataRange().getValues();
      for (let i = 1; i < vals.length; i++) { if (String(vals[i][0]) === id) return { ok: false, error: "This employee already has that clock type on that date. Edit it instead." }; }
      const ts = Utilities.parseDate(nd + " " + nt, tz, "yyyy-MM-dd HH:mm:ss").getTime();
      L.appendRow([id, nd, name, nk, nt, ts, LABELS[nk]]);
      logAct_(A, tz, "Added", name, (LABELS[nk]) + " on " + nd + " at " + nt + " (added manually)", "Admin");
      return { ok: true };
    }

    case "activity": {
      if (!adminOk()) return { ok: false, error: "Wrong admin PIN" };
      const v = A.getDataRange().getValues().slice(1).filter(function (r) { return String(r[0]) !== ""; });
      const list = v.map(function (r) { return { ts: Number(r[0]) || 0, action: String(r[2]), emp: String(r[3]), text: String(r[4]), by: String(r[5]) }; });
      list.sort(function (a, b) { return b.ts - a.ts; });
      return { ok: true, items: list.slice(0, 1000) };
    }
  }
  return { ok: false, error: "Unknown action" };
}
