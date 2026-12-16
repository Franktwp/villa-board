/**
 * Villa Board — Google Sheets backend for the GitHub Pages site.
 * Paste into the spreadsheet: Extensions → Apps Script, then Deploy → New deployment → Web app
 * (Execute as: Me, Who has access: Anyone). Copy the Web app URL into the site.
 *
 * Reads are open (the sheet is already public). Every write needs the PIN below.
 */
const PIN = "CHANGE-ME";                       // ← ตั้ง PIN ของคุณที่นี่ (อย่าน้อย 4 ตัว)
const SHEET_ID = "14wKzPRBXoMwkn53cp3csjuzt3RyRTrD6EMp1zHybqIA";
const READ_SHEETS =["Reservation", "OTA Villa Matching"];
const WRITE_SHEETS = ["Reservation", "OTA Villa Matching"];

function doGet() {
  return out_({ ok: true, app: "villa-board" });
}

function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const tool = String(req.tool || "");
    const args = req.args || {};
    const range = String(args.range || "");
    const sheetName = range.split("!")[0].replace(/^'(.*)'$/, "$1");
    const ss = SpreadsheetApp.openById(SHEET_ID);

    if (tool === "check_pin") return out_({ ok: pinOk_(req.pin) });

    if (tool === "get_values") {
      if (READ_SHEETS.indexOf(sheetName) < 0) return out_({ ok: false, code: "bad_range" });
      const rows = ss.getRange(range).getDisplayValues().map(r => {
        const a = r.slice(); while (a.length && a[a.length - 1] === "") a.pop(); return a;
      });
      while (rows.length && !rows[rows.length - 1].length) rows.pop();
      return out_({ ok: true, values: rows });
    }

    if (tool !== "append_values" && tool !== "update_values") return out_({ ok: false, code: "bad_tool" });
    if (!pinOk_(req.pin)) return out_({ ok: false, code: "bad_pin" });
    if (WRITE_SHEETS.indexOf(sheetName) < 0) return out_({ ok: false, code: "bad_range" });
    const values = args.values;
    const maxCols = sheetName === "Reservation" ? 11 : 26;
    if (!Array.isArray(values) || values.length !== 1 || !Array.isArray(values[0]) || values[0].length > maxCols)
      return out_({ ok: false, code: "bad_values" });
    // OTA Villa Matching: only editing one existing villa row (no new rows from the site)
    if (sheetName !== "Reservation" && tool !== "update_values") return out_({ ok: false, code: "bad_range" });

    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const sh = ss.getSheetByName(sheetName);
      if (tool === "append_values") {
        sh.appendRow(values[0]);
        return out_({ ok: true, row: sh.getLastRow() });
      }
      const m = range.match(/!A(\d+):([A-Z])(\d+)$/);
      if (!m || m[1] !== m[3] || +m[1] < 2) return out_({ ok: false, code: "bad_range" });
      const width = m[2].charCodeAt(0) - 64;
      if (sheetName === "Reservation" && width !== 11) return out_({ ok: false, code: "bad_range" });
      if (+m[1] > sh.getLastRow()) return out_({ ok: false, code: "bad_range" });
      const row = values[0].slice(0, width); while (row.length < width) row.push("");
      sh.getRange(+m[1], 1, 1, width).setValues([row]);
      return out_({ ok: true, row: +m[1] });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return out_({ ok: false, code: "tool_error", message: String(err && err.message || err) });
  }
}

function pinOk_(pin) {
  return PIN !== "CHANGE-ME" && String(pin || "") === PIN;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
