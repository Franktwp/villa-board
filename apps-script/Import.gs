/**
 * Villa Board — import bookings from OTA emails in this Gmail into the Reservation tab.
 * Runs every 10 minutes after setupImport() is run once from the editor.
 *
 * IMPORT_MODE "log"   = test: only writes what it found to the "Import log" tab.
 * IMPORT_MODE "write" = also adds new bookings / updates cancellations in "Reservation".
 * Uses SHEET_ID from Code.gs.
 */
const IMPORT_MODE = "log";
const IMPORT_LOOKBACK = "60d";
const IMPORT_LABEL = "VillaBoard/imported";
const LOG_SHEET = "Import log";
const LOG_HEAD = ["Time", "Message ID", "Platform", "Type", "Email subject", "Email date", "Guest", "Listing", "Check-in", "Check-out", "Guests", "Booking ID", "Amount", "Result", "Mode"];

/** Run once from the editor: creates the 10-minute trigger and does a first pass. */
function setupImport() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === "importBookings")
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("importBookings").timeBased().everyMinutes(10).create();
  importBookings();
}

/** Stop the automatic import. */
function stopImport() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === "importBookings")
    .forEach(t => ScriptApp.deleteTrigger(t));
}

function importBookings() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const log = logSheet_(ss);
    const seen = new Set();
    if (log.getLastRow() > 1) {
      log.getRange(2, 1, log.getLastRow() - 1, LOG_HEAD.length).getValues()
        .forEach(r => seen.add(r[14] + "|" + r[1]));
    }
    const res = ss.getSheetByName("Reservation");
    const label = GmailApp.getUserLabelByName(IMPORT_LABEL) || GmailApp.createLabel(IMPORT_LABEL);
    const q = "from:airbnb.com newer_than:" + IMPORT_LOOKBACK +
      " (subject:confirmed OR subject:canceled OR subject:cancelled OR subject:cancellation OR subject:altered OR subject:changed OR subject:updated)" +
      (IMPORT_MODE === "write" ? " -label:" + IMPORT_LABEL.replace(/\//g, "-") : "");
    const threads = GmailApp.search(q, 0, 50);
    const out = [];
    threads.forEach(th => {
      th.getMessages().forEach(m => {
        const id = m.getId();
        if (seen.has(IMPORT_MODE + "|" + id)) return;
        const p = parseAirbnb_(m);
        if (!p) return; // not a reservation email (messages, reviews, payouts…)
        const result = applyBooking_(res, p);
        out.push([new Date(), id, "Airbnb", p.type, m.getSubject(), fmt_(m.getDate()), p.guest, p.listing, p.cin, p.cout, p.guests, p.code, p.amount, result, IMPORT_MODE]);
      });
      if (IMPORT_MODE === "write") th.addLabel(label);
    });
    if (out.length) log.getRange(log.getLastRow() + 1, 1, out.length, LOG_HEAD.length).setValues(out);
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Airbnb ---------- */
function parseAirbnb_(m) {
  const subj = m.getSubject() || "";
  const body = (m.getPlainBody() || "").replace(/\r/g, "");
  const text = subj + "\n" + body;
  let type = "";
  if (/cancel/i.test(subj)) type = "cancel";
  else if (/(altered|changed|updated)/i.test(subj)) type = "change";
  else if (/confirmed/i.test(subj) || /New booking confirmed/i.test(body)) type = "new";
  if (!type) return null;

  const pick = (re, s) => { const x = (s || text).match(re); return x ? x[1].trim() : ""; };
  const code = pick(/Confirmation code\s*:?\s*([A-Z0-9]{8,12})\b/) || pick(/\b(HM[A-Z0-9]{8})\b/);
  const guest = pick(/\n[ \t]*([^\n]{2,60}?)[ \t]*\n\s*(?:Identity verified|On Airbnb since)/) ||
                pick(/-\s*(.+?)\s+arrives/i, subj) || pick(/confirmed!\s*(.+?)\s+arrives/i);
  const listing = pick(/\n[ \t]*([^\n]{3,150}?)[ \t]*\n\s*(?:Entire (?:home\/apt|home|place|condo|rental unit|villa|house|apartment|loft|guest suite|serviced apartment)|Private room|Shared room|Hotel room|Room in)/i);
  const dateRe = "([A-Z][a-z]{2},?\\s+[A-Z][a-z]{2,8}\\.?\\s+\\d{1,2},?\\s+\\d{4})";
  const cin = toIso_(pick(new RegExp("Check-?in\\s+" + dateRe, "i")));
  const cout = toIso_(pick(new RegExp("Check-?out\\s+" + dateRe, "i")));
  let guests = "";
  const g = text.match(/Guests\s+([^\n]*(?:\n[^\n]*){0,2})/i);
  if (g) {
    let n = 0;
    (g[1].match(/(\d+)\s+(adults?|children|child)/gi) || []).forEach(s => n += parseInt(s, 10));
    if (n) guests = n;
  }
  const amt = pick(/You earn\s*:?\s*(?:THB|฿)?\s*([\d,]+(?:\.\d+)?)/i) ||
              pick(/Total\s*\((?:THB)\)\s*(?:฿)?\s*([\d,]+(?:\.\d+)?)/i) ||
              pick(/Host payout[\s\S]{0,120}?([\d,]+\.\d{2})/i);
  const amount = amt ? Number(amt.replace(/,/g, "")) : "";
  return { type, code, guest, listing, cin, cout, guests, amount, booked: fmt_(m.getDate()) };
}

/* ---------- write / dry-run ---------- */
function applyBooking_(res, p) {
  const ids = res.getLastRow() > 1 ? res.getRange(2, 9, res.getLastRow() - 1, 1).getValues().map(r => String(r[0]).trim()) : [];
  const rowOf = code => { const i = code ? ids.indexOf(code) : -1; return i < 0 ? 0 : i + 2; };
  const write = IMPORT_MODE === "write";
  if (!p.code) return "skipped: no confirmation code found";
  const row = rowOf(p.code);
  if (p.type === "new") {
    if (row) return "already in sheet (row " + row + ")";
    if (!p.cin || !p.cout) return "skipped: dates not found";
    if (write) {
      res.appendRow(["Airbnb", p.listing, p.booked, p.cin, p.cout, p.amount, p.guest, p.guests, p.code, "Confirmed", "Imported from Airbnb email"]);
      return "added (row " + res.getLastRow() + ")";
    }
    return "would add";
  }
  if (!row) return "skipped: booking " + p.code + " not in sheet";
  if (p.type === "cancel") {
    if (write) res.getRange(row, 10).setValue("Cancelled");
    return (write ? "cancelled" : "would cancel") + " row " + row;
  }
  // change: update the dates / guests / amount that the email states
  const changes = [];
  if (p.cin) changes.push([4, p.cin]);
  if (p.cout) changes.push([5, p.cout]);
  if (p.amount !== "") changes.push([6, p.amount]);
  if (p.guests) changes.push([8, p.guests]);
  if (!changes.length) return "skipped: change email had no readable details";
  if (write) changes.forEach(([c, v]) => res.getRange(row, c).setValue(v));
  return (write ? "updated" : "would update") + " row " + row;
}

/* ---------- helpers ---------- */
function logSheet_(ss) {
  let sh = ss.getSheetByName(LOG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(LOG_SHEET);
    sh.getRange(1, 1, 1, LOG_HEAD.length).setValues([LOG_HEAD]).setFontWeight("bold");
    sh.setFrozenRows(1);
  }
  return sh;
}
function toIso_(s) {
  if (!s) return "";
  const d = new Date(s.replace(/^[A-Za-z]{3},?\s*/, "").replace(/\./g, ""));
  return isNaN(d) ? "" : fmt_(d);
}
function fmt_(d) {
  return Utilities.formatDate(d, "Asia/Bangkok", "yyyy-MM-dd");
}
