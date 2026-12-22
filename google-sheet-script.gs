/**
 * Saves Christmas table requests from the landing page into this sheet.
 * @OnlyCurrentDoc
 */
const HEAD = ['Received (IST)', 'Name', 'Mobile', 'Preferred date', 'Meal', 'Arrival time', 'Guests',
  'Estimate (before taxes)', 'Note', 'Ad / campaign', 'Booking ID', 'Status'];
const EVENTS = {
  dinner: { date: 'Thu 24 Dec 2026', name: 'Christmas Eve Dinner', price: 1249 },
  brunch: { date: 'Fri 25 Dec 2026', name: 'Christmas Brunch', price: 1149 }
};

// Run this once from the editor: it adds the column headings and asks for permission.
function setup() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEAD);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEAD.length).setFontWeight('bold');
  }
  return sheet;
}

function doPost(e) {
  const p = (e && e.parameter) || {};
  if (p.website) return reply(false); // spam trap

  const ev = EVENTS[p.event];
  const digits = String(p.phone || '').replace(/\D/g, '');
  const guests = parseInt(p.guests, 10);
  if (!ev || !String(p.name || '').trim() || digits.length < 10 || digits.length > 15 || !(guests >= 1 && guests <= 100)) {
    return reply(false);
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = setup();
    const id = clean(p.id);
    const rows = sheet.getLastRow() - 1;
    // a retry of the same request is not saved twice
    if (id && rows > 0 && sheet.getRange(2, HEAD.indexOf('Booking ID') + 1, rows, 1).createTextFinder(id).matchEntireCell(true).findNext()) {
      return reply(true);
    }
    sheet.appendRow([
      Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd MMM yyyy, hh:mm a'),
      clean(p.name), "'" + clean(p.phone).replace(/^'/, ''), ev.date, ev.name, clean(p.arrival), guests,
      guests * ev.price, clean(p.note), clean(p.source), id, 'New'
    ]);
    SpreadsheetApp.flush();
    return reply(true);
  } finally {
    lock.releaseLock();
  }
}

// keeps typed text from being run as a spreadsheet formula
function clean(v) {
  const s = String(v || '').trim().slice(0, 300);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function reply(ok) {
  return ContentService.createTextOutput(JSON.stringify({ ok: ok })).setMimeType(ContentService.MimeType.JSON);
}
