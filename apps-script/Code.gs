/**
 * Таємний Санта ЯСНО: приймає реєстрації із сайту й записує їх у таблицю.
 * Вставте цей код у таблицю «Таємний Санта ЯСНО: реєстрації»
 * (Розширення → Apps Script) і розгорніть як веб-застосунок.
 */
const SHEET_NAME = 'Реєстрації';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (d.website) return json_({ ok: true }); // пастка для ботів

    const s = (v) => {
      const t = String(v == null ? '' : v).trim().slice(0, 1000);
      return /^[=+\-@]/.test(t) ? "'" + t : t; // захист від формул у клітинках
    };
    if (!s(d.name) || !s(d.klass) || !s(d.contact) || !s(d.format) || !s(d.wishlist)) {
      return json_({ ok: false, error: 'missing' });
    }

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    sheet.appendRow([
      Utilities.formatDate(new Date(), 'Europe/Kyiv', 'dd.MM.yyyy HH:mm'),
      s(d.name), s(d.klass), s(d.contact), s(d.format),
      s(d.recipient), s(d.recipientPhone), s(d.city), s(d.branch),
      s(d.wishlist), s(d.nogift), s(d.hobbies),
      s(d.consent), s(d.rules), s(d.photo)
    ]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Лічильник для сайту: лише кількість реєстрацій, без жодних особистих даних.
function doGet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  return json_({ ok: true, count: Math.max(0, sheet.getLastRow() - 1) });
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
