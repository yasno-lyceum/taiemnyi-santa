/**
 * Таємний Санта ЯСНО: реєстрації із сайту, жеребкування й видача підопічного за кодом.
 * Код вставляється в таблицю «Таємний Санта ЯСНО: реєстрації»
 * (Розширення → Apps Script) і розгортається як веб-застосунок.
 */
const SHEET_NAME = 'Реєстрації';
const PAIRS_SHEET = 'Пари';
const SITE_URL = 'https://yasno-lyceum.github.io/taiemnyi-santa/';
const CODE_ALPHABET = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789'; // без O/0 та I/1, щоб не плутати

const PAIRS_HEADER = [
  'Код', 'Санта', 'Клас Санти', 'Контакт батьків Санти', 'Підопічний', 'Клас підопічного', 'Формат',
  'Повідомлення для батьків Санти', 'Вішліст підопічного', 'Не дарувати', 'Захоплення',
  'ПІБ отримувача', 'Телефон отримувача', 'Місто', 'Відділення НП'
];

/* ---------- Меню в таблиці ---------- */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Таємний Санта')
    .addItem('Провести жеребкування', 'drawPairs')
    .addToUi();
}

/* ---------- Реєстрація із сайту ---------- */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (d.website) return json_({ ok: true }); // пастка для ботів

    if (!clean_(d.name) || !clean_(d.klass) || !clean_(d.contact) || !clean_(d.format) || !clean_(d.wishlist)) {
      return json_({ ok: false, error: 'missing' });
    }
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    sheet.appendRow([
      Utilities.formatDate(new Date(), 'Europe/Kyiv', 'dd.MM.yyyy HH:mm'),
      clean_(d.name), clean_(d.klass), clean_(d.contact), clean_(d.format),
      clean_(d.recipient), clean_(d.recipientPhone), clean_(d.city), clean_(d.branch),
      clean_(d.wishlist), clean_(d.nogift), clean_(d.hobbies),
      clean_(d.consent), clean_(d.rules), clean_(d.photo)
    ]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Запити із сайту: лічильник або підопічний за кодом ---------- */
function doGet(e) {
  const code = String((e && e.parameter && e.parameter.code) || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  if (code) return json_(lookupWard_(code));
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const group = String((e && e.parameter && e.parameter.group) || '');
  const n = sheet.getLastRow() - 1;
  if (n < 1) return json_({ ok: true, count: 0 });
  const rows = sheet.getRange(2, 2, n, 2).getDisplayValues(); // ім'я та клас
  const count = rows.filter((r) => String(r[0]).trim() && (!group || bucket_(r[1]) === group)).length;
  return json_({ ok: true, count: count });
}

function lookupWard_(code) {
  if (code.length !== 6) return { ok: false, error: 'not_found' };
  const pairs = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PAIRS_SHEET);
  if (!pairs || pairs.getLastRow() < 2) return { ok: false, error: 'not_ready' };
  const rows = pairs.getRange(2, 1, pairs.getLastRow() - 1, PAIRS_HEADER.length).getDisplayValues();
  const r = rows.find((x) => String(x[0]).toUpperCase() === code);
  if (!r) return { ok: false, error: 'not_found' };
  if (!r[5] && !r[8]) return { ok: false, error: 'no_ward' };
  const ward = { name: r[4], klass: r[5], format: r[6], wishlist: r[8], nogift: r[9], hobbies: r[10] };
  if (r[6] === 'Поштою') {
    ward.recipient = r[11]; ward.recipientPhone = r[12]; ward.city = r[13]; ward.branch = r[14];
  }
  return { ok: true, santa: r[1], ward: ward };
}

/* ---------- Жеребкування ---------- */
function drawPairs() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const reg = ss.getSheetByName(SHEET_NAME);
  const n = reg.getLastRow() - 1;
  const all = n > 0 ? reg.getRange(2, 1, n, 15).getDisplayValues() : [];
  const confirmed = n > 0 ? reg.getRange(2, 16, n, 1).getValues().map((x) => x[0] === true) : [];

  // Повторні реєстрації однієї дитини: лишаємо останню.
  const byKey = new Map();
  all.forEach((r, i) => {
    if (String(r[1]).trim()) byKey.set(norm_(r[1]) + '|' + norm_(r[2]), { row: r, ok: confirmed[i] });
  });
  const entries = Array.from(byKey.values());
  // У жеребкуванні беруть участь лише ті, чию участь підтвердили батьки (галочка в колонці P).
  const people = entries.filter((x) => x.ok).map((x) => x.row);
  const unconfirmed = entries.filter((x) => !x.ok).map((x) => x.row[1]);
  if (people.length < 2) {
    ui.alert('Для жеребкування потрібно щонайменше 2 учасники з галочкою «Підтверджено батьками».'
      + (unconfirmed.length ? '\n\nЩе не підтверджено: ' + unconfirmed.join(', ') + '.' : ''));
    return;
  }
  if (unconfirmed.length) {
    const go = ui.alert('Не всі учасники підтверджені',
      'Без галочки «Підтверджено батьками» (не потраплять у жеребкування): ' + unconfirmed.join(', ')
      + '.\n\nПровести жеребкування лише для підтверджених?', ui.ButtonSet.YES_NO);
    if (go !== ui.Button.YES) return;
  }

  let pairs = ss.getSheetByName(PAIRS_SHEET);
  if (pairs && pairs.getLastRow() > 1) {
    const ans = ui.alert('Жеребкування вже проводилося',
      'Провести його заново? Старі пари й коди буде замінено, і батькам доведеться надіслати нові коди.',
      ui.ButtonSet.YES_NO);
    if (ans !== ui.Button.YES) return;
  }

  // 9 клас і 10–11 класи грають окремо; поштові учасники дарують поштовим, цифрові — цифровим.
  const groups = {};
  people.forEach((p) => {
    const g = (bucket_(p[2]) === '9' ? '9 клас' : '10–11 класи') + ' · ' + (String(p[4]).trim() || 'Інше');
    (groups[g] = groups[g] || []).push(p);
  });

  const used = new Set();
  const newCode = () => {
    let c;
    do {
      c = '';
      for (let i = 0; i < 6; i++) c += CODE_ALPHABET[Math.floor(Math.random() * CODE_ALPHABET.length)];
    } while (used.has(c));
    used.add(c);
    return c;
  };

  const out = [];
  const lonely = [];
  Object.keys(groups).forEach((g) => {
    const list = shuffle_(groups[g].slice());
    list.forEach((santa, i) => {
      // Одне велике коло: кожен дарує наступному, тож ніхто не випадає сам собі.
      const ward = list.length > 1 ? list[(i + 1) % list.length] : null;
      const code = newCode();
      const fmt = String(santa[4]).trim();
      if (!ward) {
        lonely.push(santa[1] + ' (' + g + ')');
        out.push([code, santa[1], santa[2], santa[3], 'ПОТРІБЕН РЕЗЕРВНИЙ САНТА', '', fmt, '', '', '', '', '', '', '', '']);
        return;
      }
      const mail = fmt === 'Поштою';
      const site = SITE_URL + (bucket_(santa[2]) === '9' ? '9/' : '');
      out.push([
        code, santa[1], santa[2], santa[3], ward[1], ward[2], fmt, message_(santa[1], code, mail, site),
        ward[9], ward[10], ward[11],
        mail ? ward[5] : '', mail ? ward[6] : '', mail ? ward[7] : '', mail ? ward[8] : ''
      ]);
    });
  });

  if (!pairs) pairs = ss.insertSheet(PAIRS_SHEET); else pairs.clear();
  const range = pairs.getRange(1, 1, out.length + 1, PAIRS_HEADER.length);
  range.setNumberFormat('@');
  range.setValues([PAIRS_HEADER].concat(out));
  range.setWrap(true).setVerticalAlignment('top');
  pairs.getRange(1, 1, 1, PAIRS_HEADER.length).setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#17402F');
  pairs.setFrozenRows(1);
  pairs.setColumnWidth(1, 90);
  pairs.setColumnWidth(8, 380);
  pairs.setColumnWidth(9, 260);

  let msg = 'Готово! Пар: ' + out.length + '. Повідомлення для батьків є в колонці «Повідомлення для батьків Санти» на аркуші «' + PAIRS_SHEET + '».';
  if (lonely.length) msg += '\n\nБез пари (потрібен резервний Санта): ' + lonely.join(', ') + '.';
  ui.alert(msg);
}

function message_(santaName, code, mail, site) {
  return 'Добрий день! Дякуємо, що ' + santaName + ' бере участь у грі «Таємний Санта ЯСНО».\n'
    + 'Особистий код Санти: ' + code + '\n'
    + 'Введіть його на сайті ' + site + '#ward, щоб дізнатися, кому готувати подарунок.\n'
    + (mail
      ? 'Подарунок потрібно надіслати Новою поштою до 17 грудня, а номер ТТН передати організатору.\n'
      : 'Цифровий подарунок потрібно передати організатору до 19 грудня.\n')
    + 'Будь ласка, тримайте ім\'я підопічного в таємниці до свята 24 грудня.';
}

/* ---------- Допоміжне ---------- */
function clean_(v) {
  const t = String(v == null ? '' : v).trim().slice(0, 1000);
  return /^[=+\-@]/.test(t) ? "'" + t : t; // захист від формул у клітинках
}
function bucket_(klass) { return /^\s*9\b/.test(String(klass || '')) ? '9' : '10-11'; }
function norm_(v) { return String(v || '').trim().toLowerCase().replace(/\s+/g, ' '); }
function shuffle_(a) {
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    const t = a[i]; a[i] = a[j]; a[j] = t;
  }
  return a;
}
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
