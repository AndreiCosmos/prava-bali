// Заявки с сайта «Права на Бали» → эта Google-таблица + фото паспорта в Google Диск + письмо на твою почту.
// Вставь этот код в Расширения → Apps Script и разверни как веб-приложение (инструкция в чате).

const SHEET = 'Заявки';
const FOLDER = 'Права Бали — паспорта';
const COLS = [
  ['date_sent', 'Дата заявки'], ['name', 'Имя'], ['phone', 'Телефон / WhatsApp'], ['email', 'Email'],
  ['cat', 'Категория'], ['height', 'Рост, см'], ['blood', 'Группа крови'], ['address', 'Адрес на Бали'],
  ['date', 'Дата визита'], ['time', 'Время визита'], ['comment', 'Комментарий'], ['lang', 'Язык сайта'],
  ['passport', 'Фото паспорта']
];

function doPost(e) {
  const p = (e && e.parameter) || {};
  if (p.hp) return ok();                       // скрытое поле от спам-ботов
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
    if (sh.getLastRow() === 0) {
      sh.appendRow(COLS.map(c => c[1]));
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, COLS.length).setFontWeight('bold');
    }
    let link = '';
    if (p.fileData) {
      const name = clean(p.name).replace(/[\\/:*?"<>|]/g, '').slice(0, 60) || 'passport';
      const ext = /pdf/.test(p.fileType || '') ? '.pdf' : '.jpg';
      const blob = Utilities.newBlob(Utilities.base64Decode(p.fileData), p.fileType || 'image/jpeg',
        Utilities.formatDate(new Date(), 'Asia/Makassar', 'yyyy-MM-dd HH-mm') + ' ' + name + ext);
      link = folder().createFile(blob).getUrl();
    }
    const row = COLS.map(([k]) => k === 'date_sent' ? new Date() : k === 'passport' ? link : clean(p[k]));
    sh.appendRow(row);
    const me = Session.getEffectiveUser().getEmail();
    if (me) {
      const body = COLS.map(([k, label], i) => label + ': ' + (k === 'date_sent'
        ? Utilities.formatDate(row[i], 'Asia/Makassar', 'dd.MM.yyyy HH:mm') : row[i])).join('\n');
      MailApp.sendEmail(me, 'Заявка на права Бали: ' + clean(p.name), body + '\n\nТаблица: ' + ss.getUrl());
    }
    return ok();
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return ok(); }

function folder() {
  const it = DriveApp.getFoldersByName(FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER);
}

// Текст из формы кладём в таблицу как текст, чтобы его нельзя было выполнить как формулу.
function clean(v) {
  v = String(v == null ? '' : v).slice(0, 2000);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function ok() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
}

// Запусти один раз вручную (кнопка «Выполнить»), чтобы Google спросил разрешения.
function setup() {
  folder();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(SHEET)) ss.insertSheet(SHEET);
  MailApp.getRemainingDailyQuota();
}
