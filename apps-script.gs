// Вставьте этот код в Google Таблицу: Расширения -> Apps Script
// Затем: Начать развертывание -> Новое развертывание -> Веб-приложение
// Запуск от имени: «От моего имени», У кого есть доступ: «Все»

const SHEET_NAME = 'Logs';
const HEADERS = [
  'Время (Красноярск)',
  'IP',
  'Устройство',
  'Событие',
  'ФИО',
  'Компания',
  'Город',
  'Телефон',
  'Email',
  'Откуда узнали',
  'User-Agent',
];

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function formatKrasnoyarskTime(date) {
  return Utilities.formatDate(date, 'Asia/Krasnoyarsk', 'dd.MM.yyyy HH:mm:ss');
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents || '{}');
    const sheet = getSheet();
    const timestamp = formatKrasnoyarskTime(new Date());

    sheet.appendRow([
      timestamp,
      data.ip || 'Неизвестно',
      data.device || 'Неизвестно',
      data.event || 'Визит',
      data.fullName || '',
      data.company || '',
      data.city || '',
      data.phone || '',
      data.email || '',
      data.source || '',
      data.userAgent || '',
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, timestamp }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet() {
  try {
    const sheet = getSheet();
    const values = sheet.getDataRange().getValues();
    if (values.length <= 1) {
      return ContentService
        .createTextOutput(JSON.stringify({ ok: true, rows: [] }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const rows = values.slice(1).reverse().map((row) => ({
      timestamp: row[0],
      ip: row[1],
      device: row[2],
      event: row[3],
      fullName: row[4],
      company: row[5],
      city: row[6],
      phone: row[7],
      email: row[8],
      source: row[9],
      userAgent: row[10],
    }));

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, rows }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
