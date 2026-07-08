/**
 * Google Apps Script для сбора анкет гостей свадьбы Лии и Антона
 * Версия 2 — каждое поле формы в своей колонке.
 *
 * КАК ОБНОВИТЬ:
 * 1. Откройте Google Таблицу: https://docs.google.com/spreadsheets/d/1NtAbaf9xeeYNLogpXaY6Ru30uamUxgvbr7GT54dNQoc
 * 2. Меню → Расширения → Apps Script
 * 3. Вставьте этот код (замените всё, что там было) → 💾 Сохранить
 * 4. «Развернуть» → «Управление развёртываниями» → карандаш ✏️ →
 *    Версия: «Новая версия» → «Развернуть»
 *    (URL при этом НЕ меняется — сайт трогать не нужно)
 * 5. В таблице удалите ВСЁ на листе «Сбор информации из приглашения»
 *    (старые заголовки и тестовые строки) — новые заголовки
 *    появятся сами при первой заполненной анкете.
 */

const SHEET_ID = '1NtAbaf9xeeYNLogpXaY6Ru30uamUxgvbr7GT54dNQoc';
const SHEET_NAME = 'Сбор информации из приглашения';

const HEADERS = [
  'Дата заполнения',
  'Имя и фамилия',
  'Приедет?',
  'Дни пребывания',
  'Ночлег',
  'С кем приедет',
  'Имя партнёра',
  'Дети (да/нет)',
  'О детях (сколько, возраст, пожелания)',
  'Алкоголь',
  'Алкоголь партнёра',
  'Питание',
  'Аллергии / ограничения',
  'Питание партнёра',
  'Аллергии партнёра',
  'Питание детей',
  'Аллергии детей',
  'Выступление',
  'Что нужно для номера',
  'Как добирается',
  'Может взять пассажиров',
  'Комментарии'
];

function doPost(e) {
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);

    if (!sheet) {
      return error('Лист "' + SHEET_NAME + '" не найден');
    }

    // Добавляем заголовки если таблица пустая
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(HEADERS);
      // Форматируем заголовки
      const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
      headerRange.setFontWeight('bold');
      headerRange.setBackground('#2d4a35');
      headerRange.setFontColor('#ffffff');
    }

    // Поддержка и JSON (text/plain, no-cors) и form-urlencoded
    let p = {};
    try {
      p = JSON.parse(e.postData.contents);
    } catch(ex) {
      p = e.parameter || {};
    }

    const row = [
      new Date(),
      p.name || '',
      p.attendance || '',
      p.days || '',
      p.accommodation || '',
      p.companion || '',
      p.partnerName || '',
      p.hasChildren || '',
      p.childrenNeeds || '',
      p.alcohol || '',
      p.alcoholPartner || '',
      p.foodType || '',
      p.foodRestrictions || '',
      p.foodTypePartner || '',
      p.foodRestrictionsPartner || '',
      p.foodTypeChildren || '',
      p.foodRestrictionsChildren || '',
      p.performance || '',
      p.performanceDesc || '',
      p.transfer || '',
      p.carpool || '',
      p.comment || ''
    ];

    sheet.appendRow(row);

    // Автоширина столбцов
    try { sheet.autoResizeColumns(1, HEADERS.length); } catch(ex) {}

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'success', name: p.name }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch(err) {
    return error(err.toString());
  }
}

function error(msg) {
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'error', message: msg }))
    .setMimeType(ContentService.MimeType.JSON);
}

// Тестовая функция — запустите её вручную чтобы проверить подключение
function testConnection() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (sheet) {
    Logger.log('✅ Подключение OK. Лист найден: ' + SHEET_NAME);
    Logger.log('Строк в таблице: ' + sheet.getLastRow());
  } else {
    Logger.log('❌ Лист "' + SHEET_NAME + '" не найден!');
    Logger.log('Доступные листы: ' + ss.getSheets().map(s => s.getName()).join(', '));
  }
}
