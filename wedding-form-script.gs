/**
 * Google Apps Script для сбора анкет гостей свадьбы Лии и Антона
 *
 * КАК ПОДКЛЮЧИТЬ К САЙТУ:
 * 1. Откройте Google Таблицу: https://docs.google.com/spreadsheets/d/1NtAbaf9xeeYNLogpXaY6Ru30uamUxgvbr7GT54dNQoc
 * 2. Меню → Расширения → Apps Script
 * 3. Вставьте этот код (замените всё что там было)
 * 4. Нажмите 💾 Сохранить
 * 5. Нажмите «Развернуть» → «Новое развёртывание»
 *    - Тип: Веб-приложение
 *    - Выполнять как: Я (your email)
 *    - Доступ: Все (Anyone)
 * 6. Нажмите «Развернуть» → скопируйте URL вида:
 *    https://script.google.com/macros/s/AK.../exec
 * 7. Откройте файл приглашение.html в текстовом редакторе
 *    Найдите строку: const SCRIPT_URL = 'PASTE_YOUR_APPS_SCRIPT_URL_HERE';
 *    Замените на:   const SCRIPT_URL = 'https://script.google.com/macros/s/AK.../exec';
 * 8. Готово! Анкеты гостей будут автоматически попадать в таблицу.
 */

const SHEET_ID = '1NtAbaf9xeeYNLogpXaY6Ru30uamUxgvbr7GT54dNQoc';
const SHEET_NAME = 'Сбор информации из приглашения';

const HEADERS = [
  'Дата заполнения',
  'Имя и фамилия',
  'Статус (приедет?)',
  'Дни пребывания',
  'С кем приедет',
  'Дети (да/нет)',
  'Количество детей',
  'Возраст детей',
  'Пожелания по детям',
  'Алкоголь',
  'Тип питания',
  'Аллергии / ограничения',
  'Выступление / номер',
  'Описание выступления',
  'Как добирается (трансфер)',
  'Комментарии / вопросы'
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
      p.companion || '',
      p.hasChildren || '',
      p.childrenCount || '',
      p.childrenAges || '',
      p.childrenNeeds || '',
      p.alcohol || '',
      p.foodType || '',
      p.foodRestrictions || '',
      p.performance || '',
      p.performanceDesc || '',
      p.transfer || '',
      p.comment || ''
    ];

    sheet.appendRow(row);

    // Автоширина столбцов (первые 15)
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
