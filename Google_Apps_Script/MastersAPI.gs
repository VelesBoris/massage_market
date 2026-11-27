// MastersAPI.gs
const SHEET_ID = '*******************************************';
const SECRET = '********************';

const TELEGRAM_BOT_TOKEN = '*******************************************';;
const MANAGER_CHAT_ID = '********************';

/**
 * Вспомогательная функция: возвращает 1-индексированный номер столбца по имени.
 * (дублируем здесь для автономности, можно вынести в общий файл)
 */
function getColumnIndex(sheet, columnName) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const index = headers.indexOf(columnName);
  return index === -1 ? -1 : index + 1;
}

// ------------------------------------------------------------
// doGet – получение списка мастеров по фильтрам
// ------------------------------------------------------------

function doGet(e) {
  if (e.parameter.secret !== SECRET) {
    return ContentService.createTextOutput(JSON.stringify({ error: 'unauthorized' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const sheet = SpreadsheetApp.openById(SHEET_ID);
  const mastersSheet = sheet.getSheetByName('Masters');

  // Получаем индексы нужных столбцов Masters по имени (Цена убрана — берётся из Practices)
  const specCol   = getColumnIndex(mastersSheet, 'Специализация');
  const statusCol = getColumnIndex(mastersSheet, 'Статус');
  const cityCol   = getColumnIndex(mastersSheet, 'Город');

  if (specCol === -1 || statusCol === -1 || cityCol === -1) {
    return ContentService.createTextOutput(JSON.stringify({
      error: 'Missing required columns in Masters sheet'
    })).setMimeType(ContentService.MimeType.JSON);
  }

  const requiredService = e.parameter.service ? e.parameter.service.trim() : '';
  const budget      = parseFloat(e.parameter.budget) || 0;
  const clientCity  = e.parameter.clientCity ? e.parameter.clientCity.trim() : '';

  // ── Загружаем лист Practices и строим Map: telegramId → первая подходящая практика ──
  const practicesSheet = sheet.getSheetByName('Practices');
  if (!practicesSheet) {
    return ContentService.createTextOutput(JSON.stringify({
      error: 'Sheet Practices not found'
    })).setMimeType(ContentService.MimeType.JSON);
  }

  const practicesData = practicesSheet.getDataRange().getValues();
  const pHeaders = practicesData[0];
  const pTgIdCol        = pHeaders.indexOf('Telegram ID');
  const pClassCol       = pHeaders.indexOf('Класс');
  const pPracticeIdCol  = pHeaders.indexOf('practiceId');
  const pPracticeUrlCol = pHeaders.indexOf('practiceUrl');
  const pMasterCardCol  = pHeaders.indexOf('masterCardId');
  const pPriceCol       = pHeaders.indexOf('Цена');

  if ([pTgIdCol, pClassCol, pPracticeIdCol, pPracticeUrlCol, pMasterCardCol, pPriceCol].includes(-1)) {
    return ContentService.createTextOutput(JSON.stringify({
      error: 'Missing required columns in Practices sheet'
    })).setMimeType(ContentService.MimeType.JSON);
  }

  // Map: telegramId (string) → объект практики (первая строка для нужного класса)
  const practicesMap = {};
  for (let i = 1; i < practicesData.length; i++) {
    const pr = practicesData[i];
    const tgId      = pr[pTgIdCol] ? pr[pTgIdCol].toString().trim() : '';
    const cls       = pr[pClassCol] ? pr[pClassCol].toString() : '';
    const practiceId  = pr[pPracticeIdCol] ? pr[pPracticeIdCol].toString() : '';
    const practiceUrl = pr[pPracticeUrlCol] ? pr[pPracticeUrlCol].toString() : '';
    const masterCardId = pr[pMasterCardCol] ? pr[pMasterCardCol].toString() : '';
    const price     = parseFloat(pr[pPriceCol]) || 0;

    if (!tgId) continue;
    if (cls !== requiredService) continue;

    // Проверяем, что все нужные поля заполнены
    if (!practiceId || !practiceUrl || !masterCardId || price <= 0) continue;

    // Берём первую подходящую строку для каждого мастера
    if (!practicesMap[tgId]) {
      practicesMap[tgId] = { practiceId, practiceUrl, masterCardId, 'Цена': price };
    }
  }

  // ── Перебираем Masters, фильтруем, джойним с Practices ──
  const mastersData = mastersSheet.getDataRange().getValues();
  const mHeaders = mastersData[0];
  const result = [];

  for (let i = 1; i < mastersData.length; i++) {
    const row = mastersData[i];

    const specialization = row[specCol - 1] ? row[specCol - 1].toString() : '';
    const status = row[statusCol - 1] ? row[statusCol - 1].toString().trim() : '';
    const city   = row[cityCol - 1]   ? row[cityCol - 1].toString().trim()   : '';

    // Фильтры Masters
    if (clientCity !== '' && city !== clientCity) continue;
    if (status !== 'active') continue;

    const services = specialization.split(',').map(s => s.trim()).filter(s => s.length > 0);
    if (services.indexOf(requiredService) === -1) continue;

    // Джойн с Practices
    const tgId = row[mHeaders.indexOf('Telegram ID')] ? row[mHeaders.indexOf('Telegram ID')].toString().trim() : '';
    const practice = practicesMap[tgId];

    // Мастер без подходящей практики — пропускаем
    if (!practice) continue;

    // Фильтр по бюджету — цена теперь из Practices
    if (budget > 0 && practice['Цена'] > budget) continue;

    // Формируем объект мастера: все поля из Masters + поля из Practices
    const master = {};
    for (let j = 0; j < mHeaders.length; j++) {
      master[mHeaders[j]] = row[j];
    }
    master['practiceId']   = practice.practiceId;
    master['practiceUrl']  = practice.practiceUrl;
    master['masterCardId'] = practice.masterCardId;
    master['Цена']         = practice['Цена']; // перезаписываем Masters.Цена значением из Practices

    result.push(master);
  }

  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

// ------------------------------------------------------------
// onEditConfirmed – триггер на галочку "Подтверждено на сайте"
// (уже использует поиск по заголовкам, оставляем без изменений)
// ------------------------------------------------------------

function onEditConfirmed(e) {
  const sheet = e.source;
  const reqSheet = sheet.getSheetByName('Requests');
  const range = e.range;

  if (range.getSheet().getName() !== 'Requests') return;

  const headers = reqSheet.getRange(1, 1, 1, reqSheet.getLastColumn()).getValues()[0];
  const confirmedColIndex = headers.indexOf('Подтверждено на сайте');
  if (confirmedColIndex === -1) return;

  if (range.getColumn() !== confirmedColIndex + 1) return;
  if (range.getValue() !== true) return;

  const row = range.getRow();
  const rowData = reqSheet.getRange(row, 1, 1, headers.length).getValues()[0];
  const rowId = rowData[headers.indexOf('Номер заявки')] || '';

  const clientName    = rowData[headers.indexOf('Имя клиента')] || '';
  const clientContact = rowData[headers.indexOf('Контакты клиента')] || '';
  const chosenMaster  = rowData[headers.indexOf('Выбранный мастер')] || '';

  if (!chosenMaster) {
    Logger.log('onEditConfirmed: Выбранный мастер не заполнен, строка ' + row);
    return;
  }

  const mastersSheet = sheet.getSheetByName('Masters');
  const mastersData = mastersSheet.getDataRange().getValues();
  const mHeaders = mastersData[0];
  const mTgIdCol   = mHeaders.indexOf('Telegram ID');
  const mNameCol   = mHeaders.indexOf('ФИО');
  const mContactCol = mHeaders.indexOf('Ссылка');

  let masterName = '';
  let masterContact = '';
  let masterTgId = '';

  for (let i = 1; i < mastersData.length; i++) {
    if (mastersData[i][mTgIdCol] && mastersData[i][mTgIdCol].toString().trim() === chosenMaster.toString().trim()) {
      masterName    = mastersData[i][mNameCol] || '';
      masterContact = mastersData[i][mContactCol] || '';
      masterTgId    = mastersData[i][mTgIdCol].toString().trim();
      break;
    }
  }

  if (!masterTgId) {
    Logger.log('onEditConfirmed: мастер не найден по telegramId=' + chosenMaster);
    return;
  }

  sendTelegramMessage(masterTgId,
    '✅ Заявка №' + rowId + ' подтверждена!\n\nКонтакты клиента:\n' + clientName + '\n' + clientContact
  );
  const statusCol = getColumnIndex(reqSheet, 'Статус заявки');
  if (statusCol !== -1) reqSheet.getRange(row, statusCol).setValue('Закрыта');
}

// ------------------------------------------------------------
// Вспомогательная отправка Telegram
// ------------------------------------------------------------

function sendTelegramMessage(chatId, text) {
  const url = 'https://api.telegram.org/bot' + TELEGRAM_BOT_TOKEN + '/sendMessage';
  const payload = JSON.stringify({ chat_id: chatId, text: text });
  UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: payload,
    muteHttpExceptions: true
  });
}