// WriteAPI.gs
const SHEET_ID = '*********************************************'; // тот же, что в MastersAPI
const SECRET = '**********************'; // общий с n8n

function getColumnIndex(sheet, columnName) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const index = headers.indexOf(columnName);
  return index === -1 ? -1 : index + 1; // возвращаем 1-based номер
}

function doPost(e) {
  const body = JSON.parse(e.postData.contents);

  if (body.secret !== SECRET) {
    return ContentService.createTextOutput(JSON.stringify({ error: 'unauthorized' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const sheet = SpreadsheetApp.openById(SHEET_ID);
  let result;

  if (body.action === 'update_status') {
    result = updateRequestStatus(sheet, body.rowId, body.status);
  } else if (body.action === 'log_response') {
    result = appendLog(sheet, body.rowId, body.telegramId, body.stage, body.response, body.responseTimeSec);
  } else if (body.action === 'check_and_log_response') {
    result = checkAndLogResponse(sheet, body.rowId, body.telegramId, body.stage, body.response, body.responseTimeSec);
  } else if (body.action === 'save_resume_url') {
    result = saveResumeUrl(sheet, body.rowId, body.resumeUrl);
  } else if (body.action === 'count_confirmed') {
    result = countConfirmed(sheet, body.rowId);
  } else if (body.action === 'get_resume_url') {
    result = getResumeUrl(sheet, body.rowId);
  } else if (body.action === 'get_responded_masters') {
    result = getRespondedMasters(sheet, body.rowId);
  } else if (body.action === 'get_confirmed_masters') {
    result = getConfirmedMasters(sheet, body.rowId);
  } else if (body.action === 'get_master_by_telegram_id') {
  result = getMasterByTelegramId(sheet, body.telegramId);
  } else if (body.action === 'set_chosen_master') {
    result = setChosenMaster(sheet, body.rowId, body.telegramId, body.force === true);
  } else if (body.action === 'set_manual_mode') {
    result = setManualMode(sheet, body.rowId);
  } else if (body.action === 'log_manager_choice') {
    result = logManagerChoice(sheet, body.rowId, body.choice);
  } else if (body.action === 'save_shortlist') {
    result = saveShortlist(sheet, body.rowId, body.shortlist);
  } else if (body.action === 'get_shortlist') {
    result = getShortlist(sheet, body.rowId);
  } else if (body.action === 'save_confirm_msg_id') {
    result = saveConfirmMsgId(sheet, body.rowId, body.messageId);
  } else if (body.action === 'save_wf5_resume_url') {
    result = saveWf5ResumeUrl(sheet, body.rowId, body.resumeUrl);
  } else if (body.action === 'get_confirm_msg_id') {
    result = getConfirmMsgId(sheet, body.rowId);
  } else if (body.action === 'save_wf5_resume_url') {
    result = saveWf5ResumeUrl(sheet, body.rowId, body.resumeUrl);
  } else if (body.action === 'get_wf5_resume_url') {
    result = getWf5ResumeUrl(sheet, body.rowId);
  } else if (body.action === 'get_request_by_row_id') {
    result = getRequestByRowId(sheet, body.rowId);
  } else if (body.action === 'save_order_url') {
    result = saveOrderUrl(sheet, body.rowId, body.orderUrl);
  } else if (body.action === 'save_sent_list') {
    result = saveSentList(sheet, body.rowId, body.sentList);
  } else if (body.action === 'get_sent_list') {
    result = getSentList(sheet, body.rowId);
  } else if (body.action === 'count_responded') {
    result = countResponded(sheet, body.rowId);
  } else {
    result = { error: 'unknown action' };
  }

  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}
function updateRequestStatus(sheet, rowId, status) {
  const reqSheet = sheet.getSheetByName('Requests');
  const data = reqSheet.getDataRange().getValues();
  const headers = data[0];
  const statusCol = getColumnIndex(reqSheet, 'Статус заявки'); // 1-based
  if (statusCol === -1) return { ok: false, error: 'Column "Статус заявки" not found' };
  const target = Number(rowId);
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] && Math.abs(new Date(data[i][0]).getTime() - target) < 1000) {
      reqSheet.getRange(i + 1, statusCol).setValue(status);
      return { ok: true, row: i + 1 };
    }
  }
  return { ok: false, error: 'rowId not found' };
}
function appendLog(sheet, rowId, telegramId, stage, response, responseTimeSec) {
  const logSheet = sheet.getSheetByName('Log');
  logSheet.appendRow([rowId, telegramId, stage, response, new Date().toISOString(), responseTimeSec || '']);
  return { ok: true };
}
function checkAndLogResponse(sheet, rowId, telegramId, stage, response, responseTimeSec) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    return { ok: false, error: 'lock_timeout' };
  }
  try {
    const logSheet = sheet.getSheetByName('Log');
    const data = logSheet.getDataRange().getValues();
    const target = Number(rowId);
    const tgId = telegramId ? telegramId.toString().trim() : '';
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const logRowId = Number(row[0]);
      const rowTgId = row[1] ? row[1].toString().trim() : '';
      const rowStage = row[2] ? row[2].toString().trim() : '';
      if (Math.abs(logRowId - target) < 1000 && rowTgId === tgId && rowStage === stage) {
        return { ok: true, alreadyResponded: true };
      }
    }
    logSheet.appendRow([rowId, telegramId, stage, response, new Date().toISOString(), responseTimeSec || '']);
    return { ok: true, alreadyResponded: false };
  } finally {
    lock.releaseLock();
  }
}
function saveResumeUrl(sheet, rowId, resumeUrl) {
  const reqSheet = sheet.getSheetByName('Requests');
  const data = reqSheet.getDataRange().getValues();
  const col = getColumnIndex(reqSheet, 'ResumeWebhookURL');
  if (col === -1) return { ok: false, error: 'Column "ResumeWebhookURL" not found' };
  const target = Number(rowId);
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] && Math.abs(new Date(data[i][0]).getTime() - target) < 1000) {
      reqSheet.getRange(i + 1, col).setValue(resumeUrl);
      return { ok: true, row: i + 1 };
    }
  }
  return { ok: false, error: 'rowId not found' };
}

// Чистая функция без обращения к таблице — тестируется отдельно
function countConfirmedFromRows(rows, rowId) {
  const target = Number(rowId);
  const confirmedIds = new Set();
  rows.forEach(function(row) {
    const logRowId = Number(row[0]);
    const telegramId = row[1] ? row[1].toString().trim() : '';
    const stage = row[2] ? row[2].toString().trim() : '';
    const response = row[3] ? row[3].toString().trim() : '';
    if (Math.abs(logRowId - target) < 1000 && stage === 'первичный опрос' && response === 'Подтвердить') {
      confirmedIds.add(telegramId);
    }
  });
  return confirmedIds.size;
}

function countConfirmed(sheet, rowId) {
  const logSheet = sheet.getSheetByName('Log');
  const data = logSheet.getDataRange().getValues();
  const rows = data.slice(1); // без строки заголовка
  return { ok: true, count: countConfirmedFromRows(rows, rowId) };
}

function getRespondedMastersFromRows(rows, rowId) {
  const target = Number(rowId);
  const respondedIds = new Set();
  rows.forEach(function(row) {
    const logRowId = Number(row[0]);
    const telegramId = row[1] ? row[1].toString().trim() : '';
    const stage = row[2] ? row[2].toString().trim() : '';
    const response = row[3] ? row[3].toString().trim() : '';
    if (Math.abs(logRowId - target) < 1000 && stage === 'первичный опрос' &&
        (response === 'Подтвердить' || response === 'Отказать')) {
      respondedIds.add(telegramId);
    }
  });
  return Array.from(respondedIds);
}
// Добавлено 2026-07-25 — задача 4.1 (формирование анкет).
// Аналог getRespondedMastersFromRows, но только response === 'Подтвердить'.
function getConfirmedMastersFromRows(rows, rowId) {
  const target = Number(rowId);
  const confirmedIds = new Set();
  rows.forEach(function(row) {
    const logRowId = Number(row[0]);
    const telegramId = row[1] ? row[1].toString().trim() : '';
    const stage = row[2] ? row[2].toString().trim() : '';
    const response = row[3] ? row[3].toString().trim() : '';
    if (Math.abs(logRowId - target) < 1000 && stage === 'первичный опрос' && response === 'Подтвердить') {
      confirmedIds.add(telegramId);
    }
  });
  return Array.from(confirmedIds);
}

function getConfirmedMasters(sheet, rowId) {
  const logSheet = sheet.getSheetByName('Log');
  const data = logSheet.getDataRange().getValues();
  const rows = data.slice(1);
  return { ok: true, confirmedIds: getConfirmedMastersFromRows(rows, rowId) };
}

function getRespondedMasters(sheet, rowId) {
  const logSheet = sheet.getSheetByName('Log');
  const data = logSheet.getDataRange().getValues();
  const rows = data.slice(1);
  return { ok: true, respondedIds: getRespondedMastersFromRows(rows, rowId) };
}
function getResumeUrl(sheet, rowId) {
  const reqSheet = sheet.getSheetByName('Requests');
  const data = reqSheet.getDataRange().getValues();
  const col = getColumnIndex(reqSheet, 'ResumeWebhookURL');
  if (col === -1) return { ok: false, error: 'Column "ResumeWebhookURL" not found' };
  const target = Number(rowId);
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] && Math.abs(new Date(data[i][0]).getTime() - target) < 1000) {
      // col - 1, потому что data[i] – массив 0-based
      return { ok: true, resumeUrl: data[i][col - 1] };
    }
  }
  return { ok: false, error: 'rowId not found' };
}

// --- WF4: выбор менеджера ---

function setChosenMaster(sheet, rowId, telegramId, force) {
  const reqSheet = sheet.getSheetByName('Requests');
  const data = reqSheet.getDataRange().getValues();
  const col = getColumnIndex(reqSheet, 'Выбранный мастер');
  if (col === -1) return { ok: false, error: 'Column "Выбранный мастер" not found' };
  const target = Number(rowId);
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] && Math.abs(new Date(data[i][0]).getTime() - target) < 1000) {
      const current = data[i][col - 1];
      if (!force && current !== '' && current !== null && current !== undefined) {
        return { ok: true, alreadyChosen: true };
      }
      reqSheet.getRange(i + 1, col).setValue(telegramId.toString());
      return { ok: true, alreadyChosen: false };
    }
  }
  return { ok: false, error: 'rowId not found' };
}

function setManualMode(sheet, rowId) {
  return updateRequestStatus(sheet, rowId, 'Ручной режим');
}

function logManagerChoice(sheet, rowId, choice) {
  return appendLog(sheet, rowId, 'менеджер', 'выбор менеджера', choice, '');
}

function getMasterByTelegramId(sheet, telegramId) {
  const mastersSheet = sheet.getSheetByName('Masters');
  const data = mastersSheet.getDataRange().getValues();
  const headers = data[0];
  const tgIdCol = headers.indexOf('Telegram ID');
  const nameCol = headers.indexOf('ФИО');
  const tgId = telegramId ? telegramId.toString().trim() : '';
  for (let i = 1; i < data.length; i++) {
    if (data[i][tgIdCol] && data[i][tgIdCol].toString().trim() === tgId) {
      return { ok: true, name: data[i][nameCol] || '' };
    }
  }
  return { ok: false, error: 'master not found' };
}

// --- Раздел 6: Двойное подтверждение ---

function saveShortlist(sheet, rowId, shortlist) {
  const reqSheet = sheet.getSheetByName('Requests');
  const data = reqSheet.getDataRange().getValues();
  const col = getColumnIndex(reqSheet, 'Shortlist');
  if (col === -1) return { ok: false, error: 'Column "Shortlist" not found' };
  const target = Number(rowId);
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] && Math.abs(new Date(data[i][0]).getTime() - target) < 1000) {
      reqSheet.getRange(i + 1, col).setValue(JSON.stringify(shortlist));
      return { ok: true, row: i + 1 };
    }
  }
  return { ok: false, error: 'rowId not found' };
}

function getShortlist(sheet, rowId) {
  const reqSheet = sheet.getSheetByName('Requests');
  const data = reqSheet.getDataRange().getValues();
  const col = getColumnIndex(reqSheet, 'Shortlist');
  if (col === -1) return { ok: false, error: 'Column "Shortlist" not found' };
  const target = Number(rowId);
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] && Math.abs(new Date(data[i][0]).getTime() - target) < 1000) {
      const raw = data[i][col - 1];
      if (!raw) return { ok: true, shortlist: [] };
      try {
        return { ok: true, shortlist: JSON.parse(raw) };
      } catch (e) {
        return { ok: false, error: 'invalid JSON in Shortlist' };
      }
    }
  }
  return { ok: false, error: 'rowId not found' };
}

function saveConfirmMsgId(sheet, rowId, messageId) {
  const reqSheet = sheet.getSheetByName('Requests');
  const data = reqSheet.getDataRange().getValues();
  const col = getColumnIndex(reqSheet, 'ConfirmMsgId');
  if (col === -1) return { ok: false, error: 'Column "ConfirmMsgId" not found' };
  const target = Number(rowId);
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] && Math.abs(new Date(data[i][0]).getTime() - target) < 1000) {
      const raw = data[i][col - 1];
      let obj = {};
      if (raw) { try { obj = JSON.parse(raw); } catch(e) { obj = {}; } }
      obj.messageId = messageId.toString();
      reqSheet.getRange(i + 1, col).setValue(JSON.stringify(obj));
      return { ok: true, row: i + 1 };
    }
  }
  return { ok: false, error: 'rowId not found' };
}

function getConfirmMsgId(sheet, rowId) {
  const reqSheet = sheet.getSheetByName('Requests');
  const data = reqSheet.getDataRange().getValues();
  const col = getColumnIndex(reqSheet, 'ConfirmMsgId');
  if (col === -1) return { ok: false, error: 'Column "ConfirmMsgId" not found' };
  const target = Number(rowId);
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] && Math.abs(new Date(data[i][0]).getTime() - target) < 1000) {
      const raw = data[i][col - 1];
      if (!raw) return { ok: false, error: 'no data' };
      try {
        const obj = JSON.parse(raw);
        if (!obj.messageId) return { ok: false, error: 'messageId not set' };
        return { ok: true, messageId: obj.messageId };
      } catch(e) {
        return { ok: false, error: 'invalid JSON' };
      }
    }
  }
  return { ok: false, error: 'rowId not found' };
}

function saveWf5ResumeUrl(sheet, rowId, resumeUrl) {
  const reqSheet = sheet.getSheetByName('Requests');
  const data = reqSheet.getDataRange().getValues();
  const col = getColumnIndex(reqSheet, 'ConfirmMsgId');
  if (col === -1) return { ok: false, error: 'Column "ConfirmMsgId" not found' };
  const target = Number(rowId);
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] && Math.abs(new Date(data[i][0]).getTime() - target) < 1000) {
      const raw = data[i][col - 1];
      let obj = {};
      if (raw) { try { obj = JSON.parse(raw); } catch(e) { obj = {}; } }
      obj.wf5ResumeUrl = resumeUrl;
      reqSheet.getRange(i + 1, col).setValue(JSON.stringify(obj));
      return { ok: true, row: i + 1 };
    }
  }
  return { ok: false, error: 'rowId not found' };
}

function getWf5ResumeUrl(sheet, rowId) {
  const reqSheet = sheet.getSheetByName('Requests');
  const data = reqSheet.getDataRange().getValues();
  const col = getColumnIndex(reqSheet, 'ConfirmMsgId');
  if (col === -1) return { ok: false, error: 'Column "ConfirmMsgId" not found' };
  const target = Number(rowId);
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] && Math.abs(new Date(data[i][0]).getTime() - target) < 1000) {
      const raw = data[i][col - 1];
      if (!raw) return { ok: false, error: 'no data in ConfirmMsgId column' };
      try {
        const obj = JSON.parse(raw);
        if (!obj.wf5ResumeUrl) return { ok: false, error: 'wf5ResumeUrl not set' };
        return { ok: true, resumeUrl: obj.wf5ResumeUrl };
      } catch(e) {
        return { ok: false, error: 'invalid JSON' };
      }
    }
  }
  return { ok: false, error: 'rowId not found' };
}

function getRequestByRowId(sheet, rowId) {
  const reqSheet = sheet.getSheetByName('Requests');
  const data = reqSheet.getDataRange().getValues();
  const headers = data[0];
  const target = Number(rowId);

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] && Math.abs(new Date(data[i][0]).getTime() - target) < 1000) {
      const row = data[i];
      const tgIdx = headers.indexOf('Telegram клиента');
      return {
        ok: true,
        clientName:    row[headers.indexOf('Имя клиента')]      || '',
        clientContact: row[headers.indexOf('Контакты клиента')] || '',
        telegramNick:  tgIdx !== -1 ? (row[tgIdx] || '') : '',
        service:       row[headers.indexOf('Услуга')]            || '',
        datetime:      row[headers.indexOf('Дата услуги')]      || '',
        clientCity:    row[headers.indexOf('Город')]             || ''
      };
    }
  }
  return { ok: false, error: 'rowId not found' };
}

function saveOrderUrl(sheet, rowId, orderUrl) {
  const reqSheet = sheet.getSheetByName('Requests');
  const data = reqSheet.getDataRange().getValues();
  const col = getColumnIndex(reqSheet, 'Ссылка на сделку');
  if (col === -1) return { ok: false, error: 'Column "Ссылка на сделку" not found' };
  const target = Number(rowId);
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] && Math.abs(new Date(data[i][0]).getTime() - target) < 1000) {
      reqSheet.getRange(i + 1, col).setValue(orderUrl);
      return { ok: true, row: i + 1 };
    }
  }
  return { ok: false, error: 'rowId not found' };
}

// --- Sent masters (задача: ожидание всех ответов) ---

function saveSentList(sheet, rowId, sentList) {
  const reqSheet = sheet.getSheetByName('Requests');
  const data = reqSheet.getDataRange().getValues();
  const col = getColumnIndex(reqSheet, 'Sent masters');
  if (col === -1) return { ok: false, error: 'Column "Sent masters" not found' };
  const target = Number(rowId);
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] && Math.abs(new Date(data[i][0]).getTime() - target) < 1000) {
      reqSheet.getRange(i + 1, col).setValue(JSON.stringify(sentList));
      return { ok: true, row: i + 1 };
    }
  }
  return { ok: false, error: 'rowId not found' };
}

function getSentList(sheet, rowId) {
  const reqSheet = sheet.getSheetByName('Requests');
  const data = reqSheet.getDataRange().getValues();
  const col = getColumnIndex(reqSheet, 'Sent masters');
  if (col === -1) return { ok: false, error: 'Column "Sent masters" not found' };
  const target = Number(rowId);
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] && Math.abs(new Date(data[i][0]).getTime() - target) < 1000) {
      const raw = data[i][col - 1];
      if (!raw) return { ok: true, sentList: [], sentCount: 0 };
      try {
        const sentList = JSON.parse(raw);
        return { ok: true, sentList: sentList, sentCount: sentList.length };
      } catch (e) {
        return { ok: false, error: 'invalid JSON in Sent masters' };
      }
    }
  }
  return { ok: false, error: 'rowId not found' };
}

function countRespondedFromRows(rows, rowId) {
  const target = Number(rowId);
  const respondedIds = new Set();
  rows.forEach(function(row) {
    const logRowId = Number(row[0]);
    const telegramId = row[1] ? row[1].toString().trim() : '';
    const stage = row[2] ? row[2].toString().trim() : '';
    const response = row[3] ? row[3].toString().trim() : '';
    if (Math.abs(logRowId - target) < 1000 &&
        stage === 'первичный опрос' &&
        (response === 'Подтвердить' || response === 'Отказать')) {
      respondedIds.add(telegramId);
    }
  });
  return respondedIds.size;
}

function countResponded(sheet, rowId) {
  const logSheet = sheet.getSheetByName('Log');
  const logData = logSheet.getDataRange().getValues();
  const rows = logData.slice(1);
  const count = countRespondedFromRows(rows, rowId);

  const reqSheet = sheet.getSheetByName('Requests');
  const reqData = reqSheet.getDataRange().getValues();
  const col = getColumnIndex(reqSheet, 'Sent masters');
  if (col === -1) return { ok: false, error: 'Column "Sent masters" not found' };
  const target = Number(rowId);
  for (let i = 1; i < reqData.length; i++) {
    if (reqData[i][0] && Math.abs(new Date(reqData[i][0]).getTime() - target) < 1000) {
      const raw = reqData[i][col - 1];
      const sentCount = raw ? JSON.parse(raw).length : 0;
      return { ok: true, count: count, sentCount: sentCount };
    }
  }
  return { ok: false, error: 'rowId not found' };
}