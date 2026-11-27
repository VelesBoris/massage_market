function onFormSubmit(e) {
  var formResponse = e.response;
  var itemResponses = formResponse.getItemResponses();
  
  // Собираем данные в объект
  var data = {};
  for (var i = 0; i < itemResponses.length; i++) {
    var question = itemResponses[i].getItem().getTitle();
    var answer = itemResponses[i].getResponse();
    data[question] = answer;
  }
  
  // Добавляем timestamp в ISO-формате для n8n
  var timestamp = formResponse.getTimestamp();
  data['Timestamp'] = timestamp.toISOString();
  
  // Записываем rowId (миллисекунды) в столбец M (13-й столбец)
  var rowId = timestamp.getTime();
  var sheet = SpreadsheetApp.openById('*********************************************')
              .getSheetByName('Requests');
  var dataRange = sheet.getDataRange();
  var values = dataRange.getValues();
  
  // Ищем строку по точному совпадению timestamp (столбец A)
  for (var row = 1; row < values.length; row++) {
    var cell = values[row][0];
    if (cell instanceof Date && cell.getTime() === timestamp.getTime()) {
      sheet.getRange(row + 1, 14).setValue(rowId);
      const allHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
      const statusColIdx = allHeaders.indexOf('Статус заявки');
      if (statusColIdx !== -1) sheet.getRange(row + 1, statusColIdx + 1).setValue('Новая');
      break;
    }
  }
  
  // Отправляем данные в n8n
  var webhookUrl = 'https://vibes-buffalo-silencer.ngrok-free.dev/webhook/************************************';
  
  var options = {
    'method': 'post',
    'contentType': 'application/json',
    'headers': {
      'User-Agent': 'Google-Apps-Script',
      'Accept': 'application/json'
    },
    'payload': JSON.stringify(data),
    'muteHttpExceptions': true
  };
  
  UrlFetchApp.fetch(webhookUrl, options);
}