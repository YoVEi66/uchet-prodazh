const SPREADSHEET_ID='1-EqSEn2WF4SOB6LVSeNrcdR5NyvpQIiLBVHJveY71LA';
const SHEET_NAME='Продажи';

function doGet(e) {
  const p = (e && e.parameter) ? e.parameter : {};
  const callback = String(p.callback || '');
  let out;
  try {
    const expected = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
    if (!expected) throw new Error('На сервере не настроен API_TOKEN');
    if (!p.token || !constantTimeEqual_(String(p.token), expected)) {
      throw new Error('Доступ запрещён: неверный ключ');
    }
    if (!p.action || p.action === 'health') {
      out = {status:'ok', message:'API учёта продаж доступен'};
    } else if (p.action === 'upsert') {
      const record = JSON.parse(p.record || '{}');
      saveRecord(record);
      out = {status:'ok', id:String(record.id)};
    } else if (p.action === 'delete') {
      const record = JSON.parse(p.record || '{}');
      markDeleted(String(record.id || ''));
      out = {status:'ok', id:String(record.id)};
    } else if (p.action === 'list') {
      out = {status:'ok', records:readRecords()};
    } else {
      throw new Error('Неизвестное действие');
    }
  } catch (err) {
    out = {status:'error', message:String(err.message || err)};
  }
  const validCallback = callback && /^[A-Za-z_$][0-9A-Za-z_$]*$/.test(callback);
  const body = validCallback ? callback + '(' + JSON.stringify(out) + ');' : JSON.stringify(out);
  return ContentService.createTextOutput(body)
    .setMimeType(validCallback ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON);
}

function constantTimeEqual_(a, b) {
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

function sheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let s = ss.getSheetByName(SHEET_NAME);
  if (!s) s = ss.insertSheet(SHEET_NAME);
  if (!s.getLastRow()) {
    s.appendRow(['ID','Запчасть','Дата продажи','TikTok','Сумма BYN','Удалено','Модель автомобиля']);
  } else if (s.getLastColumn() < 7) {
    s.getRange(1,7).setValue('Модель автомобиля');
  }
  return s;
}

function saveRecord(r) {
  if (!r.id || !r.part || !r.date || !(Number(r.amount) > 0)) throw new Error('Некорректная запись');
  const s = sheet_();
  const values = s.getDataRange().getValues();
  const row = [String(r.id),String(r.part),String(r.date),String(r.nick || ''),Number(r.amount),'',String(r.model || '')];
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(r.id)) {
      s.getRange(i+1,1,1,7).setValues([row]);
      return;
    }
  }
  s.appendRow(row);
}

function markDeleted(id) {
  if (!id) throw new Error('Нет ID');
  const s = sheet_();
  const values = s.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === id) {
      s.getRange(i+1,6).setValue(true);
      return;
    }
  }
}

function readRecords() {
  const values = sheet_().getDataRange().getValues();
  return values.slice(1).filter(r => r[0] && String(r[5]).toLowerCase() !== 'true')
    .map(r => ({
      id:String(r[0]), part:String(r[1]), date:String(r[2]),
      nick:String(r[3]), amount:Number(r[4]) || 0, model:String(r[6] || '')
    }));
}

function doPost(e) {
  return doGet({parameter:{action:'health'}});
}