// Резервируйте старый проект перед заменой кода.
// ВАЖНО: этот публичный JSONP endpoint не обеспечивает надёжную авторизацию.
const SPREADSHEET_ID='1-EqSEn2WF4SOB6LVSeNrcdR5NyvpQIiLBVHJveY71LA';
const SHEET_NAME='Продажи';
function doGet(e){
 const p=e.parameter||{},cb=String(p.callback||'');let out;
 try{
  if(!p.action||p.action==='health')out={status:'ok',message:'API учёта продаж доступен'};
  else if(p.action==='upsert'){let r=JSON.parse(p.record||'{}');saveRecord(r);out={status:'ok',id:String(r.id)};}
  else if(p.action==='delete'){let r=JSON.parse(p.record||'{}');markDeleted(String(r.id||''));out={status:'ok',id:String(r.id)};}
  else if(p.action==='list')out={status:'ok',records:readRecords()};
  else throw Error('Неизвестное действие');
 }catch(err){out={status:'error',message:String(err.message||err)};}
 let body=cb&&/^[A-Za-z_$][0-9A-Za-z_$]*$/.test(cb)?cb+'('+JSON.stringify(out)+');':JSON.stringify(out);
 return ContentService.createTextOutput(body).setMimeType(cb?ContentService.MimeType.JAVASCRIPT:ContentService.MimeType.JSON);
}
function sheet_(){let s=SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);if(!s)s=SpreadsheetApp.openById(SPREADSHEET_ID).insertSheet(SHEET_NAME);if(!s.getLastRow())s.appendRow(['ID','Запчасть','Дата продажи','TikTok','Сумма BYN','Удалено','Модель автомобиля']);else if(s.getLastColumn()<7)s.getRange(1,7).setValue('Модель автомобиля');return s;}
function saveRecord(r){if(!r.id||!r.part||!r.date||!(Number(r.amount)>0))throw Error('Некорректная запись');let s=sheet_(),v=s.getDataRange().getValues(),row=[String(r.id),String(r.part),String(r.date),String(r.nick||''),Number(r.amount),'',String(r.model||'')];for(let i=1;i<v.length;i++)if(String(v[i][0])===String(r.id)){s.getRange(i+1,1,1,7).setValues([row]);return;}s.appendRow(row);}
function markDeleted(id){if(!id)throw Error('Нет ID');let s=sheet_(),v=s.getDataRange().getValues();for(let i=1;i<v.length;i++)if(String(v[i][0])===id){s.getRange(i+1,6).setValue(true);return;}}
function readRecords(){let v=sheet_().getDataRange().getValues();return v.slice(1).filter(r=>r[0]&&String(r[5]).toLowerCase()!=='true').map(r=>({id:String(r[0]),part:String(r[1]),date:String(r[2]),nick:String(r[3]),amount:Number(r[4])||0,model:String(r[6]||'')}));}
function doPost(e){return doGet({parameter:{action:'health'}});}
