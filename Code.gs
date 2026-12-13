const AREAS = ['東京','京都','大阪','姫路','広島','博多'];
function setup(){
 const p=PropertiesService.getScriptProperties();
 if(p.getProperty('SHEET_ID')) throw new Error('設定済みです');
 const ss=SpreadsheetApp.create('テスト申し込み一覧');
 ss.setSpreadsheetTimeZone('Asia/Tokyo');
 const s=ss.getSheets()[0]; s.setName('申し込み一覧');
 s.appendRow(['送信日時','名前','所属']); s.setFrozenRows(1);
 s.getRange('A:A').setNumberFormat('yyyy/MM/dd HH:mm:ss');
 s.getRange('B:C').setNumberFormat('@');
 s.getRange('A1:C1').setBackground('#243b53').setFontColor('#ffffff').setFontWeight('bold');
 s.setColumnWidths(1,3,180);
 p.setProperty('SHEET_ID',ss.getId());
 console.log(ss.getUrl());
}
function doGet(){return HtmlService.createHtmlOutputFromFile('Index').setTitle('テスト').addMetaTag('viewport','width=device-width, initial-scale=1');}
function submitForm(data){
 const name=String(data.name||'').trim(), area=String(data.area||''), id=String(data.id||'');
 if(!name||name.length>100||!AREAS.includes(area)||!/^[a-zA-Z0-9-]{16,80}$/.test(id)) throw new Error('入力内容を確認してください');
 const lock=LockService.getScriptLock(); lock.waitLock(30000);
 try{
 const p=PropertiesService.getScriptProperties();
 const ss=SpreadsheetApp.openById(p.getProperty('SHEET_ID'));
 const s=ss.getSheetByName('申し込み一覧');
 // Store request IDs as cell notes to make retries idempotent.
 const last=s.getLastRow();
 if(last>1 && s.getRange(2,1,last-1,1).getNotes().some(r=>r[0]===id)) return true;
 const row=last+1;
 s.getRange(row,1,1,3).setValues([[new Date(), /^[=+\-@]/.test(name)?"'"+name:name,area]]);
 s.getRange(row,1).setNote(id); SpreadsheetApp.flush(); return true;
 }finally{lock.releaseLock();}
}
