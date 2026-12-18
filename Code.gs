/**
 * AL ANBARI / Fleet Control - weekly reporting backend
 * Install: set SPREADSHEET_ID, optionally REPORT_EMAIL, run setup() and deploy as Web App.
 * Set Apps Script project timezone to Asia/Tripoli.
 */
const SPREADSHEET_ID = 'PASTE_GOOGLE_SHEET_ID_HERE';
const FOLDER_NAME = 'Fleet Control Uploads';
const REPORT_EMAIL = ''; // Optional: manager email for weekly PDF delivery. Leave blank to save PDF in Drive only.
const TZ = 'Africa/Tripoli';

function setup(){
  if (SPREADSHEET_ID === 'PASTE_GOOGLE_SHEET_ID_HERE') throw new Error('ضع معرّف Google Sheet في SPREADSHEET_ID أولاً.');
  const ss=SpreadsheetApp.openById(SPREADSHEET_ID);
  const headers={
    Trucks:['ID','Name','Type','Plate','Default Driver','Status','Notes'],
    Trips:['Trip ID','Date','Truck ID','Truck Name','Driver','Cargo','Revenue LYD','Goods Cost LYD','Road Cost LYD','Other Cost LYD','Net Profit LYD','Driver Share LYD','Company Share LYD','Notes'],
    Checks:['Check ID','Timestamp','Truck ID','Truck Name','Type','Checker','Odometer','Items JSON','Notes','Photo Files JSON'],
    Dues:['Date','Type','Amount LYD','Note'],
    SyncLog:['Timestamp','Payload Summary'],
    WeeklyReports:['Generated At','Period Start','Period End','PDF URL','Delivery Status']
  };
  Object.keys(headers).forEach(n=>{let sh=ss.getSheetByName(n)||ss.insertSheet(n);if(sh.getLastRow()===0)sh.appendRow(headers[n]);});
  const folders=DriveApp.getFoldersByName(FOLDER_NAME);
  const folder=folders.hasNext()?folders.next():DriveApp.createFolder(FOLDER_NAME);
  PropertiesService.getScriptProperties().setProperty('UPLOAD_FOLDER_ID',folder.getId());
  installWeeklyTrigger();
  return 'Setup complete. Weekly report trigger installed for Thursday evening.';
}

function installWeeklyTrigger(){
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='weeklyReportAuto').forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('weeklyReportAuto').timeBased().onWeekDay(ScriptApp.WeekDay.THURSDAY).atHour(18).create();
}

function doGet(e){
  const id=(e&&e.parameter&&e.parameter.truck)||'';
  return json_({ok:true,service:'AL ANBARI Fleet Control API',truck:id,weeklyReports:'Thursday 18:00 Africa/Tripoli (after setup and timezone configuration)'});
}

function doPost(e){
  try{
    const body=JSON.parse(e.postData.contents||'{}');
    if(body.action!=='sync'||!body.data)throw new Error('Invalid payload');
    const d=body.data,ss=SpreadsheetApp.openById(SPREADSHEET_ID);
    replaceRows_(ss,'Trucks',['ID','Name','Type','Plate','Default Driver','Status','Notes'],(d.trucks||[]).map(t=>[t.id,t.name,t.type,t.plate,t.driver,t.status,t.notes]));
    replaceRows_(ss,'Trips',['Trip ID','Date','Truck ID','Truck Name','Driver','Cargo','Revenue LYD','Goods Cost LYD','Road Cost LYD','Other Cost LYD','Net Profit LYD','Driver Share LYD','Company Share LYD','Notes','Tonnage'],(d.trips||[]).map(t=>[t.no,t.date,t.truckId,t.truckName,t.driver,t.cargo,t.revenue,t.goodsCost,t.roadCost,t.otherCost,t.profit,t.driverShare,t.companyShare,t.notes,t.tonnage||0]));
    replaceRows_(ss,'Dues',['Date','Type','Amount LYD','Note'],(d.dues||[]).map(x=>[x.date,x.type,x.amount,x.note]));
    const folderId=PropertiesService.getScriptProperties().getProperty('UPLOAD_FOLDER_ID');
    const folder=folderId?DriveApp.getFolderById(folderId):DriveApp.createFolder(FOLDER_NAME);
    const checks=(d.checks||[]).map(c=>{
      const saved=[];
      (c.photos||[]).forEach(p=>{const raw=String(p.data||'');const m=raw.match(/^data:(.+);base64,(.*)$/);if(!m)return;const blob=Utilities.newBlob(Utilities.base64Decode(m[2]),m[1],p.name||'photo');const f=folder.createFile(blob);saved.push({name:f.getName(),url:f.getUrl()});});
      return [c.id,c.date,c.truckId,c.truckName,c.type,c.checker,c.odometer,JSON.stringify(c.items||[]),c.notes,JSON.stringify(saved)];
    });
    replaceRows_(ss,'Checks',['Check ID','Timestamp','Truck ID','Truck Name','Type','Checker','Odometer','Items JSON','Notes','Photo Files JSON'],checks);
    ss.getSheetByName('SyncLog').appendRow([new Date(),JSON.stringify({trucks:(d.trucks||[]).length,trips:(d.trips||[]).length,checks:checks.length,dues:(d.dues||[]).length})]);
    return json_({ok:true,message:'Synced'});
  }catch(err){return json_({ok:false,error:String(err)});}
}

function weeklyReportAuto(){
  const end=new Date();
  const day=end.getDay(); // Thursday trigger
  const daysSinceFriday=(day-5+7)%7;
  const start=new Date(end); start.setDate(end.getDate()-daysSinceFriday);
  const startStr=Utilities.formatDate(start,TZ,'yyyy-MM-dd');
  const endStr=Utilities.formatDate(end,TZ,'yyyy-MM-dd');
  createWeeklyPdf_(startStr,endStr,true);
}

// Run this function manually from Apps Script to create the current reporting week immediately.
function weeklyReportManual(){
  const end=new Date();
  const daysSinceFriday=(end.getDay()-5+7)%7;
  const start=new Date(end); start.setDate(end.getDate()-daysSinceFriday);
  return createWeeklyPdf_(Utilities.formatDate(start,TZ,'yyyy-MM-dd'),Utilities.formatDate(end,TZ,'yyyy-MM-dd'),false);
}

function createWeeklyPdf_(startStr,endStr,isAutomatic){
  if(SPREADSHEET_ID==='PASTE_GOOGLE_SHEET_ID_HERE')throw new Error('Set SPREADSHEET_ID first.');
  const ss=SpreadsheetApp.openById(SPREADSHEET_ID);
  const trucks=readRows_(ss,'Trucks');
  const trips=readRows_(ss,'Trips').filter(r=>inRange_(r[1],startStr,endStr));
  const checks=readRows_(ss,'Checks').filter(r=>inRange_(r[1],startStr,endStr));
  const dues=readRows_(ss,'Dues').filter(r=>inRange_(r[0],startStr,endStr));
  const sum=(rows,i)=>rows.reduce((n,r)=>n+(Number(r[i])||0),0);
  const revenue=sum(trips,6),goods=sum(trips,7),road=sum(trips,8),other=sum(trips,9),profit=sum(trips,10),driverShare=sum(trips,11),companyShare=sum(trips,12),tonnage=trips.reduce((n,r)=>n+(Number(r[14])||extractTons_(r[5])),0);
  const doc=DocumentApp.create('التقرير الأسبوعي - العنابي - '+startStr+' إلى '+endStr);
  const body=doc.getBody();
  body.setMarginTop(36).setMarginBottom(36).setMarginLeft(36).setMarginRight(36);
  body.appendParagraph('العنابي للشاحنات والنقل الثقيل').setHeading(DocumentApp.ParagraphHeading.TITLE).setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  body.appendParagraph('التقرير التشغيلي الأسبوعي').setHeading(DocumentApp.ParagraphHeading.HEADING1).setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  body.appendParagraph('الفترة: '+startStr+' إلى '+endStr+' | تاريخ الإنشاء: '+Utilities.formatDate(new Date(),TZ,'yyyy-MM-dd HH:mm')).setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  body.appendParagraph('1. الملخص التنفيذي').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  addTable_(body,['المؤشر','القيمة'],[
    ['عدد الشاحنات المسجلة',String(trucks.length)],['الرحلات خلال الفترة',String(trips.length)],['إجمالي الحمولة المقدرة (طن)',String(tonnage)],['الفحوصات المسجلة',String(checks.length)],['مكافآت / مستحقات المشرف',String(dues.length)]
  ]);
  body.appendParagraph('2. المؤشرات المالية للرحلات (د.ل)').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  addTable_(body,['الإيرادات','تكلفة البضاعة','مصاريف الطريق','مصاريف أخرى','صافي الربح','حصة السائقين','حصة الشركة'],[[revenue,goods,road,other,profit,driverShare,companyShare].map(fmt_)]);
  body.appendParagraph('3. سجل الشاحنات الحالي').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  addTable_(body,['الشاحنة','رقم اللوحة','السائق','الحالة'],trucks.map(r=>[r[1],r[3],r[4],r[5]]));
  body.appendParagraph('4. ملخص السائقين خلال الفترة').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  const drivers={};trips.forEach(r=>{const n=r[4]||'غير محدد';if(!drivers[n])drivers[n]={count:0,tons:0,profit:0};drivers[n].count++;drivers[n].tons+=Number(r[14])||extractTons_(r[5]);drivers[n].profit+=Number(r[10])||0;});
  addTable_(body,['السائق','عدد الرحلات','الحمولة (طن)','صافي الرحلات'],Object.keys(drivers).map(n=>[n,drivers[n].count,fmt_(drivers[n].tons),fmt_(drivers[n].profit)]));
  body.appendParagraph('5. الرحلات خلال الفترة').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  addTable_(body,['التاريخ','رقم الرحلة','الشاحنة','السائق','البضاعة','الحمولة طن','الإيراد','صافي الربح'],trips.map(r=>[dateText_(r[1]),r[0],r[3],r[4],r[5],fmt_(Number(r[14])||extractTons_(r[5])),fmt_(r[6]),fmt_(r[10])]));
  body.appendParagraph('6. الفحص الفني والملاحظات').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  addTable_(body,['التاريخ','الشاحنة','نوع الفحص','الفاحص','الملاحظات'],checks.map(r=>[dateText_(r[1]),r[3],r[4],r[5],r[8]||'—']));
  body.appendParagraph('7. المكافآت والمستحقات المسجلة').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  addTable_(body,['التاريخ','النوع','المبلغ (د.ل)','التفاصيل'],dues.map(r=>[dateText_(r[0]),r[1],fmt_(r[2]),r[3]||'—']));
  body.appendParagraph('8. ملاحظات مهمة').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  body.appendListItem('يعتمد التقرير على آخر نسخة تمت مزامنتها إلى Google Sheets قبل موعد إنشاء التقرير.').setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem('الحمولة بالطن تُستخرج من نص البضاعة إذا احتوى على رقم متبوع بكلمة طن؛ قد لا تكون دقيقة ما لم تسجل الكمية صراحةً في سجل الرحلة.').setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem('حالة الشاحنات هي الحالة الحالية المسجلة وليست سجلًا تاريخيًا للحالة طوال الأسبوع.').setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem('الوقود وقطع الغيار وتكاليف الورش لا تظهر كبنود مستقلة ما لم تُسجل في الحقول أو السجلات المخصصة.').setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendParagraph('تقرير داخلي – العنابي للشاحنات والنقل الثقيل').setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  doc.saveAndClose();
  const pdfBlob=DriveApp.getFileById(doc.getId()).getAs(MimeType.PDF).setName('تقرير-العنابي-'+startStr+'-'+endStr+'.pdf');
  const folderId=PropertiesService.getScriptProperties().getProperty('UPLOAD_FOLDER_ID');
  const folder=folderId?DriveApp.getFolderById(folderId):DriveApp.createFolder(FOLDER_NAME);
  const pdf=folder.createFile(pdfBlob);
  const status=REPORT_EMAIL?sendWeeklyEmail_(pdf,startStr,endStr):'Saved to Drive; no report email configured';
  ss.getSheetByName('WeeklyReports').appendRow([new Date(),startStr,endStr,pdf.getUrl(),status]);
  DriveApp.getFileById(doc.getId()).setTrashed(true);
  return {ok:true,url:pdf.getUrl(),period:startStr+' - '+endStr,status:status,automatic:isAutomatic};
}

function sendWeeklyEmail_(pdf,startStr,endStr){
  MailApp.sendEmail({to:REPORT_EMAIL,subject:'التقرير الأسبوعي – العنابي ('+startStr+' إلى '+endStr+')',body:'مرفق التقرير التشغيلي الأسبوعي لأسطول العنابي للشاحنات والنقل الثقيل.',attachments:[pdf.getBlob()]});
  return 'Emailed to '+REPORT_EMAIL;
}
function readRows_(ss,name){const sh=ss.getSheetByName(name);if(!sh||sh.getLastRow()<2)return [];return sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getValues();}
function inRange_(v,a,b){const d=dateText_(v);return d>=a&&d<=b;}
function dateText_(v){if(v instanceof Date)return Utilities.formatDate(v,TZ,'yyyy-MM-dd');return String(v||'').slice(0,10);}
function extractTons_(v){const m=String(v||'').match(/(\d+(?:[.,]\d+)?)\s*(?:طن|tons?)/i);return m?Number(m[1].replace(',','.')):0;}
function fmt_(v){return (Number(v)||0).toLocaleString('en-US',{maximumFractionDigits:2});}
function addTable_(body,headers,rows){const data=[headers].concat(rows.length?rows:[['لا توجد بيانات']]);const table=body.appendTable(data);for(let c=0;c<table.getRow(0).getNumCells();c++){const cell=table.getRow(0).getCell(c);cell.setBackgroundColor('#5B172B');cell.editAsText().setForegroundColor('#FFFFFF').setBold(true);}return table;}
function replaceRows_(ss,name,headers,rows){const sh=ss.getSheetByName(name)||ss.insertSheet(name);sh.clearContents();sh.appendRow(headers);if(rows.length)sh.getRange(2,1,rows.length,headers.length).setValues(rows);}
function json_(obj){return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);}
