// Extensions > Apps Script داخل شيت فاضي، ثم Deploy > Web app (Execute as: Me, Access: Anyone)
const COLS=['time','time_note','work','tried','tried_note','gain','contact'];
function doPost(e){
  const out=o=>ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
  if(e.postData.length>5000)return out({ok:false});
  const d=JSON.parse(e.postData.contents);
  if(d.website)return out({ok:true});
  const safe=v=>{v=String(v||'').slice(0,800);return /^[=+\-@\t\r]/.test(v)?"'"+v:v};
  const s=SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  if(!s.getLastRow())s.appendRow(['date'].concat(COLS));
  s.appendRow([new Date()].concat(COLS.map(k=>safe(d[k]))));
  return out({ok:true});
}
