// Google Apps Script — bound to a private Google Sheet.
// Run setup() once in the script editor, then deploy as a web app.
const KEY = 'BRACKETS_QUIZ_SHEET';
const TAB = 'ציוני בוחן הסרת סוגריים';
const ROSTER = 'רשימת תלמידים';
const ACCESS = 'BRACKETS_GROUP_CODE';
const SOL = [['7-3',4],['-8+5',-3],['9-4',5],['-6+2',-4],['4-7+6',3],['-3-5+10',2],['8+2-5+1',6],['-4+9-3+2',4],['5-3+4+2-6',2],['-7-2+8+3-1',1]];
function setup(){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  if(!ss) throw new Error('Open this script from a private Google Sheet.');
  const props=PropertiesService.getScriptProperties();
  props.setProperty(KEY,ss.getId());
  if(!props.getProperty(ACCESS)) props.setProperty(ACCESS,Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase());
  const list=ss.getSheetByName(ROSTER);
  if(!list) throw new Error('Missing roster sheet');
  list.getRange('D1:D2').setValues([['קוד כניסה לקבוצה'],[props.getProperty(ACCESS)]]);
  let sh=ss.getSheetByName(TAB);
  if(!sh) sh=ss.insertSheet(TAB);
  if(sh.getLastRow()===0){
    sh.appendRow(['מזהה הגשה','מועד קליטה','שם תלמיד','כיתה','ציון',...SOL.map((_,i)=>'שאלה '+(i+1)+' ללא סוגריים'),'תשובת בונוס','נקודות בונוס','ציון כולל']);
    sh.setFrozenRows(1);sh.setRightToLeft(true);sh.getRange(1,1,1,18).setFontWeight('bold').setBackground('#dceaf7');
  }
}
function out(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function clean(s){return s.trim().replace(/[−–—﹣]/g,'-').replace(/\s/g,'').replace(/^\+/,'')}
function safe(s){return /^[=+\-@\t\r\n]/.test(s)?"'"+s:s}
function rosterFor(cls){
  const ss=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty(KEY));
  const sh=ss.getSheetByName(ROSTER);
  if(!sh||sh.getLastRow()<2)return [];
  return sh.getRange(2,1,sh.getLastRow()-1,2).getDisplayValues().filter(x=>x[0]===cls||x[0]==='ז4/ז5').map(x=>x[1]).filter(Boolean).sort((a,b)=>a.localeCompare(b,'he'));
}
function doPost(e){
  let lock;
  try{
    const raw=e.postData.contents;if(raw.length>10000)return out({ok:false});
    const r=JSON.parse(raw);
    if(!r||typeof r.code!=='string'||!r.code||r.code.trim().toUpperCase()!==PropertiesService.getScriptProperties().getProperty(ACCESS)||!/^ז[45]$/.test(r.cls))return out({ok:false});
    if(r.action==='roster')return out({ok:true,names:rosterFor(r.cls)});
    if(typeof r.student!=='string'||!rosterFor(r.cls).includes(r.student))return out({ok:false});
    if(!r||typeof r.id!=='string'||!/^[A-Za-z0-9-]{8,80}$/.test(r.id)||typeof r.student!=='string'||!r.student.trim()||r.student.length>80||!/^ז[1-8]$/.test(r.cls)||!Array.isArray(r.answers)||r.answers.length!==10)return out({ok:false});
    if(r.answers.some(x=>!x||typeof x.s!=='string'||x.s.length>80||!x.s.trim()))return out({ok:false});
    if(typeof r.bonus!=='string'||r.bonus.length>12||(r.bonus.trim()&&!/^[+-]?\d+$/.test(r.bonus.trim().replace(/[−–—﹣]/g,'-'))))return out({ok:false});
    const score=r.answers.reduce((n,x,i)=>n+(clean(x.s)===SOL[i][0]?10:0),0);
    const bonusPoints=r.bonus.trim()&&Number(r.bonus.trim().replace(/[−–—﹣]/g,'-'))===SOL[9][1]?10:0;
    lock=LockService.getScriptLock();lock.waitLock(10000);
    const sh=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty(KEY)).getSheetByName(TAB);
    const last=sh.getLastRow();
    if(last>1&&sh.getRange(2,1,last-1,1).createTextFinder(r.id).matchEntireCell(true).findNext())return out({ok:true,id:r.id});
    sh.appendRow([r.id,new Date(),safe(r.student.trim()),r.cls,score,...r.answers.map(x=>safe(x.s)),safe(r.bonus),bonusPoints,score+bonusPoints]);
    SpreadsheetApp.flush();return out({ok:true,id:r.id});
  }catch(err){return out({ok:false})}finally{if(lock)try{lock.releaseLock()}catch(_){}}
}
