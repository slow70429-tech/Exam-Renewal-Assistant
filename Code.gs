// 在空白 Google 試算表的「擴充功能 > Apps Script」貼上本檔。
const TAB = 'ExamSharedState';
const KEY_PROP = 'EXAM_SHARE_KEY';
const SHEET_PROP = 'EXAM_SHEET_ID';
const MAX_CHARS = 8000000;
function setup() {
  const props = PropertiesService.getScriptProperties();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('請由 Google 試算表進入 Apps Script 後執行 setup');
  props.setProperty(SHEET_PROP, ss.getId());
  if (!props.getProperty(KEY_PROP)) props.setProperty(KEY_PROP, Utilities.getUuid().replace(/-/g,'') + Utilities.getUuid().replace(/-/g,''));
  let sh = ss.getSheetByName(TAB);
  if (!sh) sh = ss.insertSheet(TAB);
  if (!sh.getRange('A1').getValue()) sh.getRange('A1:D1').setValues([[1,0,0,'']]);
  Logger.log('共用金鑰（請勿放入 GitHub 原始碼）：' + props.getProperty(KEY_PROP));
}
function output(obj, cb) {
  const json = JSON.stringify(obj).replace(/\u2028/g,'\\u2028').replace(/\u2029/g,'\\u2029');
  if (cb && /^[a-zA-Z_$][a-zA-Z0-9_$]{0,100}$/.test(cb)) return ContentService.createTextOutput(cb + '(' + json + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}
function authorized(key) { const expected=PropertiesService.getScriptProperties().getProperty(KEY_PROP); return !!expected && typeof key==='string' && expected===key; }
function sheet() { return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty(SHEET_PROP)).getSheetByName(TAB); }
function header(sh) { const a=sh.getRange('A1:D1').getValues()[0]; return {slot:Number(a[0])||1,revision:Number(a[1])||0,count:Number(a[2])||0,lastOp:String(a[3]||'')}; }
function readState(sh,h) {
  if (!h.count) return [];
  return JSON.parse(sh.getRange(2,h.slot,h.count,1).getValues().map(r=>String(r[0]).slice(1)).join(''));
}
function doGet(e) {
  const q=e.parameter||{},cb=q.callback;
  if (!authorized(q.key)) return output({ok:false,error:'金鑰不正確或尚未初始化'},cb);
  const lock=LockService.getScriptLock();
  if (!lock.tryLock(10000)) return output({ok:false,error:'同步忙碌，請稍候'},cb);
  try {
    const sh=sheet(),h=header(sh);
    const receipt=q.op?CacheService.getScriptCache().get('receipt:'+q.op):null;
    const result={ok:true,revision:h.revision,lastOp:h.lastOp,receipt:receipt?JSON.parse(receipt):null};
    if (String(q.revision)!==String(h.revision)||q.full==='1') result.projects=readState(sh,h);
    return output(result,cb);
  } catch(err){return output({ok:false,error:'讀取資料失敗'},cb)} finally {lock.releaseLock();}
}
function validProjects(p) {
  return Array.isArray(p)&&p.length<=500&&p.every(x=>x&&typeof x.id==='string'&&typeof x.name==='string'&&Array.isArray(x.items)&&x.items.every(i=>i&&typeof i.id==='string'&&typeof i.name==='string'&&Number.isInteger(i.needed)&&i.needed>=1&&(i.have===null||Number.isInteger(i.have)&&i.have>=0)&&Array.isArray(i.photos)&&i.photos.every(v=>typeof v==='string'&&/^data:image\/(jpeg|png|webp);base64,/.test(v))));
}
function doPost(e) {
  let b;try{b=JSON.parse(e.postData.contents)}catch(err){return output({ok:false,error:'資料格式錯誤'})}
  if (!authorized(b.key)) return output({ok:false,error:'金鑰不正確'});
  if (typeof b.op!=='string'||!/^[a-zA-Z0-9-]{10,80}$/.test(b.op)) return output({ok:false,error:'操作識別錯誤'});
  const cache=CacheService.getScriptCache(),receiptKey='receipt:'+b.op;
  const receipt=(p)=>{cache.put(receiptKey,JSON.stringify(p),600);return output(p)};
  const lock=LockService.getScriptLock();
  if (!lock.tryLock(15000)) return receipt({ok:false,error:'同步忙碌，請重試'});
  try {
    const prev=cache.get(receiptKey);if(prev)return output(JSON.parse(prev));
    const sh=sheet(),h=header(sh);
    if(h.lastOp===b.op)return receipt({ok:true,revision:h.revision});
    if(Number(b.revision)!==h.revision)return receipt({ok:false,conflict:true,revision:h.revision,error:'其他同事已更新資料'});
    if(!validProjects(b.projects))return receipt({ok:false,error:'資料驗證失敗'});
    const str=JSON.stringify(b.projects);
    if(str.length>MAX_CHARS)return receipt({ok:false,error:'照片資料已達容量上限，請減少照片'});
    // 兩欄交替寫入：先完整寫入新快照，再更新指標，不會讓舊快照在寫入失敗時消失。
    const slot=h.slot===1?2:1, rows=[];
    for(let i=0;i<str.length;){let end=Math.min(i+30000,str.length);if(end<str.length&&/[\uD800-\uDBFF]/.test(str.charAt(end-1)))end--;rows.push(['~'+str.slice(i,end)]);i=end;}
    if(sh.getMaxRows()<rows.length+1)sh.insertRowsAfter(sh.getMaxRows(),rows.length+1-sh.getMaxRows());
    sh.getRange(2,slot,rows.length,1).setNumberFormat('@').setValues(rows);
    SpreadsheetApp.flush();
    sh.getRange('A1:D1').setValues([[slot,h.revision+1,rows.length,b.op]]);
    SpreadsheetApp.flush();
    return receipt({ok:true,revision:h.revision+1});
  }catch(err){return receipt({ok:false,error:'儲存失敗，請重試'})}finally{lock.releaseLock()}
}
