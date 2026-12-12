const BOOTSTRAP_ADMIN_USERNAME = 'admin';
const BOOTSTRAP_ADMIN_PASSWORD = '請改成至少8碼的管理員密碼';
const SESSION_HOURS = 12;

const SHEETS = {
  daily:'每日記帳', fixed:'固定支出', distributions:'分潤發放', adjustments:'銀行調整',
  settings:'店家設定', deletions:'刪除紀錄', users:'使用者', sessions:'登入工作階段', audit:'操作紀錄'
};
const ROLES = ['admin','operator','shareholder','employee'];

function setupV12() {
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  ensureDataSheets_(ss);
  const settings=ss.getSheetByName(SHEETS.settings);
  if(settings.getLastRow()<=1){
    settings.getRange(2,1,8,2).setValues([
      ['storeName','室後菸'],['openingDate','2026-04-01'],['shareholderRate','90'],['reserveRate','10'],
      ['businessHours','21:00–03:00'],['bankOpeningDate',today_()],['bankOpeningBalance','0'],['updatedAt',new Date().toISOString()]
    ]);
  }
  ensureColumns_(ss.getSheetByName(SHEETS.daily),['id','日期','收入','支出','分類','備註','建立者','建立時間']);
  ensureColumns_(ss.getSheetByName(SHEETS.fixed),['id','名稱','金額','週期','開始日期','結束日期','每月日','備註','建立者','建立時間']);
  ensureColumns_(ss.getSheetByName(SHEETS.distributions),['id','日期','金額','類型','收款人／說明','備註','建立者','建立時間']);
  ensureColumns_(ss.getSheetByName(SHEETS.adjustments),['id','日期','金額','項目','備註','建立者','建立時間']);
  ensureColumns_(ss.getSheetByName(SHEETS.users),['username','顯示名稱','role','salt','passwordHash','啟用','建立時間','強制改密碼']);
  createBootstrapAdmin_();
  cleanupSessions_();
  formatSheets_(ss);
  return 'V1.2 初始化完成：已建立使用者、登入工作階段與操作紀錄。';
}

function setupSheets(){return setupV12();}

function ensureDataSheets_(ss){
  ensureSheet_(ss,SHEETS.daily,['id','日期','收入','支出','分類','備註','建立者','建立時間']);
  ensureSheet_(ss,SHEETS.fixed,['id','名稱','金額','週期','開始日期','結束日期','每月日','備註','建立者','建立時間']);
  ensureSheet_(ss,SHEETS.distributions,['id','日期','金額','類型','收款人／說明','備註','建立者','建立時間']);
  ensureSheet_(ss,SHEETS.adjustments,['id','日期','金額','項目','備註','建立者','建立時間']);
  ensureSheet_(ss,SHEETS.settings,['設定鍵','設定值']);
  ensureSheet_(ss,SHEETS.deletions,['類型','id']);
  ensureSheet_(ss,SHEETS.users,['username','顯示名稱','role','salt','passwordHash','啟用','建立時間','強制改密碼']);
  ensureSheet_(ss,SHEETS.sessions,['token','username','到期時間','建立時間']);
  ensureSheet_(ss,SHEETS.audit,['時間','username','顯示名稱','role','動作','資料類型','內容']);
}

function doGet(e){
  const callback=safeCallback_(e.parameter.callback||'callback');
  let result;
  try{
    const action=e.parameter.action||'';
    if(action==='challenge') result=createChallenge_(e.parameter.username);
    else if(action==='login') result=login_(e.parameter.username,e.parameter.nonce,e.parameter.proof);
    else{
      const user=authenticate_(e.parameter.session);
      if(action==='load') result={ok:true,state:readStateForRole_(user),user:publicUser_(user),updatedAt:new Date().toISOString()};
      else if(action==='listUsers'){requireRole_(user,['admin']);result={ok:true,users:listUsers_()};}
      else if(action==='audit'){requireRole_(user,['admin','operator']);result=listAuditPage_(e.parameter);}
      else if(action==='operationStatus'){const raw=CacheService.getScriptCache().get('operation:'+String(e.parameter.requestId||''));result=raw?JSON.parse(raw):{ok:false,pending:true,error:'仍在處理中'};}
      else throw new Error('不支援的操作');
    }
  }catch(error){result={ok:false,error:String(error.message||error)};}
  return ContentService.createTextOutput(`${callback}(${JSON.stringify(result)});`).setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function doPost(e){
  let result;
  try{
    const action=e.parameter.action||'';
    const user=authenticate_(e.parameter.session);
    if(action==='save') result=saveStateForUser_(user,JSON.parse(e.parameter.payload||'{}'));
    else if(action==='createUser'){requireRole_(user,['admin']);createUser_(user,e.parameter);result={ok:true};}
    else if(action==='toggleUser'){requireRole_(user,['admin']);toggleUser_(user,e.parameter.username,e.parameter.enabled==='true');result={ok:true};}
    else if(action==='updateUserRole'){requireRole_(user,['admin']);updateUserRole_(user,e.parameter.username,e.parameter.role);result={ok:true};}
    else if(action==='resetPassword'){requireRole_(user,['admin']);resetUserPassword_(user,e.parameter);result={ok:true};}
    else if(action==='changePassword'){changeOwnPassword_(user,e.parameter,e.parameter.session);result={ok:true};}
    else if(action==='logout'){deleteSession_(e.parameter.session);result={ok:true};}
    else throw new Error('不支援的操作');
  }catch(error){result={ok:false,error:String(error.message||error)};}
  if(e&&e.parameter&&e.parameter.requestId) CacheService.getScriptCache().put('operation:'+String(e.parameter.requestId),JSON.stringify(result),120);
  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}

function createChallenge_(username){
  const user=findUser_(username);
  if(!user||!user.enabled) throw new Error('帳號或密碼錯誤');
  const nonce=Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,'');
  CacheService.getScriptCache().put('login:'+user.username+':'+nonce,'1',300);
  return {ok:true,username:user.username,salt:user.salt,nonce};
}

function login_(username,nonce,proof){
  const user=findUser_(username);
  const cacheKey='login:'+(user?user.username:normalizeUsername_(username))+':'+String(nonce||'');
  const cache=CacheService.getScriptCache();
  if(!user||!user.enabled||!cache.get(cacheKey)) throw new Error('登入驗證已失效，請重新登入');
  cache.remove(cacheKey);
  const expected=sha256_(user.passwordHash+String(nonce||''));
  if(!constantTimeEqual_(expected,String(proof||''))){writeAudit_(user,'登入失敗','auth','密碼驗證失敗');throw new Error('帳號或密碼錯誤');}
  const token=Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,'');
  const now=new Date(), expires=new Date(now.getTime()+SESSION_HOURS*60*60*1000);
  cleanupSessions_();
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.sessions);
  sh.appendRow([token,user.username,expires.toISOString(),now.toISOString()]);
  writeAudit_(user,'登入成功','auth','');
  return {ok:true,session:token,expiresAt:expires.toISOString(),user:publicUser_(user)};
}

function authenticate_(token){
  if(!token) throw new Error('請先登入');
  const ss=SpreadsheetApp.getActiveSpreadsheet();ensureDataSheets_(ss);
  const rows=rowsToObjects_(ss.getSheetByName(SHEETS.sessions));
  const match=rows.find(r=>String(r.token||'')===String(token));
  if(!match||new Date(String(match['到期時間']||0)).getTime()<=Date.now()) throw new Error('登入已過期，請重新登入');
  const user=findUser_(match.username);
  if(!user||!user.enabled) throw new Error('帳號已停用');
  return user;
}

function createBootstrapAdmin_(){
  if(findUser_(BOOTSTRAP_ADMIN_USERNAME)) return;
  if(String(BOOTSTRAP_ADMIN_PASSWORD).indexOf('請改成')===0||String(BOOTSTRAP_ADMIN_PASSWORD).length<8) throw new Error('全新安裝請先把 BOOTSTRAP_ADMIN_PASSWORD 改成至少8碼；既有系統會沿用原管理員密碼');
  insertUser_({username:BOOTSTRAP_ADMIN_USERNAME,displayName:'系統管理員',role:'admin',password:BOOTSTRAP_ADMIN_PASSWORD,enabled:true,mustChangePassword:false});
}

function createUser_(actor,data){
  const username=normalizeUsername_(data.username), displayName=String(data.displayName||'').trim(), role=String(data.role||''), password=String(data.password||'');
  if(!username||!displayName) throw new Error('請填寫帳號與顯示名稱');
  if(!ROLES.includes(role)) throw new Error('角色不正確');
  if(password.length<8) throw new Error('密碼至少8碼');
  if(findUser_(username)) throw new Error('帳號已存在');
  insertUser_({username,displayName,role,password,enabled:true,mustChangePassword:true});
  writeAudit_(actor,'新增使用者','users',`${username}／${displayName}／${role}`);
}

function insertUser_(data){
  const salt=Utilities.getUuid().replace(/-/g,'');
  const hash=sha256_(String(data.password)+salt);
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.users).appendRow([
    normalizeUsername_(data.username),data.displayName,data.role,salt,hash,data.enabled!==false,new Date().toISOString(),data.mustChangePassword===true
  ]);
}

function toggleUser_(actor,username,enabled){
  username=normalizeUsername_(username);
  if(username===actor.username&&!enabled) throw new Error('不能停用目前登入的管理員帳號');
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.users), values=sh.getDataRange().getValues();
  for(let i=1;i<values.length;i++) if(normalizeUsername_(values[i][0])===username){sh.getRange(i+1,6).setValue(enabled);writeAudit_(actor,enabled?'啟用使用者':'停用使用者','users',username);return;}
  throw new Error('找不到使用者');
}

function updateUserRole_(actor,username,role){
  username=normalizeUsername_(username);role=String(role||'');
  if(!username) throw new Error('使用者帳號不正確');
  if(!ROLES.includes(role)) throw new Error('角色不正確');
  if(username===actor.username) throw new Error('不能修改目前登入管理員自己的角色');
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.users),values=sh.getDataRange().getValues();
  for(let i=1;i<values.length;i++){
    if(normalizeUsername_(values[i][0])!==username) continue;
    const oldRole=String(values[i][2]||'');
    if(oldRole===role) return;
    sh.getRange(i+1,3).setValue(role);
    deleteAllSessions_(username);
    writeAudit_(actor,'修改使用者角色','users',`${username}：${oldRole}→${role}`);
    return;
  }
  throw new Error('找不到使用者');
}

function changeOwnPassword_(user,data,currentSession){
  const currentHash=String(data.currentHash||''),newSalt=String(data.newSalt||''),newHash=String(data.newHash||'');
  if(newSalt.length<16||newHash.length!==64) throw new Error('新密碼資料格式不正確');
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.users),values=sh.getDataRange().getValues();
  for(let i=1;i<values.length;i++){
    if(normalizeUsername_(values[i][0])!==user.username) continue;
    if(!constantTimeEqual_(String(values[i][4]||''),currentHash)) throw new Error('目前密碼不正確');
    sh.getRange(i+1,4,1,2).setValues([[newSalt,newHash]]);
    sh.getRange(i+1,8).setValue(false);
    deleteOtherSessions_(user.username,currentSession);
    writeAudit_(user,'修改自己的密碼','auth','已登出其他裝置');
    return;
  }
  throw new Error('找不到使用者');
}

function resetUserPassword_(actor,data){
  const username=normalizeUsername_(data.username),newSalt=String(data.newSalt||''),newHash=String(data.newHash||'');
  if(!username||username===actor.username) throw new Error('管理員不能在這裡重設目前登入帳號');
  if(newSalt.length<16||newHash.length!==64) throw new Error('臨時密碼資料格式不正確');
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.users),values=sh.getDataRange().getValues();
  for(let i=1;i<values.length;i++){
    if(normalizeUsername_(values[i][0])!==username) continue;
    sh.getRange(i+1,4,1,2).setValues([[newSalt,newHash]]);
    sh.getRange(i+1,8).setValue(true);
    deleteAllSessions_(username);
    writeAudit_(actor,'重設密碼','users',`${username}／已要求下次登入修改密碼`);
    return;
  }
  throw new Error('找不到使用者');
}

// 緊急用途：管理員完全無法登入時，在 Apps Script 編輯器手動執行。
// 執行前先修改下方兩個值；完成後請立刻改回提示文字，並在網頁登入後更換正式密碼。
function emergencyResetAdminPassword(){
  const username='admin';
  const temporaryPassword='請改成至少8碼臨時密碼';
  if(temporaryPassword.indexOf('請改成')===0||temporaryPassword.length<8) throw new Error('請先設定至少8碼臨時密碼');
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.users),values=sh.getDataRange().getValues();
  const salt=Utilities.getUuid().replace(/-/g,''),hash=sha256_(temporaryPassword+salt);
  for(let i=1;i<values.length;i++) if(normalizeUsername_(values[i][0])===username){
    sh.getRange(i+1,4,1,2).setValues([[salt,hash]]);sh.getRange(i+1,8).setValue(true);deleteAllSessions_(username);return '管理員臨時密碼已重設';
  }
  throw new Error('找不到管理員帳號');
}

function findUser_(username){
  username=normalizeUsername_(username);if(!username)return null;
  const ss=SpreadsheetApp.getActiveSpreadsheet();ensureDataSheets_(ss);
  const row=rowsToObjects_(ss.getSheetByName(SHEETS.users)).find(r=>normalizeUsername_(r.username)===username);
  return row?{username,displayName:String(row['顯示名稱']||username),role:String(row.role||''),salt:String(row.salt||''),passwordHash:String(row.passwordHash||''),enabled:bool_(row['啟用']),mustChangePassword:bool_(row['強制改密碼'])}:null;
}

function listUsers_(){return rowsToObjects_(SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.users)).map(r=>({username:String(r.username||''),displayName:String(r['顯示名稱']||''),role:String(r.role||''),enabled:bool_(r['啟用']),createdAt:String(r['建立時間']||''),mustChangePassword:bool_(r['強制改密碼'])}));}
function publicUser_(u){return {username:u.username,displayName:u.displayName,role:u.role,mustChangePassword:u.mustChangePassword===true};}
function normalizeUsername_(v){return String(v||'').trim().toLowerCase().replace(/[^a-z0-9._-]/g,'');}
function requireRole_(u,roles){if(!u||!roles.includes(u.role)) throw new Error('權限不足');}

function saveStateForUser_(user,incoming){
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const current=readState_();let merged;
    if(['admin','operator'].includes(user.role)) merged=mergeState_(current,incoming,user);
    else if(user.role==='employee') merged=mergeEmployeeDaily_(current,incoming,user);
    else throw new Error('此帳號只有查看權限');
    // 營運管理者可以處理日常帳務與銀行資料，但店家核心設定只允許系統管理員修改。
    // 這項限制放在後端，避免只靠前端隱藏按鈕而被繞過。
    if(user.role==='operator'){
      merged.storeSettings=JSON.parse(JSON.stringify(current.storeSettings));
      merged.settingsUpdatedAt=current.settingsUpdatedAt;
    }
    writeState_(merged);writeAuditChanges_(user,current,merged);
    const skipped=countInvalidIds_(incoming);
    if(skipped) writeAudit_(user,'略過資料','security',`有 ${skipped} 筆資料的編號格式不符，已拒絕寫入`);
    return {ok:true,updatedAt:new Date().toISOString(),skipped};
  }finally{lock.releaseLock();}
}

function mergeEmployeeDaily_(current,incoming,user){
  const existing=new Set((current.daily||[]).map(x=>String(x.id||'')));
  const added=(incoming.daily||[]).filter(x=>x&&validId_(x.id)&&!existing.has(String(x.id))).map(x=>stampRow_(x,user));
  const result=JSON.parse(JSON.stringify(current));result.daily=(current.daily||[]).concat(added);return result;
}

function readStateForRole_(user){
  const state=readState_();
  if(user.role==='employee') return {daily:state.daily.filter(x=>x.createdBy===user.username),fixed:[],distributions:[],adjustments:[],deleted:{daily:state.deleted.daily||[],fixed:[],distributions:[],adjustments:[]},bankOpeningDate:state.bankOpeningDate,bankOpeningBalance:0,settingsUpdatedAt:state.settingsUpdatedAt,storeSettings:{storeName:state.storeSettings.storeName,openingDate:state.storeSettings.openingDate,businessHours:state.storeSettings.businessHours,reserveRate:0,shareholderRate:0}};
  return state;
}

function readState_(){
  const ss=SpreadsheetApp.getActiveSpreadsheet();ensureDataSheets_(ss);
  const daily=rowsToObjects_(ss.getSheetByName(SHEETS.daily)).map(r=>({id:String(r.id||''),date:dateText_(r['日期']),income:num_(r['收入']),expense:num_(r['支出']),category:String(r['分類']||''),note:String(r['備註']||''),createdBy:String(r['建立者']||''),createdAt:String(r['建立時間']||'')}));
  const fixed=rowsToObjects_(ss.getSheetByName(SHEETS.fixed)).map(r=>({id:String(r.id||''),name:String(r['名稱']||''),amount:num_(r['金額']),cycle:String(r['週期']||'monthly'),start:dateText_(r['開始日期']),end:dateText_(r['結束日期']),day:num_(r['每月日'])||1,note:String(r['備註']||''),createdBy:String(r['建立者']||''),createdAt:String(r['建立時間']||'')}));
  const distributions=rowsToObjects_(ss.getSheetByName(SHEETS.distributions)).map(r=>({id:String(r.id||''),date:dateText_(r['日期']),amount:num_(r['金額']),type:String(r['類型']||'shareholder'),recipient:String(r['收款人／說明']||''),note:String(r['備註']||''),createdBy:String(r['建立者']||''),createdAt:String(r['建立時間']||'')}));
  const adjustments=rowsToObjects_(ss.getSheetByName(SHEETS.adjustments)).map(r=>({id:String(r.id||''),date:dateText_(r['日期']),amount:num_(r['金額']),category:String(r['項目']||''),note:String(r['備註']||''),createdBy:String(r['建立者']||''),createdAt:String(r['建立時間']||'')}));
  const settings={};rowsToObjects_(ss.getSheetByName(SHEETS.settings)).forEach(r=>settings[String(r['設定鍵']||'')]=r['設定值']);
  const deleted={daily:[],fixed:[],distributions:[],adjustments:[]};rowsToObjects_(ss.getSheetByName(SHEETS.deletions)).forEach(r=>{const k=String(r['類型']||'');if(deleted[k]&&r.id)deleted[k].push(String(r.id));});
  const reserveRaw=hasSettingValue_(settings,'reserveRate')?settings.reserveRate:(hasSettingValue_(settings,'employeeRate')?settings.employeeRate:10);
  const shareholderRaw=hasSettingValue_(settings,'shareholderRate')?settings.shareholderRate:90;
  return {daily,fixed,distributions,adjustments,deleted,bankOpeningDate:dateText_(settings.bankOpeningDate)||today_(),bankOpeningBalance:num_(settings.bankOpeningBalance),bankUpdatedAt:String(settings.bankUpdatedAt||''),settingsUpdatedAt:String(settings.settingsUpdatedAt||''),storeSettings:{storeName:String(settings.storeName||'室後菸'),openingDate:dateText_(settings.openingDate)||'2026-04-01',reserveRate:num_(reserveRaw),shareholderRate:num_(shareholderRaw),businessHours:String(settings.businessHours||'21:00–03:00')}};
}

function writeState_(state){
  const ss=SpreadsheetApp.getActiveSpreadsheet();ensureDataSheets_(ss);
  writeRows_(ss.getSheetByName(SHEETS.daily),['id','日期','收入','支出','分類','備註','建立者','建立時間'],(state.daily||[]).map(x=>[x.id,x.date,num_(x.income),num_(x.expense),x.category||'',x.note||'',x.createdBy||'',x.createdAt||'']));
  writeRows_(ss.getSheetByName(SHEETS.fixed),['id','名稱','金額','週期','開始日期','結束日期','每月日','備註','建立者','建立時間'],(state.fixed||[]).map(x=>[x.id,x.name||'',num_(x.amount),x.cycle||'monthly',x.start||'',x.end||'',num_(x.day)||1,x.note||'',x.createdBy||'',x.createdAt||'']));
  writeRows_(ss.getSheetByName(SHEETS.distributions),['id','日期','金額','類型','收款人／說明','備註','建立者','建立時間'],(state.distributions||[]).map(x=>[x.id,x.date,num_(x.amount),x.type||'shareholder',x.recipient||'',x.note||'',x.createdBy||'',x.createdAt||'']));
  writeRows_(ss.getSheetByName(SHEETS.adjustments),['id','日期','金額','項目','備註','建立者','建立時間'],(state.adjustments||[]).map(x=>[x.id,x.date,num_(x.amount),x.category||'',x.note||'',x.createdBy||'',x.createdAt||'']));
  const deleted=state.deleted||{};writeRows_(ss.getSheetByName(SHEETS.deletions),['類型','id'],['daily','fixed','distributions','adjustments'].reduce((a,k)=>a.concat((deleted[k]||[]).map(id=>[k,id])),[]));
  const s=state.storeSettings||{};writeRows_(ss.getSheetByName(SHEETS.settings),['設定鍵','設定值'],[['storeName',s.storeName||'室後菸'],['openingDate',s.openingDate||'2026-04-01'],['shareholderRate',hasOwn_(s,'shareholderRate')?num_(s.shareholderRate):90],['reserveRate',hasOwn_(s,'reserveRate')?num_(s.reserveRate):10],['settingsUpdatedAt',state.settingsUpdatedAt||''],['businessHours',s.businessHours||'21:00–03:00'],['bankOpeningDate',state.bankOpeningDate||today_()],['bankOpeningBalance',num_(state.bankOpeningBalance)],['bankUpdatedAt',state.bankUpdatedAt||''],['updatedAt',new Date().toISOString()]]);SpreadsheetApp.flush();
}

function mergeState_(current,incoming,user){
  current=current||{};incoming=incoming||{};const result={},deleted={daily:[],fixed:[],distributions:[],adjustments:[]};
  Object.keys(deleted).forEach(key=>{
    deleted[key]=Array.from(new Set([].concat((current.deleted||{})[key]||[],((incoming.deleted||{})[key]||[]).filter(validId_)).map(String)));
    const removed=new Set(deleted[key]),byId={};(current[key]||[]).forEach(r=>{if(r&&r.id)byId[String(r.id)]=r;});
    // 目前介面只有新增與刪除，既有 UUID 視為不可變，避免舊裝置覆蓋較新的同筆資料。
    (incoming[key]||[]).forEach(r=>{const id=String(r&&r.id||'');if(validId_(id)&&!removed.has(id)&&!byId[id])byId[id]=stampRow_(r,user);});
    result[key]=Object.keys(byId).filter(id=>!removed.has(id)).map(id=>byId[id]);
  });
  // 同名、同週期且仍有效的固定支出只保留第一筆，防止兩台裝置同時重複建立。
  const fixedKeys=new Set();result.fixed=result.fixed.filter(x=>{if(x.end)return true;const k=String(x.name||'').trim().toLowerCase()+'|'+String(x.cycle||'monthly');if(fixedKeys.has(k))return false;fixedKeys.add(k);return true;});
  result.deleted=deleted;
  const cb=String(current.bankUpdatedAt||''),ib=String(incoming.bankUpdatedAt||'');
  if(ib&&(!cb||ib>=cb)){result.bankOpeningDate=incoming.bankOpeningDate||current.bankOpeningDate||today_();result.bankOpeningBalance=hasOwn_(incoming,'bankOpeningBalance')?num_(incoming.bankOpeningBalance):num_(current.bankOpeningBalance);result.bankUpdatedAt=ib;}
  else{result.bankOpeningDate=current.bankOpeningDate||today_();result.bankOpeningBalance=num_(current.bankOpeningBalance);result.bankUpdatedAt=cb;}
  const ct=String(current.settingsUpdatedAt||''),it=String(incoming.settingsUpdatedAt||'');if(it&&(!ct||it>=ct)){result.storeSettings=Object.assign({},current.storeSettings||{},incoming.storeSettings||{});result.settingsUpdatedAt=it;}else{result.storeSettings=Object.assign({},incoming.storeSettings||{},current.storeSettings||{});result.settingsUpdatedAt=ct;}return result;
}

function stampRow_(row,user){const copy=Object.assign({},row);copy.createdBy=user.username;copy.createdAt=new Date().toISOString();return copy;}
function diffSummary_(a,b){return ['daily','fixed','distributions','adjustments'].map(k=>`${k}:${(a[k]||[]).length}→${(b[k]||[]).length}`).join('；');}
function writeAuditChanges_(user,before,after){
  const labels={daily:'每日記帳',fixed:'固定支出',distributions:'分潤',adjustments:'銀行調整'};let changes=0;
  Object.keys(labels).forEach(key=>{
    const oldIds=new Set((before[key]||[]).map(x=>String(x.id||''))),newIds=new Set((after[key]||[]).map(x=>String(x.id||'')));
    (after[key]||[]).filter(x=>!oldIds.has(String(x.id||''))).forEach(x=>{writeAudit_(user,'新增',labels[key],rowAuditText_(key,x));changes++;});
    (before[key]||[]).filter(x=>!newIds.has(String(x.id||''))).forEach(x=>{writeAudit_(user,'刪除',labels[key],rowAuditText_(key,x));changes++;});
  });
  if(String(before.settingsUpdatedAt||'')!==String(after.settingsUpdatedAt||'')){writeAudit_(user,'修改','店家設定',`${JSON.stringify(before.storeSettings||{})} → ${JSON.stringify(after.storeSettings||{})}`);changes++;}
  if(before.bankOpeningDate!==after.bankOpeningDate||num_(before.bankOpeningBalance)!==num_(after.bankOpeningBalance)){writeAudit_(user,'修改','銀行期初',`${before.bankOpeningDate||''}／${num_(before.bankOpeningBalance)} → ${after.bankOpeningDate||''}／${num_(after.bankOpeningBalance)}`);changes++;}
  if(!changes) writeAudit_(user,'同步確認','state',diffSummary_(before,after));
}
function rowAuditText_(key,x){if(key==='daily')return `${x.date} 收入${num_(x.income)} 支出${num_(x.expense)} ${x.category||''}`;if(key==='fixed')return `${x.name||''} ${num_(x.amount)}`;if(key==='distributions')return `${x.date} ${x.recipient||''} ${num_(x.amount)}`;return `${x.date} ${x.category||''} ${num_(x.amount)}`;}

function writeAudit_(user,action,target,detail){SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.audit).appendRow([new Date().toISOString(),user.username,user.displayName,user.role,action,target,String(detail||'').slice(0,500)]);}
function listAuditPage_(params){
  const page=Math.max(1,Number(params.page)||1),pageSize=Math.min(50,Math.max(10,Number(params.pageSize)||25));
  const query=String(params.query||'').trim().toLowerCase(),action=String(params.actionFilter||'').trim();
  const all=rowsToObjects_(SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.audit)).reverse().filter(r=>{
    if(action&&String(r['動作']||'')!==action)return false;
    if(!query)return true;
    return [r['時間'],r.username,r['顯示名稱'],r.role,r['動作'],r['資料類型'],r['內容']].some(v=>String(v||'').toLowerCase().indexOf(query)>=0);
  });
  const pages=Math.max(1,Math.ceil(all.length/pageSize)),safePage=Math.min(page,pages),start=(safePage-1)*pageSize;
  return {ok:true,logs:all.slice(start,start+pageSize),page:safePage,pageSize,total:all.length,pages};
}
function deleteSession_(token){const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.sessions),v=sh.getDataRange().getValues();for(let i=v.length-1;i>=1;i--)if(String(v[i][0])===String(token))sh.deleteRow(i+1);}
function deleteAllSessions_(username){const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.sessions),v=sh.getDataRange().getValues();for(let i=v.length-1;i>=1;i--)if(normalizeUsername_(v[i][1])===normalizeUsername_(username))sh.deleteRow(i+1);}
function deleteOtherSessions_(username,currentToken){const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.sessions),v=sh.getDataRange().getValues();for(let i=v.length-1;i>=1;i--)if(String(v[i][1])===String(username)&&String(v[i][0])!==String(currentToken))sh.deleteRow(i+1);}
function cleanupSessions_(){const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.sessions),v=sh.getDataRange().getValues();for(let i=v.length-1;i>=1;i--)if(new Date(String(v[i][2]||0)).getTime()<=Date.now())sh.deleteRow(i+1);}

function ensureSheet_(ss,name,headers){let sh=ss.getSheetByName(name);if(!sh)sh=ss.insertSheet(name);if(sh.getLastRow()===0)sh.getRange(1,1,1,headers.length).setValues([headers]);return sh;}
function ensureColumns_(sh,headers){const current=sh.getLastColumn()?sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(String):[];headers.forEach(h=>{if(!current.includes(h)){current.push(h);sh.getRange(1,current.length).setValue(h);}});}
function writeRows_(sh,headers,rows){sh.clearContents();sh.getRange(1,1,1,headers.length).setValues([headers]);if(rows.length)sh.getRange(2,1,rows.length,headers.length).setValues(rows);sh.setFrozenRows(1);}
function rowsToObjects_(sh){const v=sh.getDataRange().getValues();if(v.length<2)return[];const h=v[0].map(String);return v.slice(1).filter(r=>r.some(x=>x!==''&&x!==null)).map(r=>{const o={};h.forEach((x,i)=>o[x]=r[i]);return o;});}
function formatSheets_(ss){Object.values(SHEETS).forEach(n=>{const sh=ss.getSheetByName(n);if(!sh)return;sh.setFrozenRows(1);sh.getRange(1,1,1,Math.max(1,sh.getLastColumn())).setFontWeight('bold');sh.autoResizeColumns(1,Math.max(1,sh.getLastColumn()));});}
function sha256_(text){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(text),Utilities.Charset.UTF_8).map(b=>(b+256)%256).map(b=>('0'+b.toString(16)).slice(-2)).join('');}
function constantTimeEqual_(a,b){if(a.length!==b.length)return false;let d=0;for(let i=0;i<a.length;i++)d|=a.charCodeAt(i)^b.charCodeAt(i);return d===0;}
function safeCallback_(n){return /^[A-Za-z_$][0-9A-Za-z_$]*$/.test(n)?n:'callback';}
function dateText_(v){if(!v)return'';if(Object.prototype.toString.call(v)==='[object Date]'&&!isNaN(v))return Utilities.formatDate(v,Session.getScriptTimeZone(),'yyyy-MM-dd');return String(v).slice(0,10);}
// 資料編號只接受英數字、底線和連字號（UUID 或時間戳記），擋掉夾帶程式碼的特製編號。
function validId_(v){return /^[A-Za-z0-9_-]{1,64}$/.test(String(v||''));}
function countInvalidIds_(incoming){incoming=incoming||{};let n=0;['daily','fixed','distributions','adjustments'].forEach(k=>{(incoming[k]||[]).forEach(r=>{if(r&&r.id!==undefined&&r.id!==''&&!validId_(r.id))n++;});((incoming.deleted||{})[k]||[]).forEach(id=>{if(!validId_(id))n++;});});return n;}
function num_(v){const n=Number(v);return isFinite(n)?n:0;}
function hasOwn_(obj,key){return Object.prototype.hasOwnProperty.call(obj||{},key);}
function hasSettingValue_(obj,key){return hasOwn_(obj,key)&&obj[key]!==''&&obj[key]!==null&&obj[key]!==undefined;}
function bool_(v){return v===true||String(v).toLowerCase()==='true'||String(v)==='1';}
function today_(){return Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyy-MM-dd');}
