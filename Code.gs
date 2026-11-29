const SHEETS={sessions:{name:'Sessions',headers:['sessionId','classCode','teacherHash','question','optionsJson','status','resultsVisible','createdAt','updatedAt']},responses:{name:'Responses',headers:['sessionId','participantId','alias','choice','submittedAt','updatedAt']}};
function doGet(e){return HtmlService.createTemplateFromFile('Index').evaluate().setTitle('빠른 이해도 투표').addMetaTag('viewport','width=device-width, initial-scale=1');}
function include(name){return HtmlService.createHtmlOutputFromFile(name).getContent();}
// 편집기에서 한 번 실행. 공개 함수라 시트 주소는 반환하지 않고 실행 로그에만 적는다.
function setup(){ensureSetup_();Logger.log('데이터 시트: '+getSpreadsheet_().getUrl());return{ok:true};}
function createSession(payload){return withLock_(function(){const question=clean_(payload.question,120);const options=(payload.options||[]).map(function(v){return clean_(v,40);}).filter(Boolean).slice(0,6);if(!question)throw new Error('질문을 입력하세요.');if(options.length<2)throw new Error('선택지를 2개 이상 입력하세요.');const classCode=uniqueCode_(),teacherCode=randomDigits_(8),now=new Date().toISOString(),sessionId=Utilities.getUuid();sheet_('sessions').appendRow(safeRow_([sessionId,classCode,hash_(teacherCode),question,JSON.stringify(options),'open',false,now,now]));return{ok:true,classCode:classCode,teacherCode:teacherCode,joinUrl:ScriptApp.getService().getUrl()+'?code='+classCode};});}
function getStudentState(code,pid){const s=findSession_(code);if(!s)throw new Error('수업코드를 찾을 수 없습니다.');const r=pid?findResponse_(s.sessionId,pid):null;return{ok:true,session:publicSession_(s),response:r?{alias:r.data.alias,choice:Number(r.data.choice)}:null,aggregate:s.resultsVisible?aggregate_(s):null};}
function submitResponse(payload){return withLock_(function(){const s=findSession_(payload.classCode);if(!s)throw new Error('수업코드를 찾을 수 없습니다.');if(s.status!=='open')throw new Error('투표가 마감되었습니다.');const pid=clean_(payload.participantId,80),alias=clean_(payload.alias,12),choice=Number(payload.choice),options=JSON.parse(s.optionsJson);if(!pid||!alias)throw new Error('번호 또는 별칭을 입력하세요.');if(!Number.isInteger(choice)||choice<0||choice>=options.length)throw new Error('선택지를 골라 주세요.');const now=new Date().toISOString(),found=findResponse_(s.sessionId,pid),row=[s.sessionId,pid,alias,choice,found?found.data.submittedAt:now,now];if(found)sheet_('responses').getRange(found.row,1,1,row.length).setValues([safeRow_(row)]);else sheet_('responses').appendRow(safeRow_(row));return{ok:true};});}
function teacherState(code,secret){const s=requireTeacher_(code,secret);return{ok:true,session:publicSession_(s),aggregate:aggregate_(s),responses:getObjects_('responses').filter(function(r){return r.sessionId===s.sessionId;}).map(function(r){return{alias:r.alias,choice:Number(r.choice),updatedAt:r.updatedAt};})};}
function setSessionState(code,secret,status,visible){return withLock_(function(){const s=requireTeacher_(code,secret),allowed=['open','closed'];if(allowed.indexOf(status)<0)throw new Error('올바르지 않은 상태입니다.');updateSession_(s.sessionId,{status:status,resultsVisible:Boolean(visible)});return teacherState(code,secret);});}
function deleteSession(code,secret){return withLock_(function(){const s=requireTeacher_(code,secret);deleteRows_('responses',function(r){return r.sessionId===s.sessionId;});deleteRows_('sessions',function(r){return r.sessionId===s.sessionId;});return{ok:true};});}
function exportCsv(code,secret){const s=requireTeacher_(code,secret),options=JSON.parse(s.optionsJson),rows=getObjects_('responses').filter(function(r){return r.sessionId===s.sessionId;});const data=[['별칭','응답','제출시각']].concat(rows.map(function(r){return[r.alias,options[Number(r.choice)]||'',r.updatedAt];}));return{ok:true,filename:'이해도투표_'+s.classCode+'.csv',content:'\ufeff'+data.map(function(row){return row.map(csv_).join(',');}).join('\n')};}
function aggregate_(s){const options=JSON.parse(s.optionsJson),counts=options.map(function(){return 0;}),rows=getObjects_('responses').filter(function(r){return r.sessionId===s.sessionId;});rows.forEach(function(r){const i=Number(r.choice);if(Number.isInteger(i)&&counts[i]!==undefined)counts[i]++;});return{total:rows.length,counts:counts};}
function publicSession_(s){return{classCode:String(s.classCode),question:s.question,options:JSON.parse(s.optionsJson),status:s.status,resultsVisible:Boolean(s.resultsVisible),webAppUrl:ScriptApp.getService().getUrl()};}
function updateSession_(id,patch){const sh=sheet_('sessions'),all=getObjectsWithRows_('sessions'),found=all.find(function(r){return r.data.sessionId===id;});if(!found)throw new Error('세션을 찾을 수 없습니다.');const d=found.data;Object.keys(patch).forEach(function(k){d[k]=patch[k];});d.updatedAt=new Date().toISOString();sh.getRange(found.row,1,1,SHEETS.sessions.headers.length).setValues([safeRow_(SHEETS.sessions.headers.map(function(h){return d[h];}))]);}
function requireTeacher_(code,secret){const scope='teacher_'+String(code||'').replace(/[^0-9A-Za-z]/g,'').slice(0,20);const s=findSession_(code);if(s&&constantTimeEqual_(s.teacherHash,hash_(String(secret||'')))){clearFailures_(scope);return s;}assertNotLocked_(scope);recordFailure_(scope);throw new Error('수업코드 또는 관리코드가 올바르지 않습니다.');}
function findSession_(code){const c=String(code||'').replace(/\D/g,'').slice(0,6);return getObjects_('sessions').find(function(r){return String(r.classCode)===c;})||null;}
function findResponse_(sid,pid){return getObjectsWithRows_('responses').find(function(r){return r.data.sessionId===sid&&r.data.participantId===pid;})||null;}
function ensureSetup_(){const ss=getSpreadsheet_();Object.keys(SHEETS).forEach(function(k){let sh=ss.getSheetByName(SHEETS[k].name);if(!sh)sh=ss.insertSheet(SHEETS[k].name);if(sh.getLastRow()===0)sh.appendRow(SHEETS[k].headers);sh.setFrozenRows(1);});}
function getSpreadsheet_(){const p=PropertiesService.getScriptProperties();let id=p.getProperty('SPREADSHEET_ID');if(id)return SpreadsheetApp.openById(id);const created=SpreadsheetApp.create('빠른 이해도 투표 데이터');p.setProperty('SPREADSHEET_ID',created.getId());return created;}
function sheet_(k){ensureSetup_();return getSpreadsheet_().getSheetByName(SHEETS[k].name);}function getObjects_(k){return getObjectsWithRows_(k).map(function(x){return x.data;});}function getObjectsWithRows_(k){const sh=sheet_(k),last=sh.getLastRow();if(last<2)return[];return sh.getRange(2,1,last-1,SHEETS[k].headers.length).getValues().map(function(row,i){const d={};SHEETS[k].headers.forEach(function(h,j){d[h]=row[j];});return{data:d,row:i+2};});}
function deleteRows_(k,pred){const sh=sheet_(k),rows=getObjectsWithRows_(k).filter(function(x){return pred(x.data);}).map(function(x){return x.row;}).sort(function(a,b){return b-a;});rows.forEach(function(r){sh.deleteRow(r);});}
function uniqueCode_(){for(let i=0;i<30;i++){const c=randomDigits_(6);if(!findSession_(c))return c;}throw new Error('수업코드를 만들지 못했습니다.');}function randomDigits_(n){let s='';for(let i=0;i<n;i++)s+=secureRandomInt_(10);return s;}function clean_(v,n){return String(v||'').trim().replace(/\s+/g,' ').slice(0,n);}function hash_(v){return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,v));}function constantTimeEqual_(a,b){a=String(a||'');b=String(b||'');let x=a.length^b.length;for(let i=0;i<Math.max(a.length,b.length);i++)x|=(a.charCodeAt(i)||0)^(b.charCodeAt(i)||0);return x===0;}function withLock_(fn){const l=LockService.getScriptLock();l.waitLock(10000);try{return fn();}finally{l.releaseLock();}}function csv_(v){return'"'+String(sheetSafe_(v==null?'':String(v))).replace(/"/g,'""')+'"';}

// 시트 수식 주입 방어: 문자열이 = + - @ (또는 탭·줄바꿈)로 시작하면 앞에 '를 붙여 글자로 저장한다.
// 시트는 앞의 '를 값에 포함하지 않으므로 다시 읽을 때는 원래 문자열 그대로 돌아온다.
function sheetSafe_(value) {
  return typeof value === 'string' && /^[=+\-@\t\r\n]/.test(value) ? "'" + value : value;
}
function safeRow_(row) {
  return row.map(sheetSafe_);
}

// 시도 횟수 제한: 같은 범위(scope)에서 10분 동안 10번 틀리면 10분간 잠근다.
// Apps Script는 접속자 IP를 알 수 없어 범위 단위로 센다(관리자 PIN은 앱 전체, 교사 코드는 수업코드별).
var FAIL_LIMIT_ = 10;
var FAIL_WINDOW_SECONDS_ = 600;
function assertNotLocked_(scope) {
  var count = Number(CacheService.getScriptCache().get('fail_' + scope) || 0);
  if (count >= FAIL_LIMIT_) throw new Error('잘못된 시도가 많아 10분 동안 잠겼습니다. 잠시 후 다시 시도하세요.');
}
function recordFailure_(scope) {
  var cache = CacheService.getScriptCache(), key = 'fail_' + scope;
  cache.put(key, String(Number(cache.get(key) || 0) + 1), FAIL_WINDOW_SECONDS_);
}
function clearFailures_(scope) {
  CacheService.getScriptCache().remove('fail_' + scope);
}
// 예측하기 어려운 난수(Math.random 대신 UUID 기반)
function secureRandomInt_(max) {
  return parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 8), 16) % max;
}
