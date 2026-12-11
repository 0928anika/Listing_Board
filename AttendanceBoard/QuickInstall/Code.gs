// 첫 설치 시 Apps Script 편집기에서 이 함수를 실행합니다.
function setupAttendanceBoard() {
  return setupAttendanceBoard_();
}

const AB_ZONE='Asia/Seoul';
const AB_EVENT_FIELDS=['Event ID','Member ID','Work Day','Kind','Received ms','Confirmed ms'];
const AB_SCHEMAS={
  MEMBERS:['Member ID','Slot','Name','Workspace Email','Listing Worker','Role','Active','Listing Audience'],
  SETTINGS:['Key','Value','Notes'],
  SCHEDULE:['Work Day','Member ID','Start HH:mm','End HH:mm','Break minutes','Approved overtime minutes','Leave / status','Leave days','Notes'],
  AUDIT_LOG:['Correction ID','Event ID','Member ID','Work Day','Kind','Previous ms','Corrected ms','Changed ms','Admin','Reason']
};
function withWrite_(fn) {
  return gateLock_(fn);
}
function table_(book,name,headers) {
  let s=book.getSheetByName(name);
  if(!s) s=book.insertSheet(name);
  if(!s.getLastRow()) {
    if(s.getMaxColumns()<headers.length) s.insertColumnsAfter(s.getMaxColumns(),headers.length-s.getMaxColumns());
    s.getRange(1,1,1,headers.length).setValues([headers]).setBackground('#173f46').setFontColor('white').setFontWeight('bold');
    s.setFrozenRows(1);
  } else if(name==='MEMBERS' && s.getRange(1,1,1,7).getDisplayValues()[0].join('|')===headers.slice(0,7).join('|') &&
      (s.getMaxColumns()<8||s.getRange(1,8).getDisplayValues()[0][0]!==headers[7])){
    if(s.getMaxColumns()<8||s.getLastColumn()>=8)s.insertColumnsAfter(7,1);
    s.getRange(1,8).setValues([[headers[7]]]);
  } else if(!(name==='SCHEDULE' && legacySchedule_(s)) && s.getRange(1,1,1,headers.length).getDisplayValues()[0].join('|')!==headers.join('|')) throw Error(name+' 열 순서를 확인하세요.');
  return s;
}
function seed_(sheet,rows) {
  if(sheet.getLastRow()<2 && rows.length) sheet.getRange(2,1,rows.length,rows[0].length).setValues(rows);
}
function isListingBook_(book) {
  return !!book && !!(book.getSheetByName('WORK_SESSIONS') ||
    (book.getSheetByName('REQUESTS') && book.getSheetByName('CONFIG')));
}
function setupAttendanceBoard_() {
  ScriptApp.requireAllScopes(ScriptApp.AuthMode.FULL);
  const email=String(Session.getActiveUser().getEmail()||'').trim().toLowerCase();
  const effective=String(Session.getEffectiveUser().getEmail()||'').trim().toLowerCase();
  if(!email || !effective) throw Error('회사 계정 이메일을 확인할 수 없습니다. appsscript.json 적용과 이메일 권한 승인을 확인한 뒤 편집기에서 다시 실행하세요.');
  if(email!==effective) throw Error('로그인 계정과 실행 계정이 다릅니다. 설치할 회사 계정으로 Apps Script 편집기를 열어 실행하세요.');
  // Setup uses AB_BOOK for data. A spreadsheet-bound editor can run it too.
  if(typeof setWorkSessionState==='function' || isListingBook_(SpreadsheetApp.getActiveSpreadsheet()))
    throw Error('Listing Board 프로젝트가 감지되었습니다. Attendance용 프로젝트에서 실행하세요.');
  return withWrite_(function() {
    const p=PropertiesService.getScriptProperties();
    const id=p.getProperty('AB_BOOK');
    const book=id?SpreadsheetApp.openById(id):SpreadsheetApp.create('Attendance Board');
    if(id && isListingBook_(book)) throw Error('AB_BOOK이 Listing Board를 가리킵니다. 근태 파일 연결을 확인하세요.');
    if(!id)p.setProperty('AB_BOOK',book.getId());
    if(!p.getProperty('AB_DOMAIN'))p.setProperty('AB_DOMAIN',email.split('@')[1]);
    book.setSpreadsheetTimeZone(AB_ZONE);
    book.setSpreadsheetLocale('ko_KR');
    Object.entries(AB_SCHEMAS).forEach(([n,h])=>table_(book,n,h));
    const members=book.getSheetByName('MEMBERS');
    seed_(members,[['M001',1,'테스트 관리자',email,'테스트 관리자','ADMIN',true]]);
    const settings=book.getSheetByName('SETTINGS');
    settings.getRange('B:B').setNumberFormat('@');
    seed_(settings,[
      ['LISTING_URL','','작업 세션 중지에 사용하는 Listing 시트 또는 웹앱 URL'],
      ['DAY_CUTOFF_HOUR','0','서울 기준 근무일 경계 0~12시'],
      ['DEFAULT_DAYS','','예정 요일 ISO 1~7 쉼표 구분. 미설정 시 개별 일정만 사용'],
      ['DEFAULT_START','','HH:mm'],['DEFAULT_END','','HH:mm'],['DEFAULT_BREAK','','휴게 분. 미입력 시 인정시간 미확정'],
      ['EARLY_IN_MIN','','조기출근 기준 분'],['LATE_GRACE_MIN','','지각 유예 분'],['EARLY_OUT_MIN','','조기퇴근 유예 분'],['OVERTIME_MIN','','연장근무 표시 기준 분'],['MISSING_GRACE_MIN','','예정 시각 이후 누락 판정 유예 분']
    ]);
    book.getSheetByName('SCHEDULE').getRange('A:D').setNumberFormat('@');
    if(!p.getProperty('AB_MODE'))p.setProperty('AB_MODE','STANDALONE');
    if(p.getProperty('AB_MODE')==='SANDBOX')setupMockListing_(p);
    const highestSlot=Math.max(...roster_(book).map(m=>m.slot));
    const current=today_(Date.now(),settings_(book));
    monthSheet_(book,current,true,highestSlot);
    monthSheet_(book,new Date(Date.UTC(+current.slice(0,4),+current.slice(5,7),1)).toISOString().slice(0,10),true,highestSlot);
    if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='repairAttendance_')) ScriptApp.newTrigger('repairAttendance_').timeBased().everyMinutes(10).create();
    SpreadsheetApp.flush();
    console.log('근태 시트 '+book.getUrl());
  });
}
function setupMockListing_(p) {
  let mockId=p.getProperty('AB_SANDBOX_LISTING');
  if(!mockId){mockId=SpreadsheetApp.create('Listing · Attendance 연동 시험').getId();p.setProperty('AB_SANDBOX_LISTING',mockId);}
  const mock=SpreadsheetApp.openById(mockId);
  const conf=table_(mock,'CONFIG',['A','B','Worker']);
  if(conf.getLastRow()<2) seed_(conf,[['','','테스트 관리자']]);
  table_(mock,'WORK_SESSIONS',['Session ID','Worker','Request ID','Stage','Status','Started At','Ended At','Duration Minutes','Delta','Notes','Start VI','End VI','Delta VI']);
  rebuildGate_(mock);
  console.log('모의 Listing '+mock.getUrl());
}
function enableSessionSandbox_() {
  const ctx=context_(true),p=gateProps_();
  return withWrite_(function(){
    if(ctx.mode!=='STANDALONE')throw Error('독립 시간 기록 환경에서 실행하세요.');
    assertEmptyLedger_(ctx);
    setupMockListing_(p);
    p.setProperty('AB_MODE','SANDBOX');
  });
}
function assertEmptyLedger_(ctx) {
  if(ctx.book.getSheets().some(s=>/^EVENTS_/.test(s.getName())&&s.getLastRow()>1)||
     Object.keys(gateProps_().getProperties()).some(k=>k.startsWith('AB_IN_PENDING_')||k.startsWith('AB_OUT_PENDING_')))
    throw Error('모드 변경은 시험 기록이 없는 새 근태 프로젝트에서 진행하세요.');
}
function legacySchedule_(sheet) {
  const header=sheet.getRange(1,1,1,10).getDisplayValues()[0];
  return header[7]==='Planned location' && header.slice(0,7).concat(header.slice(8)).join('|')===AB_SCHEMAS.SCHEDULE.join('|');
}
function records_(book,name) {
  const s=book.getSheetByName(name);
  if(!s) throw Error(name+' 시트가 없습니다.');
  if(s.getLastRow()<2)return [];
  if(name==='SCHEDULE' && legacySchedule_(s)){
    const count=s.getLastRow()-1,head=s.getRange(2,1,count,7).getDisplayValues(),tail=s.getRange(2,9,count,2).getDisplayValues();
    return head.map((row,i)=>row.concat(tail[i]));
  }
  const range=s.getRange(2,1,s.getLastRow()-1,AB_SCHEMAS[name].length);
  return name==='AUDIT_LOG'?range.getValues():range.getDisplayValues();
}
function enabled_(v){return String(v).trim().toUpperCase()==='TRUE';}
function roster_(book,source) {
  const rows=(source||records_(book,'MEMBERS')).filter(r=>r.some(Boolean));
  const members=rows.map(r=>({id:String(r[0]||'').trim(),slot:Number(r[1]),name:String(r[2]||'').trim(),email:String(r[3]||'').trim().toLowerCase(),worker:String(r[4]||'').trim(),role:String(r[5]||'').trim(),active:enabled_(r[6]),reminderTarget:String(r[7]||'').trim()==='WORKER'}));
  for(const key of ['id','slot','email','worker']) {
    const keys=members.map(m=>m[key]);
    if(keys.some(k=>!k)||new Set(keys).size!==keys.length) throw Error('MEMBERS의 '+key+' 중복 또는 누락을 확인하세요.');
  }
  if(members.some(m=>!Number.isSafeInteger(m.slot)||m.slot<1||m.slot>1000||!m.name||!['ADMIN','WORKER'].includes(m.role))) throw Error('MEMBERS 형식을 확인하세요.');
  return members;
}
function settings_(book) { return Object.fromEntries(records_(book,'SETTINGS').map(r=>[r[0],r[1]])); }
function context_(admin) {
  const email=String(Session.getActiveUser().getEmail()||'').trim().toLowerCase();
  if(!email) throw Error('사내 Google 계정 식별이 필요합니다.');
  const p=PropertiesService.getScriptProperties().getProperties(), id=p.AB_BOOK;
  if(!id) throw Error('관리자가 초기화를 먼저 실행해야 합니다.');
  if(!p.AB_DOMAIN||email.split('@')[1]!==p.AB_DOMAIN)throw Error('사내 계정으로 접속하세요.');
  const values=Sheets.Spreadsheets.Values.batchGet(id,{ranges:['MEMBERS!A2:H','SETTINGS!A2:B'],valueRenderOption:'FORMATTED_VALUE'}).valueRanges;
  const book=SpreadsheetApp.openById(id), roster=roster_(book,values[0].values||[]), member=roster.find(m=>m.email===email&&m.active);
  if(!member || (admin&&member.role!=='ADMIN')) throw Error('이 화면의 접근 권한이 없습니다.');
  return {book:book,roster:roster,member:member,settings:Object.fromEntries((values[1].values||[]).map(r=>[r[0],r[1]||''])),mode:p.AB_MODE,paused:p.AB_PAUSED==='1'};
}
function connectListingCopy_(){
  const ctx=context_(true),p=PropertiesService.getScriptProperties();
  return withWrite_(function(){
    if(!['STANDALONE','SANDBOX'].includes(ctx.mode)||typeof ListingDev==='undefined'||!p.getProperty('LISTING_SHARED_KEY'))throw Error('ListingDev 개발 라이브러리와 연결 키를 설정하세요.');
    assertEmptyLedger_(ctx);
    if(p.getProperty('AB_USE_APPROVED')!=='YES')throw Error('직원 안내와 사내 승인 확인 후 AB_USE_APPROVED를 YES로 설정하세요.');
    ctx.roster.filter(m=>m.active).forEach(m=>ListingDev.attendanceSessionState(p.getProperty('LISTING_SHARED_KEY'),m.worker));
    p.setProperty('AB_MODE','LISTING');
  });
}
function pauseAttendanceWrites_(){context_(true);return withWrite_(()=>gateProps_().setProperty('AB_PAUSED','1'));}
function resumeAttendanceWrites_(){context_(true);return withWrite_(()=>gateProps_().deleteProperty('AB_PAUSED'));}
function today_(now,settings) {
  const h=Number(settings.DAY_CUTOFF_HOUR);
  if(!Number.isInteger(h)||h<0||h>12) throw Error('근무일 경계 설정을 확인하세요.');
  return Utilities.formatDate(new Date(now-h*3600000),AB_ZONE,'yyyy-MM-dd');
}
function dayEnd_(day,settings) { return Date.parse(day+'T00:00:00+09:00')+(24+Number(settings.DAY_CUTOFF_HOUR))*3600000; }
function validDay_(day) {
  return typeof day==='string' && /^\d{4}-\d{2}-\d{2}$/.test(day) && Number.isFinite(Date.parse(day)) && new Date(day).toISOString().slice(0,10)===day;
}
function monthSheet_(book,day,create,slot) {
  const name='EVENTS_'+day.slice(0,7).replace('-','');
  let s=book.getSheetByName(name);
  if(!s && create) s=table_(book,name,['IN','OUT'].flatMap(k=>AB_EVENT_FIELDS.map(f=>k+' '+f)));
  if(s && create && s.getMaxRows()<slot*31+1) s.insertRowsAfter(s.getMaxRows(),slot*31+1-s.getMaxRows());
  return s;
}
function doGet(e) {
  if(e?.parameter?.view==='listingProbe'||e?.parameter?.view==='listingClockIn')return listingReminderPage_(e.parameter);
  const view=e?.parameter?.view,page=view==='admin'?'Admin':view==='measure'?'Measure':'Worker';
  // Worker is a static shell. Its first RPC checks identity and returns only this member's record.
  if(page!=='Worker'){
    const ctx=context_(true);
    if(page==='Measure' && ctx.mode!=='SANDBOX') throw Error('측정기는 독립 개발 환경에서만 사용합니다.');
  }
  return HtmlService.createTemplate(AB_PAGES_[page]).evaluate().setTitle('Attendance Board').addMetaTag('viewport','width=device-width, initial-scale=1');
}
function part_(name){return AB_PAGES_[name];}


function gate_(ctx,op,...args) {
  const p=PropertiesService.getScriptProperties();
  if(ctx.mode==='SANDBOX') {
    const api={state:attendanceSessionState,reserve:attendanceReserveOut,ack:attendanceAck,pending:attendancePending};
    return api[op](p.getProperty('AB_SHARED_KEY'),...args);
  }
  if(ctx.mode!=='LISTING' || typeof ListingDev==='undefined') throw Error('Listing 개발 라이브러리 연결이 필요합니다.');
  const key=p.getProperty('LISTING_SHARED_KEY');
  if(op==='state') return ListingDev.attendanceSessionState(key,...args);
  if(op==='reserve') return ListingDev.attendanceReserveOut(key,...args);
  if(op==='ack') return ListingDev.attendanceAck(key,...args);
  return ListingDev.attendancePending(key);
}
function rowNum_(m,day){return 2+(m.slot-1)*31+Number(day.slice(-2))-1;}
function parseEvent_(row,m,day,kind) {
  if(!row[0]) {if(row.some(v=>v!==''))throw Error('불완전한 근태 행입니다.');return null;}
  if(row[1]!==m.id||row[2]!==day||row[3]!==kind||!Number(row[4])||!Number(row[5])) throw Error('근태 원본 키가 일치하지 않습니다.');
  return {id:String(row[0]),member:row[1],day:row[2],kind:row[3],received:Number(row[4]),confirmed:Number(row[5])};
}
function eventsAt_(ctx,day,create) {
  const m=ctx.member,s=monthSheet_(ctx.book,day,create,m.slot),pos=rowNum_(m,day);
  const stride=s?eventStride_(s):AB_EVENT_FIELDS.length;
  const row=s&&pos<=s.getMaxRows()?timeRows_(s,pos,1,stride)[0]:Array(12).fill('');
  return {s:s,pos:pos,stride:stride,IN:parseEvent_(row.slice(0,6),m,day,'IN'),OUT:parseEvent_(row.slice(6),m,day,'OUT')};
}
function eventStride_(sheet) {
  const headers=sheet.getRange(1,1,1,12).getDisplayValues()[0];
  const matches=(fields,kind)=>AB_EVENT_FIELDS.every((name,i)=>fields[i]===kind+' '+name);
  if(matches(headers,'IN')){
    if(matches(headers.slice(6),'OUT'))return 6;
    if(sheet.getMaxColumns()>=18&&matches(sheet.getRange(1,13,1,6).getDisplayValues()[0],'OUT'))return 12;
  }
  throw Error('근태 원본 열 순서를 확인하세요.');
}
function timeRows_(sheet,start,count,stride) {
  if(stride===6)return sheet.getRange(start,1,count,12).getValues();
  const ins=sheet.getRange(start,1,count,6).getValues(),outs=sheet.getRange(start,13,count,6).getValues();
  return ins.map((row,i)=>row.concat(outs[i]));
}
function writeEvent_(state,event) {
  const values=[event.id,event.member,event.day,event.kind,event.received,event.confirmed];
  const col=event.kind==='IN'?1:state.stride+1;
  const cells=values.map(v=>({userEnteredValue:typeof v==='number'?{numberValue:v}:{stringValue:v}}));
  Sheets.Spreadsheets.batchUpdate({requests:[{updateCells:{start:{sheetId:state.s.getSheetId(),rowIndex:state.pos-1,columnIndex:col-1},rows:[{values:cells}],fields:'userEnteredValue'}}]},state.s.getParent().getId());
  return parseEvent_(values,{id:event.member},event.day,event.kind);
}
function listingView_(ctx) {
  if(ctx.mode==='STANDALONE')return 'UNLINKED';
  try {const s=gate_(ctx,'state',ctx.member.worker);return s.active?'ACTIVE':'IDLE';}
  catch(e){return 'UNKNOWN';}
}
function workerState(){
  const ctx=context_(false),now=Date.now(),day=today_(now,ctx.settings),s=eventsAt_(ctx,day,false);
  const target=ctx.settings.LISTING_URL||'';
  const listingUrl=/^https:\/\/(docs\.google\.com\/spreadsheets\/d\/|script\.google\.com\/macros\/s\/)/.test(target)?target:'';
  return {name:ctx.member.name,day:day,now:now,paused:ctx.paused,until:dayEnd_(day,ctx.settings),IN:s.IN,OUT:s.OUT,listing:ctx.mode==='STANDALONE'?'UNLINKED':s.IN&&!s.OUT?listingView_(ctx):'IDLE',listingUrl:listingUrl};
}
function punchId_(id,day,kind) {
  return typeof id==='string' && id.startsWith(day+'/'+kind+'/') && /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(id.slice((day+'/'+kind+'/').length));
}
function savePunch(p) { const received=Date.now();return savePunch_(context_(false),p,received); }
function savePunch_(ctx,p,received) {
  if(!p||!validDay_(p.day)||!['IN','OUT'].includes(p.kind)||!punchId_(p.id,p.day,p.kind)) throw Error('잘못된 근태 요청입니다.');
  return withWrite_(function(){
    if(gateProps_().getProperty('AB_PAUSED')==='1')return {ok:false,reason:'PAUSED'};
    const currentDay=today_(received,ctx.settings);
    if(p.day!==currentDay) return {ok:false,reason:'DAY_CHANGED'};
    const state=eventsAt_(ctx,p.day,true),existing=state[p.kind];
    if(existing) return {ok:true,event:existing,own:existing.id===p.id};
    if(p.kind==='OUT' && !state.IN) return {ok:false,reason:'NO_IN'};
    if(state.OUT || (state.IN && received<state.IN.received)) return {ok:false,reason:'CONFLICT'};
    let event={id:p.id,member:ctx.member.id,book:ctx.book.getId(),day:p.day,kind:p.kind,received:received,confirmed:Date.now()};
    const local=p.kind==='IN'||ctx.mode==='STANDALONE';
    const pendingKey='AB_'+p.kind+'_PENDING_'+ctx.book.getId()+'_'+p.day+'_'+ctx.member.id;
    if(local){
      const props=PropertiesService.getScriptProperties(),previous=props.getProperty(pendingKey);
      if(previous) event=JSON.parse(previous);
      else props.setProperty(pendingKey,JSON.stringify(event));
    }else{
      const res=gate_(ctx,'reserve',ctx.member.worker,event,dayEnd_(p.day,ctx.settings));
      if(res.active)return {ok:false,reason:'ACTIVE'};
      event=res.event;
    }
    const persisted=writeEvent_(state,event);
    if(local) {try{PropertiesService.getScriptProperties().deleteProperty(pendingKey);}catch(e){/* Reconciled by the timer. */}}
    return {ok:true,event:persisted,own:persisted.id===p.id};
  });
}
function punchStatus(day,kind,id) {
  if(!validDay_(day)||!['IN','OUT'].includes(kind)||!punchId_(id,day,kind)) throw Error('조회 키가 잘못되었습니다.');
  const ctx=context_(false),event=eventsAt_(ctx,day,false)[kind];
  return {ok:!!event,event:event,own:!!event&&event.id===id};
}
function repairAttendance_(){
  const p=PropertiesService.getScriptProperties(),book=SpreadsheetApp.openById(p.getProperty('AB_BOOK'));
  const ctx={book:book,mode:p.getProperty('AB_MODE'),roster:roster_(book)};
  const trial=ctx.mode==='SANDBOX'?JSON.parse(p.getProperty('AB_BENCH')||'null'):null;
  function target(e){
    if(trial&&e.book===trial.book){
      const slot=Number(e.member.replace('BENCH-',''));
      if(!Number.isInteger(slot)||slot<1||slot>trial.count)throw Error('측정 슬롯 확인 필요');
      return {book:SpreadsheetApp.openById(trial.book),member:benchMember_(slot)};
    }
    if(e.book!==book.getId())throw Error('복구 파일 확인 필요');
    return {book:book,member:ctx.roster.find(m=>m.id===e.member)};
  }
  for(const key of Object.keys(p.getProperties()).filter(k=>k.startsWith('AB_IN_PENDING_')||k.startsWith('AB_OUT_PENDING_'))){
    withWrite_(function(){
      const raw=p.getProperty(key);if(!raw)return;
      const e=JSON.parse(raw),dest=target(e),member=dest.member;
      if(!member||!['IN','OUT'].includes(e.kind))throw Error('시간 기록 복구 대상을 확인하세요.');
      const s=eventsAt_(dest,e.day,true);
      if((s[e.kind]&&s[e.kind].id!==e.id)||(e.kind==='OUT'&&!s.IN))throw Error('근태 복구 원본 대조가 필요합니다.');
      if(!s[e.kind])writeEvent_(s,e);
      p.deleteProperty(key);
    });
  }
  if(ctx.mode==='STANDALONE')return;
  for(const item of gate_(ctx,'pending')){
    withWrite_(function(){
      const e=item.receipt.event,dest=target(e),m=dest.member;
      if(!m||m.worker!==item.worker)throw Error('복구 대상 회원 매핑을 확인하세요.');
      const s=eventsAt_(dest,e.day,true);
      if(!s.IN || (s.OUT && s.OUT.id!==e.id))throw Error('퇴근 복구 시 원본 대조가 필요합니다.');
      if(!s.OUT) writeEvent_(s,e);
      gate_(ctx,'ack',m.worker,e.id);
    });
  }
}


// Also installed in the Listing development copy. Library calls execute here, under its ScriptLock.
function gateProps_() { return PropertiesService.getScriptProperties(); }
let gateLockDepth_ = 0;
function gateLock_(fn) {
  if(gateLockDepth_) return fn();
  const lock = LockService.getScriptLock(), nested = lock.hasLock();
  if (!nested) lock.waitLock(15000);
  gateLockDepth_++;
  try { return fn(); } finally { gateLockDepth_--; if (!nested) lock.releaseLock(); }
}
function gateConfig_(token) {
  const props = gateProps_(), key = props.getProperty('AB_SHARED_KEY');
  if (!key || typeof token !== 'string' || key !== token) throw Error('Listing 연동 권한을 확인하세요.');
  const raw = props.getProperty('AB_INDEX');
  if (!raw) throw Error('Listing 인덱스 초기화가 필요합니다.');
  return JSON.parse(raw);
}
function gateState_(cfg, worker) {
  const pos = cfg.slots['@' + worker];
  if (!pos) throw Error('Listing 작업자 매핑을 확인하세요.');
  const row = SpreadsheetApp.openById(cfg.book).getSheetByName('AB_ACTIVE').getRange(pos,1,1,2).getDisplayValues()[0];
  if (row[0] !== worker) throw Error('Listing 인덱스를 점검하세요.');
  return {active:!!row[1], session:row[1]};
}
function attendanceSessionState(token, worker) {
  return gateState_(gateConfig_(token), worker);
}
function gateReceiptKey_(worker) { return 'AB_LAST_OUT_' + worker; }
function gateReceipt_(worker) {
  const raw = gateProps_().getProperty(gateReceiptKey_(worker));
  return raw ? JSON.parse(raw) : null;
}
function attendanceReserveOut(token, worker, event, until) {
  return gateLock_(function() {
    const cfg = gateConfig_(token);
    const previous = gateReceipt_(worker);
    if (previous && (previous.event.day === event.day || previous.pending)) {
      if (previous.event.member !== event.member || previous.event.book !== event.book || previous.event.day !== event.day) throw Error('이전 퇴근 원본을 먼저 복구하세요.');
      return {event:previous.event};
    }
    if (gateState_(cfg,worker).active) return {active:true};
    event.confirmed = Date.now();
    if (event.confirmed >= until) throw Error('근무일이 변경되었습니다. 화면을 다시 열어 주세요.');
    gateProps_().setProperty(gateReceiptKey_(worker),JSON.stringify({event:event,until:until,pending:true}));
    return {event:event};
  });
}
function attendancePending(token) {
  gateConfig_(token);
  const props = gateProps_().getProperties();
  return Object.keys(props).filter(k=>k.indexOf('AB_LAST_OUT_')===0).map(k=>({
    worker:k.slice('AB_LAST_OUT_'.length), receipt:JSON.parse(props[k])
  })).filter(x=>x.receipt.pending);
}
function attendanceAck(token,worker,id) {
  gateConfig_(token);
  return gateLock_(function() {
    const r = gateReceipt_(worker);
    if (r && r.event.id===id && r.pending) {
      r.pending=false;
      gateProps_().setProperty(gateReceiptKey_(worker),JSON.stringify(r));
    }
  });
}
// Run from the editor of the B008 copy after CONFIG and WORK_SESSIONS have been created.
function initializeAttendanceBridge_() {
  const book=SpreadsheetApp.getActiveSpreadsheet();
  if (!book) throw Error('Listing 개발 시트에 연결된 편집기에서 실행하세요.');
  return gateLock_(()=>{
    if(!book.getSheetByName('WORK_SESSIONS')&&typeof ensureWorkSessionsSheet_==='function')ensureWorkSessionsSheet_();
    return rebuildGate_(book);
  });
}
function rebuildGate_(book) {
  const props=gateProps_(), config=book.getSheetByName('CONFIG'), sessions=book.getSheetByName('WORK_SESSIONS');
  props.deleteProperty('AB_INDEX');
  props.setProperty('AB_GATE_ENABLED','1');
  if (!config || !sessions || sessions.getRange(1,1,1,5).getDisplayValues()[0].join('|')!=='Session ID|Worker|Request ID|Stage|Status') throw Error('Listing 스키마를 확인하세요.');
  const source=config.getLastRow()>1?config.getRange(2,3,config.getLastRow()-1,1).getDisplayValues().flat():[];
  const names=[...new Set(source.map(s=>s.trim()).filter(Boolean))].sort();
  if (!names.length) throw Error('CONFIG C열에 작업자를 먼저 등록하세요.');
  const active=new Map();
  const rows=sessions.getLastRow()>1?sessions.getRange(2,1,sessions.getLastRow()-1,7).getValues():[];
  for (const r of rows) {
    if (!r.some(v=>v!=='')) continue;
    if (!r[0] || !r[1] || !['ACTIVE','PAUSED'].includes(r[4]) || (r[4]==='ACTIVE' && (!r[5]||r[6])) || (r[4]==='PAUSED'&&!r[6])) throw Error('불완전한 세션 원본을 점검하세요.');
    if (r[4]==='ACTIVE') {
      if (active.has(r[1]) || !names.includes(r[1])) throw Error('중복 또는 매핑되지 않은 활성 세션입니다.');
      active.set(r[1],r[0]);
    }
  }
  const sh=book.getSheetByName('AB_ACTIVE')||book.insertSheet('AB_ACTIVE'),slots={};
  // Disable use of the previous index if rebuilding is interrupted.
  const data=[['Listing Worker','Active Session ID']];
  names.forEach((name,i)=>{slots['@'+name]=i+2; data.push([name,active.get(name)||'']);});
  sh.getRange(1,1,data.length,2).setValues(data);
  SpreadsheetApp.flush();
  if (!props.getProperty('AB_SHARED_KEY')) props.setProperty('AB_SHARED_KEY',Utilities.getUuid()+Utilities.getUuid());
  props.setProperty('AB_INDEX',JSON.stringify({book:book.getId(),sheet:sh.getSheetId(),slots:slots}));
}
// Called inside the existing session commit lock. Append the index edits to the SAME Sheets batch.
function gateSessionRequests_(bookId,changes,newRow) {
  const props=gateProps_(), raw=props.getProperty('AB_INDEX');
  if (!raw) {
    if (props.getProperty('AB_GATE_ENABLED')) throw Error('Listing 근태 인덱스 복구가 필요합니다.');
    return [];
  }
  const cfg=JSON.parse(raw);
  if (cfg.book!==bookId) throw Error('Listing 개발 파일 연결을 확인하세요.');
  const updates=new Map(),closing=new Map();
  for (const c of changes) if(c.record[4]==='ACTIVE' && c.next[4]==='PAUSED') {
    if(closing.has(c.record[1])) throw Error('활성 세션 중복을 먼저 점검하세요.');
    closing.set(c.record[1],String(c.record[0]));updates.set(c.record[1],'');
  }
  if(newRow && newRow[4]==='ACTIVE') {
    const worker=newRow[1], receipt=gateReceipt_(worker);
    if(receipt && Date.now()<receipt.until) throw Error('해당 근무일 퇴근이 이미 확정되었습니다.');
    updates.set(worker,newRow[0]);
  }
  if(!updates.size)return [];
  const workers=Array.from(updates.keys()),ranges=workers.map(worker=>{
    const n=cfg.slots['@'+worker];if(!n)throw Error('새 Listing 작업자는 인덱스를 갱신한 후 시작하세요.');
    return 'AB_ACTIVE!A'+n+':B'+n;
  });
  const current=Sheets.Spreadsheets.Values.batchGet(bookId,{ranges:ranges}).valueRanges;
  workers.forEach((worker,i)=>{
    const row=current[i]?.values?.[0]||[];
    if(row[0]!==worker || (row[1]||'')!==(closing.get(worker)||''))throw Error('세션 원본과 인덱스가 다릅니다. 재구축이 필요합니다.');
  });
  return Array.from(updates,([worker,id])=>{
    const pos=cfg.slots['@'+worker];
    if(!pos) throw Error('새 Listing 작업자는 인덱스를 갱신한 후 시작하세요.');
    return {updateCells:{start:{sheetId:cfg.sheet,rowIndex:pos-1,columnIndex:1},
      rows:[{values:[id?{userEnteredValue:{stringValue:id}}:{}]}],fields:'userEnteredValue'}};
  });
}


// Everything that reads the private roster or ledger runs in the Attendance project.
function reminderConfig_() {
  const p=PropertiesService.getScriptProperties();
  if(p.getProperty('REMINDER_ENABLED')!=='YES')return null;
  return {board:p.getProperty('REMINDER_LISTING_ID'),key:p.getProperty('REMINDER_BRIDGE_KEY'),
    book:p.getProperty('AB_BOOK'),url:p.getProperty('REMINDER_WEB_URL')};
}
function reminderTag_(email) {
  email=String(email||'').trim().toLowerCase();
  return email?Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,email)).slice(0,32):'';
}
function reminderMembers_(book) {
  if(!reminderAudienceConfigured_(book))return [];
  const domain=PropertiesService.getScriptProperties().getProperty('AB_DOMAIN');
  return roster_(book).filter(m=>m.active&&m.reminderTarget&&domain&&m.email.split('@')[1]===domain);
}
function reminderAudienceConfigured_(book) {
  const sheet=book.getSheetByName('MEMBERS');
  return sheet&&sheet.getMaxColumns()>=8&&sheet.getRange(1,8).getDisplayValues()[0][0]==='Listing Audience';
}
function publishReminderMembers_(cfg,book) {
  const tags=reminderMembers_(book).map(m=>reminderTag_(m.email));
  ListingDev.publishReminderDirectory(cfg.key,cfg.board,tags,cfg.url);
  CacheService.getScriptCache().put('clockin.published','1',600);
}
function installAttendanceReminder() {
  const ctx=context_(true),p=PropertiesService.getScriptProperties();
  if(ctx.member.email!==String(Session.getEffectiveUser().getEmail()).trim().toLowerCase())throw Error('관리자 편집기에서 실행하세요.');
  const cfg={board:p.getProperty('REMINDER_LISTING_ID'),key:p.getProperty('REMINDER_BRIDGE_KEY'),url:p.getProperty('REMINDER_WEB_URL')};
  if(!reminderAudienceConfigured_(ctx.book))throw Error('setupAttendanceBoard를 실행하고 MEMBERS의 Listing Audience 열을 확인하세요.');
  if(!cfg.board||cfg.board===ctx.book.getId()||!cfg.key||!cfg.url||typeof ListingDev==='undefined')throw Error('ListingDev와 REMINDER_LISTING_ID, REMINDER_BRIDGE_KEY, REMINDER_WEB_URL 설정을 확인하세요.');
  publishReminderMembers_(cfg,ctx.book);
  const triggers=ScriptApp.getProjectTriggers();
  function install(name,id,build){
    if(!triggers.some(t=>t.getHandlerFunction()===name&&(!id||t.getTriggerSourceId()===id)))build(ScriptApp.newTrigger(name)).create();
  }
  install('attendanceReminderOpened_',cfg.board,t=>t.forSpreadsheet(cfg.board).onOpen());
  install('attendanceReminderEdited_',ctx.book.getId(),t=>t.forSpreadsheet(ctx.book.getId()).onEdit());
  install('attendanceReminderTick_','',t=>t.timeBased().everyMinutes(1));
  p.setProperty('REMINDER_ENABLED','YES');
  attendanceReminderTick_();
}
function attendanceReminderEdited_(e) {
  const cfg=reminderConfig_();
  if(cfg&&e?.source?.getId()===cfg.book&&e.range.getSheet().getName()==='MEMBERS')
    publishReminderMembers_(cfg,SpreadsheetApp.openById(cfg.book));
}
function liveReminder_(book,member,settings,now) {
  const day=today_(now,settings),until=dayEnd_(day,settings),p=PropertiesService.getScriptProperties();
  if(!member||p.getProperty('AB_PAUSED')==='1'||p.getProperty('AB_IN_PENDING_'+book.getId()+'_'+day+'_'+member.id))return null;
  const sheet=monthSheet_(book,day,false,member.slot),pos=rowNum_(member,day);
  if(sheet){
    const header=sheet.getRange(1,1,1,6).getDisplayValues()[0];
    if(!AB_EVENT_FIELDS.every((f,i)=>header[i]==='IN '+f))return null;
    if(pos<=sheet.getMaxRows()&&parseEvent_(sheet.getRange(pos,1,1,6).getValues()[0],member,day,'IN'))return {state:'IN',day:day,until:until};
  }
  return {state:'MISSING',day:day,until:until};
}
function answerClockIn_(cfg,book,members,settings,tag,ticket) {
  const member=members.find(m=>reminderTag_(m.email)===tag);
  const check=member&&liveReminder_(book,member,settings,Date.now());
  if(check?.state==='MISSING'){
    CacheService.getScriptCache().put('clockin.form.'+ticket,JSON.stringify({tag:tag,member:member.id,day:check.day,board:cfg.board}),180);
  }
  ListingDev.answerReminderRequest(cfg.key,cfg.board,tag,ticket,check?.state||'SKIP',check?.until||0);
}
function checkOpeningAccount_(cfg,email,expectedTicket,waitForListing) {
  const tag=reminderTag_(email);
  if(!tag)return;
  let request;
  // The two open triggers may arrive in either order. The menu is already independent.
  for(const delay of (waitForListing?[0,350,750,1500,2400]:[0])){
    if(delay)Utilities.sleep(delay);
    request=ListingDev.readReminderRequest(cfg.key,cfg.board,tag);
    if(!request)return;
    if(request.ticket)break;
  }
  if(!request.ticket||(expectedTicket&&request.ticket!==expectedTicket))return;
  const book=SpreadsheetApp.openById(cfg.book);
  answerClockIn_(cfg,book,reminderMembers_(book),settings_(book),tag,request.ticket);
}
function attendanceReminderOpened_(e) {
  try{
    const cfg=reminderConfig_();
    if(!cfg||!e?.triggerUid||!e.user||e.source.getId()!==cfg.board)return;
    checkOpeningAccount_(cfg,e.user.getEmail(),'',true);
  }catch(err){/* No positive answer means no prompt. */}
}
function attendanceReminderTick_() {
  const cfg=reminderConfig_();
  if(!cfg)return;
  // No ledger access on an idle tick. The timer also serves sidebar checks when
  // the domain web app cannot receive the browser's background request.
  if(!CacheService.getScriptCache().get('clockin.published'))publishReminderMembers_(cfg,SpreadsheetApp.openById(cfg.book));
  const pending=ListingDev.outstandingReminderRequests(cfg.key,cfg.board);
  if(!pending.length)return;
  const book=SpreadsheetApp.openById(cfg.book),members=reminderMembers_(book),settings=settings_(book);
  pending.forEach(r=>{
    try{answerClockIn_(cfg,book,members,settings,r.tag,r.ticket);}catch(err){/* A damaged row cannot affect other workers. */}
  });
}
function reminderForm_(ticket) {
  if(!/^[0-9a-f-]{36}$/i.test(ticket||''))return null;
  const form=JSON.parse(CacheService.getScriptCache().get('clockin.form.'+ticket)||'null');
  const cfg=reminderConfig_();
  if(!form||!cfg||form.board!==cfg.board||reminderTag_(Session.getActiveUser().getEmail())!==form.tag)return null;
  const ctx=context_(false);
  if(!ctx.member.reminderTarget||!reminderAudienceConfigured_(ctx.book)||ctx.member.id!==form.member||today_(Date.now(),ctx.settings)!==form.day)return null;
  return {ctx:ctx,day:form.day};
}
function submitListingClockIn(ticket) {
  const received=Date.now(),form=reminderForm_(ticket);
  if(!form)return '확인 시간이 지났습니다. 내 작업함을 다시 열어 주세요.';
  const result=savePunch_(form.ctx,{day:form.day,kind:'IN',id:form.day+'/IN/'+ticket},received);
  if(!result.ok)return '지금은 출근을 기록할 수 없습니다. Attendance Board에서 확인해 주세요.';
  return result.own?'출근을 기록했습니다.':'이미 출근이 기록되어 있습니다.';
}
function listingReminderPage_(params) {
  try{
    const cfg=reminderConfig_(),ticket=String(params.ticket||'');
    if(cfg&&/^[0-9a-f-]{36}$/i.test(ticket)){
      if(params.view==='listingProbe'){
        checkOpeningAccount_(cfg,Session.getActiveUser().getEmail(),ticket,false);
      }else{
        const form=reminderForm_(ticket);
        if(form){
          const page='ListingClockIn',template=HtmlService.createTemplate(AB_PAGES_[page]);
          template.ticket=ticket;template.name=form.ctx.member.name;template.day=form.day;
          template.missing=liveReminder_(form.ctx.book,form.ctx.member,form.ctx.settings,Date.now())?.state==='MISSING';
          return template.evaluate().setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
        }
      }
    }
  }catch(err){/* Fail silently for a background probe. */}
  return HtmlService.createHtmlOutput(params.view==='listingProbe'?'':'현재 표시할 출근 요청이 없습니다.');
}


function sandboxAdmin_(){
  const ctx=context_(true);
  if(ctx.mode!=='SANDBOX')throw Error('모의 Listing 개발 환경에서만 실행합니다.');
  return ctx;
}
function sandboxSession(action) {
  const ctx=sandboxAdmin_(),worker=ctx.member.worker;
  if(!['START','PAUSE'].includes(action))throw Error('잘못된 동작입니다.');
  return gateLock_(function(){
    const cfg=gateConfig_(gateProps_().getProperty('AB_SHARED_KEY')),book=SpreadsheetApp.openById(cfg.book),sheet=book.getSheetByName('WORK_SESSIONS');
    const state=gateState_(cfg,worker);
    if((action==='START')===state.active)return state.active?'ACTIVE':'IDLE';
    let writes,index,now=Date.now();
    if(action==='START'){
      const id=Utilities.getUuid(),row=[id,worker,'LAB','TEST','ACTIVE',new Date(now).toISOString()];
      index=gateSessionRequests_(cfg.book,[],row);
      writes={appendCells:{sheetId:sheet.getSheetId(),rows:[{values:row.map(v=>({userEnteredValue:{stringValue:v}}))}],fields:'userEnteredValue'}};
    }else{
      const cell=sheet.getRange('A:A').createTextFinder(state.session).matchEntireCell(true).findNext();
      if(!cell)throw Error('활성 세션 원본을 확인하세요.');
      const r=sheet.getRange(cell.getRow(),1,1,7).getValues()[0],next=r.slice();next[4]='PAUSED';next[6]=new Date(now).toISOString();
      index=gateSessionRequests_(cfg.book,[{record:r,next:next}],null);
      writes={updateCells:{start:{sheetId:sheet.getSheetId(),rowIndex:cell.getRow()-1,columnIndex:4},rows:[{values:next.slice(4,7).map(v=>({userEnteredValue:{stringValue:String(v)}}))}],fields:'userEnteredValue'}};
    }
    Sheets.Spreadsheets.batchUpdate({requests:[writes,...index]},cfg.book);
    return action==='START'?'ACTIVE':'IDLE';
  });
}
function benchMember_(slot){return {id:'BENCH-'+slot,slot:slot,worker:'AB 모의 측정 '+slot,name:'합성 '+slot};}
function prepareMeasurement(count){
  const ctx=sandboxAdmin_();
  if(!Number.isInteger(count)||count<2||count>80||count%2)throw Error('2~80 사이의 짝수 슬롯이 필요합니다.');
  return withWrite_(function(){
    const props=gateProps_(),mock=SpreadsheetApp.openById(props.getProperty('AB_SANDBOX_LISTING')),conf=mock.getSheetByName('CONFIG');
    const old=JSON.parse(props.getProperty('AB_BENCH')||'null');
    if(old && !old.finished && Date.now()-old.start<600000)throw Error('진행 중인 회차가 있습니다. 10분 후 재시작할 수 있습니다.');
    const real=ctx.roster;
    if(real.some(m=>m.worker.startsWith('AB 모의 측정 ')||m.id.startsWith('BENCH-')))throw Error('측정용 예약 이름이 MEMBERS에 있습니다.');
    const existing=conf.getRange(2,3,Math.max(1,conf.getLastRow()-1),1).getDisplayValues().flat();
    const add=[];
    for(let i=1;i<=count;i++){
      const m=benchMember_(i),previous=gateReceipt_(m.worker);
      if(previous){
        if(!old||!previous.event.member.startsWith('BENCH-')||previous.event.book!==old.book)throw Error('이전 측정 원본을 확인하세요.');
        const hist=eventsAt_({book:SpreadsheetApp.openById(old.book),member:m},previous.event.day,false);
        if(hist.OUT?.id!==previous.event.id)throw Error('측정 기록 복구 후 다시 실행하세요.');
        props.deleteProperty(gateReceiptKey_(m.worker));
      }
      if(!existing.includes(m.worker))add.push([m.worker]);
    }
    if(add.length)conf.getRange(conf.getLastRow()+1,3,add.length,1).setValues(add);
    // Receipts from a larger preceding run must not follow this smaller run.
    if(old)for(let i=count+1;i<=old.count;i++){
      const m=benchMember_(i),r=gateReceipt_(m.worker);
      if(r&&r.event.book===old.book&&eventsAt_({book:SpreadsheetApp.openById(old.book),member:m},r.event.day,false).OUT?.id===r.event.id)props.deleteProperty(gateReceiptKey_(m.worker));
    }
    rebuildGate_(mock);
    const book=SpreadsheetApp.create('Attendance · 합성 성능측정 '+new Date().toISOString());
    book.setSpreadsheetLocale('ko_KR');book.setSpreadsheetTimeZone(AB_ZONE);
    const day=today_(Date.now(),ctx.settings);
    monthSheet_(book,day,true,count);
    const run={id:Utilities.getUuid(),book:book.getId(),count:count,day:day,start:Date.now(),finished:false};
    props.setProperty('AB_BENCH',JSON.stringify(run));return {id:run.id,day:day,count:count};
  });
}
function benchContext_(runId,slot) {
  const ctx=sandboxAdmin_(),run=JSON.parse(gateProps_().getProperty('AB_BENCH')||'null');
  if(!run||run.id!==runId||run.finished||!Number.isInteger(slot)||slot<1||slot>run.count)throw Error('측정 회차를 확인하세요.');
  return Object.assign({},ctx,{book:SpreadsheetApp.openById(run.book),member:benchMember_(slot)});
}
function measurePunch(run,slot,p) {
  const t=Date.now(),ctx=benchContext_(run,slot),res=savePunch_(ctx,p,t);
  res.serverMs=Date.now()-t;return res;
}
function finishMeasurement(runId) {
  sandboxAdmin_();return withWrite_(function(){const p=gateProps_(),r=JSON.parse(p.getProperty('AB_BENCH'));
    if(r.id!==runId)throw Error('회차가 변경되었습니다.');r.finished=true;p.setProperty('AB_BENCH',JSON.stringify(r));return true;});
}


function numberOrNull_(v) {
  if(v===undefined||String(v).trim()==='')return null;
  const n=Number(v);return Number.isFinite(n)&&n>=0?n:null;
}
function minutes_(hh) {
  if(!/^([01]\d|2[0-3]):[0-5]\d$/.test(hh||''))return null;
  return Number(hh.slice(0,2))*60+Number(hh.slice(3));
}
function monthlyReport(month) {
  const ctx=context_(true);
  if(typeof month!=='string'||!/^20\d{2}-(0[1-9]|1[0-2])$/.test(month))throw Error('조회 월을 확인하세요.');
  const now=Date.now(),days=new Date(Date.UTC(+month.slice(0,4),+month.slice(5),0)).getUTCDate();
  const sheet=monthSheet_(ctx.book,month+'-01',false,1),last=sheet?sheet.getLastRow():1;
  const data=last>1?timeRows_(sheet,2,last-1,eventStride_(sheet)):[];
  const schedules=new Map(),fixes=new Map();
  for(const r of records_(ctx.book,'SCHEDULE').filter(r=>r[0].startsWith(month+'-'))){
    const key=r[0]+'/'+r[1];
    if(schedules.has(key))throw Error('SCHEDULE에 같은 근무일·회원이 중복되어 있습니다.');
    schedules.set(key,r);
  }
  for(const r of records_(ctx.book,'AUDIT_LOG').filter(r=>r[3].startsWith(month+'-')))fixes.set(r[1],{time:Number(r[6]),reason:r[9]});
  const roster=ctx.roster.filter(m=>m.active||data.slice((m.slot-1)*31,m.slot*31).some(r=>r[0]||r[6])||Array.from(schedules.values()).some(r=>r[1]===m.id));
  return {month:month,days:days,today:today_(now,ctx.settings),members:roster.map(m=>({id:m.id,name:m.name})),
    rows:roster.flatMap(m=>Array.from({length:days},(_,index)=>{
      const day=month+'-'+String(index+1).padStart(2,'0'),raw=data[rowNum_(m,day)-2]||Array(12).fill('');
      const read=(kind,start)=>{
        const e=parseEvent_(raw.slice(start,start+6),m,day,kind);
        if(!e)return null;
        const f=fixes.get(e.id);return {id:e.id,t:f?f.time:e.received,original:e.received,reason:f?f.reason:''};
      };
      return reportDay_(m,day,read('IN',0),read('OUT',6),schedules.get(day+'/'+m.id),ctx.settings,now);
    }))};
}
function reportDay_(m,day,arrive,leave,s,settings,now) {
  const weekday=(new Date(day+'T12:00:00Z').getUTCDay()||7);
  const normal=m.active&&String(settings.DEFAULT_DAYS||'').split(',').map(x=>x.trim()).includes(String(weekday));
  const absence=s?s[6]:'',off=['휴무','휴가'].includes(absence);
  const scheduled=!!(s||normal)&&!off;
  const start=minutes_(s&&s[2]||settings.DEFAULT_START),end=minutes_(s&&s[3]||settings.DEFAULT_END);
  const midnight=Date.parse(day+'T00:00:00+09:00');
  const from=start===null?null:midnight+start*60000+(start<Number(settings.DAY_CUTOFF_HOUR)*60?86400000:0);
  const to=from===null||end===null?null:from+((end-start+1440)%1440)*60000;
  const breakMin=numberOrNull_(s&&s[4]!==''?s[4]:settings.DEFAULT_BREAK),approved=numberOrNull_(s?s[5]:'')||0;
  const grace=numberOrNull_(settings.MISSING_GRACE_MIN);
  let inStamp=arrive?'출근':'—',outStamp=leave?'퇴근':arrive?'근무 중':'—';
  const delta=(a,b)=>(a-b)/60000;
  const early=numberOrNull_(settings.EARLY_IN_MIN),late=numberOrNull_(settings.LATE_GRACE_MIN),short=numberOrNull_(settings.EARLY_OUT_MIN),over=numberOrNull_(settings.OVERTIME_MIN);
  if(scheduled&&from!==null&&arrive){
    if(late!==null&&delta(arrive.t,from)>late)inStamp='지각';
    else if(early!==null&&arrive.t<from&&delta(from,arrive.t)>=early)inStamp='조기출근';
    else if(early!==null&&late!==null)inStamp='정상출근';
  }
  if(scheduled&&to!==null&&leave){
    if(short!==null&&delta(to,leave.t)>short)outStamp='조기퇴근';
    else if(over!==null&&leave.t>to&&delta(leave.t,to)>=over)outStamp='연장근무';
    else if(short!==null&&over!==null)outStamp='정상퇴근';
  }
  const missingIn=scheduled&&!arrive&&from!==null&&grace!==null&&now>from+grace*60000;
  const missingOut=scheduled&&!leave&&to!==null&&grace!==null&&now>to+grace*60000;
  if(missingIn)inStamp='출근 미기록';if(missingOut)outStamp='퇴근 미기록';
  const elapsed=arrive?Math.max(0,Math.floor(delta(leave?leave.t:Math.min(now,dayEnd_(day,settings)),arrive.t))):null;
  let credit=null,extra=null;
  if(scheduled&&arrive&&leave&&from!==null&&to!==null&&breakMin!==null&&leave.t>=arrive.t){
    const overlap=Math.max(0,Math.floor(delta(Math.min(leave.t,to),Math.max(arrive.t,from))));
    extra=Math.min(approved,Math.max(0,elapsed-overlap));
    credit=Math.max(0,overlap-breakMin)+extra;
  }
  const notes=[absence,s&&s[8],arrive?.reason||leave?.reason?'관리자 정정':'',missingIn||missingOut?'기록 확인 필요':''].filter(Boolean);
  return {member:m.id,day:day,scheduled:scheduled,scheduleStart:scheduled?from:null,scheduleEnd:scheduled?to:null,absence:absence,leaveDays:numberOrNull_(s?s[7]:''),
    arrive:arrive,leave:leave,inStamp:inStamp,outStamp:outStamp,elapsed:elapsed,credit:credit,extra:extra,missing:Number(missingIn)+Number(missingOut),notes:notes.join(' · ')};
}
function correctAttendance(p) {
  const ctx=context_(true);
  if(!p||!validDay_(p.day)||!['IN','OUT'].includes(p.kind)||typeof p.reason!=='string'||!p.reason.trim()||p.reason.length>240||!Number.isSafeInteger(p.at))throw Error('정정 시각과 사유를 확인하세요.');
  const m=ctx.roster.find(m=>m.id===p.member);
  if(!m||today_(p.at,ctx.settings)!==p.day||p.at>Date.now())throw Error('근무일 범위 안의 과거 시각을 입력하세요.');
  return withWrite_(function(){
    const state=eventsAt_(Object.assign({},ctx,{member:m}),p.day,false),e=state[p.kind];
    if(!e||p.event!==e.id)throw Error('정정할 원본 이벤트를 확인하세요.');
    const prior=records_(ctx.book,'AUDIT_LOG'),effective=v=>{if(!v)return null;const r=prior.filter(x=>x[1]===v.id).pop();return r?Number(r[6]):v.received;};
    const before=effective(e),counter=effective(state[p.kind==='IN'?'OUT':'IN']);
    if(before!==p.before)throw Error('다른 정정이 적용되었습니다. 다시 조회하세요.');
    if(counter!==null&&(p.kind==='IN'?p.at>counter:p.at<counter))throw Error('출퇴근 순서가 올바르지 않습니다.');
    Sheets.Spreadsheets.Values.append({values:[[Utilities.getUuid(),e.id,m.id,p.day,p.kind,before,p.at,Date.now(),ctx.member.email,p.reason.trim()]]},ctx.book.getId(),'AUDIT_LOG!A:J',{valueInputOption:'RAW'});
    return true;
  });
}

const AB_PAGES_ = {
  "Admin": "<!doctype html><html lang=\"ko\"><head><meta charset=\"utf-8\"><?!= part_('Common') ?>\n<style>\nbody{background:#f4f5ef}main{max-width:1580px;margin:auto;padding:clamp(12px,3vw,38px)}header,.bar,nav,.numbers{display:flex;align-items:center;flex-wrap:wrap;gap:8px}header,.bar{justify-content:space-between}header{border-bottom:1px solid #b9c7bd;padding-bottom:12px}h1{font-family:Georgia,serif;font-size:clamp(27px,4vw,42px);margin:0;color:#203f39}h2{margin:0}.bar{margin:20px 0 12px}button,input,select{border:1px solid #b4c5ba;background:#fff;color:#29463c;border-radius:5px;padding:6px 9px}nav button[aria-pressed=true],.dates button[aria-pressed=true]{background:#294f42;color:#fff}.numbers{gap:0;margin:12px 0}.metric{border-left:2px solid #b5c7bd;margin:5px 0;padding:0 16px}.metric strong{display:block;font-size:22px}.tablebox{overflow:auto;max-height:64vh;position:relative;border:1px solid #c7d1c6;border-radius:6px;background:white}table{border-collapse:separate;border-spacing:0;width:100%;font-size:13px}th,td{white-space:nowrap;text-align:left;padding:6px 8px;border-bottom:1px solid #dde5df}thead th{position:sticky;top:0;z-index:2;background:#e1e8df}tbody th{position:sticky;left:0;z-index:1;background:#f7f9f4}thead th:first-child{left:0;z-index:3}td button{padding:2px 4px}.dates{display:grid;grid-template-columns:repeat(7,minmax(0,1fr));gap:3px}.dates button{text-align:left;min-height:62px;white-space:normal}.dates small{display:block;color:inherit;font-size:11px} .detail{background:#fff;margin:12px 0;padding:12px}.detail label{display:inline-grid;font-size:12px;margin:5px}.two{display:grid;gap:2px}.matrix td button{display:grid;text-align:left;gap:2px;background:none;border:0}.matrix .stamp{font-size:10px}summary{font-weight:600}.guide{margin:8px 0;font-size:13px}button.link{border:0;background:none;text-decoration:underline}.cell{display:grid;justify-items:start;gap:2px}@media(max-width:650px){.dates button{padding:3px;font-size:12px}.metric{padding:0 8px}}\n</style></head><body><main><header><span class=\"brand\">Attendance Board</span><span>관리자 근태부</span></header><div class=\"bar\"><h1 id=\"heading\">Daily Register</h1><nav id=\"nav\"></nav></div><div class=\"bar\"><label>조회 날짜 <input type=\"date\" id=\"date\"></label><button id=\"reload\">새로고침</button></div><p id=\"status\" role=\"status\"></p><section id=\"body\"></section><section id=\"detail\" class=\"detail\" hidden></section></main>\n<script>\nconst $=id=>document.getElementById(id);\nlet report=null,view='Daily Register',sequence=0;\nconst esc=s=>String(s??'').replace(/[&<>\"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','\"':'&quot;',\"'\":'&#39;'})[c]);\nconst names=()=>Object.fromEntries(report.members.map(m=>[m.id,m.name]));\nfunction dateSeoul(){return new Intl.DateTimeFormat('sv-SE',{timeZone:'Asia/Seoul'}).format(new Date());}\nfunction stamp(r,kind){\n  const e=kind==='IN'?r.arrive:r.leave,label=kind==='IN'?r.inStamp:r.outStamp;\n  return '<span class=\"stamp '+(kind==='OUT'?'out':'')+'\">'+esc(label)+(e?' '+stampTime(e.t):'')+'</span>';\n}\nfunction nav(){\n  $('nav').innerHTML=['Daily Register','Calendar','Monthly Matrix'].map(v=>'<button data-view=\"'+v+'\" aria-pressed=\"'+(v===view)+'\">'+v+'</button>').join('');\n  $('heading').textContent=view;\n}\nfunction daily(day){\n  const rows=report.rows.filter(r=>r.day===day),n=names(),worked=rows.filter(r=>r.arrive);\n  const metrics=[['근무 예정',rows.filter(r=>r.scheduled).length],['출근 완료',worked.length],['현재 근무',worked.filter(r=>!r.leave&&day===report.today).length],['퇴근 완료',worked.filter(r=>r.leave).length],['미출근',rows.filter(r=>r.scheduled&&!r.arrive).length],['지각',rows.filter(r=>r.inStamp==='지각').length],['휴가·휴무',rows.filter(r=>r.absence).length],['기록 누락',rows.filter(r=>r.missing).length]];\n  return '<div class=\"numbers\">'+metrics.map(([k,v])=>'<div class=\"metric\"><small>'+esc(k)+'</small><strong>'+v+'</strong></div>').join('')+'</div>' + '<div class=\"tablebox\"><table><thead><tr>'+['팀원','예정 출퇴근','출근','퇴근','경과','인정','특이사항'].map(s=>'<th>'+s+'</th>').join('')+'</tr></thead><tbody>'+rows.map(r=>'<tr><th><button class=\"link\" data-detail=\"'+esc(r.member)+'\" data-day=\"'+day+'\">'+esc(n[r.member])+'</button></th><td>'+stampTime(r.scheduleStart)+' / '+stampTime(r.scheduleEnd)+'</td><td>'+stamp(r,'IN')+'</td><td>'+stamp(r,'OUT')+'</td><td>'+(r.elapsed===null?'—':durationLabel(r.elapsed))+'</td><td>'+durationLabel(r.credit)+'</td><td>'+esc(r.notes)+'</td></tr>').join('')+'</tbody></table></div>';\n}\nfunction calendar(day){\n  const first=new Date(report.month+'-01T12:00:00Z').getUTCDay();\n  let h='<div class=\"dates\">'+['일','월','화','수','목','금','토'].map(x=>'<small>'+x+'</small>').join('')+'<i></i>'.repeat(first);\n  for(let d=1;d<=report.days;d++){\n    const date=report.month+'-'+String(d).padStart(2,'0'),rows=report.rows.filter(r=>r.day===date&&r.arrive);\n    h+='<button data-date=\"'+date+'\" aria-pressed=\"'+(date===day)+'\"><b>'+d+'</b> · '+rows.length+'명<small>퇴근 '+rows.filter(r=>r.leave).length+'명</small></button>';\n  }\n  return h+'</div><h3>'+esc(day)+' 근무자</h3><p>'+report.rows.filter(r=>r.day===day&&r.arrive).map(r=>esc(names()[r.member])).join(', ')+'</p><button data-view=\"Daily Register\">이 날짜의 Daily Register</button>'+daily(day);\n}\nfunction matrix(){\n  let h='<div class=\"tablebox\"><table class=\"matrix\"><thead><tr><th>팀원</th><th>인정 / 경과</th><th>근무일 · 지각 · 조퇴 · 누락</th><th>승인연장 · 휴가/휴무</th>';\n  for(let d=1;d<=report.days;d++){const date=report.month+'-'+String(d).padStart(2,'0');h+='<th><button data-daily=\"'+date+'\">'+d+'일</button></th>';}\n  h+='</tr></thead><tbody>';\n  for(const m of report.members){\n    const rows=report.rows.filter(r=>r.member===m.id),worked=rows.filter(r=>r.arrive),unknown=worked.filter(r=>r.credit===null).length;\n    h+='<tr><th>'+esc(m.name)+'</th><td>'+durationLabel(worked.reduce((s,r)=>s+(r.credit||0),0))+(unknown?' ('+unknown+'일 미확정)':'')+' / '+durationLabel(worked.reduce((s,r)=>s+(r.elapsed||0),0))+'</td><td>'+[worked.length,rows.filter(r=>r.inStamp==='지각').length,rows.filter(r=>r.outStamp==='조기퇴근').length,rows.reduce((s,r)=>s+r.missing,0)].join(' / ')+'</td><td>'+durationLabel(rows.reduce((s,r)=>s+(r.extra||0),0))+' / '+rows.reduce((s,r)=>s+(r.leaveDays??(r.absence==='휴무'||r.absence==='휴가'?1:0)),0)+'일</td>';\n    for(const r of rows)h+='<td><button data-detail=\"'+esc(m.id)+'\" data-day=\"'+r.day+'\">'+stamp(r,'IN')+stamp(r,'OUT')+esc(r.absence)+'</button></td>';\n    h+='</tr>';\n  }\n  return h+'</tbody></table></div>';\n}\nfunction render(){nav();$('detail').hidden=true;if(!report)return;const day=$('date').value;$('body').innerHTML=view==='Calendar'?calendar(day):view==='Monthly Matrix'?matrix():daily(day);}\nasync function load(){\n  if(!$('date').value)return;\n  const seq=++sequence;$('status').textContent='근태부를 불러오고 있습니다.';$('body').replaceChildren();$('detail').hidden=true;\n  try{const result=await rpc('monthlyReport',$('date').value.slice(0,7));if(seq!==sequence)return;report=result;$('status').textContent='';render();}\n  catch(e){if(seq===sequence){report=null;$('status').textContent=e.message||'조회 실패';}}\n}\nfunction detail(id,day){\n  const r=report.rows.find(r=>r.member===id&&r.day===day),d=$('detail');d.hidden=false;\n  d.innerHTML='<h3>'+esc(names()[id])+' · '+day+'</h3><p>'+esc(r.notes)+'</p>'+['IN','OUT'].map(k=>{\n    const e=k==='IN'?r.arrive:r.leave;if(!e)return '<p>'+k+' 기록 없음</p>';\n    return '<p>'+stamp(r,k)+' 최초 '+stampTime(e.original)+' · '+esc(e.reason)+'</p><form data-edit=\"'+k+'\"><label>정정 시각(서울)<input type=\"datetime-local\" name=\"at\" required></label><label>정정 사유<input name=\"reason\" maxlength=\"240\" required></label><button>정정 기록</button></form>';\n  }).join('');\n  d.querySelectorAll('form').forEach(f=>f.onsubmit=async ev=>{ev.preventDefault();const k=f.dataset.edit,e=k==='IN'?r.arrive:r.leave;f.querySelector('button').disabled=true;\n    try{await rpc('correctAttendance',{day:day,member:id,kind:k,event:e.id,before:e.t,at:Date.parse(f.elements.at.value+':00+09:00'),reason:f.elements.reason.value});await load();}catch(err){$('status').textContent=err.message;f.querySelector('button').disabled=false;}});\n  d.scrollIntoView({block:'nearest'});\n}\ndocument.addEventListener('click',e=>{const b=e.target.closest('button');if(!b)return;if(b.dataset.view){view=b.dataset.view;render();}if(b.dataset.date||b.dataset.daily){$('date').value=b.dataset.date||b.dataset.daily;if(b.dataset.daily)view='Daily Register';render();}if(b.dataset.detail)detail(b.dataset.detail,b.dataset.day);});\n$('date').value=dateSeoul();$('date').onchange=()=>{if(report&&report.month===$('date').value.slice(0,7))render();else load();};$('reload').onclick=load;nav();load();\n</script></body></html>\n",
  "Common": "<style>\n:root{color-scheme:light;font:15px/1.5 system-ui,\"Malgun Gothic\",sans-serif;color:#19363b;background:#edf2f1}*{box-sizing:border-box}body{margin:0}button,input,select{font:inherit}button{cursor:pointer}button:focus-visible,a:focus-visible{outline:3px solid #d88936;outline-offset:3px}button:disabled{cursor:default;opacity:.55}.sheet{background:#fff;border:1px solid #c9d7d5;border-radius:12px}.muted,small{color:#526967}.brand{font-weight:750;color:#345954;letter-spacing:.03em}.stamp{display:inline-block;border:1.5px solid currentColor;border-radius:4px;box-shadow:inset 0 0 0 1px #fff,inset 0 0 0 2px #cad9d5;padding:2px 6px;line-height:1.45;color:#1d6556;font-weight:650;white-space:nowrap;font-size:.84em}.stamp.out{color:#426183}.flag{color:#9d5429}button.primary{background:#145d4e;color:white;border:none;border-radius:8px;font-weight:700;padding:12px 18px}.error{color:#983f29}.mono,time{font-variant-numeric:tabular-nums}\n</style>\n<script>\nfunction rpc(name,...args){return new Promise((ok,fail)=>{google.script.run.withSuccessHandler(ok).withFailureHandler(fail)[name](...args);});}\nfunction stampTime(ms){return ms?new Intl.DateTimeFormat('ko-KR',{timeZone:'Asia/Seoul',hour:'2-digit',minute:'2-digit',hourCycle:'h23'}).format(ms):'—';}\nfunction durationLabel(min){if(min===null||min===undefined)return '미확정';return Math.floor(min/60)+'시간 '+Math.floor(min%60)+'분';}\n</script>\n",
  "ListingClockIn": "<!doctype html><html lang=\"ko\"><head><meta charset=\"utf-8\"><meta name=\"referrer\" content=\"no-referrer\">\n<style>body{margin:0;padding:15px 18px;color:#193b35;font:14px/1.5 system-ui,sans-serif}p{margin:0 0 8px}small{color:#526963}\nbutton{margin-top:4px;border:0;border-radius:6px;background:#195b48;color:white;padding:7px 18px;font:inherit;font-weight:650}button:disabled{opacity:.55}</style></head><body>\n<small><?= day ?> · <?= name ?></small>\n<? if(missing){ ?><p>오늘 출근 기록이 비어 있습니다.</p><button id=\"save\" data-ticket=\"<?= ticket ?>\">출근 기록하기</button><? }else{ ?><p>지금은 출근을 추가로 기록할 필요가 없습니다.</p><? } ?>\n<p id=\"result\" role=\"status\"></p><script>\nconst button=document.getElementById('save');\nif(button)button.onclick=()=>{\n  button.disabled=true;\n  const result=document.getElementById('result');result.textContent='저장 중…';\n  google.script.run.withSuccessHandler(message=>{result.textContent=message;button.hidden=true;})\n    .withFailureHandler(()=>{result.textContent='저장 결과를 확인하지 못했습니다. 다시 확인해 주세요.';button.disabled=false;})\n    .submitListingClockIn(button.dataset.ticket);\n};\n</script></body></html>\n",
  "Measure": "<!doctype html><html lang=\"ko\"><head><meta charset=\"utf-8\"><?!= part_('Common') ?><style>main{max-width:850px;margin:24px auto;padding:18px}.sheet{padding:20px;margin:12px 0}label,button{margin:5px}button,select{padding:7px}pre{white-space:pre-wrap;max-height:360px;overflow:auto}progress{width:100%}</style></head><body><main><span class=\"brand\">Attendance Board · 개발 환경</span><h1>출퇴근 응답시간 측정</h1><div class=\"sheet\"><h2>활성 세션 연동 확인</h2><p>현재 테스트 관리자의 모의 Listing 세션을 조작합니다. 같은 계정의 작업자 창에서 퇴근 차단 및 해제를 확인하세요.</p><button id=\"start\">모의 작업 시작</button><button id=\"pause\">모의 작업 중지</button><output id=\"sess\"></output></div><div class=\"sheet\"><h2>동시 출퇴근 측정</h2><p>합성 작업자의 출근·퇴근을 실제 저장 함수로 실행합니다. 개인 근태 시트와 분리된 새 측정 파일을 만듭니다. 한 브라우저의 병렬 요청 수와 실제 사용자 수를 구분합니다.</p><label>전체 슬롯 <select id=\"count\"><option>4</option><option>40</option><option>80</option></select></label><label>동시 요청 <select id=\"parallel\"><option>1</option><option>5</option><option>10</option></select></label><button class=\"primary\" id=\"run\">측정 시작</button><progress id=\"progress\" value=\"0\" max=\"1\"></progress><p id=\"status\" role=\"status\"></p><pre id=\"result\"></pre><button disabled id=\"export\">측정 결과 JSON 받기</button></div></main>\n<script>\nconst el=id=>document.getElementById(id);let result=null;\nfor(const [id,action] of [['start','START'],['pause','PAUSE']])el(id).onclick=async()=>{try{el('sess').textContent=await rpc('sandboxSession',action);}catch(e){el('sess').textContent=e.message;}};\nfunction summary(rows){\n  const stats={};\n  for(const kind of ['IN','OUT']){\n    const group=rows.filter(r=>r.kind===kind),ordered=group.filter(r=>r.ok).map(r=>r.ackMs).sort((a,b)=>a-b);\n    const q=p=>ordered.length?ordered[Math.ceil(ordered.length*p)-1]:null;\n    stats[kind]={n:group.length,succeeded:ordered.length,failed:group.length-ordered.length,p50:q(.5),p95:q(.95),max:q(1)};\n  }return stats;\n}\nel('run').onclick=async()=>{\n  el('run').disabled=true;el('export').disabled=true;el('result').textContent='';\n  const count=+el('count').value,parallel=+el('parallel').value,rows=[];\n  try{\n    el('status').textContent='회차 준비 중';const trial=await rpc('prepareMeasurement',count);\n    el('progress').max=count*2;el('progress').value=0;\n    for(const kind of ['IN','OUT']){\n      let next=0;\n      async function runOne(){\n        while(next<count){\n          const slot=++next,p={kind:kind,day:trial.day,id:trial.day+'/'+kind+'/'+crypto.randomUUID()};\n          const t=performance.now(),row={slot:slot,kind:kind,ok:false};rows.push(row);\n          const saving=rpc('measurePunch',trial.id,slot,p);\n          try{\n            const r=await saving;row.ackMs=Math.round(performance.now()-t);row.serverMs=r.serverMs;row.ok=r.ok&&r.own;\n          }catch(e){row.ackMs=Math.round(performance.now()-t);}\n          el('progress').value++;el('status').textContent='저장 응답 '+el('progress').value+' / '+count*2;\n        }\n      }\n      await Promise.all(Array.from({length:parallel},runOne));\n    }\n    await rpc('finishMeasurement',trial.id);\n    result={time:new Date().toISOString(),context:'Apps Script / synthetic members / one browser',count:count,parallel:parallel,summary:summary(rows),samples:rows};\n    el('result').textContent=JSON.stringify(result.summary,null,2);el('status').textContent='완료 · 브라우저 요청 시작부터 저장 응답까지(ms)';el('export').disabled=false;\n  }catch(e){el('status').textContent=e.message;}finally{el('run').disabled=false;}\n};\nel('export').onclick=()=>{const u=URL.createObjectURL(new Blob([JSON.stringify(result,null,2)],{type:'application/json'}));const a=document.createElement('a');a.href=u;a.download='attendance-measurement.json';a.click();setTimeout(()=>URL.revokeObjectURL(u),1000);};\n</script></body></html>\n",
  "Worker": "<!doctype html><html lang=\"ko\"><head><meta charset=\"utf-8\"><?!= part_('Common') ?>\n<style>\nmain{width:min(100% - 28px,440px);margin:clamp(14px,7vh,64px) auto}.top{display:flex;align-items:center;justify-content:space-between;margin-bottom:12px}article{overflow:hidden}.hero{background:#173f42;color:#fff;padding:24px}.hero p{margin:0;color:#cde1dd}.hero time{display:block;font-size:clamp(42px,12vw,64px);letter-spacing:-.06em;font-weight:550}.content{padding:22px}h1{font-size:21px;margin:0 0 6px}.times{display:grid;grid-template-columns:repeat(3,1fr);gap:8px;margin:20px 0}.times dd{margin:4px 0 0;font-variant-numeric:tabular-nums;font-weight:650}.times dt{font-size:12px;color:#526967}button.primary{width:100%;font-size:18px}#msg{min-height:1.4em;font-size:13px;margin:8px 0}\n</style></head><body><main><div class=\"top\"><span class=\"brand\">Attendance Board</span></div><article class=\"sheet\"><div class=\"hero\"><p id=\"day\">근무일 확인 중</p><time id=\"clock\">--:--:--</time></div><div class=\"content\"><h1 id=\"name\">근태 확인 중</h1><span id=\"state\">계정을 확인하고 있습니다.</span><dl class=\"times\"><div><dt>출근</dt><dd id=\"in\">—</dd></div><div><dt>퇴근</dt><dd id=\"out\">—</dd></div><div><dt>경과시간</dt><dd id=\"elapsed\">—</dd></div></dl><p id=\"msg\" role=\"status\"></p><button class=\"primary\" id=\"punch\" disabled>불러오는 중</button></div></article></main>\n<script>\nconst el=id=>document.getElementById(id);\nlet model=null,busy=false,generation=0,offset=0,lastLoad=0,refreshDelay=10000,unresolved=null,pageActive=true;\nconst clockNow=()=>Date.now()+offset;\nfunction formatClock(){const now=clockNow();el('clock').textContent=new Date(now).toLocaleTimeString('ko-KR',{timeZone:'Asia/Seoul',hourCycle:'h23'});el('elapsed').textContent=model?.IN?durationLabel(Math.max(0,((model.OUT?.received||now)-model.IN.received)/60000)):'—';}\nfunction draw(){\n  if(!model)return;\n  el('name').textContent=model.name;el('day').textContent=model.day+' · 서울';el('in').textContent=stampTime(model.IN?.received);el('out').textContent=stampTime(model.OUT?.received);\n  const status=model.OUT?'퇴근 완료':model.IN?'근무 중':'출근 전';\n  el('state').textContent=status;\n  const blocked=!!model.IN&&!model.OUT&&['ACTIVE','UNKNOWN'].includes(model.listing);\n  el('punch').disabled=busy||!!model.OUT||blocked||model.paused;\n  el('punch').textContent=busy?'기록 확인 중…':model.OUT?'기록 완료':model.IN?'퇴근하기':'출근하기';\n  if(blocked)el('msg').textContent=model.listing==='ACTIVE'?'진행 중인 작업 세션이 있습니다. Listing Board에서 작업을 중지한 후 퇴근해 주세요.':'Listing 작업 상태를 확인 중입니다. 잠시 후 다시 확인합니다.';\n  if(blocked&&model.listingUrl){const link=document.createElement('a');link.href=model.listingUrl;link.target='_blank';link.rel='noopener';link.textContent='Listing Board 열기';el('msg').append(' ',link);}\n  if(model.paused)el('msg').textContent='관리자가 근태 접수를 일시 중지했습니다.';\n  formatClock();\n}\nfunction remember(p){try{if(p)sessionStorage.setItem('ab-pending',JSON.stringify(p));else sessionStorage.removeItem('ab-pending');}catch(e){}}\nfunction recalled(){try{return JSON.parse(sessionStorage.getItem('ab-pending'));}catch(e){return null;}}\nasync function refresh(){\n  if(busy)return;\n  const gen=++generation;lastLoad=Date.now();\n  try{\n    const m=await rpc('workerState');\n    if(busy||gen!==generation)return;\n    model=m;offset=m.now-Date.now();el('msg').textContent='';\n    if(unresolved){\n      if(m[unresolved.kind]||m.day!==unresolved.day){unresolved=null;remember(null);}\n      else el('msg').textContent='이전 요청이 아직 확인되지 않았습니다. 다시 누르면 서버가 중복 기록을 확인합니다.';\n    }\n    draw();\n    refreshDelay=model.listing==='IDLE'?10000:Math.min(refreshDelay*2,40000);\n  }catch(e){if(gen===generation){el('msg').textContent='상태를 읽지 못했습니다. 사내 계정과 연결을 확인하세요.';el('punch').disabled=true;if(model)model.listing='UNKNOWN';}}\n}\nasync function punch(){\n  if(busy||!model||el('punch').disabled)return;\n  if(clockNow()>=model.until){await refresh();return;}\n  busy=true;++generation;\n  const kind=model.IN?'OUT':'IN',day=model.day;\n  const p=unresolved?.day===day&&unresolved.kind===kind?unresolved:{day:day,kind:kind,id:day+'/'+kind+'/'+crypto.randomUUID()};\n  remember(p);unresolved=p;\n  el('msg').textContent='근태 기록을 저장하고 있습니다.';draw();\n  let result;\n  try{\n    try{result=await rpc('savePunch',p);}catch(e){\n      el('msg').textContent='서버에 저장된 결과를 확인하고 있습니다.';\n      for(const delay of [0,700,1600]){\n        if(delay)await new Promise(r=>setTimeout(r,delay));\n        try{result=await rpc('punchStatus',p.day,p.kind,p.id);}catch(ignored){}\n        if(result?.ok)break;\n      }\n      if(!result?.ok)throw Error('미확정');\n    }\n    if(!pageActive)return;\n    if(!result.ok){\n      el('msg').textContent=result.reason==='ACTIVE'?'진행 중인 작업 세션이 있습니다. Listing Board에서 먼저 중지해 주세요.':'현재 근무일과 출퇴근 순서를 다시 확인해 주세요.';\n      if(result.reason==='ACTIVE')model.listing='ACTIVE';\n      if(result.reason==='PAUSED')model.paused=true;\n      remember(null);unresolved=null;\n    }else{\n      model[kind]=result.event;if(model.listing!=='UNLINKED')model.listing=kind==='IN'?'UNKNOWN':'IDLE';\n      el('msg').textContent=result.own?'기록했습니다.':'이미 저장된 기록을 확인했습니다.';\n      remember(null);unresolved=null;\n    }\n  }catch(e){if(pageActive){el('msg').textContent='기록 결과를 아직 확인하지 못했습니다. 연결이 복구되면 다시 확인합니다.';}}\n  finally{busy=false;if(pageActive){draw();if((kind==='IN'&&model.listing!=='UNLINKED')||unresolved||result?.reason==='DAY_CHANGED')refresh();}}\n}\nel('punch').addEventListener('click',punch);unresolved=recalled();refresh();\nwindow.addEventListener('pagehide',()=>{pageActive=false;++generation;});\nwindow.addEventListener('pageshow',e=>{pageActive=true;if(e.persisted)refresh();});\nwindow.addEventListener('focus',()=>{if(Date.now()-lastLoad>750)refresh();});\ndocument.addEventListener('visibilitychange',()=>{if(!document.hidden)refresh();});\nsetInterval(()=>{formatClock();if(!busy&&!document.hidden&&(!model||unresolved||clockNow()>=model.until||model.IN&&!model.OUT&&model.listing!=='UNLINKED')&&Date.now()-lastLoad>refreshDelay)refresh();},1000);\n</script></body></html>\n"
};
