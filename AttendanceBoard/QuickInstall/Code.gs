// 첫 설치 시 Apps Script 편집기에서 이 함수를 실행합니다.
function setupAttendanceBoard() {
  return setupAttendanceBoard_();
}

const AB_ZONE='Asia/Seoul';
const AB_EVENT_FIELDS=['Event ID','Member ID','Work Day','Kind','Received ms','Confirmed ms'];
const AB_CLOSE_FIELDS=['Close due ms','Auto closed ms','Admin confirmed OUT ms'];
const AB_SCHEMAS={
  MEMBERS:['Member ID','Slot','Name','Workspace Email','Listing Worker','Role','Active','Listing Audience','Slack User ID','Slack Reminders'],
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
  } else if(name==='MEMBERS') {
    const header=s.getRange(1,1,1,headers.length).getDisplayValues()[0];
    if(header.some((v,i)=>v!==headers[i] && (i<7 || v!=='')))throw Error('MEMBERS 열 순서를 확인하세요.');
    if(header.join('|')!==headers.join('|'))s.getRange(1,8,1,3).setValues([headers.slice(7)]);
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
      ['DEFAULT_START','09:30','HH:mm'],['DEFAULT_END','','HH:mm'],['DEFAULT_BREAK','','휴게 분. 미입력 시 인정시간 미확정'],
      ['EARLY_IN_MIN','','조기출근 기준 분'],['LATE_GRACE_MIN','','지각 유예 분'],['EARLY_OUT_MIN','','조기퇴근 유예 분'],['OVERTIME_MIN','','연장근무 표시 기준 분'],['MISSING_GRACE_MIN','','예정 시각 이후 누락 판정 유예 분']
    ]);
    setupSlackSchema_(book);
    const closeKeys=new Set(records_(book,'SETTINGS').map(r=>r[0]));
    const closeSettings=[['AUTO_CLOSE_TIME','23:50','서울 기준 퇴근 미기록 마감 HH:mm'],['NIGHT_CLOSE_GRACE_MIN','30','마감 이후까지 승인된 일정의 종료 후 퇴근 입력 유예 분'],['AUTO_CLOSE_FROM',today_(Date.now(),settings_(book)),'자동 마감 적용 첫 근무일 yyyy-MM-dd']];
    const newSettings=closeSettings.filter(r=>!closeKeys.has(r[0]));
    if(newSettings.length)settings.getRange(settings.getLastRow()+1,1,newSettings.length,3).setValues(newSettings);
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
  const members=rows.map(r=>({id:String(r[0]||'').trim(),slot:Number(r[1]),name:String(r[2]||'').trim(),email:String(r[3]||'').trim().toLowerCase(),worker:String(r[4]||'').trim(),role:String(r[5]||'').trim(),active:enabled_(r[6])}));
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
  const values=Sheets.Spreadsheets.Values.batchGet(id,{ranges:['MEMBERS!A2:G','SETTINGS!A2:B'],valueRenderOption:'FORMATTED_VALUE'}).valueRanges;
  const book=SpreadsheetApp.openById(id), roster=roster_(book,values[0].values||[]), member=roster.find(m=>m.email===email&&m.active);
  if(!member || (admin&&member.role!=='ADMIN')) throw Error('이 화면의 접근 권한이 없습니다.');
  return {book:book,roster:roster,member:member,settings:Object.fromEntries((values[1].values||[]).map(r=>[r[0],r[1]||''])),mode:p.AB_MODE,paused:p.AB_PAUSED==='1',slackEnabled:!!p.AB_SLACK_BOOK};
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
  if(!s && create) s=table_(book,name,['IN','OUT'].flatMap(k=>AB_EVENT_FIELDS.map(f=>k+' '+f)).concat(AB_CLOSE_FIELDS));
  if(s && create && s.getMaxRows()<slot*31+1) s.insertRowsAfter(s.getMaxRows(),slot*31+1-s.getMaxRows());
  return s;
}
function doGet(e) {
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
  const state={s:s,pos:pos,stride:stride,IN:parseEvent_(row.slice(0,6),m,day,'IN'),OUT:parseEvent_(row.slice(6,12),m,day,'OUT'),due:Number(row[12])||0,closed:Number(row[13])||0,manual:Number(row[14])||0};
  if(state.IN&&state.manual&&!state.OUT)state.OUT={id:missingOutId_(state.IN.id),member:m.id,day:day,kind:'OUT',received:state.manual,confirmed:null,manual:true};
  return state;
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
  if(stride===6)return sheet.getRange(start,1,count,Math.min(15,sheet.getMaxColumns())).getValues();
  const ins=sheet.getRange(start,1,count,6).getValues(),outs=sheet.getRange(start,13,count,6).getValues();
  const width=Math.min(3,sheet.getMaxColumns()-24);
  const meta=width>0?sheet.getRange(start,25,count,width).getValues():[];
  return ins.map((row,i)=>row.concat(outs[i],meta[i]||[]));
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
  const ctx=context_(false),now=Date.now(),view=workerDay_(ctx,now),day=view.day,s=view.state;
  const target=ctx.settings.LISTING_URL||'';
  const listingUrl=/^https:\/\/(docs\.google\.com\/spreadsheets\/d\/|script\.google\.com\/macros\/s\/)/.test(target)?target:'';
  const closeBase=baseClose_(day,ctx.settings);
  return {name:ctx.member.name,day:day,now:now,paused:ctx.paused,slackEnabled:ctx.slackEnabled,until:view.until,closeBase:Number.isFinite(closeBase)?closeBase:null,closed:view.closed,IN:s.IN,OUT:s.OUT,listing:ctx.mode==='STANDALONE'?'UNLINKED':s.IN&&!s.OUT&&!view.closed?listingView_(ctx):'IDLE',listingUrl:listingUrl};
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
    if(p.day!==currentDay && !(p.kind==='OUT'&&p.day===shiftDay_(currentDay,-1)))return {ok:false,reason:'DAY_CHANGED'};
    const state=eventsAt_(ctx,p.day,true),existing=state[p.kind];
    if(existing) return {ok:true,event:existing,own:existing.id===p.id};
    if(p.kind==='OUT' && !state.IN) return {ok:false,reason:'NO_IN'};
    let until=dayEnd_(p.day,ctx.settings);
    if(p.kind==='OUT'){
      if(state.closed&&received>=state.due)return {ok:false,reason:'DAY_CLOSED'};
      if(received>=baseClose_(p.day,ctx.settings)||p.day!==currentDay){
        if(p.day!==currentDay&&eventsAt_(ctx,currentDay,false).IN)return {ok:false,reason:'DAY_CHANGED'};
        const due=memberCloseDue_(ctx,p.day);
        if(received>=due||p.day!==currentDay&&!Number.isFinite(due))return {ok:false,reason:'DAY_CLOSED'};
        if(Number.isFinite(due))until=Math.max(until,due);
      }
    }
    if(state.OUT || (state.IN && received<state.IN.received)) return {ok:false,reason:'CONFLICT'};
    let event={id:p.id,member:ctx.member.id,book:ctx.book.getId(),day:p.day,kind:p.kind,received:received,confirmed:Date.now()};
    const local=p.kind==='IN'||ctx.mode==='STANDALONE';
    const pendingKey='AB_'+p.kind+'_PENDING_'+ctx.book.getId()+'_'+p.day+'_'+ctx.member.id;
    if(local){
      const props=PropertiesService.getScriptProperties(),previous=props.getProperty(pendingKey);
      if(previous) event=JSON.parse(previous);
      else props.setProperty(pendingKey,JSON.stringify(event));
    }else{
      const res=gate_(ctx,'reserve',ctx.member.worker,event,until);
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
  try{repairPendingPunches_();}finally{recoverMissingOuts_();}
}
function repairPendingPunches_(){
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
      if(e.kind==='IN'&&e.book===book.getId())p.setProperty('AB_CLOSE_RECHECK/'+e.day,'1');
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


function shiftDay_(day,days){
  return new Date(Date.parse(day+'T00:00:00Z')+days*86400000).toISOString().slice(0,10);
}
function missingOutId_(inId){return 'manual-out/'+inId;}
function baseClose_(day,settings){
  if(settings.AUTO_CLOSE_FROM&&(!validDay_(settings.AUTO_CLOSE_FROM)||day<settings.AUTO_CLOSE_FROM))return Infinity;
  const min=minutes_(settings.AUTO_CLOSE_TIME||'23:50');
  if(min===null)return Infinity;
  return Date.parse(day+'T00:00:00+09:00')+min*60000+(min<Number(settings.DAY_CUTOFF_HOUR)*60?86400000:0);
}
function closeSchedules_(book,day){
  const legacy=legacySchedule_(book.getSheetByName('SCHEDULE')),byMember=new Map();
  for(const raw of dateRecords_(book,'SCHEDULE',1,day,legacy?'J':'I')){
    const r=legacy?raw.slice(0,7).concat(raw.slice(8)):raw;
    byMember.set(r[1],byMember.has(r[1])?false:r);
  }
  return byMember;
}
function closeDue_(m,day,s,settings){
  const base=baseClose_(day,settings);
  if(s===false)return Infinity;
  const night=['야간근무','승인 야간근무'].includes(String(s?.[6]||'').trim());
  if(night&&(minutes_(s[2])===null||minutes_(s[3])===null))return Infinity;
  const extra=s?.[5]?integerInRange_(s[5],0,1440):0;
  const grace=integerInRange_(settings.NIGHT_CLOSE_GRACE_MIN??'30',0,1440);
  if(extra===null||grace===null)return Infinity;
  if(!s&&!settings.DEFAULT_DAYS)return base;
  const d=reportDay_(m,day,null,null,s,settings,0);
  if((night||extra)&&(!d.scheduleEnd||d.scheduleEnd<=d.scheduleStart))return Infinity;
  const end=d.scheduleEnd?d.scheduleEnd+extra*60000:0;
  return end>base||night?Math.max(base,end+grace*60000):base;
}
function memberCloseDue_(ctx,day){
  return closeDue_(ctx.member,day,closeSchedules_(ctx.book,day).get(ctx.member.id),ctx.settings);
}
function workerDay_(ctx,now){
  const day=today_(now,ctx.settings),state=eventsAt_(ctx,day,false),boundary=dayEnd_(day,ctx.settings);
  if(!state.IN&&!state.OUT){
    const prev=shiftDay_(day,-1),prior=eventsAt_(ctx,prev,false);
    if(prior.IN&&!prior.OUT&&!prior.closed){
      const due=memberCloseDue_(ctx,prev);
      if(Number.isFinite(due)&&now<due)return {day:prev,state:prior,until:due,closed:false};
    }
  }
  const base=baseClose_(day,ctx.settings);
  let until=boundary,closed=!!state.closed&&!state.OUT;
  if(state.IN&&!state.OUT&&!closed){
    if(now>=base){
      const due=memberCloseDue_(ctx,day);
      closed=now>=due;
      if(!closed&&Number.isFinite(due))until=Math.min(boundary,due);
    }else until=Math.min(base,boundary);
  }
  return {day:day,state:state,until:until,closed:closed};
}
function ensureCloseColumns_(s,stride){
  const col=stride*2+1;
  if(s.getMaxColumns()<col+2)s.insertColumnsAfter(s.getMaxColumns(),col+2-s.getMaxColumns());
  const header=s.getRange(1,col,1,3).getDisplayValues()[0];
  if(header.every((v,i)=>v===AB_CLOSE_FIELDS[i]))return;
  if(header.some((v,i)=>v&&v!==AB_CLOSE_FIELDS[i]))throw Error('마감 메타데이터 열을 확인하세요.');
  s.getRange(1,col,1,3).setValues([AB_CLOSE_FIELDS]);
}
// Read this workday only; re-read candidates after acquiring the normal punch lock.
function closeWorkDay_(book,members,settings,day,now){
  if(now<baseClose_(day,settings))return false;
  const sheet=monthSheet_(book,day,false,1);
  if(!sheet||sheet.getLastRow()<2)return true;
  const stride=eventStride_(sheet),limit=sheet.getLastRow();
  const targets=members.filter(m=>rowNum_(m,day)<=limit);
  const ranges=targets.map(m=>{const n=rowNum_(m,day);return sheet.getName()+'!A'+n+':A'+n;});
  const ins=readRanges_(book,ranges,'UNFORMATTED_VALUE');
  const outCol=stride===6?'G':'M';
  const withIn=targets.filter((m,i)=>ins[i][0]?.[0]);
  const outs=readRanges_(book,withIn.map(m=>{const n=rowNum_(m,day);return sheet.getName()+'!'+outCol+n+':'+outCol+n;}),'UNFORMATTED_VALUE');
  const open=withIn.filter((m,i)=>!outs[i][0]?.[0]);
  if(!open.length)return true;
  ensureCloseColumns_(sheet,stride);
  const closeCol=stride===6?'N':'Z';
  const marked=readRanges_(book,open.map(m=>{const n=rowNum_(m,day);return sheet.getName()+'!'+closeCol+n+':'+closeCol+n;}),'UNFORMATTED_VALUE');
  const candidates=open.filter((m,i)=>!marked[i][0]?.[0]);
  if(!candidates.length)return true;
  const schedules=closeSchedules_(book,day);
  let complete=true;
  const ready=[];
  for(const m of candidates){
    const due=closeDue_(m,day,schedules.get(m.id),settings);
    if(!Number.isFinite(due))continue; // ambiguous or open-ended approval requires an administrator
    if(now<due){complete=false;continue;}
    ready.push({m:m,due:due});
  }
  // Bound lock occupancy. Up to eight workers share a final read and an atomic metadata write.
  for(let i=0;i<ready.length;i+=8){
    const batch=ready.slice(i,i+8);
    withWrite_(function(){
      const ranges=batch.flatMap(({m})=>{
        const n=rowNum_(m,day),prefix=sheet.getName()+'!';
        return [prefix+'A'+n+':F'+n,prefix+outCol+n+':'+outCol+n,prefix+closeCol+n+':'+closeCol+n];
      });
      const current=readRanges_(book,ranges,'UNFORMATTED_VALUE'),changes=[];
      const processed=Date.now();
      batch.forEach(({m,due},j)=>{
        const [arrive,out,marked]=current.slice(j*3,j*3+3);
        if(out[0]?.[0]||marked[0]?.[0])return;
        try{
          if(parseEvent_(arrive[0]||[],m,day,'IN'))changes.push(rowUpdate_(sheet,rowNum_(m,day),stride*2+1,[due,processed]));
        }catch(err){console.warn('마감 대조 필요 '+sheet.getName()+' 행 '+rowNum_(m,day));}
      });
      if(changes.length)Sheets.Spreadsheets.batchUpdate({requests:changes},book.getId());
    });
  }
  return complete;
}
function recoverMissingOuts_(){
  const p=PropertiesService.getScriptProperties(),id=p.getProperty('AB_BOOK');
  if(!id)return;
  // Concurrent invocations may recheck a day, but cannot duplicate a closure.
  const book=SpreadsheetApp.openById(id),settings=settings_(book),now=Date.now();
  if(!validDay_(settings.AUTO_CLOSE_FROM))return;
  const today=today_(now,settings),yesterday=shiftDay_(today,-1);
  const saved=p.getProperty('AB_CLOSE_CURSOR');
  let cursor=saved&&saved>settings.AUTO_CLOSE_FROM?saved:settings.AUTO_CLOSE_FROM;
  const roster=roster_(book),done=new Map();
  const run=d=>{if(!done.has(d))done.set(d,closeWorkDay_(book,roster,settings,d,now));return done.get(d);};
  // Check recent dates even when catching up following a long outage.
  run(today);
  if(p.getProperty('AB_CLOSE_ROLLOVER')!==today&&(yesterday<settings.AUTO_CLOSE_FROM||run(yesterday)))p.setProperty('AB_CLOSE_ROLLOVER',today);
  for(const key of Object.keys(p.getProperties()).filter(k=>k.startsWith('AB_CLOSE_RECHECK/')).sort().slice(0,4)){
    const day=key.split('/')[1];
    if(validDay_(day)&&(day<settings.AUTO_CLOSE_FROM||run(day)))p.deleteProperty(key);
  }
  for(let count=0;count<4&&cursor<=today;count++){
    if(!run(cursor))break;
    cursor=shiftDay_(cursor,1);
  }
  if(saved!==cursor)p.setProperty('AB_CLOSE_CURSOR',cursor);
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
      const arrive=read('IN',0),rawLeave=read('OUT',6),manual=Number(raw[14])||0;
      const key=arrive?missingOutId_(arrive.id):'';
      const leave=rawLeave||(arrive&&manual?{id:key,t:manual,original:null,reason:fixes.get(key)?.reason||'',manual:true}:null);
      const r=reportDay_(m,day,arrive,leave,schedules.get(day+'/'+m.id),ctx.settings,now);
      r.closedAt=Number(raw[13])||null;r.closeDue=Number(raw[12])||null;
      r.autoClosed=!!(arrive&&!leave&&(r.closedAt||now>=closeDue_(m,day,schedules.get(day+'/'+m.id),ctx.settings)));
      if(r.autoClosed){
        r.outStamp='퇴근 미기록';r.elapsed=null;r.credit=null;r.extra=null;r.missing=1;
        r.notes=[r.notes,r.closedAt?'자동 마감 · 근무시간 미확정':'자동 마감 처리 대기 · 근무시간 미확정'].filter(Boolean).join(' · ');
      }
      return r;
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
  if(!m||p.at>Date.now())throw Error('근무일 범위 안의 과거 시각을 입력하세요.');
  return withWrite_(function(){
    const state=eventsAt_(Object.assign({},ctx,{member:m}),p.day,false),e=state[p.kind];
    const missing=p.kind==='OUT'&&state.closed&&state.IN&&(!e||e.manual);
    if(missing?p.event!==missingOutId_(state.IN.id):!e||p.event!==e.id)throw Error('정정할 원본 이벤트를 확인하세요.');
    if(today_(p.at,ctx.settings)!==p.day){
      const limit=p.kind==='OUT'&&(state.due||memberCloseDue_(Object.assign({},ctx,{member:m}),p.day));
      if(today_(p.at,ctx.settings)!==shiftDay_(p.day,1)||(!missing&&(!Number.isFinite(limit)||p.at>limit)))throw Error('정정 시각의 근무일을 확인하세요.');
      if(missing){
        const next=eventsAt_(Object.assign({},ctx,{member:m}),shiftDay_(p.day,1),false);
        if(next.IN&&p.at>next.IN.received)throw Error('다음 근무일 출근 시각과 겹칩니다.');
      }
    }
    const prior=records_(ctx.book,'AUDIT_LOG'),effective=v=>{if(!v)return null;const r=prior.filter(x=>x[1]===v.id).pop();return r?Number(r[6]):v.received;};
    const before=missing?(state.manual||null):effective(e),counter=effective(state[p.kind==='IN'?'OUT':'IN']);
    if(before!==p.before)throw Error('다른 정정이 적용되었습니다. 다시 조회하세요.');
    if(counter!==null&&(p.kind==='IN'?p.at>counter:p.at<counter))throw Error('출퇴근 순서가 올바르지 않습니다.');
    const log=[Utilities.getUuid(),p.event,m.id,p.day,p.kind,before??'',p.at,Date.now(),ctx.member.email,p.reason.trim()];
    if(missing){
      const audit=ctx.book.getSheetByName('AUDIT_LOG');
      Sheets.Spreadsheets.batchUpdate({requests:[
        rowUpdate_(state.s,state.pos,state.stride*2+3,[p.at]),
        {appendCells:{sheetId:audit.getSheetId(),rows:[{values:log.map(v=>({userEnteredValue:typeof v==='number'?{numberValue:v}:{stringValue:v}}))}],fields:'userEnteredValue'}}
      ]},ctx.book.getId());
    }else Sheets.Spreadsheets.Values.append({values:[log]},ctx.book.getId(),'AUDIT_LOG!A:J',{valueInputOption:'RAW'});
    return true;
  });
}


function integerInRange_(value,min,max){
  const n=Number(value);
  return /^\d+$/.test(String(value))&&Number.isSafeInteger(n)&&n>=min&&n<=max?n:null;
}

// Search only the date column and fetch the matching sections. Historical punches are never scanned.
function dateRecords_(book,name,dateCol,day,width){
  const s=book.getSheetByName(name),last=s.getLastRow();
  if(last<2)return [];
  const hits=s.getRange(2,dateCol,last-1,1).createTextFinder(day).matchEntireCell(true).findAll();
  const blocks=[];
  for(const n of hits.map(c=>c.getRow()).sort((a,b)=>a-b)){
    const prev=blocks[blocks.length-1];
    if(prev&&prev[1]===n-1)prev[1]=n;else blocks.push([n,n]);
  }
  return readRanges_(book,blocks.map(([a,b])=>name+'!A'+a+':'+width+b),'FORMATTED_VALUE').flat();
}
function readRanges_(book,ranges,render){
  let rows=[];
  for(let i=0;i<ranges.length;i+=60){
    const res=Sheets.Spreadsheets.Values.batchGet(book.getId(),{ranges:ranges.slice(i,i+60),valueRenderOption:render});
    rows=rows.concat(res.valueRanges.map(r=>r.values||[]));
  }
  return rows;
}

function typedCell_(v,index){
  if(v===undefined||v==='')return {};
  if(index>=8&&index<=10&&typeof v==='string'&&v.startsWith('='))return {userEnteredValue:{formulaValue:v}};
  const key=typeof v==='boolean'?'boolValue':typeof v==='number'?'numberValue':'stringValue';
  return {userEnteredValue:{[key]:v}};
}
function rowUpdate_(sheet,row,col,values){
  return {updateCells:{start:{sheetId:sheet.getSheetId(),rowIndex:row-1,columnIndex:col-1},
    rows:[{values:values.map((v,i)=>typedCell_(v,col+i-1))}],fields:'userEnteredValue'}};
}


const SLACK_HEADERS_=['Worker','Slack User ID','Work Date','Scheduled Clock In','Scheduled Clock Out','Clock In','Clock Out','Attendance Status','Clock In Reminder','Clock Out Reminder','Updated At'];
const SLACK_SETTINGS_=[
  ['SLACK_IN_ENABLED','FALSE','출근 워크플로 사용 TRUE/FALSE'],
  ['SLACK_OUT_ENABLED','FALSE','퇴근 워크플로 사용 TRUE/FALSE'],
  ['SLACK_IN_FIRST','09:25','기본 출근 시각 기준 첫 안내 HH:mm. 개인 일정에 같은 차이 적용'],
  ['SLACK_IN_SECOND','09:35','기본 출근 시각 기준 재안내 HH:mm'],
  ['SLACK_OUT_DELAY_MIN','5','예정 종료 + 승인 연장 후 안내까지의 분 (0~1440)'],
  ['SLACK_WINDOW_MIN','5','각 조회 창 길이 (1~60분). Slack 실행은 창당 한 번']
];
function setupSlackSchema_(book){
  const sheet=book.getSheetByName('SETTINGS'),rows=records_(book,'SETTINGS');
  const keys=new Set(rows.map(r=>r[0]));
  const missing=SLACK_SETTINGS_.filter(r=>!keys.has(r[0]));
  if(missing.length)sheet.getRange(sheet.getLastRow()+1,1,missing.length,3).setValues(missing);
  const start=rows.findIndex(r=>r[0]==='DEFAULT_START'&&!r[1]);
  if(start>=0)sheet.getRange(start+2,2).setValues([['09:30']]);
  table_(book,'SLACK_STATUS',SLACK_HEADERS_);
}
function slackSerial_(ms){return 25569+(ms+32400000)/86400000;}
function slackTime_(ms,day){
  if(ms==null)return '';
  const iso=new Date(ms+32400000).toISOString();
  return iso.slice(0,10)===day?iso.slice(11,16):iso.slice(0,16).replace('T',' ');
}
function slackFlag_(row,cutoff,starts,window,nightUntil){
  if(!starts.length||window===null)return false;
  const intervals=starts.map(t=>'AND(NOW()>='+slackSerial_(t)+',NOW()<'+slackSerial_(t+window*60000)+')');
  const dayCheck='C'+row+'=TEXT(NOW()-'+cutoff+'/24,"yyyy-mm-dd")';
  const validDay=nightUntil?'OR('+dayCheck+',AND(C'+row+'=TEXT(NOW()-'+cutoff+'/24-1,"yyyy-mm-dd"),NOW()<'+slackSerial_(nightUntil)+'))':dayCheck;
  return '=IFERROR(AND('+validDay+',ISNUMBER($L$2),NOW()>=$L$2,NOW()<$L$2+12/1440,OR('+intervals.join(',')+')),FALSE)';
}
function slackMemberRows_(rows){
  const activeRows=rows.filter(r=>r.some(v=>v!=='')),members=roster_(null,activeRows);
  const ids=activeRows.map(r=>String(r[8]||'').trim()),counts=new Map();
  ids.forEach(id=>counts.set(id,(counts.get(id)||0)+1));
  return members.map((m,i)=>Object.assign(m,{
    managed:m.active&&String(activeRows[i][7]||'').trim().toUpperCase()==='WORKER',
    slackId:/^[UW][A-Z0-9]{8,}$/.test(ids[i])&&counts.get(ids[i])===1?ids[i]:'',
    opted:enabled_(activeRows[i][9])
  }));
}
function slackRow_(m,day,punch,schedule,settings,now){
  const base=[m.name,m.managed&&m.opted?m.slackId:'',day,'','','','','근무 대상 아님',false,false];
  if(!m.managed)return base;
  if(schedule===false||punch===false){base[7]='확인 필요';return base;}
  const {arrive,leave}=punch;
  const d=reportDay_(m,day,arrive,leave,schedule,settings,now);
  const absence=String(d.absence||'').trim();
  const approved=schedule&&schedule[5]!==''&&schedule[5]!=null?integerInRange_(schedule[5],0,1440):0;
  base[3]=slackTime_(d.scheduleStart,day);base[4]=slackTime_(d.scheduleEnd,day);
  base[5]=slackTime_(arrive?.t,day);base[6]=slackTime_(leave?.t,day);
  const fullLeave=absence==='휴가'||absence==='휴무';
  const partial=absence==='반차'&&minutes_(schedule[2])!==null&&minutes_(schedule[3])!==null;
  const due=closeDue_(m,day,schedule,settings);
  if(arrive&&!leave&&(punch.closed||now>=due)){base[7]='퇴근 미기록';return base;}
  if((leave&&(!arrive||leave.t<arrive.t))||(fullLeave&&arrive)||
     (absence&&!fullLeave&&!partial&&!['야간근무','승인 야간근무','근무'].includes(absence))||(!absence&&Number(schedule?.[7])>0)||
     approved===null||(d.scheduled&&d.scheduleStart===null)){
    base[7]='확인 필요';return base;
  }
  base[7]=fullLeave?absence:leave?'퇴근 완료':arrive?'근무 중':d.scheduled?'미출근':settings.DEFAULT_DAYS?'휴무':'근무 대상 아님';
  if(!base[1]||!d.scheduled||fullLeave)return base;
  const window=integerInRange_(settings.SLACK_WINDOW_MIN,1,60),cutoff=Number(settings.DAY_CUTOFF_HOUR);
  const first=minutes_(settings.SLACK_IN_FIRST),second=minutes_(settings.SLACK_IN_SECOND),usual=minutes_(settings.DEFAULT_START);
  if(base[7]==='미출근'&&enabled_(settings.SLACK_IN_ENABLED)&&usual!==null&&first!==null&&second!==null&&window!==null&&second-first>=window){
    const starts=[first,second].map(t=>d.scheduleStart+(t-usual)*60000);
    base[8]=slackFlag_(m.slot+1,cutoff,starts,window);
  }
  const delay=integerInRange_(settings.SLACK_OUT_DELAY_MIN,0,1440);
  if(base[7]==='근무 중'&&enabled_(settings.SLACK_OUT_ENABLED)&&d.scheduleEnd!==null&&d.scheduleEnd>d.scheduleStart&&delay!==null){
    const start=d.scheduleEnd+(approved+delay)*60000;
    const endWindow=Math.min(window,(due-start)/60000);
    if(window!==null&&endWindow>0)base[9]=slackFlag_(m.slot+1,cutoff,[start],endWindow,Number.isFinite(due)&&due>dayEnd_(day,settings)?due:null);
  }
  return base;
}

function slackProjection_(book,only,now){
  const [memberRows,settingsRows]=readRanges_(book,['MEMBERS!A2:J','SETTINGS!A2:B'],'FORMATTED_VALUE');
  const settings=Object.fromEntries(settingsRows),day=today_(now,settings);
  const members=slackMemberRows_(memberRows).filter(m=>!only||only.has(m.id));
  const current=slackDayProjection_(book,members,day,settings,now);
  const priorDay=shiftDay_(day,-1),previous=closeSchedules_(book,priorDay);
  const night=members.filter(m=>{
    const row=current.get(m.slot+1),due=closeDue_(m,priorDay,previous.get(m.id),settings);
    return m.managed&&!row[5]&&!row[6]&&Number.isFinite(due)&&now<due;
  });
  if(night.length){
    const prior=slackDayProjection_(book,night,priorDay,settings,now,previous);
    for(const [n,row] of prior)if(row[7]==='근무 중')current.set(n,row);
  }
  return current;
}
function slackDayProjection_(book,members,day,settings,now,schedules){
  schedules=schedules||closeSchedules_(book,day);
  const fixes=new Map();
  // Corrections are written as RAW integer milliseconds; formatted cells can contain grouping separators.
  for(const r of dateRecords_(book,'AUDIT_LOG',4,day,'J'))fixes.set(r[1],Number(String(r[6]).replace(/,/g,'')));
  const month=monthSheet_(book,day,false,1),stride=month?eventStride_(month):6;
  const max=month?month.getMaxRows():0;
  const targets=members.filter(m=>m.managed&&rowNum_(m,day)<=max);
  const range=(m,a,b)=>{const n=rowNum_(m,day);return month.getName()+'!'+a+n+':'+b+n;};
  const parts=stride===6?[['A',month&&month.getMaxColumns()>=15?'O':'L']]:[['A','F'],['M','R']];
  if(stride===12&&month.getMaxColumns()>=27)parts.push(['Y','AA']);
  const slice=readRanges_(book,targets.flatMap(m=>parts.map(([a,b])=>range(m,a,b))),'UNFORMATTED_VALUE');
  const rawByMember=new Map(targets.map((m,i)=>{
    const cells=[];
    parts.forEach((_,j)=>(slice[i*parts.length+j][0]||[]).forEach((v,k)=>{cells[j*6+k]=v;}));
    return [m.id,cells];
  }));
  const result=new Map();
  for(const m of members){
    const raw=rawByMember.get(m.id)||[];
    function effective(kind,start){
      const e=parseEvent_(raw.slice(start,start+6),m,day,kind);
      if(!e)return null;
      const t=fixes.has(e.id)?fixes.get(e.id):e.received;
      if(!Number.isSafeInteger(t)||(today_(t,settings)!==day&&!(kind==='OUT'&&today_(t,settings)===shiftDay_(day,1))))throw Error('근태 시각 확인 필요');
      return {t:t};
    }
    let punch;
    try{punch={arrive:effective('IN',0),leave:effective('OUT',6)||(Number(raw[14])?{t:Number(raw[14])}:null),closed:!!raw[13]};}catch(err){punch=false;}
    result.set(m.slot+1,slackRow_(m,day,punch,schedules.get(m.id),settings,now));
  }
  return result;
}

function slackPublish_(book,rows,full,now){
  const s=book.getSheetByName('SLACK_STATUS');
  if(!s||s.getRange(1,1,1,11).getDisplayValues()[0].join('|')!==SLACK_HEADERS_.join('|'))throw Error('SLACK_STATUS 헤더를 확인하세요.');
  if(!full&&!rows.size)return;
  const end=Math.max(2,...rows.keys(),full?s.getLastRow():0);
  if(end>s.getMaxRows())s.insertRowsAfter(s.getMaxRows(),end-s.getMaxRows());
  const start=full?2:Math.min(...rows.keys());
  const [old]=readRanges_(book,['SLACK_STATUS!A'+start+':K'+end],'FORMULA');
  const requests=[];
  for(let n=start;n<=end;n++){
    const before=old[n-start]||[],after=rows.get(n);
    if(!after){
      if(full&&before.some(v=>v!==''))requests.push(rowUpdate_(s,n,1,Array(11).fill('')));
      continue;
    }
    if(after.every((v,i)=>v===(before[i]??''))&&before[10])continue;
    requests.push(rowUpdate_(s,n,1,after.concat('=MAX($L$2,'+slackSerial_(now)+')')));
  }
  // Only a successful, full snapshot can renew the file-wide freshness deadline.
  if(full)requests.push(rowUpdate_(s,2,12,[slackSerial_(now)]));
  if(requests.length)Sheets.Spreadsheets.batchUpdate({requests:requests},book.getId());
}
function slackFormat_(book,s){
  book.setSpreadsheetLocale('ko_KR');
  book.setSpreadsheetTimeZone(AB_ZONE);
  book.setRecalculationInterval(SpreadsheetApp.RecalculationInterval.MINUTE);
  s.getRange('K2:K').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  s.getRange('L1').setValues([['Last full sync']]);
  s.hideColumns(12);
}
// A spreadsheet-scoped unique metadata ID serializes writers without ever taking the punch lock.
const SLACK_LEASE_ID_=7102501;
function slackRelease_(dest,ticket){
  const lookup={metadataId:SLACK_LEASE_ID_,metadataKey:'attendance.slack.writer',metadataValue:ticket};
  Sheets.Spreadsheets.batchUpdate({requests:[{deleteDeveloperMetadata:{dataFilter:{developerMetadataLookup:lookup}}}]},dest);
}
function slackAcquire_(dest){
  const cache=CacheService.getScriptCache(),key='slack-writer:'+dest;
  if(cache.get(key))return '';
  const ticket=(Date.now()+7*60000)+'/'+Utilities.getUuid();
  const metadata={metadataId:SLACK_LEASE_ID_,metadataKey:'attendance.slack.writer',metadataValue:ticket,visibility:'PROJECT',location:{spreadsheet:true}};
  try{
    Sheets.Spreadsheets.batchUpdate({requests:[{createDeveloperMetadata:{developerMetadata:metadata}}]},dest);
  }catch(err){
    const current=Sheets.Spreadsheets.DeveloperMetadata.get(dest,SLACK_LEASE_ID_);
    if(current.metadataKey!==metadata.metadataKey)throw err;
    if(Number(current.metadataValue.split('/')[0])<Date.now())slackRelease_(dest,current.metadataValue);
    return '';
  }
  cache.put(key,ticket,10);
  return ticket;
}
function slackSync_(queuedOnly){
  const p=PropertiesService.getScriptProperties(),dest=p.getProperty('AB_SLACK_BOOK');
  if(!dest)return false;
  const ticket=slackAcquire_(dest);
  if(!ticket)return false;
  let source,output;
  try{
    const now=Date.now();
    source=SpreadsheetApp.openById(p.getProperty('AB_BOOK'));
    if(source.getId()===dest)throw Error('Slack 전용 파일 연결을 확인하세요.');
    output=SpreadsheetApp.openById(dest);
    for(let round=0;round<2;round++){
      const pending=Object.entries(p.getProperties()).filter(([k])=>k.startsWith('AB_SLACK_DIRTY/'));
      const full=!queuedOnly&&round===0;
      if(!full&&!pending.length)break;
      const observed=round?Date.now():now;
      const rows=slackProjection_(source,full?null:new Set(pending.map(pair=>pair[1])),observed);
      slackPublish_(output,rows,full,observed);
      slackPublish_(source,rows,full,observed);
      pending.forEach(([key])=>p.deleteProperty(key));
    }
    return true;
  }catch(err){
    // If the connector file is unavailable, its existing flags expire on their own.
    for(const book of [output,source]){
      try{if(book)book.getSheetByName('SLACK_STATUS').getRange('L2').setValue(0);}catch(ignored){}
    }
    throw err;
  }finally{
    slackRelease_(dest,ticket);
    CacheService.getScriptCache().remove('slack-writer:'+dest);
  }
}
function slackStatusTick_(){slackSync_(null);}
function slackStatusEdited_(e){
  const name=e.range.getSheet().getName();
  if(['MEMBERS','SETTINGS','SCHEDULE','AUDIT_LOG'].includes(name)||/^EVENTS_\d{6}$/.test(name))slackSync_(null);
}
function refreshMySlackStatus(kind){
  const p=PropertiesService.getScriptProperties();
  if(!p.getProperty('AB_SLACK_BOOK')||!['IN','OUT'].includes(kind))return;
  const ctx=context_(false),day=today_(Date.now(),ctx.settings);
  // Separate keys for IN and OUT prevent a completed IN publication from clearing a later OUT.
  p.setProperty('AB_SLACK_DIRTY/'+day+'/'+kind+'/'+ctx.member.slot,ctx.member.id);
  if(!slackSync_(true)){Utilities.sleep(1000);slackSync_(true);}
}
function refreshSlackWorkflow(){context_(true);return slackSync_(null);}
function setupSlackWorkflow(){
  const ctx=context_(true),p=PropertiesService.getScriptProperties();
  if(Session.getEffectiveUser().getEmail().toLowerCase()!==ctx.member.email)throw Error('배포자 계정의 편집기에서 실행하세요.');
  const installer=LockService.getUserLock();
  if(!installer.tryLock(5000))throw Error('다른 설치가 진행 중입니다. 잠시 후 다시 실행하세요.');
  try{
    setupSlackSchema_(ctx.book);
    let id=p.getProperty('AB_SLACK_BOOK'),out;
    if(id===ctx.book.getId())throw Error('Slack 전용 파일은 근태 원본과 분리해야 합니다.');
    if(id)out=SpreadsheetApp.openById(id);
    else{
      out=SpreadsheetApp.create('Attendance Board · Slack 알림');
      out.getSheets()[0].setName('SLACK_STATUS');
      p.setProperty('AB_SLACK_BOOK',out.getId());
    }
    if(out.getSheets().some(s=>s.getName()!=='SLACK_STATUS'))throw Error('Slack 전용 파일에는 SLACK_STATUS 탭만 두세요.');
    slackFormat_(out,table_(out,'SLACK_STATUS',SLACK_HEADERS_));
    slackFormat_(ctx.book,ctx.book.getSheetByName('SLACK_STATUS'));
    const handlers=ScriptApp.getProjectTriggers().map(t=>t.getHandlerFunction());
    if(!handlers.includes('slackStatusTick_'))ScriptApp.newTrigger('slackStatusTick_').timeBased().everyMinutes(5).create();
    if(!handlers.includes('slackStatusEdited_'))ScriptApp.newTrigger('slackStatusEdited_').forSpreadsheet(ctx.book).onEdit().create();
    console.log('Slack Workflow에서 선택할 전용 파일 '+out.getUrl());
  }finally{installer.releaseLock();}
  if(!slackSync_(null))throw Error('초기 상태 갱신 대기 중입니다. refreshSlackWorkflow를 실행하세요.');
}

const AB_PAGES_ = {
  "Admin": "<!doctype html><html lang=\"ko\"><head><meta charset=\"utf-8\"><?!= part_('Common') ?>\n<style>\nbody{background:#f4f5ef}main{max-width:1580px;margin:auto;padding:clamp(12px,3vw,38px)}header,.bar,nav,.numbers{display:flex;align-items:center;flex-wrap:wrap;gap:8px}header,.bar{justify-content:space-between}header{border-bottom:1px solid #b9c7bd;padding-bottom:12px}h1{font-family:Georgia,serif;font-size:clamp(27px,4vw,42px);margin:0;color:#203f39}h2{margin:0}.bar{margin:20px 0 12px}button,input,select{border:1px solid #b4c5ba;background:#fff;color:#29463c;border-radius:5px;padding:6px 9px}nav button[aria-pressed=true],.dates button[aria-pressed=true]{background:#294f42;color:#fff}.numbers{gap:0;margin:12px 0}.metric{border-left:2px solid #b5c7bd;margin:5px 0;padding:0 16px}.metric strong{display:block;font-size:22px}.tablebox{overflow:auto;max-height:64vh;position:relative;border:1px solid #c7d1c6;border-radius:6px;background:white}table{border-collapse:separate;border-spacing:0;width:100%;font-size:13px}th,td{white-space:nowrap;text-align:left;padding:6px 8px;border-bottom:1px solid #dde5df}thead th{position:sticky;top:0;z-index:2;background:#e1e8df}tbody th{position:sticky;left:0;z-index:1;background:#f7f9f4}thead th:first-child{left:0;z-index:3}td button{padding:2px 4px}.dates{display:grid;grid-template-columns:repeat(7,minmax(0,1fr));gap:3px}.dates button{text-align:left;min-height:62px;white-space:normal}.dates small{display:block;color:inherit;font-size:11px} .detail{background:#fff;margin:12px 0;padding:12px}.detail label{display:inline-grid;font-size:12px;margin:5px}.two{display:grid;gap:2px}.matrix td button{display:grid;text-align:left;gap:2px;background:none;border:0}.matrix .stamp{font-size:10px}summary{font-weight:600}.guide{margin:8px 0;font-size:13px}button.link{border:0;background:none;text-decoration:underline}.cell{display:grid;justify-items:start;gap:2px}@media(max-width:650px){.dates button{padding:3px;font-size:12px}.metric{padding:0 8px}}\n</style></head><body><main><header><span class=\"brand\">Attendance Board</span><span>관리자 근태부</span></header><div class=\"bar\"><h1 id=\"heading\">Daily Register</h1><nav id=\"nav\"></nav></div><div class=\"bar\"><label>조회 날짜 <input type=\"date\" id=\"date\"></label><button id=\"reload\">새로고침</button></div><p id=\"status\" role=\"status\"></p><section id=\"body\"></section><section id=\"detail\" class=\"detail\" hidden></section></main>\n<script>\nconst $=id=>document.getElementById(id);\nlet report=null,view='Daily Register',sequence=0;\nconst esc=s=>String(s??'').replace(/[&<>\"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','\"':'&quot;',\"'\":'&#39;'})[c]);\nconst names=()=>Object.fromEntries(report.members.map(m=>[m.id,m.name]));\nfunction dateSeoul(){return new Intl.DateTimeFormat('sv-SE',{timeZone:'Asia/Seoul'}).format(new Date());}\nfunction stamp(r,kind){\n  const e=kind==='IN'?r.arrive:r.leave,label=kind==='IN'?r.inStamp:r.outStamp;\n  return '<span class=\"stamp '+(kind==='OUT'?'out':'')+'\">'+esc(label)+(e?' '+stampTime(e.t):'')+'</span>';\n}\nfunction nav(){\n  $('nav').innerHTML=['Daily Register','Calendar','Monthly Matrix'].map(v=>'<button data-view=\"'+v+'\" aria-pressed=\"'+(v===view)+'\">'+v+'</button>').join('');\n  $('heading').textContent=view;\n}\nfunction daily(day){\n  const rows=report.rows.filter(r=>r.day===day),n=names(),worked=rows.filter(r=>r.arrive);\n  const metrics=[['근무 예정',rows.filter(r=>r.scheduled).length],['출근 완료',worked.length],['현재 근무',worked.filter(r=>!r.leave&&!r.autoClosed&&day===report.today).length],['퇴근 완료',worked.filter(r=>r.leave).length],['미출근',rows.filter(r=>r.scheduled&&!r.arrive).length],['지각',rows.filter(r=>r.inStamp==='지각').length],['휴가·휴무',rows.filter(r=>r.absence).length],['기록 누락',rows.filter(r=>r.missing).length]];\n  return '<div class=\"numbers\">'+metrics.map(([k,v])=>'<div class=\"metric\"><small>'+esc(k)+'</small><strong>'+v+'</strong></div>').join('')+'</div>' + '<div class=\"tablebox\"><table><thead><tr>'+['팀원','예정 출퇴근','출근','퇴근','경과','인정','특이사항'].map(s=>'<th>'+s+'</th>').join('')+'</tr></thead><tbody>'+rows.map(r=>'<tr><th><button class=\"link\" data-detail=\"'+esc(r.member)+'\" data-day=\"'+day+'\">'+esc(n[r.member])+'</button></th><td>'+stampTime(r.scheduleStart)+' / '+stampTime(r.scheduleEnd)+'</td><td>'+stamp(r,'IN')+'</td><td>'+stamp(r,'OUT')+'</td><td>'+(r.elapsed===null?(r.autoClosed?'미확정':'—'):durationLabel(r.elapsed))+'</td><td>'+durationLabel(r.credit)+'</td><td>'+esc(r.notes)+'</td></tr>').join('')+'</tbody></table></div>';\n}\nfunction calendar(day){\n  const first=new Date(report.month+'-01T12:00:00Z').getUTCDay();\n  let h='<div class=\"dates\">'+['일','월','화','수','목','금','토'].map(x=>'<small>'+x+'</small>').join('')+'<i></i>'.repeat(first);\n  for(let d=1;d<=report.days;d++){\n    const date=report.month+'-'+String(d).padStart(2,'0'),rows=report.rows.filter(r=>r.day===date&&r.arrive);\n    h+='<button data-date=\"'+date+'\" aria-pressed=\"'+(date===day)+'\"><b>'+d+'</b> · '+rows.length+'명<small>퇴근 '+rows.filter(r=>r.leave).length+'명</small></button>';\n  }\n  return h+'</div><h3>'+esc(day)+' 근무자</h3><p>'+report.rows.filter(r=>r.day===day&&r.arrive).map(r=>esc(names()[r.member])).join(', ')+'</p><button data-view=\"Daily Register\">이 날짜의 Daily Register</button>'+daily(day);\n}\nfunction matrix(){\n  let h='<div class=\"tablebox\"><table class=\"matrix\"><thead><tr><th>팀원</th><th>인정 / 경과</th><th>근무일 · 지각 · 조퇴 · 누락</th><th>승인연장 · 휴가/휴무</th>';\n  for(let d=1;d<=report.days;d++){const date=report.month+'-'+String(d).padStart(2,'0');h+='<th><button data-daily=\"'+date+'\">'+d+'일</button></th>';}\n  h+='</tr></thead><tbody>';\n  for(const m of report.members){\n    const rows=report.rows.filter(r=>r.member===m.id),worked=rows.filter(r=>r.arrive),unknown=worked.filter(r=>r.credit===null).length;\n    h+='<tr><th>'+esc(m.name)+'</th><td>'+durationLabel(worked.reduce((s,r)=>s+(r.credit||0),0))+(unknown?' ('+unknown+'일 미확정)':'')+' / '+durationLabel(worked.reduce((s,r)=>s+(r.elapsed||0),0))+'</td><td>'+[worked.length,rows.filter(r=>r.inStamp==='지각').length,rows.filter(r=>r.outStamp==='조기퇴근').length,rows.reduce((s,r)=>s+r.missing,0)].join(' / ')+'</td><td>'+durationLabel(rows.reduce((s,r)=>s+(r.extra||0),0))+' / '+rows.reduce((s,r)=>s+(r.leaveDays??(r.absence==='휴무'||r.absence==='휴가'?1:0)),0)+'일</td>';\n    for(const r of rows)h+='<td><button data-detail=\"'+esc(m.id)+'\" data-day=\"'+r.day+'\">'+stamp(r,'IN')+stamp(r,'OUT')+esc(r.absence)+'</button></td>';\n    h+='</tr>';\n  }\n  return h+'</tbody></table></div>';\n}\nfunction render(){nav();$('detail').hidden=true;if(!report)return;const day=$('date').value;$('body').innerHTML=view==='Calendar'?calendar(day):view==='Monthly Matrix'?matrix():daily(day);}\nasync function load(){\n  if(!$('date').value)return;\n  const seq=++sequence;$('status').textContent='근태부를 불러오고 있습니다.';$('body').replaceChildren();$('detail').hidden=true;\n  try{const result=await rpc('monthlyReport',$('date').value.slice(0,7));if(seq!==sequence)return;report=result;$('status').textContent='';render();}\n  catch(e){if(seq===sequence){report=null;$('status').textContent=e.message||'조회 실패';}}\n}\nfunction detail(id,day){\n  const r=report.rows.find(r=>r.member===id&&r.day===day),d=$('detail');d.hidden=false;\n  d.innerHTML='<h3>'+esc(names()[id])+' · '+day+'</h3><p>'+esc(r.notes)+'</p>'+['IN','OUT'].map(k=>{\n    const e=k==='IN'?r.arrive:r.leave;if(!e&&!(k==='OUT'&&r.closedAt&&r.arrive))return '<p>'+k+' 기록 없음</p>';\n    const closure=k==='OUT'&&r.closedAt?'<p>마감 기준 '+esc(new Date(r.closeDue).toLocaleString('ko-KR',{timeZone:'Asia/Seoul'}))+' · 자동 처리 '+esc(new Date(r.closedAt).toLocaleString('ko-KR',{timeZone:'Asia/Seoul'}))+'</p>':'';\n    return closure+'<p>'+stamp(r,k)+(e?.original?' 최초 '+stampTime(e.original):'')+' '+esc(e?.reason)+'</p><form data-edit=\"'+k+'\"><label>확인된 실제 시각(서울)<input type=\"datetime-local\" name=\"at\" required></label><label>정정 사유<input name=\"reason\" maxlength=\"240\" required></label><button>정정 기록</button></form>';\n  }).join('');\n  d.querySelectorAll('form').forEach(f=>f.onsubmit=async ev=>{ev.preventDefault();const k=f.dataset.edit,e=k==='IN'?r.arrive:r.leave;f.querySelector('button').disabled=true;\n    try{await rpc('correctAttendance',{day:day,member:id,kind:k,event:e?.id||'manual-out/'+r.arrive.id,before:e?.t??null,at:Date.parse(f.elements.at.value+':00+09:00'),reason:f.elements.reason.value});rpc('refreshSlackWorkflow').catch(()=>{});await load();}catch(err){$('status').textContent=err.message;f.querySelector('button').disabled=false;}});\n  d.scrollIntoView({block:'nearest'});\n}\ndocument.addEventListener('click',e=>{const b=e.target.closest('button');if(!b)return;if(b.dataset.view){view=b.dataset.view;render();}if(b.dataset.date||b.dataset.daily){$('date').value=b.dataset.date||b.dataset.daily;if(b.dataset.daily)view='Daily Register';render();}if(b.dataset.detail)detail(b.dataset.detail,b.dataset.day);});\n$('date').value=dateSeoul();$('date').onchange=()=>{if(report&&report.month===$('date').value.slice(0,7))render();else load();};$('reload').onclick=load;nav();load();\n</script></body></html>\n",
  "Common": "<style>\n:root{color-scheme:light;font:15px/1.5 system-ui,\"Malgun Gothic\",sans-serif;color:#19363b;background:#edf2f1}*{box-sizing:border-box}body{margin:0}button,input,select{font:inherit}button{cursor:pointer}button:focus-visible,a:focus-visible{outline:3px solid #d88936;outline-offset:3px}button:disabled{cursor:default;opacity:.55}.sheet{background:#fff;border:1px solid #c9d7d5;border-radius:12px}.muted,small{color:#526967}.brand{font-weight:750;color:#345954;letter-spacing:.03em}.stamp{display:inline-block;border:1.5px solid currentColor;border-radius:4px;box-shadow:inset 0 0 0 1px #fff,inset 0 0 0 2px #cad9d5;padding:2px 6px;line-height:1.45;color:#1d6556;font-weight:650;white-space:nowrap;font-size:.84em}.stamp.out{color:#426183}.flag{color:#9d5429}button.primary{background:#145d4e;color:white;border:none;border-radius:8px;font-weight:700;padding:12px 18px}.error{color:#983f29}.mono,time{font-variant-numeric:tabular-nums}\n</style>\n<script>\nfunction rpc(name,...args){return new Promise((ok,fail)=>{google.script.run.withSuccessHandler(ok).withFailureHandler(fail)[name](...args);});}\nfunction stampTime(ms){return ms?new Intl.DateTimeFormat('ko-KR',{timeZone:'Asia/Seoul',hour:'2-digit',minute:'2-digit',hourCycle:'h23'}).format(ms):'—';}\nfunction durationLabel(min){if(min===null||min===undefined)return '미확정';return Math.floor(min/60)+'시간 '+Math.floor(min%60)+'분';}\n</script>\n",
  "Measure": "<!doctype html><html lang=\"ko\"><head><meta charset=\"utf-8\"><?!= part_('Common') ?><style>main{max-width:850px;margin:24px auto;padding:18px}.sheet{padding:20px;margin:12px 0}label,button{margin:5px}button,select{padding:7px}pre{white-space:pre-wrap;max-height:360px;overflow:auto}progress{width:100%}</style></head><body><main><span class=\"brand\">Attendance Board · 개발 환경</span><h1>출퇴근 응답시간 측정</h1><div class=\"sheet\"><h2>활성 세션 연동 확인</h2><p>현재 테스트 관리자의 모의 Listing 세션을 조작합니다. 같은 계정의 작업자 창에서 퇴근 차단 및 해제를 확인하세요.</p><button id=\"start\">모의 작업 시작</button><button id=\"pause\">모의 작업 중지</button><output id=\"sess\"></output></div><div class=\"sheet\"><h2>동시 출퇴근 측정</h2><p>합성 작업자의 출근·퇴근을 실제 저장 함수로 실행합니다. 개인 근태 시트와 분리된 새 측정 파일을 만듭니다. 한 브라우저의 병렬 요청 수와 실제 사용자 수를 구분합니다.</p><label>전체 슬롯 <select id=\"count\"><option>4</option><option>40</option><option>80</option></select></label><label>동시 요청 <select id=\"parallel\"><option>1</option><option>5</option><option>10</option></select></label><button class=\"primary\" id=\"run\">측정 시작</button><progress id=\"progress\" value=\"0\" max=\"1\"></progress><p id=\"status\" role=\"status\"></p><pre id=\"result\"></pre><button disabled id=\"export\">측정 결과 JSON 받기</button></div></main>\n<script>\nconst el=id=>document.getElementById(id);let result=null;\nfor(const [id,action] of [['start','START'],['pause','PAUSE']])el(id).onclick=async()=>{try{el('sess').textContent=await rpc('sandboxSession',action);}catch(e){el('sess').textContent=e.message;}};\nfunction summary(rows){\n  const stats={};\n  for(const kind of ['IN','OUT']){\n    const group=rows.filter(r=>r.kind===kind),ordered=group.filter(r=>r.ok).map(r=>r.ackMs).sort((a,b)=>a-b);\n    const q=p=>ordered.length?ordered[Math.ceil(ordered.length*p)-1]:null;\n    stats[kind]={n:group.length,succeeded:ordered.length,failed:group.length-ordered.length,p50:q(.5),p95:q(.95),max:q(1)};\n  }return stats;\n}\nel('run').onclick=async()=>{\n  el('run').disabled=true;el('export').disabled=true;el('result').textContent='';\n  const count=+el('count').value,parallel=+el('parallel').value,rows=[];\n  try{\n    el('status').textContent='회차 준비 중';const trial=await rpc('prepareMeasurement',count);\n    el('progress').max=count*2;el('progress').value=0;\n    for(const kind of ['IN','OUT']){\n      let next=0;\n      async function runOne(){\n        while(next<count){\n          const slot=++next,p={kind:kind,day:trial.day,id:trial.day+'/'+kind+'/'+crypto.randomUUID()};\n          const t=performance.now(),row={slot:slot,kind:kind,ok:false};rows.push(row);\n          const saving=rpc('measurePunch',trial.id,slot,p);\n          try{\n            const r=await saving;row.ackMs=Math.round(performance.now()-t);row.serverMs=r.serverMs;row.ok=r.ok&&r.own;\n          }catch(e){row.ackMs=Math.round(performance.now()-t);}\n          el('progress').value++;el('status').textContent='저장 응답 '+el('progress').value+' / '+count*2;\n        }\n      }\n      await Promise.all(Array.from({length:parallel},runOne));\n    }\n    await rpc('finishMeasurement',trial.id);\n    result={time:new Date().toISOString(),context:'Apps Script / synthetic members / one browser',count:count,parallel:parallel,summary:summary(rows),samples:rows};\n    el('result').textContent=JSON.stringify(result.summary,null,2);el('status').textContent='완료 · 브라우저 요청 시작부터 저장 응답까지(ms)';el('export').disabled=false;\n  }catch(e){el('status').textContent=e.message;}finally{el('run').disabled=false;}\n};\nel('export').onclick=()=>{const u=URL.createObjectURL(new Blob([JSON.stringify(result,null,2)],{type:'application/json'}));const a=document.createElement('a');a.href=u;a.download='attendance-measurement.json';a.click();setTimeout(()=>URL.revokeObjectURL(u),1000);};\n</script></body></html>\n",
  "Worker": "<!doctype html><html lang=\"ko\"><head><meta charset=\"utf-8\"><?!= part_('Common') ?>\n<style>\nmain{width:min(100% - 28px,440px);margin:clamp(14px,7vh,64px) auto}.top{display:flex;align-items:center;justify-content:space-between;margin-bottom:12px}article{overflow:hidden}.hero{background:#173f42;color:#fff;padding:24px}.hero p{margin:0;color:#cde1dd}.hero time{display:block;font-size:clamp(42px,12vw,64px);letter-spacing:-.06em;font-weight:550}.content{padding:22px}h1{font-size:21px;margin:0 0 6px}.times{display:grid;grid-template-columns:repeat(3,1fr);gap:8px;margin:20px 0}.times dd{margin:4px 0 0;font-variant-numeric:tabular-nums;font-weight:650}.times dt{font-size:12px;color:#526967}button.primary{width:100%;font-size:18px}#msg{min-height:1.4em;font-size:13px;margin:8px 0}\n</style></head><body><main><div class=\"top\"><span class=\"brand\">Attendance Board</span></div><article class=\"sheet\"><div class=\"hero\"><p id=\"day\">근무일 확인 중</p><time id=\"clock\">--:--:--</time></div><div class=\"content\"><h1 id=\"name\">근태 확인 중</h1><span id=\"state\">계정을 확인하고 있습니다.</span><dl class=\"times\"><div><dt>출근</dt><dd id=\"in\">—</dd></div><div><dt>퇴근</dt><dd id=\"out\">—</dd></div><div><dt>경과시간</dt><dd id=\"elapsed\">—</dd></div></dl><p id=\"msg\" role=\"status\"></p><button class=\"primary\" id=\"punch\" disabled>불러오는 중</button></div></article></main>\n<script>\nconst el=id=>document.getElementById(id);\nlet model=null,busy=false,generation=0,offset=0,lastLoad=0,refreshDelay=10000,unresolved=null,pageActive=true;\nconst clockNow=()=>Date.now()+offset;\nfunction formatClock(){const now=clockNow();el('clock').textContent=new Date(now).toLocaleTimeString('ko-KR',{timeZone:'Asia/Seoul',hourCycle:'h23'});el('elapsed').textContent=model?.closed?'미확정':model?.IN?durationLabel(Math.max(0,((model.OUT?.received||now)-model.IN.received)/60000)):'—';}\nfunction draw(){\n  if(!model)return;\n  el('name').textContent=model.name;el('day').textContent=model.day+' · 서울';el('in').textContent=stampTime(model.IN?.received);el('out').textContent=stampTime(model.OUT?.received);\n  const status=model.OUT?'퇴근 완료':model.closed?'퇴근 미기록':model.IN?'근무 중':'출근 전';\n  el('state').textContent=status;\n  const blocked=!!model.IN&&!model.OUT&&['ACTIVE','UNKNOWN'].includes(model.listing);\n  el('punch').disabled=busy||!!model.OUT||model.closed||blocked||model.paused;\n  el('punch').textContent=busy?'기록 확인 중…':model.closed?'자동 마감':model.OUT?'기록 완료':model.IN?'퇴근하기':'출근하기';\n  if(model.closed)el('msg').textContent='퇴근 기록 없이 마감되었습니다. 실제 퇴근 시각은 관리자에게 정정을 요청해 주세요.';\n  if(blocked)el('msg').textContent=model.listing==='ACTIVE'?'진행 중인 작업 세션이 있습니다. Listing Board에서 작업을 중지한 후 퇴근해 주세요.':'Listing 작업 상태를 확인 중입니다. 잠시 후 다시 확인합니다.';\n  if(blocked&&model.listingUrl){const link=document.createElement('a');link.href=model.listingUrl;link.target='_blank';link.rel='noopener';link.textContent='Listing Board 열기';el('msg').append(' ',link);}\n  if(model.paused)el('msg').textContent='관리자가 근태 접수를 일시 중지했습니다.';\n  formatClock();\n}\nfunction remember(p){try{if(p)sessionStorage.setItem('ab-pending',JSON.stringify(p));else sessionStorage.removeItem('ab-pending');}catch(e){}}\nfunction recalled(){try{return JSON.parse(sessionStorage.getItem('ab-pending'));}catch(e){return null;}}\nfunction syncReminder(kind){if(model?.slackEnabled)rpc('refreshMySlackStatus',kind).catch(()=>{});}\nasync function refresh(){\n  if(busy)return;\n  const gen=++generation;lastLoad=Date.now();\n  try{\n    const m=await rpc('workerState');\n    if(busy||gen!==generation)return;\n    model=m;offset=m.now-Date.now();el('msg').textContent='';\n    if(unresolved){\n      if(m[unresolved.kind]||m.day!==unresolved.day){\n        if(m.day===unresolved.day&&m[unresolved.kind])syncReminder(unresolved.kind);\n        unresolved=null;remember(null);\n      }\n      else el('msg').textContent='이전 요청이 아직 확인되지 않았습니다. 다시 누르면 서버가 중복 기록을 확인합니다.';\n    }\n    draw();\n    refreshDelay=model.listing==='IDLE'?10000:Math.min(refreshDelay*2,40000);\n  }catch(e){if(gen===generation){el('msg').textContent='상태를 읽지 못했습니다. 사내 계정과 연결을 확인하세요.';el('punch').disabled=true;if(model)model.listing='UNKNOWN';}}\n}\nasync function punch(){\n  if(busy||!model||el('punch').disabled)return;\n  if(clockNow()>=model.until){await refresh();return;}\n  busy=true;++generation;\n  const kind=model.IN?'OUT':'IN',day=model.day;\n  const p=unresolved?.day===day&&unresolved.kind===kind?unresolved:{day:day,kind:kind,id:day+'/'+kind+'/'+crypto.randomUUID()};\n  remember(p);unresolved=p;\n  el('msg').textContent='근태 기록을 저장하고 있습니다.';draw();\n  let result;\n  try{\n    try{result=await rpc('savePunch',p);}catch(e){\n      el('msg').textContent='서버에 저장된 결과를 확인하고 있습니다.';\n      for(const delay of [0,700,1600]){\n        if(delay)await new Promise(r=>setTimeout(r,delay));\n        try{result=await rpc('punchStatus',p.day,p.kind,p.id);}catch(ignored){}\n        if(result?.ok)break;\n      }\n      if(!result?.ok)throw Error('미확정');\n    }\n    if(!pageActive)return;\n    if(!result.ok){\n      el('msg').textContent=result.reason==='ACTIVE'?'진행 중인 작업 세션이 있습니다. Listing Board에서 먼저 중지해 주세요.':'현재 근무일과 출퇴근 순서를 다시 확인해 주세요.';\n      if(result.reason==='ACTIVE')model.listing='ACTIVE';\n      if(result.reason==='PAUSED')model.paused=true;\n      remember(null);unresolved=null;\n    }else{\n      model[kind]=result.event;if(model.listing!=='UNLINKED')model.listing=kind==='IN'?'UNKNOWN':'IDLE';\n      if(kind==='IN'&&model.closeBase)model.until=Math.min(model.until,model.closeBase);\n      el('msg').textContent=result.own?'기록했습니다.':'이미 저장된 기록을 확인했습니다.';\n      remember(null);unresolved=null;\n    }\n  }catch(e){if(pageActive){el('msg').textContent='기록 결과를 아직 확인하지 못했습니다. 연결이 복구되면 다시 확인합니다.';}}\n  finally{\n    busy=false;\n    if(pageActive){\n      draw();\n      if(result?.ok)syncReminder(kind);\n      if((kind==='IN'&&model.listing!=='UNLINKED')||unresolved||['DAY_CHANGED','DAY_CLOSED'].includes(result?.reason))refresh();\n    }\n  }\n}\nel('punch').addEventListener('click',punch);unresolved=recalled();refresh();\nwindow.addEventListener('pagehide',()=>{pageActive=false;++generation;});\nwindow.addEventListener('pageshow',e=>{pageActive=true;if(e.persisted)refresh();});\nwindow.addEventListener('focus',()=>{if(Date.now()-lastLoad>750)refresh();});\ndocument.addEventListener('visibilitychange',()=>{if(!document.hidden)refresh();});\nsetInterval(()=>{formatClock();if(!busy&&!document.hidden&&(!model||unresolved||clockNow()>=model.until||model.IN&&!model.OUT&&!model.closed&&model.listing!=='UNLINKED')&&Date.now()-lastLoad>refreshDelay)refresh();},1000);\n</script></body></html>\n"
};
