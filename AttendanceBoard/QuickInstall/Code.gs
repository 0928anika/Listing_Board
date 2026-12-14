// 첫 설치 시 Apps Script 편집기에서 이 함수를 실행합니다.
function setupAttendanceBoard() {
  setupAttendanceBoard_();
  const book=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('AB_BOOK'));
  captureDayPolicy_(book);
  // Remove only retired handlers installed by this account when updating an older project.
  for(const trigger of ScriptApp.getProjectTriggers()){
    if(['slackStatusTick_','slackStatusEdited_'].includes(trigger.getHandlerFunction()))ScriptApp.deleteTrigger(trigger);
  }
  if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='policyEdited_'))
    ScriptApp.newTrigger('policyEdited_').forSpreadsheet(book).onEdit().create();
}

const AB_ZONE='Asia/Seoul';
const AB_EVENT_FIELDS=['Event ID','Member ID','Work Day','Kind','Received ms','Confirmed ms'];
const AB_CLOSE_FIELDS=['Close due ms','Auto closed ms','Admin confirmed OUT ms'];
const AB_SCHEMAS={
  MEMBERS:['회사 계정','계정 이름','재직 여부','권한','Member ID','Slot'],
  SETTINGS:['Key','Value','Notes'],
  SCHEDULE:['Work Day','Member ID','Start HH:mm','End HH:mm','Leave / status','Leave days','Notes'],
  AUDIT_LOG:['Correction ID','Event ID','Member ID','Work Day','Kind','Previous ms','Corrected ms','Changed ms','Admin','Reason']
};
function withWrite_(fn) {
  const lock=LockService.getScriptLock();
  lock.waitLock(15000);
  try{return fn();}finally{lock.releaseLock();}
}
function table_(book,name,headers) {
  let s=book.getSheetByName(name);
  if(!s) s=book.insertSheet(name);
  if(!s.getLastRow()) {
    if(s.getMaxColumns()<headers.length) s.insertColumnsAfter(s.getMaxColumns(),headers.length-s.getMaxColumns());
    s.getRange(1,1,1,headers.length).setValues([headers]).setBackground('#173f46').setFontColor('white').setFontWeight('bold');
    s.setFrozenRows(1);
  } else if(!(name==='SCHEDULE' && legacySchedule_(s)) && s.getRange(1,1,1,headers.length).getDisplayValues()[0].join('|')!==headers.join('|')) throw Error(name+' 열 순서를 확인하세요.');
  return s;
}
function seed_(sheet,rows) {
  if(sheet.getLastRow()<2 && rows.length) sheet.getRange(2,1,rows.length,rows[0].length).setValues(rows);
}
function updateSettingNotes_(sheet){
  const notes={
    DAY_CUTOFF_HOUR:['서울 기준 근무일 경계 0~12시','서울 시각으로 근무일이 바뀌는 시(0~12). 0이면 자정, 4이면 새벽 04:00 전까지 전날 근무일입니다.'],
    DEFAULT_DAYS:['예정 요일 ISO 1~7 쉼표 구분','기본 근무 요일. 월=1, 일=7이며 쉼표로 나눕니다. 개인 예외 일정이 우선합니다.'],
    DEFAULT_START:['HH:mm','개인별 시간이 없는 근무일의 예정 출근 시각(HH:mm). 지각·출근 미기록 판단 기준입니다.'],
    DEFAULT_END:['HH:mm','개인별 시간이 없는 근무일의 예정 퇴근 시각(HH:mm). 조기퇴근·퇴근 미기록 판단 기준이며 시작보다 이르면 다음 날입니다.'],
    LATE_GRACE_MIN:['지각 유예 분. 공란은 지각 판정 보류','예정 출근 후 허용할 분. 0은 유예 없음, 공란은 지각 판정 보류. 유예를 넘으면 예정 시각부터의 전체 지연을 분 단위로 올림합니다.'],
    EARLY_OUT_MIN:['조기퇴근 유예 분','예정 퇴근보다 일찍 나갈 수 있는 유예(분). 5이면 18:30 예정에 18:25 퇴근까지 정상입니다. 0은 유예 없음, 공란은 조기퇴근 판정 보류입니다.'],
    MISSING_GRACE_MIN:['예정 시각 이후 누락 판정 유예 분 (공란은 0)','예정 출근·퇴근 시각이 지난 후 미기록 표시까지 기다릴 분. 퇴근 미기록은 출근한 사람에게 적용합니다. 공란은 0이며 자동 마감 시각은 별도입니다.'],
    AUTO_CLOSE_TIME:['서울 기준 퇴근 미기록 마감 HH:mm','열려 있는 출근 기록을 마감할 서울 기준 시각(HH:mm). 실제 퇴근은 공란으로 남고 시스템이 처리한 시각을 따로 보관합니다.'],
    NIGHT_CLOSE_GRACE_MIN:['마감 이후까지 승인된 일정의 종료 후 퇴근 입력 유예 분','기본 마감보다 늦게 끝나는 일정이나 명시적 야간근무의 퇴근 입력 유예(분, 0~1440). 예: 02:00 종료 + 30분 → 02:30 마감.'],
    AUTO_CLOSE_FROM:['자동 마감 적용 첫 근무일 yyyy-MM-dd','자동 마감을 적용하기 시작할 근무일(YYYY-MM-DD, 해당 날짜 포함). 이 날짜 이전의 기록은 자동 마감 대상에서 제외합니다.'],
    HOLIDAY_CALENDAR:['한국 공휴일 · 연도별 MM-DD 목록','KR은 해당 연도의 공휴일 목록이 필요하다는 표시입니다. 목록이 비면 개인 일정이 없는 기본 근무 요일의 판정을 보류합니다.'],
  };
  const holidays=['한국 공휴일 및 대체공휴일','해당 연도의 기본 휴무일을 MM-DD 형식으로 쉼표로 나눠 입력합니다. 개인 예외 일정이 우선하며 연도가 바뀌면 새 연도 목록이 필요합니다.'];
  records_(sheet.getParent(),'SETTINGS').forEach(([key,,old],i)=>{
    const help=notes[key]||(/^HOLIDAYS_\d{4}$/.test(key)?holidays:null);
    if(help&&(!old||old===help[0]))sheet.getRange(i+2,3).setValue(help[1]);
  });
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
  const p=PropertiesService.getScriptProperties(),review=p.getProperty('AB_REVIEW_PARENT');
  const host=SpreadsheetApp.getActiveSpreadsheet();
  if(review&&host?.getId?.()!==review)throw Error('지정한 Attendance 시트에서 실행하세요.');
  if(typeof setWorkSessionState==='function' || isListingBook_(host))
    throw Error('Listing Board 프로젝트가 감지되었습니다. Attendance용 프로젝트에서 실행하세요.');
  return withWrite_(function() {
    const id=p.getProperty('AB_BOOK');
    if(host&&id&&host.getId()!==id)throw Error('이 프로젝트는 다른 근태 원장에 연결되어 있습니다. 기록이 있는 원장의 확장 프로그램 → Apps Script에서 설치하세요.');
    if(!host&&!id)throw Error('근태를 기록할 스프레드시트에서 확장 프로그램 → Apps Script를 열고 실행하세요.');
    const book=host||SpreadsheetApp.openById(id);
    if(id && isListingBook_(book)) throw Error('AB_BOOK이 Listing Board를 가리킵니다. 근태 파일 연결을 확인하세요.');
    const tabs=book.getSheets();
    if(tabs.length===1&&!tabs[0].getLastRow()&&['Sheet1','시트1'].includes(tabs[0].getName()))tabs[0].setName('MEMBERS');
    if(!id)p.setProperty('AB_BOOK',book.getId());
    if(!p.getProperty('AB_DOMAIN'))p.setProperty('AB_DOMAIN',email.split('@')[1]);
    book.setSpreadsheetTimeZone(AB_ZONE);
    book.setSpreadsheetLocale('ko_KR');
    migrateMembers_(book);
    migrateSchedule_(book);
    Object.entries(AB_SCHEMAS).forEach(([n,h])=>table_(book,n,h));
    const members=book.getSheetByName('MEMBERS');
    seed_(members,[[email,'','재직','ADMIN','M001',1]]);
    prepareMembers_(book,true);
    members.hideColumns(5,2);
    const settings=book.getSheetByName('SETTINGS');
    settings.getRange('B:B').setNumberFormat('@');
    seed_(settings,[
      ['DAY_CUTOFF_HOUR','0','서울 기준 근무일 경계 0~12시'],
      ['DEFAULT_DAYS','1,2,3,4,5','예정 요일 ISO 1~7 쉼표 구분'],
      ['DEFAULT_START','09:30','HH:mm'],['DEFAULT_END','18:30','HH:mm'],
      ['LATE_GRACE_MIN','0','지각 유예 분. 공란은 지각 판정 보류'],['EARLY_OUT_MIN','','조기퇴근 유예 분'],['MISSING_GRACE_MIN','0','예정 시각 이후 누락 판정 유예 분 (공란은 0)']
    ]);
    setupPersonalSchedules_(book);
    const closeKeys=new Set(records_(book,'SETTINGS').map(r=>r[0]));
    const closeSettings=[['AUTO_CLOSE_TIME','23:50','서울 기준 퇴근 미기록 마감 HH:mm'],['NIGHT_CLOSE_GRACE_MIN','30','마감 이후까지 승인된 일정의 종료 후 퇴근 입력 유예 분'],['AUTO_CLOSE_FROM',today_(Date.now(),settings_(book)),'자동 마감 적용 첫 근무일 yyyy-MM-dd']];
    const newSettings=closeSettings.filter(r=>!closeKeys.has(r[0]));
    if(newSettings.length)settings.getRange(settings.getLastRow()+1,1,newSettings.length,3).setValues(newSettings);
    updateSettingNotes_(settings);
    book.getSheetByName('SCHEDULE').getRange('A:D').setNumberFormat('@');
    installFixedLedgers_(book);
    if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='repairAttendance_')) ScriptApp.newTrigger('repairAttendance_').timeBased().everyMinutes(10).create();
    SpreadsheetApp.flush();
    console.log('근태 시트 '+book.getUrl());
  });
}
function migrateSchedule_(book){
  const sheet=book.getSheetByName('SCHEDULE');
  if(!sheet||!sheet.getLastRow())return;
  const header=sheet.getRange(1,1,1,Math.min(10,sheet.getMaxColumns())).getDisplayValues()[0];
  if(header[4]!=='Break minutes'||header[5]!=='Approved overtime minutes')return;
  const old=header.slice(0,4).concat(header.slice(6,7),header.slice(header[7]==='Planned location'?8:7,header[7]==='Planned location'?10:9));
  if(old.join('|')!==AB_SCHEMAS.SCHEDULE.join('|'))throw Error('SCHEDULE 열 순서를 확인하세요.');
  sheet.deleteColumns(5,2);
  SpreadsheetApp.flush();
  console.log('SCHEDULE의 휴게·연장 분 열을 제거했습니다. 일정 행 '+Math.max(sheet.getLastRow()-1,0)+'개.');
}
function legacySchedule_(sheet) {
  const header=sheet.getRange(1,1,1,Math.min(8,sheet.getMaxColumns())).getDisplayValues()[0];
  if(header.slice(0,7).join('|')===AB_SCHEMAS.SCHEDULE.join('|'))return false;
  if(header[5]==='Planned location' && header.slice(0,5).concat(header.slice(6)).join('|')===AB_SCHEMAS.SCHEDULE.join('|'))return true;
  throw Error('관리자가 setupAttendanceBoard를 실행해 SCHEDULE 열을 갱신해 주세요.');
}
function scheduleValues_(row,legacy){
  return legacy?row.slice(0,5).concat(row.slice(6)):row;
}
function records_(book,name) {
  const s=book.getSheetByName(name);
  if(!s) throw Error(name+' 시트가 없습니다.');
  if(s.getLastRow()<2)return [];
  if(name==='SCHEDULE' && legacySchedule_(s)){
    return s.getRange(2,1,s.getLastRow()-1,8).getDisplayValues().map(row=>scheduleValues_(row,true));
  }
  const range=s.getRange(2,1,s.getLastRow()-1,AB_SCHEMAS[name].length);
  return name==='AUDIT_LOG'?range.getValues():range.getDisplayValues();
}
function enabled_(v){return String(v).trim().toUpperCase()==='TRUE';}
function settings_(book) { return Object.fromEntries(records_(book,'SETTINGS').map(r=>[r[0],r[1]])); }
function context_(admin,allowAdminLanding=false) {
  const email=String(Session.getActiveUser().getEmail()||'').trim().toLowerCase();
  if(!email) throw Error('사내 Google 계정 식별이 필요합니다.');
  const p=PropertiesService.getScriptProperties().getProperties(), id=p.AB_BOOK;
  if(!id||p.AB_FIXED_LEDGER!==id) throw Error('관리자가 원장 초기화 또는 이전을 완료한 후 다시 열어 주세요.');
  if(!p.AB_DOMAIN||email.split('@')[1]!==p.AB_DOMAIN)throw Error('사내 계정으로 접속하세요.');
  const values=Sheets.Spreadsheets.Values.batchGet(id,{ranges:['MEMBERS!A1:F','SETTINGS!A2:B'],valueRenderOption:'FORMATTED_VALUE'}).valueRanges;
  const [header,...rows]=values[0].values||[];
  if(header?.join('|')!==AB_SCHEMAS.MEMBERS.join('|'))throw Error('관리자가 setupAttendanceBoard를 실행해 작업자 목록을 준비해 주세요.');
  const book=SpreadsheetApp.openById(id),roster=roster_(book,rows),matched=roster.filter(m=>m.email===email),member=matched.length===1&&matched[0].active?matched[0]:null;
  if(!member || (admin&&!['ADMIN','ADMIN_ONLY'].includes(member.role)))throw Error('이 화면의 접근 권한이 없습니다.');
  if(!admin&&!allowAdminLanding&&member.role==='ADMIN_ONLY')throw Error('관리 전용 계정입니다. 관리자 근태부를 이용하세요.');
  return {book:book,roster:roster,member:member,settings:Object.fromEntries((values[1].values||[]).map(r=>[r[0],r[1]||''])),paused:p.AB_PAUSED==='1'};
}
function pauseAttendanceWrites_(){context_(true);return withWrite_(()=>PropertiesService.getScriptProperties().setProperty('AB_PAUSED','1'));}
function resumeAttendanceWrites_(){context_(true);return withWrite_(()=>PropertiesService.getScriptProperties().deleteProperty('AB_PAUSED'));}
function today_(now,settings) {
  const h=Number(settings.DAY_CUTOFF_HOUR);
  if(!Number.isInteger(h)||h<0||h>12) throw Error('근무일 경계 설정을 확인하세요.');
  return Utilities.formatDate(new Date(now-h*3600000),AB_ZONE,'yyyy-MM-dd');
}
function dayEnd_(day,settings) { return Date.parse(day+'T00:00:00+09:00')+(24+Number(settings.DAY_CUTOFF_HOUR))*3600000; }
function validDay_(day) {
  return typeof day==='string' && /^\d{4}-\d{2}-\d{2}$/.test(day) && Number.isFinite(Date.parse(day)) && new Date(day).toISOString().slice(0,10)===day;
}
function doGet(e) {
  // The static shell contains no records. Every data or correction RPC checks its own account.
  const page=e?.parameter?.view==='admin'?'Admin':'Worker';
  return HtmlService.createTemplate(AB_PAGES_[page]).evaluate().setTitle('Attendance Board').addMetaTag('viewport','width=device-width, initial-scale=1');
}
function part_(name){return AB_PAGES_[name];}


function parseEvent_(row,m,day,kind) {
  if(!row[0]) {if(row.some(v=>v!==''))throw Error('불완전한 근태 행입니다.');return null;}
  if(row[1]!==m.id||row[2]!==day||row[3]!==kind||!Number(row[4])||!Number(row[5])) throw Error('근태 원본 키가 일치하지 않습니다.');
  return {id:String(row[0]),member:row[1],day:row[2],kind:row[3],received:Number(row[4]),confirmed:Number(row[5])};
}
function eventsAt_(ctx,day) {
  const m=ctx.member,s=ctx.book.getSheetByName('EVENTS');
  if(!s)throw Error('EVENTS 원장을 확인하세요.');
  const cache=CacheService.getScriptCache(),key='event/'+s.getSheetId()+'/'+day+'/'+m.id;
  let pos=Number(cache.get(key))||0,row;
  if(pos>=2&&pos<=s.getLastRow()){
    row=s.getRange(pos,1,1,15).getValues()[0];
    if(row[1]!==m.id||row[2]!==day)row=null;
  }
  if(!row){
    const found=eventRecords_(s,day).get(day+'/'+m.id);
    pos=found?.pos||0;row=found?.row||Array(15).fill('');
    if(pos)cache.put(key,String(pos),21600);
  }
  const state={s,pos,IN:parseEvent_(row.slice(0,6),m,day,'IN'),OUT:parseEvent_(row.slice(6,12),m,day,'OUT'),due:Number(row[12])||0,closed:Number(row[13])||0,manual:Number(row[14])||0};
  if(state.IN&&state.manual&&!state.OUT)state.OUT={id:missingOutId_(state.IN.id),member:m.id,day:day,kind:'OUT',received:state.manual,confirmed:null,manual:true};
  return state;
}
function writeEvent_(state,event) {
  const values=[event.id,event.member,event.day,event.kind,event.received,event.confirmed];
  if(!state.pos&&event.kind!=='IN')throw Error('출근 원본을 찾을 수 없습니다.');
  const cells=values.map(typedCell_),sheetId=state.s.getSheetId(),rows=[{values:cells}];
  const request=state.pos?{updateCells:{start:{sheetId,rowIndex:state.pos-1,columnIndex:event.kind==='IN'?0:6},rows,fields:'userEnteredValue'}}:
    {appendCells:{sheetId,rows,fields:'userEnteredValue'}};
  Sheets.Spreadsheets.batchUpdate({requests:[request]},state.s.getParent().getId());
  return parseEvent_(values,{id:event.member},event.day,event.kind);
}
function workerState(){
  const ctx=context_(false,true);
  if(ctx.member.role==='ADMIN_ONLY')return {name:ctx.member.name,adminUrl:ScriptApp.getService().getUrl()+'?view=admin',canSchedule:false};
  const now=Date.now(),view=workerDay_(ctx,now),day=view.day,s=view.state;
  const closeBase=baseClose_(day,ctx.settings);
  return {name:ctx.member.name,owner:ctx.member.id,canSchedule:true,day:day,now:now,paused:ctx.paused,until:view.until,closeBase:Number.isFinite(closeBase)?closeBase:null,closed:view.closed,IN:s.IN,OUT:s.OUT};
}
function punchId_(id,day,kind) {
  return typeof id==='string' && id.startsWith(day+'/'+kind+'/') && /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(id.slice((day+'/'+kind+'/').length));
}
function savePunch(p) { const received=Date.now();const ctx=context_(false);
  if(!p||p.owner!==ctx.member.id)return {ok:false,reason:'ACCOUNT_CHANGED'};
  return savePunch_(ctx,p,received); }
function savePunch_(ctx,p,received) {
  if(!p||!validDay_(p.day)||!['IN','OUT'].includes(p.kind)||!punchId_(p.id,p.day,p.kind)) throw Error('잘못된 근태 요청입니다.');
  return withWrite_(function(){
    if(PropertiesService.getScriptProperties().getProperty('AB_PAUSED')==='1')return {ok:false,reason:'PAUSED'};
    const currentDay=today_(received,ctx.settings);
    if(p.day!==currentDay && !(p.kind==='OUT'&&p.day===shiftDay_(currentDay,-1)))return {ok:false,reason:'DAY_CHANGED'};
    const state=eventsAt_(ctx,p.day),existing=state[p.kind];
    if(existing) return {ok:true,event:existing,own:existing.id===p.id};
    if(p.kind==='OUT' && !state.IN) return {ok:false,reason:'NO_IN'};
    if(p.kind==='OUT'){
      if(state.closed&&received>=state.due)return {ok:false,reason:'DAY_CLOSED'};
      if(received>=baseClose_(p.day,ctx.settings)||p.day!==currentDay){
        if(p.day!==currentDay&&eventsAt_(ctx,currentDay).IN)return {ok:false,reason:'DAY_CHANGED'};
        const due=memberCloseDue_(ctx,p.day);
        if(received>=due||p.day!==currentDay&&!Number.isFinite(due))return {ok:false,reason:'DAY_CLOSED'};
      }
    }
    if(state.OUT || (state.IN && received<state.IN.received)) return {ok:false,reason:'CONFLICT'};
    let event={id:p.id,member:ctx.member.id,book:ctx.book.getId(),day:p.day,kind:p.kind,received:received,confirmed:Date.now()};
    const props=PropertiesService.getScriptProperties(),pendingKey='AB_'+p.kind+'_PENDING_'+ctx.book.getId()+'_'+p.day+'_'+ctx.member.id;
    const previous=props.getProperty(pendingKey);
    if(previous)event=JSON.parse(previous);
    else props.setProperty(pendingKey,JSON.stringify(event));
    const persisted=writeEvent_(state,event);
    try{props.deleteProperty(pendingKey);}catch(e){/* Timer verifies and clears the receipt. */}
    return {ok:true,event:persisted,own:persisted.id===p.id};
  });
}
function punchStatus(day,kind,id,owner) {
  if(!validDay_(day)||!['IN','OUT'].includes(kind)||!punchId_(id,day,kind)) throw Error('조회 키가 잘못되었습니다.');
  const ctx=context_(false);
  if(owner!==undefined&&owner!==ctx.member.id)return {ok:false,reason:'ACCOUNT_CHANGED'};
  const event=eventsAt_(ctx,day)[kind];
  return {ok:!!event,event:event,own:!!event&&event.id===id};
}
function repairAttendance_(){
  const p=PropertiesService.getScriptProperties();
  if(!p.getProperty('AB_BOOK')||p.getProperty('AB_FIXED_LEDGER')!==p.getProperty('AB_BOOK'))return;
  try{repairPendingPunches_();}
  finally{
    try{recoverMissingOuts_();}
    finally{captureDayPolicy_(SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('AB_BOOK')));}
  }
}
function repairPendingPunches_(){
  const p=PropertiesService.getScriptProperties(),book=SpreadsheetApp.openById(p.getProperty('AB_BOOK'));
  const members=roster_(book);
  for(const key of Object.keys(p.getProperties()).filter(k=>k.startsWith('AB_IN_PENDING_')||k.startsWith('AB_OUT_PENDING_'))){
    withWrite_(function(){
      const raw=p.getProperty(key);if(!raw)return;
      const e=JSON.parse(raw);
      if(e.book!==book.getId())return; // Only this ledger's pending receipts belong to this app.
      const member=members.find(m=>m.id===e.member),dest={book,member};
      if(!member||!['IN','OUT'].includes(e.kind))throw Error('시간 기록 복구 대상을 확인하세요.');
      const s=eventsAt_(dest,e.day);
      if((s[e.kind]&&s[e.kind].id!==e.id)||(e.kind==='OUT'&&!s.IN))throw Error('근태 복구 원본 대조가 필요합니다.');
      if(e.kind==='IN'&&e.book===book.getId())p.setProperty('AB_CLOSE_RECHECK/'+e.day,'1');
      if(!s[e.kind])writeEvent_(s,e);
      p.deleteProperty(key);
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
  for(const raw of dateRecords_(book,'SCHEDULE',1,day,legacy?'H':'G')){
    const r=scheduleValues_(raw,legacy);
    byMember.set(r[1],byMember.has(r[1])?false:r);
  }
  return byMember;
}
function closeDue_(m,day,s,settings){
  const base=baseClose_(day,settings);
  if(s===false)return Infinity;
  const night=['야간근무','승인 야간근무'].includes(String(s?.[4]||'').trim());
  if(night&&(minutes_(s[2])===null||minutes_(s[3])===null))return Infinity;
  const extra=integerInRange_(m.archivedExtension||0,0,1440);
  const grace=integerInRange_(settings.NIGHT_CLOSE_GRACE_MIN??'30',0,1440);
  if(extra===null||grace===null)return Infinity;
  if(!s&&!settings.DEFAULT_DAYS)return base;
  const d=reportDay_(m,day,null,null,s,settings,0);
  if((night||extra)&&(!d.scheduleEnd||d.scheduleEnd<=d.scheduleStart))return Infinity;
  const end=d.scheduleEnd?d.scheduleEnd+extra*60000:0;
  return end>base||night?Math.max(base,end+grace*60000):base;
}
function memberCloseDue_(ctx,day){
  if(day<today_(Date.now(),ctx.settings)){
    const prior=readDayPolicies_(ctx.book,day.slice(0,7),day).get(day);
    const m=prior?.members.get(ctx.member.id);
    if(m)return closeDue_(m,day,m.schedule,m.settings||prior.settings);
  }
  return closeDue_(ctx.member,day,closeSchedules_(ctx.book,day).get(ctx.member.id),ctx.settings);
}
function workerDay_(ctx,now){
  const day=today_(now,ctx.settings),state=eventsAt_(ctx,day),boundary=dayEnd_(day,ctx.settings);
  if(!state.IN&&!state.OUT){
    const prev=shiftDay_(day,-1),prior=eventsAt_(ctx,prev);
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
// Read this workday only; re-read candidates after acquiring the normal punch lock.
function closeWorkDay_(book,members,settings,day,now){
  const past=day<today_(now,settings)?readDayPolicies_(book,day.slice(0,7),day).get(day):null;
  if(past){
    const historical=new Map(members.map(m=>[m.id,m]));
    for(const m of past.members.values())historical.set(m.id,m);
    members=[...historical.values()];
  }
  if(now<baseClose_(day,(!past?.partial&&past?.settings)||settings))return false;
  const sheet=book.getSheetByName('EVENTS'),entries=eventRecords_(sheet,day);
  const candidates=members.filter(m=>{
    const row=entries.get(day+'/'+m.id)?.row;
    return row&&row[0]&&!row[6]&&!row[13];
  });
  if(!candidates.length)return true;
  const schedules=candidates.some(m=>!past?.members.has(m.id))?closeSchedules_(book,day):null;
  let complete=true;
  const ready=[];
  for(const m of candidates){
    const frozen=past?.members.get(m.id);
    const due=frozen?closeDue_(frozen,day,frozen.schedule,frozen.settings||past.settings):closeDue_(m,day,schedules.get(m.id),settings);
    if(!Number.isFinite(due))continue; // ambiguous or open-ended approval requires an administrator
    if(now<due){complete=false;continue;}
    ready.push({m:m,due:due});
  }
  // Bound lock occupancy. Up to eight workers share a final read and an atomic metadata write.
  for(let i=0;i<ready.length;i+=8){
    const batch=ready.slice(i,i+8);
    withWrite_(function(){
      const ranges=batch.flatMap(({m})=>{
        const n=entries.get(day+'/'+m.id).pos,prefix=sheet.getName()+'!';
        return [prefix+'A'+n+':F'+n,prefix+'G'+n+':G'+n,prefix+'N'+n+':N'+n];
      });
      const current=readRanges_(book,ranges,'UNFORMATTED_VALUE'),changes=[];
      const processed=Date.now();
      batch.forEach(({m,due},j)=>{
        const [arrive,out,marked]=current.slice(j*3,j*3+3);
        if(out[0]?.[0]||marked[0]?.[0])return;
        try{
          if(parseEvent_(arrive[0]||[],m,day,'IN'))changes.push(rowUpdate_(sheet,entries.get(day+'/'+m.id).pos,13,[due,processed]));
        }catch(err){console.warn('마감 대조 필요 '+sheet.getName()+' 행 '+entries.get(day+'/'+m.id).pos);}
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


// Daily calculation inputs. Punch reads/writes never touch this table.
const POLICY_KEYS_=['DEFAULT_DAYS','DEFAULT_START','DEFAULT_END','DAY_CUTOFF_HOUR',
  'LATE_GRACE_MIN','EARLY_OUT_MIN','MISSING_GRACE_MIN',
  'AUTO_CLOSE_FROM','AUTO_CLOSE_TIME','NIGHT_CLOSE_GRACE_MIN'];
function dayRules_(settings,day){
  const keys=POLICY_KEYS_.concat(['HOLIDAY_CALENDAR','HOLIDAYS_'+day.slice(0,4)]);
  return Object.fromEntries(keys.filter(k=>settings[k]!==undefined).map(k=>[k,settings[k]]));
}
function policyEdited_(e){
  if(e.range.getSheet().getName()==='MEMBERS')withWrite_(()=>prepareMembers_(e.source));
  if(['MEMBERS','SCHEDULE','SETTINGS'].includes(e.range.getSheet().getName()))captureDayPolicy_(e.source);
}
function captureDayPolicy_(book){
  // This owner-only lock is independent of the script lock used for attendance.
  const lock=LockService.getUserLock();
  if(!lock.tryLock(5000))return;
  try{
    const settings=settings_(book),now=Date.now(),day=today_(now,settings);
    const rules=JSON.stringify(dayRules_(settings,day));
    const schedules=closeSchedules_(book,day),members=roster_(book);
    const cells=members.map(m=>JSON.stringify([m.id,m.slot,m.name,tracksAttendance_(m),schedules.get(m.id)??null,2]));
    const sheet=book.getSheetByName('POLICY');
    if(!sheet||PropertiesService.getScriptProperties().getProperty('AB_FIXED_LEDGER')!==book.getId())return;
    const width=4+cells.length;
    if(sheet.getMaxColumns()<width)sheet.insertColumnsAfter(sheet.getMaxColumns(),width-sheet.getMaxColumns());
    const matches=ledgerBlocks_(sheet,1,day);
    if(matches.length>1||(matches.length&&matches[0][1]!==matches[0][0]))throw Error('POLICY 날짜가 중복되어 있습니다.');
    const row=matches.length?matches[0][0]:sheet.getLastRow()+1;
    ensureLedgerRows_(sheet,row);
    const range=sheet.getRange(row,1,1,width),old=range.getValues()[0];
    if(old[0]===day&&old[2]===rules&&old[3]===cells.length&&cells.every((v,i)=>v===old[i+4]))return;
    // A single row write commits the rules and roster together. Obsolete tail cells are ignored by count.
    sheet.getRange(row,1).setNumberFormat('@');
    range.setValues([[day,now,rules,cells.length,...cells]]);
    SpreadsheetApp.flush();
  }finally{lock.releaseLock();}
}
// Old snapshots can end after any populated cell. Decode by version, never by array length.
function archivedPlan_(schedule,version){
  if(version===2||!Array.isArray(schedule))return {schedule,archivedExtension:0};
  return {schedule:[schedule[0],schedule[1],schedule[2]||'',schedule[3]||'',schedule[6]||'',schedule[7]||'',schedule[8]||''],archivedExtension:schedule[5]||0};
}
function readDayPolicies_(book,month,onlyDay,auditRows,member){
  const days=storedDayPolicies_(book,month,onlyDay,member);
  const changes=auditRows||(onlyDay?dateRecords_(book,'AUDIT_LOG',4,onlyDay,'J'):monthRecords_(book,'AUDIT_LOG',4,month,'J','UNFORMATTED_VALUE'));
  for(const r of changes){
    if(r[4]!=='SCHEDULE')continue;
    const day=r[3],id=r[2],edit=JSON.parse(r[6]);
    const archive=days.get(day)||{settings:edit.rules,members:new Map(),captured:0,partial:true};
    const m=archive.members.get(id);
    if(m&&Number(String(r[7]).replace(/,/g,''))<archive.captured)continue;
    archive.members.set(id,Object.assign({},m||edit.member,archivedPlan_(edit.schedule,edit.scheduleVersion),{settings:m?.settings||(!archive.partial&&m?archive.settings:edit.rules)}));
    days.set(day,archive);
  }
  return days;
}
function ownPolicyRows_(book,s,start,count,member){
  const end=start+count-1,prefix=s.getName()+'!',width=s.getLastColumn();
  const ranges=[prefix+'A'+start+':D'+end],col=member.slot+4;
  if(col<=width)ranges.push(prefix+columnLetter_(col)+start+':'+columnLetter_(col)+end);
  const [headers,guesses=[]]=readRanges_(book,ranges,'UNFORMATTED_VALUE');
  const fallback=[],rows=headers.map((row,i)=>{
    if(!row[0])return [];
    const cell=guesses[i]?.[0];
    if(member.slot<=row[3]&&cell&&JSON.parse(cell)[0]===member.id)return row.slice(0,3).concat(1,cell);
    // Older snapshots follow roster order, which can differ from slot order.
    if(row[3])fallback.push(i);
    return row.slice(0,3).concat(0);
  });
  const blocks=readRanges_(book,fallback.map(i=>prefix+'E'+(start+i)+':'+columnLetter_(width)+(start+i)),'UNFORMATTED_VALUE');
  fallback.forEach((i,j)=>{
    const cell=(blocks[j][0]||[]).slice(0,headers[i][3]).find(v=>v&&JSON.parse(v)[0]===member.id);
    if(cell){rows[i][3]=1;rows[i][4]=cell;}
  });
  return rows;
}
function storedDayPolicies_(book,month,onlyDay,member){
  const s=book.getSheetByName('POLICY'),days=new Map();
  const rows=ledgerBlocks_(s,1,onlyDay||month).flatMap(([start,end])=>member?ownPolicyRows_(book,s,start,end-start+1,member):s.getRange(start,1,end-start+1,s.getLastColumn()).getValues());
  for(const row of rows){
    if(!row[0])continue;
    const day=String(row[0]);
    if(!validDay_(day)||day.slice(0,7)!==month||!Number.isInteger(row[3])||row[3]<0||row.length<4+row[3])
      throw Error('근무일 정책 저장 상태를 확인하세요.');
    const members=new Map(row.slice(4,4+row[3]).map(cell=>{
      const [id,slot,name,active,schedule,version]=JSON.parse(cell);
      return [id,{id,slot,name,active,...archivedPlan_(schedule,version)}];
    }));
    if(days.has(day))throw Error('POLICY 날짜가 중복되어 있습니다.');
    days.set(day,{settings:JSON.parse(row[2]),captured:Number(row[1]),members});
  }
  return days;
}


function eventHeaders_(){return ['IN','OUT'].flatMap(kind=>AB_EVENT_FIELDS.map(name=>kind+' '+name)).concat(AB_CLOSE_FIELDS);}
const POLICY_HEADERS_=['Work day','Captured ms','Rules v1','Member count'];

function ensureLedgerRows_(sheet,last){
  const max=sheet.getMaxRows();
  if(last>max)sheet.insertRowsAfter(max,Math.max(last-max,100));
}

// Search one date column, then read only the contiguous blocks belonging to this day or month.
// Recovered punches can be appended out of order.
function ledgerBlocks_(sheet,col,period){
  const last=sheet.getLastRow();
  if(last<2)return [];
  const monthly=period.length===7;
  const finder=sheet.getRange(2,col,last-1,1).createTextFinder(monthly?period+'-[0-9]{2}':period).matchEntireCell(true);
  if(monthly)finder.useRegularExpression(true);
  const blocks=[];
  for(const pos of finder.findAll().map(cell=>cell.getRow()).sort((a,b)=>a-b)){
    const tail=blocks[blocks.length-1];
    if(tail&&tail[1]===pos-1)tail[1]=pos;else blocks.push([pos,pos]);
  }
  return blocks;
}

function eventRecords_(sheet,period,memberId){
  const records=new Map(),blocks=ledgerBlocks_(sheet,3,period);
  const batches=blocks.length>1?readRanges_(sheet.getParent(),blocks.map(([a,b])=>'EVENTS!A'+a+':O'+b),'UNFORMATTED_VALUE'):null;
  blocks.forEach(([first,last],i)=>{
    const rows=batches?batches[i]:sheet.getRange(first,1,last-first+1,15).getValues();
    rows.forEach((cells,j)=>{
      if(memberId!==undefined&&cells[1]!==memberId)return;
      const key=cells[2]+'/'+cells[1];
      if(records.has(key))throw Error('EVENTS에 같은 날짜와 작업자의 기록이 중복되어 있습니다.');
      const row=Array.from({length:15},(_,k)=>cells[k]??'');
      records.set(key,{pos:first+j,row});
    });
  });
  return records;
}

function installFixedLedgers_(book){
  const p=PropertiesService.getScriptProperties(),id=book.getId();
  const legacy=book.getSheets().filter(s=>/^(EVENTS|POLICY)_20[0-9]{2}(0[1-9]|1[0-2])$/.test(s.getName()))
    .sort((a,b)=>a.getName().localeCompare(b.getName()));
  const policyLock=LockService.getUserLock();
  if(!policyLock.tryLock(10000))throw Error('일정 보관 중입니다. 잠시 후 초기화를 다시 실행하세요.');
  try{
    if(legacy.length){
      p.deleteProperty('AB_FIXED_LEDGER');
      const backupKey='AB_FIXED_BACKUP/'+id;
      if(!p.getProperty(backupKey)){
        SpreadsheetApp.flush();
        const copy=book.copy(book.getName()+' · 고정 탭 전환 전 백업');
        for(const source of book.getSheets()){
          const saved=copy.getSheetByName(source.getName());
          if(!saved||saved.getLastRow()!==source.getLastRow()||saved.getLastColumn()!==source.getLastColumn())throw Error('백업 대조에 실패했습니다.');
        }
        p.setProperty(backupKey,copy.getId());
      }
      console.log('이전 백업 https://docs.google.com/spreadsheets/d/'+p.getProperty(backupKey)+'/edit');
    }
    for(const [name,headers] of [['EVENTS',eventHeaders_()],['POLICY',POLICY_HEADERS_]]){
      const existing=book.getSheetByName(name);
      if(!existing&&p.getProperty('AB_FIXED_LEDGER')===id)throw Error(name+' 원장이 없습니다. 백업을 확인하세요.');
      const sheet=table_(book,name,headers);
      if(!existing){
        const max=sheet.getMaxColumns();
        if(max>headers.length)sheet.deleteColumns(headers.length+1,max-headers.length);
        sheet.getRange(name==='EVENTS'?'C:C':'A:A').setNumberFormat('@');
      }
    }
    for(const source of legacy){
      const count=migrateLedgerMonth_(book,source);
      const name=source.getName();
      book.deleteSheet(source);
      console.log(name+' 대조 완료 '+count+'행');
    }
    p.setProperty('AB_FIXED_LEDGER',id);
    if(legacy.length){
      const grids=book.getSheets().map(s=>[s.getName(),s.getMaxRows(),s.getMaxColumns()]);
      console.log('전환 후 할당 격자 '+JSON.stringify(grids));
    }
  }finally{policyLock.releaseLock();}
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
function migrateLedgerMonth_(book,source){
  const [kind,ym]=source.getName().split('_'),month=ym.slice(0,4)+'-'+ym.slice(4);
  const events=kind==='EVENTS',dest=book.getSheetByName(kind),count=source.getLastRow()-1;
  const stride=events?eventStride_(source):0;
  if(!events&&source.getRange(1,1,1,4).getValues()[0].join('|')!==POLICY_HEADERS_.join('|'))throw Error('기존 POLICY 열을 확인하세요.');
  if(count<=0)return 0;
  const input=events?timeRows_(source,2,count,stride):source.getRange(2,1,count,source.getLastColumn()).getValues();
  const normalize=values=>{
    if(!values.some(v=>v!==''))return null;
    const day=values[events?2:0];
    if(!validDay_(day)||day.slice(0,7)!==month)throw Error(source.getName()+' 날짜를 대조할 수 없습니다.');
    if(events){
      const m={id:values[1]},row=Array.from({length:15},(_,i)=>values[i]??'');
      if(!parseEvent_(row.slice(0,6),m,day,'IN'))throw Error('출근 원본이 없습니다.');
      parseEvent_(row.slice(6,12),m,day,'OUT');
      return [day+'/'+m.id,row];
    }
    const n=values[3];
    if(!Number.isInteger(n)||n<0||values.length<4+n)throw Error('일정 보관 열을 확인하세요.');
    JSON.parse(values[2]);values.slice(4,4+n).forEach(v=>JSON.parse(v));
    return [day,values.slice(0,4+n)];
  };
  const expected=new Map();
  for(const row of input){
    const pair=normalize(row);if(!pair)continue;
    if(expected.has(pair[0]))throw Error('이전 원장에 중복 키가 있습니다.');
    expected.set(...pair);
  }
  const dateColumn=events?'C':'A',prefix=kind+'!',dateRange=prefix+dateColumn+'2:'+dateColumn;
  const width=Math.max(events?15:4,...Array.from(expected.values(),row=>row.length));
  const allocated=dest.getMaxColumns();if(allocated<width)dest.insertColumnsAfter(allocated,width-allocated);
  // Use the same Sheets API for typed writes and read-back. SpreadsheetApp can
  // retain a cached grid within an execution that uses both spreadsheet services.
  SpreadsheetApp.flush();
  const readDest=(repairTypes)=>{
    const index=new Map(),fixes=[],spans=[];
    const [dates]=readRanges_(book,[dateRange],'UNFORMATTED_VALUE');
    dates.forEach(([day],i)=>{
      if(!String(day).startsWith(month+'-'))return;
      const pos=i+2,last=spans[spans.length-1];
      if(last&&last[1]===pos-1)last[1]=pos;else spans.push([pos,pos]);
    });
    const endCol=columnLetter_(dest.getMaxColumns());
    const blocks=readRanges_(book,spans.map(([a,b])=>prefix+'A'+a+':'+endCol+b),'UNFORMATTED_VALUE');
    blocks.forEach((rows,block)=>rows.forEach((values,i)=>{
      // A staged copy from an interrupted older importer may contain a Sheets date serial.
      // Repair it only when all fields, including the date, match the retained original.
      if(events&&repairTypes&&typeof values[8]==='number'&&values[8]===Date.parse(values[2]+'T00:00:00Z')/86400000+25569){
        values[8]=values[2];
        const [key,row]=normalize(values);
        if(JSON.stringify(row)!==JSON.stringify(expected.get(key)))throw Error('퇴근일 변환 값을 원본에서 확인할 수 없습니다.');
        fixes.push(rowUpdate_(dest,spans[block][0]+i,9,[values[8]]));
      }
      const [key,row]=normalize(values);
      if(index.has(key))throw Error('고정 원장에 중복 키가 있습니다.');
      index.set(key,JSON.stringify(row));
    }));
    if(fixes.length)Sheets.Spreadsheets.batchUpdate({requests:fixes},book.getId());
    return {index,next:dates.length+2};
  };
  const already=readDest(true),append=[];
  for(const [key,row] of [...expected].sort(([a],[b])=>a.localeCompare(b))){
    if(!already.index.has(key))append.push(row);
    else if(already.index.get(key)!==JSON.stringify(row))throw Error('기존 고정 원장과 이전 원장의 값이 다릅니다.');
  }
  if(append.length){
    ensureLedgerRows_(dest,already.next+append.length-1);
    SpreadsheetApp.flush();
    for(let i=0;i<append.length;i+=250){
      const rows=append.slice(i,i+250).map(r=>({values:r.map(typedCell_)}));
      Sheets.Spreadsheets.batchUpdate({requests:[{updateCells:{start:{sheetId:dest.getSheetId(),rowIndex:already.next-1+i,columnIndex:0},rows,fields:'userEnteredValue'}}]},book.getId());
    }
  }
  const verified=readDest(false).index;
  for(const [key,row] of expected)if(verified.get(key)!==JSON.stringify(row))throw Error('이전 결과가 원본과 일치하지 않습니다.');
  return expected.size;
}


// Existing ledgers keep their original member IDs and monthly row addresses.
function migrateMembers_(book){
  const sheet=book.getSheetByName('MEMBERS');
  if(!sheet||!sheet.getLastRow())return;
  const width=Math.max(7,Math.min(sheet.getLastColumn(),10));
  const [header,...rows]=sheet.getRange(1,1,sheet.getLastRow(),width).getValues();
  if(header[0]===AB_SCHEMAS.MEMBERS[0])return;
  const old=['Member ID','Slot','Name','Workspace Email','Listing Worker','Role','Active'];
  if(!old.every((h,i)=>header[i]===h))throw Error('MEMBERS 기존 열 구성을 확인하세요.');
  const changes=[AB_SCHEMAS.MEMBERS,...rows.map(r=>r.some(v=>v!=='')?
    [r[3],r[2]==='테스트 관리자'?'':r[2],enabled_(r[6])&&String(r[7]).toUpperCase()!=='AM'?'재직':'퇴사',r[5],r[0],r[1]]:[])];
  // The bound spreadsheet service keeps its own read cache. Migrate through the same
  // service that validates and reads these headers during the rest of setup.
  const retired=['Listing Audience','Slack User ID','Slack Reminders'];
  let used=7;
  while(used<header.length&&header[used]===retired[used-7])used++;
  sheet.getRange(1,1,changes.length,used).setValues(changes.map(r=>r.concat(Array(used-r.length).fill(''))));
  SpreadsheetApp.flush();
}
function validMemberEmail_(value){return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(value);}
function tracksAttendance_(member){return member.active&&member.role!=='ADMIN_ONLY';}
function roster_(book,source){
  const rows=source||records_(book,'MEMBERS');
  const members=[],ids=new Set(),slots=new Set();
  for(const [account,label,status,role,id,cellSlot] of rows){
    const email=String(account||'').trim().toLowerCase(),slot=Number(cellSlot);
    // A row being entered by an administrator cannot authorize a user.
    if(!id||!validMemberEmail_(email))continue;
    if(!Number.isInteger(slot)||slot<1||slot>1000||slots.has(slot)||ids.has(id))throw Error('MEMBERS 내부 ID와 슬롯을 확인하세요.');
    ids.add(id);slots.add(slot);
    const name=String(label||'').trim();
    members.push({id:String(id),slot,email,name:name&&name!=='@'?name:email,role:String(role||'WORKER').trim().toUpperCase(),
      active:['재직','TRUE'].includes(String(status).trim().toUpperCase())});
  }
  return members;
}
// Run under the Attendance write lock, only on installation or roster edits.
function prepareMembers_(book,installDropdowns=false){
  const sheet=book.getSheetByName('MEMBERS'),rows=records_(book,'MEMBERS');
  const props=PropertiesService.getScriptProperties();
  let highest=Math.max(Number(props.getProperty('AB_MEMBER_SLOT_MAX')||0),...rows.map(r=>Number(r[5])||0));
  const requests=[];
  let chips;
  for(const [i,row] of rows.entries()){
    let email=String(row[0]||'').trim().toLowerCase();
    if(!email)continue;
    let picked=false;
    if(!validMemberEmail_(email)){
      if(!chips){
        const data=Sheets.Spreadsheets.get(book.getId(),{ranges:['MEMBERS!A2:A'+(rows.length+1)],fields:'sheets(data(rowData(values(userEnteredValue,chipRuns))))'});
        chips=data.sheets[0].data[0].rowData||[];
      }
      const cell=chips[i]?.values?.[0],runs=cell?.chipRuns||[];
      email=String(runs[0]?.chip?.personProperties?.email||'').trim().toLowerCase();
      if(cell?.userEnteredValue?.stringValue!=='@'||runs.length!==1||!validMemberEmail_(email))continue;
      picked=true;
      requests.push(rowUpdate_(sheet,i+2,1,[email]));
    }
    if(picked||!row[1]){
      requests.push({updateCells:{start:{sheetId:sheet.getSheetId(),rowIndex:i+1,columnIndex:1},
        rows:[{values:[{userEnteredValue:{stringValue:'@'},chipRuns:[{startIndex:0,chip:{personProperties:{email,displayFormat:'DEFAULT'}}}]}]}],
        fields:'userEnteredValue,chipRuns'}});
    }
    if(!row[4]&&!row[5]){
      if(highest>=1000)throw Error('사용 가능한 작업자 슬롯이 없습니다.');
      requests.push(rowUpdate_(sheet,i+2,5,[Utilities.getUuid(),++highest]));
    }
    const status=String(row[2]??'').trim().toUpperCase();
    if(status===''||status==='TRUE')requests.push(rowUpdate_(sheet,i+2,3,['재직']));
    if(status==='FALSE')requests.push(rowUpdate_(sheet,i+2,3,['퇴사']));
  }
  if(installDropdowns){
    for(const [col,options] of [[2,['재직','퇴사']],[3,['WORKER','ADMIN','ADMIN_ONLY']]]){
      requests.push({setDataValidation:{
        range:{sheetId:sheet.getSheetId(),startRowIndex:1,startColumnIndex:col,endColumnIndex:col+1},
        rule:{condition:{type:'ONE_OF_LIST',values:options.map(userEnteredValue=>({userEnteredValue}))},strict:true,showCustomUi:true}
      }});
    }
  }
  // Reserve numbers before writing so a failed or interrupted edit never reuses an old slot.
  props.setProperty('AB_MEMBER_SLOT_MAX',String(highest));
  if(requests.length)Sheets.Spreadsheets.batchUpdate({requests},book.getId());
}


const SELF_TYPES_=['정상근무','연차','반차','단축근무','휴무','주말·공휴일 지원 근무','기타 근무시간 변경'];
const TIMED_TYPES_=['반차','단축근무','주말·공휴일 지원 근무','기타 근무시간 변경'];

function setupPersonalSchedules_(book){
  const sheet=book.getSheetByName('SETTINGS'),rows=records_(book,'SETTINGS'),keys=new Set(rows.map(r=>r[0]));
  const add=[
    ['HOLIDAY_CALENDAR','KR','한국 공휴일 · 연도별 MM-DD 목록'],
    ['HOLIDAYS_2026','01-01,02-16,02-17,02-18,03-01,03-02,05-01,05-05,05-24,05-25,06-03,06-06,07-17,08-15,08-17,09-24,09-25,09-26,10-03,10-05,10-09,12-25','한국 공휴일 및 대체공휴일'],
    ['HOLIDAYS_2027','01-01,02-06,02-07,02-08,02-09,03-01,05-01,05-03,05-05,05-13,06-06,07-17,07-19,08-15,08-16,09-14,09-15,09-16,10-03,10-04,10-09,10-11,12-25,12-27','한국 공휴일 및 대체공휴일']
  ].filter(r=>!keys.has(r[0]));
  if(!keys.has('HOLIDAY_CALENDAR')){
    const defaults={DEFAULT_DAYS:'1,2,3,4,5',DEFAULT_START:'09:30',DEFAULT_END:'18:30',EARLY_OUT_MIN:'0'};
    rows.forEach(([key,value],i)=>{if(!value&&defaults[key])sheet.getRange(i+2,2).setValue(defaults[key]);});
  }
  if(add.length)sheet.getRange(sheet.getLastRow()+1,1,add.length,3).setValues(add);
}
function editablePlan_(row){
  if(!row||row[4]==='기본 일정')return null;
  const type=row[4]==='휴가'?'연차':SELF_TYPES_.includes(row[4])?row[4]:row[2]||row[3]?'기타 근무시간 변경':'정상근무';
  return {type,start:String(row[2]||''),end:String(row[3]||'')};
}
function myScheduleMonth(month){
  const ctx=context_(false),report=attendanceMonth_(ctx,month,true);
  return {month,owner:ctx.member.id,today:report.today,rows:report.rows.map(personalDayView_)};
}
function personalDayView_(r){
  return {
    day:r.day,plan:r.plan,scheduled:r.scheduled,start:r.scheduleStart,end:r.scheduleEnd,
    punchedIn:r.arrive?.original??null,punchedOut:r.leave?.original??null,
    clockIn:r.arrive?.t??null,clockOut:r.leave?.t??null,late:r.lateMin,early:r.outStamp==='조기퇴근',
    missing:r.missingIn,unplanned:r.unplanned,closed:r.autoClosed,holiday:r.holiday,
    calendarPending:r.calendarPending,known:r.policyKnown,
    inStamp:r.inStamp,outStamp:r.outStamp,missingOut:r.missingOut
  };
}
function personalScheduleRows_(book,member,days){
  const sheet=book.getSheetByName('SCHEDULE'),legacy=legacySchedule_(sheet),width=legacy?8:7,count=sheet.getLastRow()-1;
  const hits=[];
  if(count>0&&days.size===1){
    hits.push(...sheet.getRange(2,1,count,1).createTextFinder(days.values().next().value).matchEntireCell(true).findAll().map(c=>c.getRow()));
  }else if(count>0){
    sheet.getRange(2,1,count,2).getDisplayValues().forEach(([day,id],i)=>{if(id===member&&days.has(day))hits.push(i+2);});
  }
  const ranges=hits.map(pos=>'SCHEDULE!A'+pos+':'+(legacy?'H':'G')+pos);
  const rows=readRanges_(book,ranges,'FORMATTED_VALUE');
  const byDay=new Map();
  rows.forEach((block,i)=>{
    const raw=block[0];if(raw?.[1]!==member)return;
    if(byDay.has(raw[0]))throw Error('같은 날짜에 중복된 일정이 있습니다.');
    byDay.set(raw[0],{pos:hits[i],raw,row:scheduleValues_(raw,legacy)});
  });
  return {sheet,legacy,width,byDay};
}
function appendScheduleCells_(sheet,values){
  return {appendCells:{sheetId:sheet.getSheetId(),rows:[{values:values.map(v=>({userEnteredValue:typeof v==='number'?{numberValue:v}:{stringValue:String(v??'')}}))}],fields:'userEnteredValue'}};
}
function saveMySchedule(p){
  if(!p||!Object.prototype.hasOwnProperty.call(p,'before')||Object.keys(p).some(k=>!['day','type','start','end','before','expectedOwner'].includes(k)))
    throw Error('날짜와 근무 유형을 확인하세요.');
  saveMySchedules({dates:[{day:p.day,before:p.before}],type:p.type,start:p.start,end:p.end,expectedOwner:p.expectedOwner});
  return true;
}
function saveMySchedules(p){
  const ctx=context_(false),id=ctx.member.id;
  if(!p||Object.keys(p).some(k=>!['dates','type','start','end','expectedOwner'].includes(k))||!(p.type===null||SELF_TYPES_.includes(p.type))||
    !Array.isArray(p.dates)||!p.dates.length||p.dates.length>31)throw Error('날짜와 근무 유형을 확인하세요.');
  const days=new Set();
  for(const item of p.dates){
    if(!item||Object.keys(item).some(k=>!['day','before'].includes(k))||!Object.prototype.hasOwnProperty.call(item,'before')||
      typeof item.day!=='string'||!validDay_(item.day)||!/^20/.test(item.day)||item.day.slice(0,7)!==p.dates[0].day.slice(0,7)||days.has(item.day))
      throw Error('같은 달에서 서로 다른 날짜를 선택하세요.');
    days.add(item.day);
  }
  const timed=TIMED_TYPES_.includes(p.type);
  if(p.expectedOwner!==undefined&&p.expectedOwner!==id)throw Error('로그인 계정이 바뀌었습니다. 본인 일정을 다시 열어 주세요.');
  if(timed&&(typeof p.start!=='string'||typeof p.end!=='string'||minutes_(p.start)===null||minutes_(p.end)===null||p.start===p.end))throw Error('예정 출근·퇴근 시각을 확인하세요.');
  const lock=LockService.getUserLock();
  if(!lock.tryLock(6000))throw Error('일정을 갱신 중입니다. 잠시 후 다시 저장하세요.');
  let changed=0;
  try{
    const today=today_(Date.now(),ctx.settings),first=p.dates[0].day,month=first.slice(0,7);
    const store=personalScheduleRows_(ctx.book,id,days),requests=[];
    let archives=new Map();
    if(p.dates.some(item=>item.day<today)){
      const single=days.size===1;
      const history=single?null:monthRecords_(ctx.book,'AUDIT_LOG',4,month,'J','UNFORMATTED_VALUE',id);
      archives=readDayPolicies_(ctx.book,month,single?first:null,history,ctx.member);
    }
    const audit=ctx.book.getSheetByName('AUDIT_LOG');
    const next=p.type?{type:p.type,start:timed?p.start:'',end:timed?p.end:''}:null;
    for(const item of p.dates){
      if(addPersonalChange_(requests,ctx,store,audit,item,next,item.day<today?archives.get(item.day):null))changed++;
    }
    if(changed)Sheets.Spreadsheets.batchUpdate({requests},ctx.book.getId());
  }finally{lock.releaseLock();}
  return {changed,selected:days.size};
}
function addPersonalChange_(requests,ctx,store,audit,item,next,archive){
  const day=item.day,id=ctx.member.id,existing=store.byDay.get(day),frozen=archive?.members.get(id);
  const old=frozen?frozen.schedule:existing?.row,before=editablePlan_(old);
  const same=(a,b)=>a===null||b===null?a===b:a?.type===b?.type&&a?.start===b?.start&&a?.end===b?.end;
  if(same(before,next))return false;
  if(!same(before,item.before))throw Error(day+' 일정이 다른 창에서 바뀌었습니다. 최신 일정을 확인해 주세요.');
  const note=(existing?.row||old)?.[6]||'',location=store.legacy?existing?.raw[5]||'':'';
  const row=next||note||location?[day,id,next?.start||'',next?.end||'',
    next?.type||'기본 일정',next?.type==='반차'?'0.5':next?.type==='연차'?'1':'',note]:null;
  const raw=row?(store.legacy?row.slice(0,5).concat(location,row.slice(5)):row):Array(store.width).fill('');
  if(existing&&row){
    const pos=existing.pos;
    if(store.legacy)requests.push(rowUpdate_(store.sheet,pos,3,row.slice(2,5)),rowUpdate_(store.sheet,pos,7,[row[5]]));
    else requests.push(rowUpdate_(store.sheet,pos,3,row.slice(2,6)));
  }else if(existing){
    const update=appendScheduleCells_(store.sheet,raw).appendCells;
    requests.push({updateCells:{start:{sheetId:update.sheetId,rowIndex:existing.pos-1,columnIndex:0},rows:update.rows,fields:update.fields}});
  }else if(row)requests.push(appendScheduleCells_(store.sheet,raw));
  const member={id,slot:ctx.member.slot,name:ctx.member.name,active:ctx.member.active};
  const rules=dayRules_(frozen?.settings||(frozen&&archive.settings)||ctx.settings,day);
  const edit=JSON.stringify({member,rules,schedule:row,scheduleVersion:2});
  const uid=Utilities.getUuid(),now=Date.now();
  requests.push(appendScheduleCells_(audit,[uid,'schedule/'+day+'/'+id,id,day,'SCHEDULE',JSON.stringify(old||null),edit,now,ctx.member.email,next?'일정 저장':'기본 일정 복원']));
  return true;
}
function adminScheduleRevision(){return context_(true).book.getSheetByName('AUDIT_LOG').getLastRow();}
function personalNotice_(row,owner,mutedMask){
  const reasons=[row.late?'지각':'',row.missing?'출근 미기록':'',row.early?'조기퇴근':'',row.missingOut?'퇴근 미기록':'',row.unplanned?'예정 외 근무':''];
  const mask=reasons.reduce((n,label,i)=>label?n|(1<<i):n,0)&~mutedMask;
  return mask?{day:row.day,row,owner,tags:reasons.filter((_,i)=>mask&(1<<i)),key:row.day+'/'+mask}:null;
}
function myScheduleNotices(){
  const ctx=context_(false),today=today_(Date.now(),ctx.settings),first=shiftDay_(today,-30);
  const muted=JSON.parse(PropertiesService.getUserProperties().getProperty('AB_NOTICE/'+ctx.member.id)||'{}'),items=[];
  let month=first.slice(0,7);
  while(month<=today.slice(0,7)){
    for(const r of attendanceMonth_(ctx,month,true).rows){
      if(r.day<first||r.day>today)continue;
      const notice=personalNotice_(personalDayView_(r),ctx.member.id,muted[r.day]||0);
      if(notice)items.push(notice);
    }
    month=shiftDay_(month+'-28',4).slice(0,7);
  }
  return items.reverse();
}
function dismissMyScheduleNotices(keys,expectedOwner){
  const ctx=context_(false),props=PropertiesService.getUserProperties(),key='AB_NOTICE/'+ctx.member.id;
  if(expectedOwner!==undefined&&expectedOwner!==ctx.member.id)throw Error('로그인 계정이 바뀌었습니다. 화면을 다시 열어 주세요.');
  if(!Array.isArray(keys)||keys.length>31||keys.some(v=>typeof v!=='string'||!/^\d{4}-\d{2}-\d{2}\/([1-9]|[12]\d|3[01])$/.test(v)))throw Error('안내 대상을 확인하세요.');
  const lock=LockService.getUserLock();if(!lock.tryLock(5000))throw Error('잠시 후 다시 시도하세요.');
  try{
    const first=shiftDay_(today_(Date.now(),ctx.settings),-30),saved=JSON.parse(props.getProperty(key)||'{}');
    for(const k of Object.keys(saved))if(k.slice(0,10)<first)delete saved[k];
    const today=today_(Date.now(),ctx.settings);
    for(const k of keys){const [day,mask]=k.split('/');if(day>=first&&day<=today)saved[day]=(saved[day]||0)|Number(mask);}
    props.setProperty(key,JSON.stringify(saved));
  }finally{lock.releaseLock();}
  return true;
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
  return attendanceMonth_(context_(true),month,false);
}
function attendanceMonth_(ctx,month,own) {
  if(typeof month!=='string'||!/^20\d{2}-(0[1-9]|1[0-2])$/.test(month))throw Error('조회 월을 확인하세요.');
  const now=Date.now(),days=new Date(Date.UTC(+month.slice(0,4),+month.slice(5),0)).getUTCDate();
  const data=eventRecords_(ctx.book.getSheetByName('EVENTS'),month,own?ctx.member.id:undefined);
  const today=today_(now,ctx.settings),live=own||month+'-'+String(days).padStart(2,'0')>=today;
  const indexes=readRanges_(ctx.book,[own?'AUDIT_LOG!C2:D':'AUDIT_LOG!D2:D',...(live?[own?'SCHEDULE!A2:B':'SCHEDULE!A2:A']:[])],'FORMATTED_VALUE');
  const revision=indexes[0].length+1,id=own?ctx.member.id:undefined;
  const audit=monthRecords_(ctx.book,'AUDIT_LOG',4,month,'J','UNFORMATTED_VALUE',id,indexes[0]);
  const snapshots=readDayPolicies_(ctx.book,month,null,audit,own?ctx.member:null);
  const schedules=new Map(),fixes=new Map();
  const legacy=live&&legacySchedule_(ctx.book.getSheetByName('SCHEDULE'));
  const planned=live?monthRecords_(ctx.book,'SCHEDULE',1,month,legacy?'H':'G','FORMATTED_VALUE',id,indexes[1]):[];
  for(const raw of planned.filter(r=>own?r[1]===ctx.member.id:r[0]>=today)){
    const r=scheduleValues_(raw,legacy);
    const key=r[0]+'/'+r[1];
    if(schedules.has(key))throw Error('SCHEDULE에 같은 근무일·회원이 중복되어 있습니다.');
    schedules.set(key,r);
  }
  for(const r of audit.filter(r=>r[4]==='IN'||r[4]==='OUT')){
    if(!fixes.has(r[1]))fixes.set(r[1],[]);
    fixes.get(r[1]).push({at:Number(r[7]),t:Number(r[6]),before:r[5]===''?null:Number(r[5]),reason:String(r[9])});
  }
  const rosterMap=new Map(ctx.roster.map(m=>[m.id,m]));
  for(const snapshot of snapshots.values())for(const m of snapshot.members.values())if(!rosterMap.has(m.id))rosterMap.set(m.id,m);
  const roster=own?[ctx.member]:[...rosterMap.values()];
  const rows=roster.flatMap(m=>Array.from({length:days},(_,index)=>{
      const day=month+'-'+String(index+1).padStart(2,'0');
      const projected=day>=today,archive=!projected?snapshots.get(day):null,frozen=archive?.members.get(m.id);
      const member=frozen||m,raw=data.get(day+'/'+m.id)?.row||Array(12).fill('');
      if(!own&&archive&&!archive.partial&&!frozen&&!raw[0]&&!raw[6])return null;
      const read=(kind,start)=>{
        const e=parseEvent_(raw.slice(start,start+6),m,day,kind);
        if(!e)return null;
        const history=fixes.get(e.id)||[],f=history[history.length-1];
        return {id:e.id,t:f?f.t:e.received,original:e.received,confirmed:e.confirmed,reason:f?.reason||'',history};
      };
      const arrive=read('IN',0),rawLeave=read('OUT',6),manual=Number(raw[14])||0;
      const key=arrive?missingOutId_(arrive.id):'';
      const history=fixes.get(key)||[];
      const leave=rawLeave||(arrive&&manual?{id:key,t:manual,original:null,reason:history[history.length-1]?.reason||'',manual:true,history}:null);
      if(!own&&!arrive&&!leave&&!tracksAttendance_(member))return null;
      const known=projected||!!frozen;
      const rules=projected?ctx.settings:(frozen?.settings||(frozen&&archive.settings)||{DAY_CUTOFF_HOUR:0});
      const schedule=projected?schedules.get(day+'/'+m.id):frozen?.schedule;
      const r=reportDay_(member,day,arrive,leave,schedule,rules,now);
      r.policyKnown=known;
      if(own)r.plan=editablePlan_(known?schedule:schedules.get(day+'/'+m.id));
      if(!known&&(arrive||leave)){
        r.notes=[r.notes,'당시 정책 미보존'].filter(Boolean).join(' · ');
        if(!leave)r.elapsed=null;
      }
      r.closedAt=Number(raw[13])||null;r.closeDue=Number(raw[12])||null;
      r.autoClosed=!!(arrive&&!leave&&(r.closedAt||(known&&now>=closeDue_(member,day,schedule,rules))));
      if(r.autoClosed){
        r.outStamp='퇴근 미기록';r.elapsed=null;r.missing=1;r.missingOut=true;
        r.notes=[r.notes,r.closedAt?'자동 마감 · 근무시간 미확정':'자동 마감 처리 대기 · 근무시간 미확정'].filter(Boolean).join(' · ');
      }
      return r;
    }).filter(Boolean));
  const visible=new Set(rows.map(row=>row.member));
  return {month,days,today,revision,asOf:now,rows,members:roster.filter(m=>visible.has(m.id)).map(m=>({id:m.id,name:m.name}))};
}
function reportDay_(m,day,arrive,leave,s,settings,now) {
  const weekday=(new Date(day+'T12:00:00Z').getUTCDay()||7);
  const weekdayOn=String(settings.DEFAULT_DAYS||'').split(',').map(x=>x.trim()).includes(String(weekday));
  const calendar=settings['HOLIDAYS_'+day.slice(0,4)],holiday=String(calendar||'').split(/[\s,]+/).includes(day.slice(5));
  const explicit=!!s&&s[4]!=='기본 일정',calendarPending=!explicit&&weekdayOn&&settings.HOLIDAY_CALENDAR==='KR'&&!calendar;
  const normal=weekdayOn&&!holiday&&!calendarPending;
  const absence=s?.[4]==='기본 일정'?'':String(s?.[4]||'').trim(),off=['휴무','휴가','연차','근무 대상 아님'].includes(absence);
  const invalid=s===false||(absence==='반차'&&(minutes_(s[2])===null||minutes_(s[3])===null));
  const scheduled=tracksAttendance_(m)&&!off&&!invalid&&(explicit||normal);
  const start=minutes_(s&&s[2]||settings.DEFAULT_START),end=minutes_(s&&s[3]||settings.DEFAULT_END);
  const midnight=Date.parse(day+'T00:00:00+09:00');
  const from=start===null?null:midnight+start*60000+(start<Number(settings.DAY_CUTOFF_HOUR)*60?86400000:0);
  const to=from===null||end===null?null:from+((end-start+1440)%1440)*60000;
  const archivedExtension=numberOrNull_(m.archivedExtension)||0;
  const grace=numberOrNull_(settings.MISSING_GRACE_MIN)??0;
  let inStamp=arrive?'출근':'—',outStamp=leave?'퇴근':arrive?'근무 중':'—';
  const delta=(a,b)=>(a-b)/60000;
  const late=numberOrNull_(settings.LATE_GRACE_MIN),short=numberOrNull_(settings.EARLY_OUT_MIN);
  if(scheduled&&from!==null&&arrive){
    if(late!==null&&delta(arrive.t,from)>late)inStamp='지각';
    else if(late!==null||arrive.t<=from)inStamp='정상출근';
  }
  if(scheduled&&to!==null&&leave){
    if(short!==null&&delta(to,leave.t)>short)outStamp='조기퇴근';
    else if(short!==null||leave.t>=to)outStamp='정상퇴근';
  }
  const missingIn=scheduled&&!arrive&&from!==null&&grace!==null&&now>from+grace*60000;
  const missingOut=scheduled&&!!arrive&&!leave&&to!==null&&now>to+(archivedExtension+grace)*60000;
  if(missingIn)inStamp='출근 미기록';if(missingOut)outStamp='퇴근 미기록';
  const elapsed=arrive?Math.max(0,Math.floor(delta(leave?leave.t:Math.min(now,dayEnd_(day,settings)),arrive.t))):null;
  const unplanned=!!arrive&&!scheduled&&!invalid&&!calendarPending&&(settings.DEFAULT_DAYS!==undefined||off||holiday);
  const notes=[absence,s&&s[6],holiday?'공휴일':'',calendarPending?'공휴일 달력 미등록':'',unplanned?'예정 외 근무':'',invalid?'일정 확인 필요':'',arrive?.reason||leave?.reason?'관리자 정정':'',missingIn||missingOut?'기록 확인 필요':''].filter(Boolean);
  // Compare exact timestamps to the grace period. Once late, show the full delay rounded up to a minute.
  const lateMin=inStamp==='지각'?Math.ceil(delta(arrive.t,from)):0;
  return {member:m.id,day:day,scheduled:scheduled,scheduleStart:scheduled?from:null,scheduleEnd:scheduled?to:null,absence:absence,leaveDays:numberOrNull_(s?s[5]:''),
    arrive,leave,inStamp,outStamp,elapsed,lateMin,missingIn,missingOut,unplanned,holiday,calendarPending,
    lateAssessable:scheduled&&from!==null&&late!==null,invalidSchedule:invalid,
    missing:Number(missingIn)+Number(missingOut),notes:notes.join(' · ')};
}
function correctAttendance(p) {
  const ctx=context_(true);
  if(!p||!validDay_(p.day)||!['IN','OUT'].includes(p.kind)||typeof p.reason!=='string'||!p.reason.trim()||p.reason.length>240||!Number.isSafeInteger(p.at))throw Error('정정 시각과 사유를 확인하세요.');
  const m=ctx.roster.find(m=>m.id===p.member);
  if(!m||p.at>Date.now())throw Error('근무일 범위 안의 과거 시각을 입력하세요.');
  const frozen=p.day<today_(Date.now(),ctx.settings)?readDayPolicies_(ctx.book,p.day.slice(0,7),p.day).get(p.day):null;
  const rules=frozen?.members.get(m.id)?.settings||(!frozen?.partial&&frozen?.settings)||ctx.settings;
  return withWrite_(function(){
    const state=eventsAt_(Object.assign({},ctx,{member:m}),p.day),e=state[p.kind];
    const missing=p.kind==='OUT'&&state.closed&&state.IN&&(!e||e.manual);
    if(missing?p.event!==missingOutId_(state.IN.id):!e||p.event!==e.id)throw Error('정정할 원본 이벤트를 확인하세요.');
    if(today_(p.at,rules)!==p.day){
      const limit=p.kind==='OUT'&&(state.due||memberCloseDue_(Object.assign({},ctx,{member:m}),p.day));
      if(today_(p.at,rules)!==shiftDay_(p.day,1)||(!missing&&(!Number.isFinite(limit)||p.at>limit)))throw Error('정정 시각의 근무일을 확인하세요.');
      if(missing){
        const next=eventsAt_(Object.assign({},ctx,{member:m}),shiftDay_(p.day,1));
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
        rowUpdate_(state.s,state.pos,15,[p.at]),
        {appendCells:{sheetId:audit.getSheetId(),rows:[{values:log.map(v=>({userEnteredValue:typeof v==='number'?{numberValue:v}:{stringValue:v}}))}],fields:'userEnteredValue'}}
      ]},ctx.book.getId());
    }else Sheets.Spreadsheets.Values.append({values:[log]},ctx.book.getId(),'AUDIT_LOG!A:J',{valueInputOption:'RAW'});
    return true;
  });
}


function columnLetter_(n){return n<=26?String.fromCharCode(64+n):columnLetter_(Math.floor((n-1)/26))+String.fromCharCode(65+(n-1)%26);}
function integerInRange_(value,min,max){
  const n=Number(value);
  return /^\d+$/.test(String(value))&&Number.isSafeInteger(n)&&n>=min&&n<=max?n:null;
}

// Inspect just the date index, then batch-read contiguous matching rows.
function monthRecords_(book,name,dateCol,month,lastCol,render,member,indexRows){
  const paired=member!==undefined,first=paired&&name==='AUDIT_LOG'?3:dateCol;
  const columns=paired?(name==='AUDIT_LOG'?'C2:D':'A2:B'):(dateCol===4?'D2:D':'A2:A');
  const dates=indexRows||readRanges_(book,[name+'!'+columns],'FORMATTED_VALUE')[0],blocks=[];
  dates.forEach((cells,i)=>{
    const value=cells[dateCol-first];
    if(paired&&cells[name==='AUDIT_LOG'?0:1]!==member)return;
    if(!String(value).startsWith(month+'-'))return;
    const row=i+2,last=blocks[blocks.length-1];
    if(last&&last[1]===row-1)last[1]=row;else blocks.push([row,row]);
  });
  return readRanges_(book,blocks.map(([a,b])=>name+'!A'+a+':'+lastCol+b),render).flat();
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

function typedCell_(v){
  if(v===undefined||v==='')return {};
  const key=typeof v==='boolean'?'boolValue':typeof v==='number'?'numberValue':'stringValue';
  return {userEnteredValue:{[key]:v}};
}
function rowUpdate_(sheet,row,col,values){
  return {updateCells:{start:{sheetId:sheet.getSheetId(),rowIndex:row-1,columnIndex:col-1},
    rows:[{values:values.map(typedCell_)}],fields:'userEnteredValue'}};
}

const AB_PAGES_ = {
  "Admin": "<!doctype html>\n<html lang=\"ko\"><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">\n<?!= part_('Common') ?><?!= part_('AdminStyle') ?>\n</head><body>\n<header class=\"appbar\"><div class=\"app-inner\">\n  <div class=\"wordmark\"><i class=\"mark\" aria-hidden=\"true\"></i>Attendance Board</div>\n  <h1>관리자 근태부</h1><span class=\"preview-label\"></span>\n  <button id=\"reload\">새로고침</button>\n</div></header>\n<main>\n  <p id=\"status\" role=\"status\"></p>\n  <section class=\"card month\" aria-labelledby=\"monthTitle\">\n    <header class=\"card-head\"><h2 id=\"monthTitle\">월간 달력</h2><div class=\"month-nav\">\n      <button id=\"prevDate\" aria-label=\"이전 달\">‹</button><button id=\"today\">오늘</button><button id=\"nextDate\" aria-label=\"다음 달\">›</button>\n    </div></header>\n    <div id=\"calendar\" class=\"calendar\" role=\"group\" aria-label=\"근무일 선택\"></div>\n    <div class=\"legend\"><span><i class=\"late-dot\"></i>지각·조기퇴근</span><span><i class=\"missing-dot\"></i>출근·퇴근 미기록</span><span><i class=\"correction-triangle\" aria-hidden=\"true\"></i>기록 정정</span></div>\n  </section>\n  <section class=\"card daily\" aria-labelledby=\"dailyTitle\">\n    <header class=\"card-head\"><h2 id=\"dailyTitle\">선택일 특이사항</h2><span id=\"selectedDay\"></span></header>\n    <div id=\"daily\"></div>\n  </section>\n  <section class=\"card monthly\" aria-labelledby=\"monthlyTitle\">\n    <header class=\"card-head\"><h2 id=\"monthlyTitle\">월간 지각 현황</h2><span id=\"monthLabel\"></span></header>\n    <div id=\"monthly\"></div>\n  </section>\n</main>\n<dialog id=\"drawer\" aria-labelledby=\"panelTitle\"><header><div><small id=\"panelDay\"></small><h2 id=\"panelTitle\"></h2></div><button id=\"close\" aria-label=\"상세 패널 닫기\">닫기</button></header><div id=\"panel\"></div><p id=\"feedback\" role=\"status\"></p></dialog>\n<?!= part_('AdminViews') ?><?!= part_('AdminRecords') ?>\n</body></html>\r\n",
  "AdminRecords": "<script>\r\nfunction showDetail(id,day){\r\n  const p=current?.people.get(id),r=current?.days.get(day)?.rows.find(row=>row.member===id);\r\n  if(!r)return;\r\n  selected={id,day};$('feedback').textContent='';$('panelDay').textContent=day;$('panelTitle').textContent=p.name;\r\n  const facts=(entries)=>'<dl class=\"facts\">'+entries.map(([k,v])=>`<div><dt>${esc(k)}</dt><dd>${esc(v)}</dd></div>`).join('')+'</dl>';\r\n  let html=facts([['예정 출근',time(r.scheduleStart)],['예정 퇴근',time(r.scheduleEnd)],['실제 출근',time(r.arrive?.t)],['실제 퇴근',time(r.leave?.t)],['출근 판정',r.inStamp],['퇴근 판정',r.outStamp],['경과시간',r.elapsed===null?'—':durationLabel(r.elapsed)]]);\r\n  const notes=flags(r);\r\n  if(notes.length)html+='<p class=\"warn\">'+esc(notes.join(' · '))+'</p>';\r\n  html+='<section><h3>원본 및 정정 이력</h3>';\r\n  if(r.notes)html+=`<p>${esc(r.notes)}</p>`;\r\n  if(r.closedAt)html+=`<p class=\"warn\">자동 마감 ${dateText(r.closedAt)} · 기준 ${dateText(r.closeDue)}</p>`;\r\n  for(const kind of ['IN','OUT']){\r\n    const e=kind==='IN'?r.arrive:r.leave,label=kind==='IN'?'출근':'퇴근';\r\n    html+=`<section><h3>${label}</h3><p>최초 기록 ${dateText(e?.original)} · 유효 기록 ${dateText(e?.t)}</p>`;\r\n    if(e?.history?.length)html+='<ol class=\"audit\">'+e.history.map(a=>`<li>${dateText(a.at)} 정정 · ${time(a.before)} → ${time(a.t)}<br>${esc(a.reason)}</li>`).join('')+'</ol>';\r\n    if(e||(kind==='OUT'&&r.closedAt&&r.arrive))html+=`<details><summary>${label} 정정</summary><form data-kind=\"${kind}\"><label>확인된 실제 시각 (서울)<input required type=\"datetime-local\" name=\"at\" value=\"${e?dateText(e.t).replace(' ','T'):''}\"></label><label>정정 사유<input required name=\"reason\" maxlength=\"240\"></label><button>정정 저장</button></form></details>`;\r\n    html+='</section>';\r\n  }\r\n  $('panel').innerHTML=html+'</section>';if(!$('drawer').open)$('drawer').showModal();$('drawer').scrollTop=0;\r\n}\r\n$('drawer').addEventListener('submit',async ev=>{\r\n  ev.preventDefault();const form=ev.target,{id,day}=selected,r=current.days.get(day).rows.find(row=>row.member===id);\r\n  const kind=form.dataset.kind,e=kind==='IN'?r.arrive:r.leave,button=form.querySelector('button');button.disabled=true;\r\n  try{\r\n    await rpc('correctAttendance',{day,member:id,kind,event:e?.id||'manual-out/'+r.arrive.id,before:e?.t??null,at:Date.parse(form.elements.at.value+':00+09:00'),reason:form.elements.reason.value});\r\n  }catch(err){$('feedback').textContent=err.message||'정정 저장 실패';button.disabled=false;return;}\r\n  const sameRecord=$('drawer').open&&selected?.day===day&&selected?.id===id;\r\n  if(sameRecord)$('drawer').close();\r\n  await load(true);\r\n  if(sameRecord&&current?.month===day.slice(0,7)&&!$('drawer').open){showDetail(id,day);$('feedback').textContent='정정한 기록을 반영했습니다.';}\r\n});\r\n\r\ndocument.addEventListener('click',event=>{\r\n  const button=event.target.closest('button');\r\n  if(!button)return;\r\n  if(button.dataset.member){showDetail(button.dataset.member,button.dataset.day);return;}\r\n  if(button.dataset.person){showLateDates(button.dataset.person);return;}\r\n  if(button.dataset.date){\r\n    day=button.dataset.date;\r\n    renderCalendar();renderDay();\r\n    $('calendar').querySelector('[aria-pressed=\"true\"]').focus({preventScroll:true});\r\n    return;\r\n  }\r\n  switch(button.id){\r\n    case 'today': day=localDay();load(true,true);break;\r\n    case 'prevDate':\r\n    case 'nextDate': {\r\n      const offset=button.id==='nextDate'?1:-1;\r\n      const month=new Date(Date.UTC(+day.slice(0,4),+day.slice(5,7)-1+offset,1)).toISOString().slice(0,7);\r\n      if(!/^20\\d{2}-\\d{2}$/.test(month))break;\r\n      day=serverToday?.startsWith(month)?serverToday:month+'-01';\r\n      load();break;\r\n    }\r\n    case 'reload': load(true);break;\r\n    case 'close': $('drawer').close();break;\r\n  }\r\n});\r\nlet checkingSchedule=false;\r\nasync function checkScheduleRevision(){\r\n  if(!current||!Number.isInteger(current.revision)||document.hidden||$('drawer').open||checkingSchedule)return;\r\n  const snapshot=current;\r\n  checkingSchedule=true;\r\n  try{\r\n    const revision=await rpc('adminScheduleRevision');\r\n    if(current===snapshot&&!$('drawer').open&&Number.isInteger(revision)&&revision!==snapshot.revision)await load(true);\r\n  }catch(ignored){}finally{checkingSchedule=false;}\r\n}\r\nsetInterval(checkScheduleRevision,30000);\r\nwindow.addEventListener('focus',checkScheduleRevision);\r\n$('drawer').addEventListener('close',checkScheduleRevision);\r\nload();\r\n</script>\r\n",
  "AdminStyle": "<style>\n:root{--ink:#1c302a;--quiet:#5a6960;--green:#18584a;--line:#d8dfd6;--late:#9a4831;--miss:#86561c;color:var(--ink);background:#f6f7f2;font:14px/1.48 \"Segoe UI\",\"Apple SD Gothic Neo\",\"Malgun Gothic\",system-ui,sans-serif;font-variant-numeric:tabular-nums}\nbody,h1,h2,h3,p{margin:0}h1,h2,h3{letter-spacing:-.045em}h1{font-size:16px;font-weight:600}h2{font-size:19px}h3{font-size:16px}\nbutton,input{font:inherit;color:inherit;background:white;border:1px solid var(--line);border-radius:6px;padding:5px 10px;min-height:32px}\nbutton:hover{background:#eff4ee}button:focus-visible,input:focus-visible,summary:focus-visible{outline:2px solid #16755e;outline-offset:2px}\n.appbar{background:white;border-bottom:1px solid var(--line)}.app-inner,main{width:min(calc(100% - 40px),1090px);margin:auto}\n.app-inner{display:flex;align-items:center;gap:14px;min-height:55px}.wordmark{display:flex;align-items:center;gap:8px;font-weight:700;font-size:18px;letter-spacing:-.05em}\n.mark{position:relative;width:26px;height:28px;background:#12483f;border-radius:7px}.mark::before,.mark::after{content:\"\";position:absolute}.mark::before{inset:6px 5px;border:1.5px solid white;border-radius:100%}.mark::after{left:12px;top:8px;width:4px;height:6px;border-bottom:2px solid #ffc381;border-left:2px solid #ffc381}\n.app-inner h1{padding-left:14px;border-left:1px solid var(--line)}#reload{margin-left:auto;font-size:13px}\n.preview-label,.card-head>span,small,.muted-note,.empty{font-size:12px;color:var(--quiet)}\nmain{padding:22px 0 32px;display:grid;grid-template-columns:minmax(272px,.8fr) minmax(0,1.55fr);grid-template-rows:auto auto;gap:14px;align-items:start}\n#status:empty{display:none}#status:not(:empty){grid-column:1/-1;padding:8px 12px;border-left:3px solid var(--green)}\n.card{background:white;border:1px solid var(--line);border-radius:12px;min-width:0;overflow:hidden}\n.month{grid-column:1;grid-row:span 2;padding:15px}.daily,.monthly{grid-column:2}\n.card-head{display:flex;align-items:center;justify-content:space-between;gap:8px;padding:14px 18px 10px}.month .card-head{padding:0 0 10px}\n.month-nav{display:flex;align-items:center;gap:4px}.month-nav button{min-height:30px;padding:1px 7px;font-size:13px}.month-nav button:not(#today){font-size:18px;line-height:1}\n.calendar{display:grid;grid-template-columns:repeat(7,minmax(0,1fr));text-align:center;gap:3px 2px}\n.calendar>small{padding:5px;color:#53665a;font-weight:600}.calendar button{position:relative;display:grid;justify-items:center;align-content:center;gap:2px;min-width:0;padding:4px 0 1px;min-height:39px;border:0;background:transparent;font-size:14px}\n.calendar button:hover{background:#eef3ed}.calendar [aria-current=date]{font-weight:740;box-shadow:inset 0 0 0 1px #a6b9ab}\n.calendar [aria-pressed=true]{color:white;background:var(--green)}.calendar [aria-pressed=true]:hover{background:#114c40}\n.markers,.legend,.legend span{display:flex;align-items:center;justify-content:center;gap:3px}.markers{height:5px}\n.late-dot,.missing-dot{display:inline-block;width:6px;height:6px;background:#b35841;border-radius:50%}.missing-dot{background:#c48a36;border-radius:1px}\n.correction-triangle{width:0;height:0;border-inline:4px solid transparent;border-bottom:7px solid #727272}\n[aria-pressed=true] .correction-triangle{border-bottom-color:#d6d6d6}\n[aria-pressed=true] .late-dot{background:#ffad91}[aria-pressed=true] .missing-dot{background:#ffda85}\n.legend{justify-content:flex-end;flex-wrap:wrap;gap:4px 12px;border-top:1px solid #e4e8e1;padding-top:9px;margin-top:8px;font-size:11px;color:var(--quiet)}.legend span{gap:5px;white-space:nowrap}\n.counts{display:flex;flex-wrap:wrap;gap:3px 14px;align-items:center;margin:0 18px 11px;color:var(--quiet);font-size:13px}.counts b{color:var(--ink);font-size:14px;margin-left:2px}\n.tablebox{overflow:auto;max-height:255px}.monthly .tablebox{max-height:245px}table{width:100%;border-spacing:0;text-align:left;white-space:nowrap}th,td{padding:7px 10px;border-bottom:1px solid #edf0ea;height:34px}\nth:first-child,td:first-child{padding-left:18px}th:last-child,td:last-child{padding-right:16px}thead th{position:sticky;top:0;background:#f2f5ef;color:var(--quiet);font-size:12px;font-weight:600;z-index:1}tbody th{font-weight:600}tbody tr:last-child>*{border:0}tbody tr:hover>*{background:#f8faf6}\n.link{border:0;min-height:24px;padding:0;background:none;color:var(--green);font-weight:650}.link:hover{text-decoration:underline}\n.issue{display:inline-block;padding:1px 6px;border-radius:4px;font-size:12px}.issue.late{color:var(--late);background:#faeee8}.issue.missing{color:var(--miss);background:#fbf1de}\n.issue.audit-mark{color:#395777;background:#edf2f8}.plan-chip{display:inline-block;border-radius:4px;padding:1px 6px;background:#eef2ed;color:#3c5147}\n.plan-default{color:var(--quiet)}.normal-result{color:var(--green)}\n.sort-time{border:0;min-height:26px;padding:0 3px;background:transparent;font:inherit;color:inherit}.sort-time span{display:inline-block;width:1em;color:#617568}\n[aria-sort] .sort-time{color:var(--green);font-weight:700}\n.empty,.muted-note{padding:12px 18px}.empty{font-size:14px}details summary{cursor:pointer;color:var(--green)}\n#fullDay{border-top:1px solid var(--line);font-size:13px}#fullDay summary{padding:9px 18px;font-weight:600}#fullDay small{margin-left:3px}\ndialog{position:fixed;inset:0 0 0 auto;margin:0;width:min(440px,100%);height:100dvh;max-height:none;max-width:100%;overflow:auto;border:0;border-left:1px solid var(--line);padding:0 18px 20px;color:var(--ink)}\ndialog::backdrop{background:#18302555}#drawer header{display:flex;align-items:center;justify-content:space-between;position:sticky;top:0;z-index:2;padding:13px 0;background:white;border-bottom:1px solid var(--line)}\n.facts{display:grid;grid-template-columns:1fr 1fr;gap:8px;padding:12px;background:#f2f5ef;border-radius:8px}.facts dt{color:var(--quiet);font-size:12px}.facts dd{margin:2px 0 0;font-weight:650}\n#panel section,#panel>.tablebox{margin-top:12px}#panel>.tablebox{max-height:none}#panel p,#feedback{font-size:13px;margin:6px 0}.warn{color:var(--miss)}\nform{display:grid;gap:8px;margin-top:8px}form label{display:grid;font-size:13px}form button{justify-self:start;background:var(--green);color:white}.audit{padding-left:16px;font-size:13px}\n@media(max-width:780px){main{grid-template-columns:minmax(235px,.8fr) minmax(0,1.4fr);gap:10px}.app-inner,main{width:calc(100% - 24px)}.month{padding:10px}th,td{padding:6px}.card-head{padding:12px}.counts{margin-left:12px}th:first-child,td:first-child{padding-left:12px}}\n@media(max-width:650px){main{display:flex;flex-direction:column;gap:10px;padding:12px 0 24px}.card{width:100%}.app-inner{gap:8px;flex-wrap:wrap;padding:6px 0}.app-inner h1{padding-left:8px;font-size:14px}.preview-label{display:none}.wordmark{font-size:15px}#reload{padding:3px 6px}.calendar button{min-height:32px}.card-head h2{font-size:17px}.tablebox{max-height:210px}.legend{margin-top:4px}.month .card-head{padding:0 0 4px}}\n</style>\r\n",
  "AdminViews": "<script>\r\n'use strict';\r\nconst $ = id => document.getElementById(id);\r\nconst esc = value => String(value ?? '').replace(/[&<>\"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','\"':'&quot;',\"'\":'&#39;'})[c]);\r\nconst time = stampTime;\r\nconst dateText = ms => ms ? new Date(ms + 32400000).toISOString().slice(0,16).replace('T',' ') : '—';\r\nconst shortDay = day => new Intl.DateTimeFormat('ko-KR',{month:'long',day:'numeric',weekday:'short',timeZone:'Asia/Seoul'}).format(new Date(day+'T12:00:00+09:00'));\r\nconst monthText = month => Number(month.slice(0,4))+'년 '+Number(month.slice(5))+'월';\r\nconst localDay = () => window.attendancePreviewDay || new Intl.DateTimeFormat('sv-SE',{timeZone:'Asia/Seoul'}).format(new Date());\r\nlet day = localDay(), current = null, selected = null, sequence = 0, serverToday = null;\r\n\r\nfunction attendanceFlags(r){\r\n  return [r.lateMin?'지각':'', r.missingIn?'출근 미기록':'', r.missingOut?'퇴근 미기록':'',\r\n    r.outStamp==='조기퇴근'?'조기퇴근':''].filter(Boolean);\r\n}\r\nfunction isCorrected(event){return !!(event?.history?.length||event?.manual);}\r\nfunction flags(r){\r\n  const labels=attendanceFlags(r);\r\n  if(r.invalidSchedule)labels.push('일정 확인 필요');\r\n  if(isCorrected(r.arrive))labels.push('출근 정정');\r\n  if(isCorrected(r.leave))labels.push('퇴근 정정');\r\n  return labels;\r\n}\r\nfunction issueBadge(label){\r\n  const tone=label.endsWith('정정')?'audit-mark':['지각','조기퇴근'].includes(label)?'late':'missing';\r\n  return '<span class=\"issue '+tone+'\">'+esc(label)+'</span>';\r\n}\r\nfunction indexReport(report){\r\n  const days=new Map(), people=new Map();\r\n  for(let i=1;i<=report.days;i++)days.set(report.month+'-'+String(i).padStart(2,'0'),{rows:[],issues:[],late:0,early:0,missingIn:0,missingOut:0,corrected:0});\r\n  for(const member of report.members)people.set(member.id,{...member,lateRows:[],minutes:0});\r\n  for(const row of report.rows){\r\n    const d=days.get(row.day);\r\n    d.rows.push(row);\r\n    if(row.day>report.today)continue;\r\n    if(flags(row).length)d.issues.push(row);\r\n    if(row.missingIn)d.missingIn++;\r\n    if(row.missingOut)d.missingOut++;\r\n    if(isCorrected(row.arrive)||isCorrected(row.leave))d.corrected++;\r\n    if(row.outStamp==='조기퇴근')d.early++;\r\n    if(row.lateMin>0){\r\n      d.late++;\r\n      const person=people.get(row.member);\r\n      person.lateRows.push(row);\r\n      person.minutes+=row.lateMin;\r\n    }\r\n  }\r\n  return {month:report.month,today:report.today,revision:report.revision,days,people};\r\n}\r\nfunction memberButton(row){\r\n  return `<button class=\"link\" data-member=\"${esc(row.member)}\" data-day=\"${row.day}\">${esc(current.people.get(row.member).name)}</button>`;\r\n}\r\nfunction table(headers,body){\r\n  return '<div class=\"tablebox\"><table><thead><tr>'+headers.map(h=>'<th scope=\"col\">'+h+'</th>').join('')+'</tr></thead><tbody>'+body+'</tbody></table></div>';\r\n}\r\nconst empty = message => '<p class=\"empty\">'+message+'</p>';\r\n\r\nfunction renderCalendar(){\r\n  const weekday=new Date(current.month+'-01T12:00Z').getUTCDay();\r\n  let cells=Array.from('일월화수목금토',name=>'<small>'+name+'</small>').join('')+'<span></span>'.repeat(weekday);\r\n  for(const [date,d] of current.days){\r\n    const missing=d.missingIn+d.missingOut;\r\n    const label=[shortDay(date),d.late?'지각 '+d.late+'명':'',d.early?'조기퇴근 '+d.early+'명':'',\r\n      d.missingIn?'출근 미기록 '+d.missingIn+'명':'',d.missingOut?'퇴근 미기록 '+d.missingOut+'명':'',\r\n      d.corrected?'기록 정정 '+d.corrected+'명':''].filter(Boolean).join(', ');\r\n    cells+=`<button data-date=\"${date}\" aria-label=\"${label}\" aria-pressed=\"${date===day}\" ${date===current.today?'aria-current=\"date\"':''}>\r\n      ${Number(date.slice(-2))}<span class=\"markers\" aria-hidden=\"true\">${d.late||d.early?'<i class=\"late-dot\"></i>':''}${missing?'<i class=\"missing-dot\"></i>':''}${d.corrected?'<i class=\"correction-triangle\"></i>':''}</span></button>`;\r\n  }\r\n  $('calendar').innerHTML=cells;\r\n}\r\nfunction scheduleCell(r){\r\n  const type=r.absence;\r\n  const names={'단축근무':'단축 근무','주말·공휴일 지원 근무':'지원 근무','기타 근무시간 변경':'시간 변경'};\r\n  if(type&&!['정상근무','근무'].includes(type))return '<span class=\"plan-chip\" title=\"'+esc(type)+'\">'+esc(names[type]||type)+'</span>';\r\n  const label=!r.policyKnown||r.calendarPending||r.invalidSchedule?'일정 미확인':r.scheduled?'기본 일정':r.holiday?'공휴일':'휴무';\r\n  return '<span class=\"plan-default\">'+label+'</span>';\r\n}\r\nfunction resultCell(r){\r\n  const labels=attendanceFlags(r);\r\n  if(labels.length)return labels.map(issueBadge).join(' ');\r\n  if(r.inStamp==='정상출근'&&r.outStamp==='정상퇴근')return '<span class=\"normal-result\">정상</span>';\r\n  if(r.unplanned)return '예정 외 근무';\r\n  if(r.arrive&&r.leave)return '출퇴근 기록';\r\n  if(r.leave)return '퇴근 기록';\r\n  if(r.arrive)return r.day===current.today?'근무 중':'출근 기록';\r\n  return '—';\r\n}\r\nfunction sortTime(row,field){\r\n  if(field==='leave'&&row.missingOut&&!row.leave)return -Infinity;\r\n  return row[field]?.t??null;\r\n}\r\nfunction enableFullList(details,rows){\r\n  let field=null, direction=1;\r\n  const target=details.querySelector('.full-list');\r\n  function updateRows(){\r\n    const ordered=rows.slice().sort((a,b)=>{\r\n      if(field){\r\n        const x=sortTime(a,field),y=sortTime(b,field);\r\n        // Unscheduled, not yet due and other empty times stay below the sortable records.\r\n        if(x!==y)return x===null?1:y===null?-1:direction*(x<y?-1:1);\r\n      }\r\n      return current.people.get(a.member).name.localeCompare(current.people.get(b.member).name,'ko');\r\n    });\r\n    target.querySelector('tbody').innerHTML=ordered.map(r=>`<tr><th scope=\"row\">${memberButton(r)}</th><td>${time(r.arrive?.t)}</td><td>${time(r.leave?.t)}</td><td>${scheduleCell(r)}</td><td>${resultCell(r)}</td></tr>`).join('');\r\n    for(const button of target.querySelectorAll('[data-sort]')){\r\n      const active=button.dataset.sort===field;\r\n      const header=button.closest('th');\r\n      if(active)header.setAttribute('aria-sort',direction===1?'ascending':'descending');\r\n      else header.removeAttribute('aria-sort');\r\n      button.querySelector('span').textContent=active?(direction===1?'↑':'↓'):'↕';\r\n      button.setAttribute('aria-label',button.dataset.label+(active&&direction===1?' 늦은 순 정렬':' 빠른 순 정렬'));\r\n    }\r\n  }\r\n  details.addEventListener('toggle',()=>{\r\n    if(!details.isConnected||!details.open||target.firstChild)return;\r\n    const sortHeader=(key,label)=>'<button class=\"sort-time\" data-sort=\"'+key+'\" data-label=\"'+label+'\">'+label+' <span aria-hidden=\"true\"></span></button>';\r\n    target.innerHTML=table(['팀원',sortHeader('arrive','출근'),sortHeader('leave','퇴근'),'근무 일정','근태 결과'],'');\r\n    updateRows();\r\n  });\r\n  target.addEventListener('click',event=>{\r\n    const button=event.target.closest('[data-sort]');\r\n    if(!button)return;\r\n    direction=button.dataset.sort===field?-direction:1;\r\n    field=button.dataset.sort;\r\n    updateRows();\r\n    target.querySelector('.tablebox').scrollTop=0;\r\n  });\r\n}\r\nfunction renderDay(){\r\n  const d=current.days.get(day);\r\n  $('selectedDay').textContent=shortDay(day);\r\n  const reviewing=day<=current.today;\r\n  const counts=[['지각',d.late],['출근 미기록',d.missingIn]];\r\n  if(d.early)counts.push(['조기퇴근',d.early]);\r\n  if(d.missingOut)counts.push(['퇴근 미기록',d.missingOut]);\r\n  let html=reviewing?'<p class=\"counts\">'+counts.map(([label,n])=>'<span>'+label+' <b>'+n+'명</b></span>').join('')+'</p>':'';\r\n  if(d.issues.length){\r\n    const sorted=d.issues.slice().sort((a,b)=>b.lateMin-a.lateMin||current.people.get(a.member).name.localeCompare(current.people.get(b.member).name,'ko'));\r\n    html+=table(['팀원','확인 사항','출근 시각','지각시간','월 지각'],sorted.map(r=>`<tr><th scope=\"row\">${memberButton(r)}</th><td>${flags(r).map(issueBadge).join(' ')}</td><td>${time(r.arrive?.t)}</td><td>${r.lateMin?r.lateMin+'분':'—'}</td><td>${current.people.get(r.member).lateRows.length}회</td></tr>`).join(''));\r\n  }else{\r\n    const message=!reviewing?'예정된 근무일입니다.':!d.rows.length?'등록된 팀원 기록이 없습니다.':\r\n      d.rows.every(r=>!r.policyKnown)?'당시 일정이 보존되지 않아 출퇴근 시각만 확인할 수 있습니다.':\r\n      '확인할 특이사항이 없습니다.';\r\n    html+=empty(message);\r\n  }\r\n  if(reviewing&&d.rows.some(r=>r.calendarPending))html+='<p class=\"muted-note\">공휴일 달력 미등록으로 일부 일정의 판정을 보류했습니다.</p>';\r\n  if(d.rows.length)html+=`<details id=\"fullDay\"><summary>전체 기록 보기 <small>${d.rows.length}명</small></summary><div class=\"full-list\"></div></details>`;\r\n  $('daily').innerHTML=html;\r\n  const list=$('fullDay');\r\n  if(list)enableFullList(list,d.rows);\r\n}\r\nfunction renderMonthly(){\r\n  const people=[...current.people.values()].filter(p=>p.lateRows.length).sort((a,b)=>a.name.localeCompare(b.name,'ko'));\r\n  $('monthLabel').textContent=Number(current.month.slice(5))+'월';\r\n  if(!people.length){$('monthly').innerHTML=empty('이 달에 집계된 지각 기록이 없습니다.');return;}\r\n  $('monthly').innerHTML=table(['팀원','지각 횟수','누적 지각시간'],people.map(p=>`<tr><th scope=\"row\"><button class=\"link\" data-person=\"${esc(p.id)}\" aria-haspopup=\"dialog\">${esc(p.name)}</button></th><td>${p.lateRows.length}회</td><td>${p.minutes}분</td></tr>`).join(''));\r\n}\r\nfunction showLateDates(id){\r\n  const p=current.people.get(id);\r\n  if(!p)return;\r\n  selected=null;\r\n  $('panelDay').textContent=monthText(current.month)+' · 지각 기록';\r\n  $('panelTitle').textContent=p.name;\r\n  $('feedback').textContent='';\r\n  $('panel').innerHTML=table(['날짜','예정 출근','실제 출근','지각시간'],p.lateRows.slice().sort((a,b)=>b.day.localeCompare(a.day)).map(r=>`<tr><th scope=\"row\"><button class=\"link\" data-member=\"${esc(id)}\" data-day=\"${r.day}\">${shortDay(r.day)}</button></th><td>${time(r.scheduleStart)}</td><td>${time(r.arrive.t)}</td><td>${r.lateMin}분</td></tr>`).join(''));\r\n  $('drawer').showModal();\r\n}\r\nasync function load(refresh=false,selectToday=false){\r\n  const token=++sequence, month=day.slice(0,7);\r\n  $('monthTitle').textContent=monthText(month);\r\n  if(!refresh&&current?.month===month){\r\n    renderCalendar();renderDay();return;\r\n  }\r\n  current=null;\r\n  for(const id of ['calendar','daily','monthly','selectedDay','monthLabel'])$(id).replaceChildren();\r\n  $('status').textContent='근태 기록을 불러오는 중…';\r\n  try{\r\n    const report=await rpc('monthlyReport',month);\r\n    if(token!==sequence)return;\r\n    const first=!serverToday;\r\n    serverToday=report.today;\r\n    if((selectToday||(first&&!window.attendancePreviewDay&&day===localDay()))&&day!==report.today){\r\n      day=report.today;\r\n      if(day.slice(0,7)!==month){await load();return;}\r\n    }\r\n    current=indexReport(report);\r\n    $('status').textContent='';\r\n    renderCalendar();renderDay();renderMonthly();\r\n  }catch(err){\r\n    if(token===sequence)$('status').textContent='조회 실패 · '+(err.message||'새로고침해 주세요.');\r\n  }\r\n}\r\n</script>\r\n",
  "Common": "<style>\n:root{color-scheme:light;font:15px/1.5 system-ui,\"Malgun Gothic\",sans-serif;color:#242e42;background:#f3f5fa}\n*{box-sizing:border-box}body{margin:0}button,input,select{font:inherit}button{cursor:pointer}\nbutton:focus-visible,a:focus-visible{outline:3px solid #4e72ce;outline-offset:3px}button:disabled{cursor:default;opacity:.55}\n.sheet{background:#fff;border:1px solid #d7deea;border-radius:8px}.muted,small{color:#58657a}\n.brand{font-weight:750;color:#25344e}.error{color:#ac353d}.mono,time{font-variant-numeric:tabular-nums}\nbutton.primary{background:#344e89;color:white;border:0;border-radius:5px;font-weight:700;padding:12px 18px}\n</style>\n<script>\nfunction rpc(name,...args){return new Promise((ok,fail)=>{google.script.run.withSuccessHandler(ok).withFailureHandler(fail)[name](...args);});}\nconst attendanceTimeFormat=new Intl.DateTimeFormat('ko-KR',{timeZone:'Asia/Seoul',hour:'2-digit',minute:'2-digit',hourCycle:'h23'});\nfunction stampTime(ms){return ms?attendanceTimeFormat.format(ms):'—';}\nfunction durationLabel(min){if(min===null||min===undefined)return '미확정';return Math.floor(min/60)+'시간 '+Math.floor(min%60)+'분';}\n</script>\n",
  "Worker": "<!doctype html><html lang=\"ko\"><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width, initial-scale=1\"><?!= part_('Common') ?>\r\n<style>\r\n:root {\r\n  --ink:#192e2a; --muted:#52655e; --green:#14594b; --forest:#12483f; --paper:#f7f7f2;\r\n  --line:#d8dfd7; --wash:#eef3ed; --amber:#9b5424; --focus:#167663;\r\n  color:var(--ink);background:var(--paper);\r\n  font-family:\"Segoe UI Variable Text\",\"Apple SD Gothic Neo\",\"Malgun Gothic\",system-ui,sans-serif;\r\n}\r\nbody{margin:0;min-height:100vh;word-break:keep-all;overflow-wrap:break-word}\r\nbutton:focus-visible,a:focus-visible,input:focus-visible,select:focus-visible{outline:3px solid var(--focus);outline-offset:3px}\r\nbutton{touch-action:manipulation}\r\n.appbar{background:#fff;border-bottom:1px solid var(--line)}\r\n.bar-inner,main{width:min(calc(100% - 48px),872px);margin-inline:auto}\r\n.bar-inner{display:flex;justify-content:space-between;align-items:center;gap:16px;min-height:66px}\r\n.wordmark,.schedule-link,.section-title,.notice-heading{display:flex;align-items:center}\r\n.wordmark{gap:10px;font-size:19px;font-weight:700;letter-spacing:-.055em}\r\n.brand-mark{width:30px;height:32px;border-radius:8px;background:var(--forest);display:grid;place-items:center}\r\n.brand-mark i{position:relative;width:17px;height:17px;border:1.6px solid #eff8eb;border-radius:50%}\r\n.brand-mark i::before{content:\"\";position:absolute;top:3px;left:7px;width:4px;height:5px;border-bottom:2px solid #ffc381;border-left:2px solid #ffc381}\r\n.schedule-link{gap:8px;border:1px solid var(--line);border-radius:8px;background:#fff;color:var(--ink);min-height:38px;padding:6px 13px;font-size:14px;font-weight:650}\r\n.schedule-link:hover:enabled{background:var(--wash);border-color:#9eb5a9}\r\n.calendar-icon{display:inline-block;position:relative;width:15px;height:14px;border:1.5px solid currentColor;border-radius:3px}\r\n.calendar-icon::before{content:\"\";position:absolute;left:-1px;right:-1px;top:3px;border-top:1px solid currentColor}\r\n.calendar-icon::after{content:\"\";position:absolute;top:-3px;left:3px;width:5px;height:4px;border-inline:1.5px solid currentColor}\r\nmain{margin-block:clamp(22px,4.5vh,48px) 48px}\r\n.section-title{margin:0 0 16px;font-size:clamp(24px,3vw,31px);letter-spacing:-.065em;line-height:1.28}\r\n.punch-card{display:grid;grid-template-columns:minmax(0,.86fr) minmax(0,1.14fr);border-radius:18px;overflow:hidden;background:#fff;border:1px solid var(--line);box-shadow:0 3px 12px #163a2b0a}\r\n.clock-face{background:var(--forest);color:#fff;padding:20px 30px;min-width:0;display:flex;flex-direction:column;justify-content:space-between;gap:10px}\r\n.clock-head{display:flex;align-items:center;gap:8px;font-size:14px;color:#e8f2eb;font-weight:570}\r\n.clock-head::before{content:\"\";width:7px;height:7px;flex:none;border-radius:50%;background:#f6b979}\r\n.dial{margin:0;display:flex;align-items:baseline;white-space:nowrap;font-family:\"Segoe UI Variable Display\",\"Segoe UI\",system-ui,sans-serif;font-variant-numeric:tabular-nums;line-height:1.05}\r\n#clockHM{font-size:clamp(48px,5.6vw,76px);font-weight:520;letter-spacing:-.065em}\r\n#clockSec{margin-left:3px;font-size:clamp(21px,2.2vw,31px);font-weight:480;letter-spacing:-.04em;color:#b9ddcc}\r\n.ruler{position:relative;height:11px;background:repeating-linear-gradient(to right,#adcbbc77 0 1px,transparent 1px calc(100% / 60)) left bottom/100% 5px no-repeat,repeating-linear-gradient(to right,#b6daca 0 1px,transparent 1px calc(100% / 12)) left bottom/100% 9px no-repeat}\r\n.ruler::after{content:\"\";position:absolute;bottom:0;left:var(--progress,0%);width:3px;height:11px;border-radius:1px;background:#ffc185}\r\n.record-body{min-width:0;padding:16px 28px 20px;display:flex;flex-direction:column;justify-content:center}\r\n#state{align-self:flex-end;flex:none;display:inline-flex;align-items:center;gap:6px;border-radius:99px;padding:4px 9px;color:#485c52;background:#eff2ee;font-size:12px;font-weight:650}\r\n#state::before{content:\"\";width:6px;height:6px;border-radius:50%;background:currentColor}\r\n[data-phase=\"working\"] #state{background:#dcf1e4;color:#166347}\r\n[data-phase=\"done\"] #state{background:#e7eef6;color:#385a78}\r\n[data-phase=\"closed\"] #state,[data-phase=\"error\"] #state{background:#fff0df;color:#85491c}\r\n.times{display:grid;grid-template-columns:1fr 1fr 1.35fr;margin:6px 0 14px;padding:0}\r\n.times div{min-width:0;padding-inline:12px;border-left:1px solid var(--line)}\r\n.times div:first-child{padding-left:0;border:0}.times div:last-child{padding-right:0}\r\n.times dt{font-size:12px;font-weight:550;color:var(--muted)}.times dd{margin:3px 0 0;font-size:17px;font-weight:650;font-variant-numeric:tabular-nums;line-height:1.4}\r\nbutton.primary{position:relative;width:100%;display:flex;align-items:center;justify-content:center;min-height:48px;border:0;border-radius:9px;background:var(--green);color:white;font-size:16px;font-weight:680;letter-spacing:-.025em;padding:10px 42px}\r\nbutton.primary:not(:disabled)::after{content:\"\";position:absolute;right:20px;width:7px;height:7px;border-top:2px solid currentColor;border-right:2px solid currentColor;transform:rotate(45deg)}\r\nbutton.primary:hover:enabled{background:#0c493d}button.primary:active:enabled{background:#083c31}\r\nbutton.primary:disabled{color:#57675e;background:#e9eee8;opacity:1}\r\nbutton.primary[aria-busy=true]::before{content:\"\";width:13px;height:13px;margin-right:8px;border:2px solid #aec2b4;border-top-color:var(--green);border-radius:50%;animation:turn .9s linear infinite}\r\n@keyframes turn{to{transform:rotate(360deg)}}@media(prefers-reduced-motion:reduce){button.primary[aria-busy=true]::before{animation:none}}\r\n.feedback{display:flex;align-items:center;flex-wrap:wrap;gap:6px}\r\n#msg,#quickError{font-size:13px;color:#40574b;line-height:1.5}\r\n#msg{margin:0}#msg:not(:empty){margin:0 0 10px}#msg a,#retryState{color:var(--green);text-underline-offset:3px}\r\n#retryState{border:0;background:transparent;text-decoration:underline;padding:4px 0;margin-bottom:6px;font-size:13px}\r\n#quickError{display:block;margin:0}#quickError:not(:empty){margin-top:12px}\r\n@media(max-width:620px){\r\n  .bar-inner,main{width:min(calc(100% - 32px),480px)}.bar-inner{min-height:57px}\r\n  .wordmark{font-size:17px}.brand-mark{width:27px;height:29px}.schedule-link{min-height:40px}\r\n  main{margin-block:21px 32px}.section-title{margin-bottom:12px}\r\n  .punch-card{grid-template-columns:minmax(0,1fr);border-radius:14px}\r\n  .clock-face{gap:7px;padding:15px 21px}#clockHM{font-size:54px}#clockSec{font-size:24px}\r\n  .clock-head{font-size:13px}.ruler{height:9px}\r\n  .record-body{padding:12px 19px 16px}\r\n  .times{margin:4px 0 12px}.times dd{font-size:16px}\r\n}\r\n#punchCard[hidden],#openSchedule[hidden]{display:none}\r\n#adminLink{color:var(--ink);font-weight:650}\r\n</style></head><body>\r\n<header class=\"appbar\"><div class=\"bar-inner\">\r\n  <div class=\"wordmark\" lang=\"en\"><span class=\"brand-mark\" aria-hidden=\"true\"><i></i></span>Attendance Board</div>\r\n  <button type=\"button\" class=\"schedule-link\" id=\"openSchedule\" disabled><span class=\"calendar-icon\" aria-hidden=\"true\"></span>내 일정</button>\r\n</div></header>\r\n<main>\r\n<h1 class=\"section-title\" id=\"name\">안녕하세요</h1>\r\n<a id=\"adminLink\" target=\"_top\" hidden>관리자 근태부 열기</a>\r\n<article class=\"punch-card\" id=\"punchCard\" aria-label=\"출퇴근 기록\">\r\n  <div class=\"clock-face\">\r\n    <div class=\"clock-head\" id=\"day\">근무일 확인 중</div>\r\n    <time class=\"dial\" id=\"clock\" aria-label=\"현재 시각\"><span id=\"clockHM\">--:--</span><span id=\"clockSec\">:--</span></time>\r\n    <div class=\"ruler\" id=\"ruler\" aria-hidden=\"true\"></div>\r\n  </div>\r\n  <div class=\"record-body\">\r\n    <span id=\"state\">확인 중</span>\r\n    <dl class=\"times\"><div><dt>출근</dt><dd id=\"in\">—</dd></div><div><dt>퇴근</dt><dd id=\"out\">—</dd></div><div><dt>경과시간</dt><dd id=\"elapsed\">—</dd></div></dl>\r\n    <div class=\"feedback\"><p id=\"msg\" role=\"status\"></p><button type=\"button\" id=\"retryState\" hidden>다시 확인</button></div>\r\n    <button class=\"primary\" id=\"punch\" aria-busy=\"true\" disabled>불러오는 중</button>\r\n  </div>\r\n</article>\r\n<section id=\"noticeBox\" hidden aria-labelledby=\"noticeHeading\">\r\n  <div class=\"notice-heading\"><h2 id=\"noticeHeading\">확인할 근무 일정</h2><span id=\"noticeCount\"></span></div>\r\n  <p class=\"notice-intro\">예정 시간과 기록이 다른 날입니다. 별도 일정이 있었다면 수정해 주세요.</p>\r\n  <div id=\"noticeList\"></div>\r\n  <template id=\"noticeTemplate\"><section class=\"notice-card\">\r\n    <div class=\"notice-summary\"><time></time><span class=\"notice-reasons\"></span></div>\r\n    <div class=\"notice-actions\"><button type=\"button\" data-action=\"edit\" aria-label=\"근무 일정 수정\">일정 수정</button><button type=\"button\" data-action=\"dismiss\">닫기</button></div>\r\n    <div class=\"notice-editor\"></div><small class=\"notice-error\" role=\"status\"></small>\r\n  </section></template>\r\n</section>\r\n<output id=\"quickError\" role=\"status\"></output></main>\r\n<script>\r\nconst el=id=>document.getElementById(id);\r\nlet model=null,busy=false,generation=0,offset=0,lastLoad=0,refreshDelay=10000,unresolved=null,pageActive=true;\r\nconst clockNow=()=>Date.now()+offset;\r\nconst clockFormat=new Intl.DateTimeFormat('en-GB',{timeZone:'Asia/Seoul',hourCycle:'h23',hour:'2-digit',minute:'2-digit',second:'2-digit'});\r\nconst workDateFormat=new Intl.DateTimeFormat('ko-KR',{timeZone:'Asia/Seoul',year:'numeric',month:'long',day:'numeric',weekday:'long'});\r\nfunction formatClock(){\r\n  const now=clockNow(),value=clockFormat.format(now),minute=value.slice(0,5);\r\n  if(el('clockHM').textContent!==minute){\r\n    el('clockHM').textContent=minute;\r\n    el('clock').setAttribute('aria-label','서울 기준 현재 시각 '+minute);\r\n  }\r\n  el('clockSec').textContent=value.slice(5);el('clock').dateTime=value;\r\n  el('ruler').style.setProperty('--progress',(Number(value.slice(-2))/60*100)+'%');\r\n  const elapsed=model?.closed?'미확정':model?.IN?durationLabel(Math.max(0,((model.OUT?.received||now)-model.IN.received)/60000)):'—';\r\n  if(el('elapsed').textContent!==elapsed)el('elapsed').textContent=elapsed;\r\n}\r\nfunction draw(){\r\n  if(!model||model.adminUrl)return;\r\n  el('name').textContent=model.name+'님, 안녕하세요';el('day').textContent=workDateFormat.format(new Date(model.day+'T12:00:00+09:00'));\r\n  el('in').textContent=stampTime(model.IN?.received);el('out').textContent=stampTime(model.OUT?.received);\r\n  const phase=model.OUT?'done':model.closed?'closed':model.IN?'working':'ready';\r\n  el('punchCard').dataset.phase=phase;el('state').textContent={done:'퇴근 완료',closed:'퇴근 미기록',working:'근무 중',ready:'출근 전'}[phase];\r\n  el('punch').setAttribute('aria-busy',String(busy));\r\n  el('punch').disabled=busy||!!model.OUT||model.closed||model.paused;\r\n  el('punch').textContent=busy?'기록 확인 중…':model.closed?'자동 마감':model.OUT?'기록 완료':model.IN?'퇴근하기':'출근하기';\r\n  if(model.closed)el('msg').textContent='퇴근 기록 없이 마감되었습니다. 실제 퇴근 시각은 관리자에게 정정을 요청해 주세요.';\r\n  if(model.paused)el('msg').textContent='관리자가 근태 접수를 일시 중지했습니다.';\r\n  formatClock();\r\n}\r\nfunction remember(p){try{if(p)sessionStorage.setItem('ab-pending',JSON.stringify(p));else sessionStorage.removeItem('ab-pending');}catch(e){}}\r\nfunction recalled(){try{return JSON.parse(sessionStorage.getItem('ab-pending'));}catch(e){return null;}}\r\nasync function refresh(){\r\n  if(busy)return;\r\n  const gen=++generation;lastLoad=Date.now();el('retryState').disabled=true;\r\n  try{\r\n    const m=await rpc('workerState');\r\n    if(busy||gen!==generation)return;\r\n    el('retryState').hidden=true;model=m;el('msg').textContent='';\r\n    const adminOnly=!!m.adminUrl;\r\n    el('punchCard').hidden=adminOnly;el('openSchedule').hidden=adminOnly;el('adminLink').hidden=!adminOnly;\r\n    if(adminOnly){\r\n      el('name').textContent=m.name+'님, 안녕하세요';el('adminLink').href=m.adminUrl;\r\n      el('punch').disabled=true;unresolved=null;remember(null);\r\n      if(el('scheduleDialog')?.open)el('scheduleDialog').close();\r\n      if(typeof scheduleWorkerReady==='function')scheduleWorkerReady();\r\n      return;\r\n    }\r\n    offset=m.now-Date.now();\r\n    if(unresolved){\r\n      if(m.owner!==unresolved.owner||m[unresolved.kind]||m.day!==unresolved.day){\r\n        unresolved=null;remember(null);\r\n      }\r\n      else el('msg').textContent='이전 요청이 아직 확인되지 않았습니다. 다시 누르면 서버가 중복 기록을 확인합니다.';\r\n    }\r\n    draw();\r\n    if(typeof scheduleWorkerReady==='function')scheduleWorkerReady();\r\n  }catch(e){\r\n    if(gen!==generation)return;\r\n    el('msg').textContent='근태 상태를 불러오지 못했습니다. 사내 계정과 연결을 확인해 주세요.';\r\n    el('punchCard').dataset.phase='error';el('state').textContent='확인 필요';el('punch').disabled=true;\r\n    el('punch').textContent='기록 상태 확인 필요';el('punch').setAttribute('aria-busy','false');\r\n    el('retryState').hidden=false;el('retryState').disabled=false;\r\n  }\r\n}\r\nasync function punch(){\r\n  if(busy||!model||el('punch').disabled)return;\r\n  if(clockNow()>=model.until){await refresh();return;}\r\n  busy=true;++generation;\r\n  const kind=model.IN?'OUT':'IN',day=model.day;\r\n  const p=unresolved&&unresolved.owner===model.owner&&unresolved.day===day&&unresolved.kind===kind?unresolved:{owner:model.owner,day:day,kind:kind,id:day+'/'+kind+'/'+crypto.randomUUID()};\r\n  remember(p);unresolved=p;\r\n  el('msg').textContent='근태 기록을 저장하고 있습니다.';draw();\r\n  let result;\r\n  try{\r\n    try{result=await rpc('savePunch',p);}catch(e){\r\n      el('msg').textContent='서버에 저장된 결과를 확인하고 있습니다.';\r\n      for(const delay of [0,700,1600]){\r\n        if(delay)await new Promise(r=>setTimeout(r,delay));\r\n        try{result=await rpc('punchStatus',p.day,p.kind,p.id,p.owner);}catch(ignored){}\r\n        if(result?.ok||result?.reason==='ACCOUNT_CHANGED')break;\r\n      }\r\n      if(!result?.ok&&result?.reason!=='ACCOUNT_CHANGED')throw Error('미확정');\r\n    }\r\n    if(!pageActive)return;\r\n    if(!result.ok){\r\n      el('msg').textContent=result.reason==='ACCOUNT_CHANGED'?'로그인 계정이 바뀌어 근태 상태를 다시 확인합니다.':'현재 근무일과 출퇴근 순서를 다시 확인해 주세요.';\r\n      if(result.reason==='PAUSED')model.paused=true;\r\n      remember(null);unresolved=null;\r\n    }else{\r\n      model[kind]=result.event;\r\n      if(kind==='IN'&&model.closeBase)model.until=Math.min(model.until,model.closeBase);\r\n      el('msg').textContent=result.own?'기록했습니다.':'이미 저장된 기록을 확인했습니다.';\r\n      remember(null);unresolved=null;\r\n    }\r\n  }catch(e){if(pageActive){el('msg').textContent='기록 결과를 아직 확인하지 못했습니다. 연결이 복구되면 다시 확인합니다.';}}\r\n  finally{\r\n    busy=false;\r\n    if(pageActive){\r\n      draw();\r\n      if(result?.ok&&typeof scheduleWorkerReady==='function')scheduleWorkerReady(true);\r\n      if(unresolved||['ACCOUNT_CHANGED','DAY_CHANGED','DAY_CLOSED'].includes(result?.reason))refresh();\r\n    }\r\n  }\r\n}\r\nel('retryState').onclick=refresh;el('punch').addEventListener('click',punch);unresolved=recalled();refresh();\r\nwindow.addEventListener('pagehide',()=>{pageActive=false;++generation;});\r\nwindow.addEventListener('pageshow',e=>{pageActive=true;if(e.persisted)refresh();});\r\nwindow.addEventListener('focus',()=>{if(Date.now()-lastLoad>750)refresh();});\r\ndocument.addEventListener('visibilitychange',()=>{if(!document.hidden)refresh();});\r\nsetInterval(()=>{formatClock();if(!busy&&!document.hidden&&(!model||unresolved||clockNow()>=model.until)&&Date.now()-lastLoad>refreshDelay)refresh();},1000);\r\n</script><?!= part_('WorkerSchedule') ?></body></html>\r\n",
  "WorkerSchedule": "<style>\r\n#noticeBox{margin-top:30px}\r\n.notice-heading{gap:9px}.notice-heading h2{margin:0;font-size:20px;letter-spacing:-.05em}\r\n#noticeCount{font-size:12px;font-weight:650;color:#586756;border:1px solid #d3dcca;border-radius:20px;padding:1px 8px}\r\n.notice-intro{margin:4px 0 12px;font-size:13px;color:var(--muted)}\r\n#noticeList{border:1px solid var(--line);border-radius:13px;background:white;overflow:hidden}\r\n.notice-card{display:grid;grid-template-columns:minmax(0,1fr) auto;align-items:center;column-gap:12px;padding:12px 18px}\r\n.notice-card+.notice-card{border-top:1px solid #e4e8e1}\r\n.notice-summary,.notice-actions,.plan-head,.monthbar,.month-switch,.pick-tools,.day-heading,.plan-actions{display:flex;align-items:center;gap:8px}\r\n.notice-summary{flex-wrap:wrap;column-gap:18px;row-gap:3px}.notice-summary time{min-width:132px;font-weight:650;font-size:15px}\r\n.notice-reasons{color:#825126;font-size:12px}\r\n.notice-actions button,.my-plan button,.plan-form button{color:var(--ink);border:1px solid var(--line);background:#fff;border-radius:7px;padding:7px 11px;font:inherit;font-size:13px;font-weight:600;min-height:35px}\r\n.notice-actions button[data-action=dismiss],.plan-form #deletePlan,.plan-form #cancelQuick{color:var(--muted);background:transparent;border-color:transparent}\r\n.notice-actions button:hover:enabled,.my-plan button:hover:enabled,.plan-form button:hover:enabled{background:var(--wash);border-color:#a3b6a6}\r\n.notice-editor,.notice-error{grid-column:1/-1}.notice-editor:not(:empty){margin-top:10px}\r\n.notice-error:not(:empty){margin-top:6px;color:var(--amber);font-size:13px}\r\n.my-plan{width:min(calc(100% - 40px),1020px);max-width:100%;max-height:92vh;max-height:92dvh;overflow:auto;overscroll-behavior:contain;color:var(--ink);border:1px solid #c9d5ca;border-radius:18px;background:#fff;padding:0 22px 22px;box-shadow:0 18px 70px #173e2a30}\r\n.my-plan::backdrop{background:#182d2570}\r\n.plan-head{position:sticky;z-index:2;top:0;justify-content:space-between;padding:15px 0;border-bottom:1px solid var(--line);background:white}\r\n.plan-head h2{display:flex;align-items:center;gap:10px;margin:0;font-size:21px;letter-spacing:-.055em}\r\n.plan-head .calendar-icon{color:var(--green)}\r\n.monthbar{justify-content:space-between;flex-wrap:wrap;gap:8px;margin:14px 0 12px}.month-switch{gap:5px}\r\n.monthbar input,.plan-form select,.plan-form input{font:inherit;background:#fff;color:var(--ink);border:1px solid #c9d4c9;border-radius:6px;max-width:100%;min-width:0}\r\n.monthbar input{font-size:15px;font-weight:650;padding:5px 8px;min-height:36px}\r\n.monthbar .arrow{min-width:34px;font-size:20px;font-weight:450;padding:0 5px;line-height:1}\r\n#bulkMode[aria-pressed=true]{background:var(--green);color:white;border-color:var(--green)}\r\n.pick-tools{align-items:baseline;flex-wrap:wrap;margin:0;gap:6px 12px}.pick-tools:has(#bulkTools:not([hidden])){margin:0 0 12px}\r\n.pick-tools p{margin:0;color:var(--muted);font-size:12px}\r\n.plan-layout{display:grid;grid-template-columns:minmax(0,1fr) minmax(250px,30%);gap:18px;align-items:start}\r\n.calendar-days{display:grid;grid-template-columns:repeat(7,minmax(0,1fr));gap:4px}\r\n.calendar-days>small{font-size:12px;text-align:center;padding:3px 0;color:var(--muted)}\r\n.calendar-days>button{position:relative;display:flex;flex-direction:column;align-items:flex-start;min-width:0;min-height:70px;padding:5px 6px;gap:2px;border:1px solid #dfe5de;border-radius:6px;text-align:left;line-height:1.2}\r\n.calendar-days b{font-size:14px;font-variant-numeric:tabular-nums;margin-bottom:2px}\r\n.calendar-days button.planned{background:#edf3f9}.calendar-days button.off{background:#f6f6f2}\r\n.calendar-days button.issue{border-top:2px solid #ba793f;padding-top:4px}\r\n.calendar-days button[aria-current=date] b{text-decoration:underline;text-underline-offset:3px;color:var(--green)}\r\n.calendar-days button[aria-pressed=true]{outline:2px solid var(--green);outline-offset:-2px;background:#e8f2eb}\r\n.calendar-days button:focus-visible{outline:3px solid var(--focus);outline-offset:1px;z-index:1}\r\n.cal-label{font-size:11px;line-height:1.23;color:#4f6058;font-weight:450}\r\n.cal-label.ok{color:#24624b}.cal-label.issue{color:#8a451b;font-weight:650}.cal-label.plan{color:#3b5876;font-weight:600}\r\n.plan-form{min-width:0;background:#f8faf6;border:1px solid var(--line);border-radius:12px;padding:15px}\r\n.plan-form fieldset{border:0;margin:0;padding:0;min-width:0}.day-heading{justify-content:space-between;align-items:baseline;flex-wrap:wrap}\r\n.plan-form h3{margin:0;font-size:17px;letter-spacing:-.035em;font-variant-numeric:tabular-nums}\r\n.plan-form .kind{font-size:12px;color:#3f5848;background:#e7eee5;border-radius:4px;padding:2px 6px}.plan-form .kind:empty{display:none}\r\n.time-grid{width:100%;margin:12px 0 15px;background:white;border:1px solid var(--line);border-radius:8px;border-spacing:0;overflow:hidden;table-layout:fixed;font-variant-numeric:tabular-nums}\r\n.time-grid th,.time-grid td{padding:7px 2px;text-align:center;vertical-align:top}\r\n.time-grid thead th{font-size:12px;font-weight:550;color:var(--muted)}\r\n.time-grid tr>:first-child{width:43px;text-align:left;padding-left:9px}\r\n.time-grid tbody th,.time-grid tbody td{border-top:1px solid #dfe6dc;padding-block:9px}\r\n.time-grid tbody th{font-size:12px;font-weight:650;color:#48604e}\r\n.time-grid td{font-size:15px;line-height:1.35;white-space:nowrap;color:#4d6054}\r\n.time-grid .recorded{background:#eaf3eb}.time-grid .recorded td{font-size:17px;font-weight:680;color:#234e3c}\r\n.time-grid td.empty{color:#788579}.time-grid small{display:block;white-space:normal;font-size:11px;line-height:1.35;font-weight:500}.time-grid small.issue{color:var(--amber)}\r\n.plan-form label{display:grid;gap:4px;font-size:13px;font-weight:550}\r\n.plan-form input,.plan-form select{width:100%;padding:7px;min-height:37px;font-size:14px}\r\n.batch-detail,#planStatus{font-size:13px;color:var(--muted)}.batch-detail{margin:8px 0 14px}\r\n.type-control{position:relative;display:block}.select-prompt{pointer-events:none;position:absolute;left:8px;top:50%;transform:translateY(-50%);color:var(--muted)}\r\n.timed{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,112px),1fr));gap:8px;margin-top:9px}\r\n.plan-actions{justify-content:flex-end;flex-wrap:wrap;margin-top:14px}\r\n.plan-form .save{background:var(--green);border-color:var(--green);color:white;min-width:64px}.plan-form .save:hover:enabled{background:#0c493d;border-color:#0c493d}\r\n#planStatus{display:block}#planStatus:not(:empty){margin:6px 0}\r\n.my-plan [hidden],#noticeBox [hidden]{display:none!important}\r\n@media(min-width:721px){\r\n  .notice-editor fieldset{display:grid;grid-template-columns:minmax(180px,1fr) minmax(220px,1fr);column-gap:24px;align-items:start}\r\n  .notice-editor .day-heading{grid-column:1/-1;margin-bottom:9px}\r\n  .notice-editor .time-grid{grid-column:1;grid-row:2/5;margin:0}\r\n  .notice-editor fieldset>label,.notice-editor .timed,.notice-editor .plan-actions,.notice-editor #overnight{grid-column:2}\r\n}\r\n@media(max-width:720px){\r\n  .my-plan{width:min(calc(100% - 12px),570px);max-height:96vh;max-height:96dvh;padding:0 10px 12px;border-radius:13px}\r\n  .plan-head{padding:10px 0}.plan-head h2{font-size:19px}.monthbar{margin:10px 0}\r\n  .month-switch{gap:3px}.month-switch .arrow{min-width:30px}.month-switch input{font-size:13px;padding:4px}\r\n  .plan-layout{display:block}#calendarEditor{margin-top:12px;scroll-margin-top:62px}\r\n  .calendar-days{gap:2px}.calendar-days>button{min-height:58px;padding:3px 2px}.calendar-days button.issue{padding-top:2px}\r\n  .calendar-days b{font-size:12px}.cal-label{font-size:10px}\r\n  .plan-form .timed{grid-template-columns:repeat(2,minmax(0,1fr))}\r\n  .notice-card{padding:9px 12px}.notice-actions{gap:2px}.notice-actions button{min-height:40px;padding-inline:8px}\r\n}\r\n@media(max-width:620px){\r\n  #noticeBox{margin-top:23px}.notice-heading h2{font-size:18px}.notice-intro{font-size:12px}\r\n  .notice-summary{align-items:flex-start;flex-direction:column}.notice-summary time{min-width:0;font-size:14px}\r\n}\r\n</style>\r\n<dialog class=\"my-plan\" id=\"scheduleDialog\" aria-labelledby=\"scheduleHeading\">\r\n<header class=\"plan-head\"><h2 id=\"scheduleHeading\"><span class=\"calendar-icon\" aria-hidden=\"true\"></span>내 근무 일정</h2><button id=\"closeSchedule\">닫기</button></header>\r\n<div class=\"monthbar\">\r\n  <div class=\"month-switch\"><button class=\"arrow\" id=\"prevMonth\" aria-label=\"이전 달\">‹</button><input id=\"myMonth\" aria-label=\"조회 월\" type=\"month\" min=\"2000-01\" max=\"2099-12\"><button class=\"arrow\" id=\"nextMonth\" aria-label=\"다음 달\">›</button></div>\r\n  <button id=\"bulkMode\" aria-pressed=\"false\">여러 날짜 선택</button>\r\n</div>\r\n<div class=\"pick-tools\"><span id=\"bulkTools\" hidden><button id=\"pickWork\">기본 근무일 선택</button> <button id=\"pickNone\">선택 해제</button></span><p id=\"pickHint\" hidden>기본 근무일 선택은 휴일과 이미 등록한 개인 일정을 건너뜁니다. 날짜를 눌러 선택을 조정하세요.</p></div>\r\n<output id=\"planStatus\" role=\"status\"></output><div class=\"plan-layout\"><div class=\"calendar-days\" id=\"myDays\" aria-label=\"월간 일정과 출퇴근 상태\"></div>\r\n<div id=\"calendarEditor\"><form id=\"planForm\" class=\"plan-form\" hidden><fieldset id=\"planFields\">\r\n<div class=\"day-heading\"><h3 id=\"myDay\"></h3><span class=\"kind\" id=\"dayKind\"></span></div>\r\n<table class=\"time-grid\" id=\"actualTime\" aria-label=\"예정 및 실제 출퇴근 시각\">\r\n<thead><tr><th scope=\"col\">구분</th><th scope=\"col\">출근</th><th scope=\"col\">퇴근</th></tr></thead>\r\n<tbody>\r\n<tr><th scope=\"row\">예정</th><td id=\"expectedIn\"></td><td id=\"expectedOut\"></td></tr>\r\n<tr class=\"recorded\"><th scope=\"row\">실제</th><td id=\"recordedIn\"></td><td id=\"recordedOut\"></td></tr>\r\n</tbody></table>\r\n<p id=\"batchDetail\" class=\"batch-detail\" hidden></p>\r\n<label>근무 유형<span class=\"type-control\"><select id=\"planType\">\r\n<option value=\"\">기본 일정</option>\r\n<option value=\"단축근무\">단축 근무</option>\r\n<option value=\"주말·공휴일 지원 근무\">주말공휴일지원근무</option>\r\n<option>반차</option><option>연차</option><option>휴무</option><option>기타 근무시간 변경</option>\r\n</select><span class=\"select-prompt\" id=\"selectPrompt\" aria-hidden=\"true\" hidden>변경할 유형 선택</span></span></label>\r\n<div id=\"planTimes\" class=\"timed\" hidden><label>예정 출근<input type=\"time\" id=\"planStart\"></label><label>예정 퇴근<input type=\"time\" id=\"planEnd\"></label></div>\r\n<small id=\"overnight\" hidden>퇴근은 다음 날입니다.</small><div class=\"plan-actions\"><button type=\"button\" id=\"cancelQuick\" hidden>취소</button><button type=\"button\" id=\"deletePlan\">일정 삭제</button><button class=\"save\" id=\"applyPlan\" type=\"submit\">저장</button></div>\r\n</fieldset></form></div></div></dialog>\r\n<script>\r\nlet personalRows=[],personalDay='',personalOwner='',personalToday='',monthRequest=0,savingPlan=false;\r\nlet noticeGeneration=0,lastNoticeCheck=0,noticeItems=[],noticeAccount='',quickItem=null;\r\nlet batchMode=false,selectedDays=new Set();\r\nconst timedTypes=['반차','단축근무','주말·공휴일 지원 근무','기타 근무시간 변경'];\r\nlet noticeReadPending=false;\r\nconst noticeDateFormat=new Intl.DateTimeFormat('ko-KR',{timeZone:'Asia/Seoul',month:'long',day:'numeric',weekday:'short'});\r\nfunction cardFor(day){return el('noticeList').querySelector('[data-notice-day=\"'+day+'\"]');}\r\nfunction renderNotices(){\r\n  const list=el('noticeList');\r\n  if(quickItem&&!noticeItems.some(n=>n.day===quickItem.day&&n.owner===quickItem.owner))endQuick();\r\n  for(const card of [...list.children]){\r\n    if(!noticeItems.some(n=>n.day===card.dataset.noticeDay&&n.owner===card.dataset.owner))card.remove();\r\n  }\r\n  noticeItems.forEach((item,index)=>{\r\n    let card=cardFor(item.day);\r\n    if(!card){\r\n      card=el('noticeTemplate').content.firstElementChild.cloneNode(true);\r\n      card.dataset.noticeDay=item.day;card.dataset.owner=item.owner;\r\n      const date=card.querySelector('time');date.dateTime=item.day;\r\n      const year=item.day.slice(0,4)===model.day.slice(0,4)?'':item.day.slice(0,4)+'년 ';\r\n      date.textContent=year+noticeDateFormat.format(new Date(item.day+'T12:00:00+09:00'));\r\n      card.setAttribute('aria-label',item.day+' 일정 안내');\r\n    }\r\n    if(card!==list.children[index])list.insertBefore(card,list.children[index]||null);\r\n    card.querySelector('.notice-reasons').textContent=item.tags.join(' · ');\r\n    const editing=quickItem?.day===item.day;\r\n    card.querySelector('.notice-actions').hidden=editing;\r\n    card.querySelector('[data-action=edit]').disabled=!!quickItem||card.hasAttribute('aria-busy');\r\n    card.querySelector('[data-action=dismiss]').disabled=card.hasAttribute('aria-busy');\r\n  });\r\n  el('noticeCount').textContent=noticeItems.length+'일';el('noticeBox').hidden=!noticeItems.length;\r\n}\r\nfunction scheduleWorkerReady(force=false){\r\n  if(!model||!pageActive)return;\r\n  el('openSchedule').disabled=model.canSchedule===false;\r\n  if(model.canSchedule===false){++noticeGeneration;noticeReadPending=false;noticeAccount='';noticeItems=[];renderNotices();return;}\r\n  const identity=model.day+'/'+model.owner;\r\n  if(!force&&noticeAccount===identity&&Date.now()-lastNoticeCheck<300000)return;\r\n  noticeAccount=identity;lastNoticeCheck=Date.now();\r\n  const seq=++noticeGeneration;noticeReadPending=true;\r\n  rpc('myScheduleNotices').then(items=>{\r\n    if(seq!==noticeGeneration||!pageActive||!Array.isArray(items))return;\r\n    noticeItems=items;renderNotices();\r\n  }).catch(()=>{if(seq===noticeGeneration)lastNoticeCheck=0;}).finally(()=>{if(seq===noticeGeneration)noticeReadPending=false;});\r\n}\r\nfunction showTimeInputs(){\r\n  el('selectPrompt').hidden=el('planType').selectedIndex>=0;\r\n  const timed=timedTypes.includes(el('planType').value);\r\n  el('planTimes').hidden=!timed;el('planStart').required=el('planEnd').required=timed;\r\n  el('overnight').hidden=!timed||!el('planEnd').value||el('planEnd').value>=el('planStart').value;\r\n  el('planEnd').setCustomValidity(timed&&el('planStart').value&&el('planStart').value===el('planEnd').value?'예정 출근과 다른 퇴근 시각을 입력해 주세요.':'');\r\n}\r\nfunction writeTimeCell(id,ms,day,issue='',adjusted=null){\r\n  const cell=el(id);\r\n  const midnight=Date.parse(day+'T00:00:00+09:00');\r\n  const dateNote=value=>{\r\n    const offset=Math.floor((value-midnight)/86400000);\r\n    if(offset===0)return '';\r\n    if(offset===1)return '다음 날';\r\n    if(offset===-1)return '전날';\r\n    return new Date(value+32400000).toISOString().slice(0,10);\r\n  };\r\n  cell.textContent=stampTime(ms);cell.classList.toggle('empty',ms==null);\r\n  if(ms!=null&&dateNote(ms)){\r\n    const note=document.createElement('small');note.textContent=dateNote(ms);cell.append(note);\r\n  }\r\n  if(adjusted!=null&&adjusted!==ms){\r\n    const note=document.createElement('small');note.textContent=['정정',dateNote(adjusted),stampTime(adjusted)].filter(Boolean).join(' ');cell.append(note);\r\n  }\r\n  if(issue){\r\n    const note=document.createElement('small');note.className='issue';note.textContent=issue;cell.append(note);\r\n  }\r\n}\r\nfunction fillDay(row){\r\n  el('planForm').hidden=false;el('myDay').textContent=row.day;\r\n  const select=el('planType');select.value=row.plan?.type||'';\r\n  el('dayKind').textContent=row.plan?(select.selectedOptions[0]?.text||row.plan.type):(row.calendarPending?'공휴일 달력 미등록':row.holiday?'공휴일':!row.known?'당시 일정 미보존':row.scheduled?'기본 일정':'휴무');\r\n  el('actualTime').hidden=false;el('batchDetail').hidden=true;\r\n  writeTimeCell('expectedIn',row.start,row.day);writeTimeCell('expectedOut',row.end,row.day);\r\n  const {punchedIn=row.clockIn,punchedOut=row.clockOut}=row;\r\n  writeTimeCell('recordedIn',punchedIn,row.day,row.missing?'출근 미기록':row.late?'지각':'',row.clockIn);\r\n  writeTimeCell('recordedOut',punchedOut,row.day,row.closed||row.missingOut?'퇴근 미기록':row.early?'조기퇴근':'',row.clockOut);\r\n  el('planStart').value=row.plan?.start||(row.start?stampTime(row.start):'');\r\n  el('planEnd').value=row.plan?.end||(row.end?stampTime(row.end):'');\r\n  el('deletePlan').hidden=!row.plan;el('applyPlan').textContent='저장';el('applyPlan').disabled=select.selectedIndex<0;showTimeInputs();\r\n}\r\nfunction dayLabels(row,today){\r\n  const labels=[],compact={'단축근무':'단축 근무','주말·공휴일 지원 근무':'지원근무','기타 근무시간 변경':'시간 변경'};\r\n  if(row.plan)labels.push([compact[row.plan.type]||row.plan.type,'plan']);\r\n  else if(row.calendarPending||!row.known)labels.push(['일정 미확인','muted']);\r\n  else if(!row.scheduled)labels.push(['휴무','muted']);\r\n  if(row.unplanned)labels.push(['예정 외 근무','plan']);\r\n  if(row.clockIn){\r\n    const onTime=row.scheduled&&row.start!=null&&row.clockIn<=row.start;\r\n    labels.push([row.inStamp==='출근'&&onTime?'정상출근':row.inStamp||'출근',row.late?'issue':'ok']);\r\n  }\r\n  else if(row.missing)labels.push(['출근 미기록','issue']);\r\n  else if(row.scheduled&&!row.clockOut&&row.day<today)labels.push(['출근 기록 없음','muted']);\r\n  if(row.clockOut){\r\n    const onTime=row.scheduled&&row.end!=null&&row.clockOut>=row.end;\r\n    labels.push([row.outStamp==='퇴근'&&onTime?'정상퇴근':row.outStamp||'퇴근',row.early?'issue':'ok']);\r\n  }\r\n  else if(row.closed||row.missingOut)labels.push(['퇴근 미기록','issue']);\r\n  else if(row.clockIn)labels.push(['근무 중','ok']);\r\n  return labels;\r\n}\r\nfunction markSelection(){\r\n  el('myDays').querySelectorAll('button').forEach(b=>b.setAttribute('aria-pressed',String(batchMode?selectedDays.has(b.dataset.day):b.dataset.day===personalDay)));\r\n}\r\nfunction selectDay(row){\r\n  personalDay=row.day;fillDay(row);markSelection();\r\n}\r\nfunction drawPersonalMonth(rows,day){\r\n  personalRows=rows;const grid=el('myDays');grid.replaceChildren();\r\n  for(const name of '일월화수목금토'){const h=document.createElement('small');h.textContent=name;grid.append(h);}\r\n  if(!rows.length){el('planForm').hidden=true;return;}\r\n  const pad=new Date(rows[0].day+'T12:00Z').getUTCDay();for(let i=0;i<pad;i++)grid.append(document.createElement('span'));\r\n  for(const row of rows){\r\n    const b=document.createElement('button'),n=document.createElement('b');b.type='button';b.dataset.day=row.day;n.textContent=String(Number(row.day.slice(-2)));b.append(n);\r\n    const labels=dayLabels(row,personalToday);\r\n    b.classList.toggle('off',!row.scheduled);b.classList.toggle('issue',labels.some(tag=>tag[1]==='issue'));\r\n    if(row.day===personalToday)b.setAttribute('aria-current','date');\r\n    const planned=row.scheduled&&row.day>=personalToday&&!row.clockIn&&!row.clockOut&&!row.missing;\r\n    b.classList.toggle('planned',planned);\r\n    b.setAttribute('aria-label',[row.day,...labels.map(tag=>tag[0]),...(planned?['근무 예정']:[])].join(' · '));\r\n    for(const [name,tone] of labels){const label=document.createElement('span');label.className='cal-label '+tone;label.textContent=name;b.append(label);}\r\n    grid.append(b);\r\n  }\r\n  selectDay(rows.find(r=>r.day===day)||rows[0]);\r\n}\r\nfunction batchSummary(){\r\n  const n=selectedDays.size;el('myDay').textContent=n+'일 선택';el('dayKind').textContent='';\r\n  const existing=personalRows.filter(r=>selectedDays.has(r.day)&&r.plan).length;\r\n  el('actualTime').hidden=true;el('batchDetail').hidden=false;\r\n  el('batchDetail').textContent=existing?'기존 개인 일정 '+existing+'일이 선택에 포함되어 있습니다.':n?'선택한 날짜에 같은 일정을 적용합니다.':'달력에서 날짜를 선택하세요.';\r\n  el('deletePlan').hidden=true;el('applyPlan').textContent=n+'일 적용';el('applyPlan').disabled=!n;markSelection();\r\n}\r\nfunction setBatch(on){\r\n  batchMode=on;selectedDays.clear();el('bulkMode').setAttribute('aria-pressed',String(on));\r\n  el('bulkTools').hidden=el('pickHint').hidden=!on;\r\n  if(on){\r\n    el('planType').value='단축근무';const row=personalRows.find(r=>r.scheduled&&r.start&&r.end&&!r.plan);\r\n    el('planStart').value=row?stampTime(row.start):'';el('planEnd').value=row?stampTime(row.end):'';showTimeInputs();batchSummary();\r\n  }else if(personalRows.length)selectDay(personalRows.find(r=>r.day===personalDay)||personalRows[0]);\r\n}\r\nasync function loadPersonalMonth(day,message=''){\r\n  const month=day.slice(0,7);if(!/^20\\d{2}-(0[1-9]|1[0-2])$/.test(month))return;\r\n  const seq=++monthRequest;personalRows=[];setBatch(false);el('bulkMode').disabled=true;el('myMonth').value=month;\r\n  el('planStatus').textContent='일정을 불러오는 중…';el('planForm').hidden=true;el('myDays').replaceChildren();\r\n  try{\r\n    const result=await rpc('myScheduleMonth',month);if(seq!==monthRequest)return;\r\n    personalOwner=result.owner;personalToday=result.today;drawPersonalMonth(result.rows,day);\r\n    el('bulkMode').disabled=!result.rows.length;el('planStatus').textContent=message;\r\n  }catch(err){if(seq===monthRequest)el('planStatus').textContent=err.message||'일정을 읽지 못했습니다. 다시 열어 주세요.';}\r\n}\r\nfunction endQuick(){\r\n  if(!quickItem)return;\r\n  const card=cardFor(quickItem.day);if(card)card.querySelector('.notice-error').textContent='';\r\n  quickItem=null;el('calendarEditor').append(el('planForm'));el('planForm').hidden=true;el('cancelQuick').hidden=true;\r\n}\r\nfunction openQuick(item,card){\r\n  if(quickItem||savingPlan)return;\r\n  quickItem=item;el('quickError').textContent=card.querySelector('.notice-error').textContent='';\r\n  card.querySelector('.notice-editor').append(el('planForm'));el('cancelQuick').hidden=false;\r\n  renderNotices();fillDay(item.row);el('planType').focus();\r\n}\r\nasync function dismissNotice(item,card){\r\n  card.setAttribute('aria-busy','true');card.querySelector('.notice-error').textContent='';renderNotices();\r\n  try{\r\n    await rpc('dismissMyScheduleNotices',[item.key],item.owner);\r\n    const changed=noticeItems.some(n=>n.owner===item.owner&&n.day===item.day&&n.key!==item.key);\r\n    noticeItems=noticeItems.filter(n=>n.owner!==item.owner||n.key!==item.key);renderNotices();\r\n    if(noticeReadPending||changed)scheduleWorkerReady(true);\r\n  }catch(err){\r\n    card.querySelector('.notice-error').textContent='안내를 닫지 못했습니다. 다시 시도해 주세요.';\r\n  }finally{card.removeAttribute('aria-busy');renderNotices();}\r\n}\r\nasync function commitPersonal(remove){\r\n  if(savingPlan||(!remove&&el('planType').selectedIndex<0))return;\r\n  const quick=quickItem,bulk=!quick&&batchMode;\r\n  const rows=quick?[quick.row]:personalRows.filter(r=>bulk?selectedDays.has(r.day):r.day===personalDay);\r\n  if(!rows.length)return;\r\n  const type=remove?null:el('planType').value||null,day=rows[0].day;\r\n  const dates=rows.map(r=>({day:r.day,before:r.plan||null}));\r\n  const payload={type,start:el('planStart').value,end:el('planEnd').value,expectedOwner:quick?quick.owner:personalOwner};\r\n  const status=quick?cardFor(quick.day).querySelector('.notice-error'):el('planStatus');status.textContent='일정을 저장하는 중…';\r\n  savingPlan=true;el('myMonth').disabled=true;el('planFields').disabled=true;\r\n  try{\r\n    if(bulk)await rpc('saveMySchedules',{...payload,dates});\r\n    else await rpc('saveMySchedule',{...payload,...dates[0]});\r\n    scheduleWorkerReady(true);\r\n    if(quick){endQuick();renderNotices();}\r\n    else await loadPersonalMonth(day);\r\n  }catch(err){\r\n    const message=err.message||'저장 결과를 확인해 주세요.';\r\n    if(/다른 창|계정이 바뀌/.test(message)){\r\n      if(quick){endQuick();renderNotices();el('quickError').textContent=message;scheduleWorkerReady(true);}\r\n      else await loadPersonalMonth(day,message);\r\n    }else status.textContent=message+' 같은 일정으로 다시 저장할 수 있습니다.';\r\n  }finally{savingPlan=false;el('myMonth').disabled=false;el('planFields').disabled=false;}\r\n}\r\nfunction moveMonth(offset){\r\n  if(savingPlan||!el('myMonth').value)return;\r\n  const [y,m]=el('myMonth').value.split('-').map(Number);\r\n  loadPersonalMonth(new Date(Date.UTC(y,m-1+offset,1)).toISOString().slice(0,10));\r\n}\r\nel('openSchedule').onclick=()=>{if(!model||savingPlan)return;endQuick();renderNotices();el('scheduleDialog').showModal();loadPersonalMonth(model.day);};\r\nel('cancelQuick').onclick=()=>{\r\n  const card=cardFor(quickItem.day);endQuick();renderNotices();card?.querySelector('[data-action=edit]').focus();\r\n};\r\nel('noticeList').onclick=e=>{\r\n  const button=e.target.closest('button[data-action]');if(!button||button.disabled)return;\r\n  const card=button.closest('.notice-card'),item=noticeItems.find(n=>n.day===card.dataset.noticeDay&&n.owner===card.dataset.owner);\r\n  if(!item)return;\r\n  if(button.dataset.action==='dismiss')dismissNotice(item,card);else openQuick(item,card);\r\n};\r\nel('myDays').onclick=e=>{\r\n  const b=e.target.closest('button');if(!b||savingPlan)return;\r\n  const day=b.dataset.day;el('planStatus').textContent='';\r\n  if(batchMode){if(selectedDays.has(day))selectedDays.delete(day);else selectedDays.add(day);batchSummary();}\r\n  else{selectDay(personalRows.find(r=>r.day===day));if(matchMedia('(max-width:720px)').matches)el('planForm').scrollIntoView({block:'nearest'});}\r\n};\r\nel('bulkMode').onclick=()=>{if(!savingPlan)setBatch(!batchMode);};\r\nfunction pickDays(predicate){if(!savingPlan){selectedDays=new Set(personalRows.filter(predicate).map(r=>r.day));batchSummary();}}\r\nel('pickWork').onclick=()=>pickDays(r=>r.known&&r.scheduled&&!r.plan&&!r.holiday&&!r.calendarPending);\r\nel('pickNone').onclick=()=>pickDays(()=>false);\r\nel('closeSchedule').onclick=()=>{if(!savingPlan)el('scheduleDialog').close();};\r\nel('scheduleDialog').oncancel=e=>{if(savingPlan)e.preventDefault();};\r\nel('scheduleDialog').onclose=()=>{++monthRequest;};\r\nel('myMonth').onchange=()=>{if(!savingPlan)loadPersonalMonth(el('myMonth').value+'-01');};\r\nel('prevMonth').onclick=()=>moveMonth(-1);el('nextMonth').onclick=()=>moveMonth(1);\r\nel('planType').onchange=()=>{showTimeInputs();if(quickItem||!batchMode)el('applyPlan').disabled=el('planType').selectedIndex<0;};el('planStart').oninput=el('planEnd').oninput=showTimeInputs;\r\nel('planForm').onsubmit=e=>{e.preventDefault();commitPersonal(false);};el('deletePlan').onclick=()=>commitPersonal(true);\r\nif(model)scheduleWorkerReady();\r\nsetInterval(()=>{if(!document.hidden&&!busy)scheduleWorkerReady();},60000);\r\n</script>\r\n"
};
