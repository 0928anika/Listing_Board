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
  return HtmlService.createTemplateFromFile(page).evaluate().setTitle('Attendance Board').addMetaTag('viewport','width=device-width, initial-scale=1');
}
function part_(name){return HtmlService.createHtmlOutputFromFile(name).getContent();}
