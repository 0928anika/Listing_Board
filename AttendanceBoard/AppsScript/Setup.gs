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
  return HtmlService.createTemplateFromFile(page).evaluate().setTitle('Attendance Board').addMetaTag('viewport','width=device-width, initial-scale=1');
}
function part_(name){return HtmlService.createHtmlOutputFromFile(name).getContent();}
