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
