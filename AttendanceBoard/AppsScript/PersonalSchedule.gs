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
