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
