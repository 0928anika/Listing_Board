const previewDay='2026-12-14',previewBegin=Date.now(),previewNow=()=>Date.parse(previewDay+'T14:28:00+09:00')+Date.now()-previewBegin;
const previewPunches={IN:null,OUT:null},previewPlans=new Map([
  ['2026-12-08',{type:'연차',start:'',end:''}],['2026-12-17',{type:'반차',start:'13:30',end:'18:00'}],
  ['2026-12-21',{type:'단축근무',start:'09:30',end:'16:00'}]
]),previewMuted=new Map();
const previewRules={DEFAULT_DAYS:'1,2,3,4,5',DEFAULT_START:'09:30',DEFAULT_END:'18:30',LATE_GRACE_MIN:'0',EARLY_OUT_MIN:'0',MISSING_GRACE_MIN:'0',DAY_CUTOFF_HOUR:'0',HOLIDAY_CALENDAR:'KR',
  ...previewHolidayLists};
function previewPersonalMonth(month){
  const days=new Date(Date.UTC(+month.slice(0,4),+month.slice(5),0)).getUTCDate(),rows=[];
  for(let i=1;i<=days;i++){
    const day=month+'-'+String(i).padStart(2,'0'),midnight=Date.parse(day+'T00:00:00+09:00');
    const plan=previewPlans.get(day)||null,member={id:'W1',active:true};
    const s=plan?[day,'W1',plan.start,plan.end,plan.type,plan.type==='반차'?'0.5':plan.type==='연차'?'1':'','']:null;
    const usual=reportDay_(member,day,null,null,null,previewRules,previewNow());
    let ci=null,co=null;
    if(day===previewDay){ci=previewPunches.IN?.received;co=previewPunches.OUT?.received;}
    else if(day<previewDay&&usual.scheduled&&day!=='2026-12-08'&&day!=='2026-12-09'){ci=day==='2026-12-11'?midnight+(14*60+28)*60000:usual.scheduleStart;co=usual.scheduleEnd-(day==='2026-12-10'?45*60000:0);}
    const r=reportDay_(member,day,ci?{t:ci}:null,co?{t:co}:null,s,previewRules,previewNow());
    rows.push({day,plan,start:r.scheduleStart,end:r.scheduleEnd,clockIn:ci,clockOut:co,punchedIn:ci,punchedOut:co,scheduled:r.scheduled,late:r.lateMin,early:r.outStamp==='조기퇴근',missing:r.missingIn,unplanned:r.unplanned,closed:false,holiday:r.holiday,calendarPending:r.calendarPending,known:true,inStamp:r.inStamp,outStamp:r.outStamp,missingOut:r.missingOut});
  }
  return {rows,month,owner:'W1',today:previewDay};
}
function previewScheduleRPC(name,args){
  if(name==='workerState')return {name:'김서연',day:previewDay,now:previewNow(),until:Date.parse(previewDay+'T00:00:00+09:00')+86400000,owner:'W1',canSchedule:true,...previewPunches};
  if(name==='savePunch'){const p=args[0];previewPunches[p.kind]??={...p,received:previewNow()};return {ok:true,event:previewPunches[p.kind],own:previewPunches[p.kind].id===p.id};}
  if(name==='punchStatus'){const e=previewPunches[args[1]];return {ok:!!e,event:e,own:e?.id===args[2]};}
  if(name==='myScheduleMonth')return previewPersonalMonth(args[0]);
  if(name==='saveMySchedule'||name==='saveMySchedules'){
    const {day,type,start,end,dates=[{day}]}=args[0];
    const timed=['반차','단축근무','주말·공휴일 지원 근무','기타 근무시간 변경'].includes(type);
    if(timed&&(!start||!end||start===end))throw Error('예정 출근·퇴근 시각을 확인하세요.');
    let changed=0;
    for(const item of dates){
      const plan=type?{type,start:timed?start:'',end:timed?end:''}:null;
      if(JSON.stringify(previewPlans.get(item.day)||null)===JSON.stringify(plan))continue;
      changed++;
      if(plan)previewPlans.set(item.day,plan);else previewPlans.delete(item.day);
    }
    return name==='saveMySchedules'?{changed,selected:dates.length}:true;
  }
  if(name==='myScheduleNotices')return previewPersonalMonth('2026-12').rows
    .filter(row=>row.day<=previewDay).map(row=>personalNotice_(row,'W1',previewMuted.get(row.day)||0)).filter(Boolean).reverse();
  if(name==='dismissMyScheduleNotices'){
    for(const key of args[0]){const [day,mask]=key.split('/');previewMuted.set(day,(previewMuted.get(day)||0)|Number(mask));}
    return true;
  }
  return true;
}
window.google={script:{run:{withSuccessHandler(ok){return {withFailureHandler(fail){return new Proxy({},{get:(_,name)=>(...args)=>setTimeout(()=>{try{ok(previewScheduleRPC(name,args));}catch(err){fail(err);}},35)});}};}}}};
