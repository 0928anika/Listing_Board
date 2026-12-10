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
