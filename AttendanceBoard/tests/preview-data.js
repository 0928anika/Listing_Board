const demoDay='2026-12-14',demoNow=Date.parse(demoDay+'T14:10:00+09:00');
const demoNames='김서연 이도윤 박지우 최민준 정하은 강서준 조유진 윤지호 장예린 임도현 한소윤 오현우 서다인 신예준 권시은 황우진 안서현 송지훈 류하린 홍시우 전민서 고건우 문가은 양태윤 손지안 배시현 백수아 허도영 유채원 남준서 심유나 노지후 하예원 곽성민 성다은 차세진 주아린 우승현 민아윤 진우성'.split(' ');
const demoEdits=new Map();
function demoReport(month){
  const mockMonths=['2026-11','2026-12'],pastData=mockMonths.includes(month),days=new Date(Date.UTC(+month.slice(0,4),+month.slice(5),0)).getUTCDate();
  const rules={...previewHolidayLists,HOLIDAY_CALENDAR:'KR',DEFAULT_DAYS:'1,2,3,4,5',DAY_CUTOFF_HOUR:'0',DEFAULT_START:'09:30',DEFAULT_END:'18:30',LATE_GRACE_MIN:'2',MISSING_GRACE_MIN:'5',EARLY_OUT_MIN:'5'};
  const members=demoNames.map((name,i)=>({id:'W'+(i+1),name,active:true})),rows=[];
  for(let n=1;n<=days;n++){
    const day=month+'-'+String(n).padStart(2,'0'),weekday=new Date(day+'T12:00Z').getUTCDay(),future=day>demoDay;
    const midnight=Date.parse(day+'T00:00:00+09:00'),known=pastData||future;
    for(const [i,m] of members.entries()){
      const holiday=String(rules['HOLIDAYS_'+day.slice(0,4)]||'').split(',').includes(day.slice(5));
      const work=weekday>0&&weekday<6&&!holiday,focus=day===demoDay;
      const absence=work&&n!==1?(i===36?'단축근무':i===37?'휴무':i===38?'연차':i===39?'반차':''):'';
      const start=i===39&&absence?'14:30':i===8?'10:00':'09:30';
      const end=absence==='단축근무'?'16:00':'18:30';
      const s=work&&known?[day,m.id,start,end,absence,absence==='반차'?'0.5':absence==='연차'?'1':'','']:null;
      const at=midnight+(+start.slice(0,2)*60+ +start.slice(-2))*60000;
      const event=(kind,t)=>({id:day+'/'+m.id+'/'+kind,t,original:t,history:[],reason:''});
      let arrive=null,leave=null,closedAt=null;
      if(s&&pastData&&!future&&!['휴무','연차'].includes(absence)&&at<=demoNow&&!(focus&&[6,7].includes(i))&&!(n%9===0&&i===20)){
        let delay=-3;
        if(focus&&i<3)delay=[17,11,5][i];
        else if(!focus&&n!==1&&((i===0&&n%3===0)||(i===1&&n%4===0)||(i===4&&n%6===0)))delay=4+(n+i)%17;
        arrive=event('IN',at+delay*60000);
        if(!focus){
          if(i===12&&n%5===0)closedAt=midnight+(23*60+53)*60000;
          else leave=event('OUT',midnight+(minutes_(end)+(i===5&&(n%4===0||n===11)?-23:1))*60000);
        }
        if(focus&&i===12){arrive.original=at+12*60000;arrive.history.push({at:at+20*60000,before:arrive.original,t:arrive.t,reason:'시작 시각 확인'});arrive.reason='시작 시각 확인';}
      }
      for(const kind of ['IN','OUT']){
        const base=kind==='IN'?arrive:leave,changes=demoEdits.get(day+'/'+m.id+'/'+kind)||[];
        if(!changes.length)continue;
        const last=changes[changes.length-1],e={...base,id:base?.id||'manual-out/'+arrive.id,original:base?.original??null,t:last.t,reason:last.reason,history:[...(base?.history||[]),...changes]};
        if(kind==='IN')arrive=e;else leave=e;
      }
      const r=reportDay_(m,day,arrive,leave,s,known?rules:{DAY_CUTOFF_HOUR:0},demoNow);
      Object.assign(r,{closedAt,closeDue:closedAt?closedAt-180000:null,autoClosed:!!closedAt&&!leave,policyKnown:known});
      if(r.autoClosed){r.outStamp='퇴근 미기록';r.elapsed=null;r.missingOut=true;r.missing=1;}
      rows.push(r);
    }
  }
  return {month,days,today:demoDay,asOf:demoNow,members,rows};
}
function demoCorrect(p){
  const r=demoReport(p.day.slice(0,7)).rows.find(r=>r.member===p.member&&r.day===p.day);
  const event=p.kind==='IN'?r.arrive:r.leave,counter=p.kind==='IN'?r.leave:r.arrive;
  if((event?.t??null)!==p.before||!p.reason.trim()||!Number.isFinite(p.at)||p.at>demoNow||p.day!==new Date(p.at+32400000).toISOString().slice(0,10)||(counter&&(p.kind==='IN'?p.at>counter.t:p.at<counter.t)))throw Error('정정 시각과 사유를 확인하세요.');
  const key=p.day+'/'+p.member+'/'+p.kind,changes=demoEdits.get(key)||[];
  changes.push({at:demoNow,before:p.before,t:p.at,reason:p.reason});demoEdits.set(key,changes);return true;
}
window.attendancePreviewDay=demoDay;
window.google={script:{run:{withSuccessHandler(ok){return {withFailureHandler(fail){return new Proxy({},{get:(_,name)=>(...args)=>setTimeout(()=>{try{
  if(name==='monthlyReport')ok(demoReport(...args));else if(name==='correctAttendance')ok(demoCorrect(...args));else ok(true);
}catch(e){fail(e);}},35)});}};}}}};
