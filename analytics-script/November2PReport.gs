/** 2P operating scenario in the existing November dashboard layout. */
const NOVEMBER_2P_REPORT_OPTIONS={mixedTwoPShare:0.5,noTwoPRateMultiplier:2,referenceVIperD:1000,referenceRequestVI:500,slowFactor:0.8,fastFactor:1.2};
function buildNovember2PReport(){
  const ss=SpreadsheetApp.getActiveSpreadsheet(),c=laConfig_(ss),o=Object.assign({},CRAWLER_HUB_REPORT_OPTIONS,NOVEMBER_2P_REPORT_OPTIONS),lock=LockService.getDocumentLock();
  if(!lock.tryLock(1000))throw Error('다른 분석 실행이 끝난 후 다시 실행하세요.');
  try{const r=p2rBuild_(laRead_(c.id),c,o);p2rRender_(ss,r);console.log(JSON.stringify({report:'11월 보고_2p',asOf:r.asOf,rate:r.months['2026-11'].rate,capacity:r.capacity,assumptions:r.options,quality:r.quality}));}finally{lock.releaseLock();}
}
function p2rName_(v){return String(v||'').trim().toLowerCase();}
function p2rSum_(xs,fn){return xs.reduce((n,x)=>n+fn(x),0);}
function p2rMean_(xs){return xs.length?p2rSum_(xs,x=>x)/xs.length:0;}
function p2rMedian_(xs){const a=xs.filter(v=>Number.isFinite(v)&&v>0).slice().sort((a,b)=>a-b),n=a.length;return n?(a[Math.floor((n-1)/2)]+a[Math.floor(n/2)])/2:0;}
function p2rRead_(data,c,o){
  const end=o.asOf,start='2026-09-01';if(!/^2026-11-(0[1-9]|[12]\d|30)$/.test(end))throw Error('asOf는 기존 11월 보고와 같은 2026-11-DD여야 합니다.');
  const rt=laTable_(data.REQUESTS,['Request ID','Node','Requested At','Total VI','Request Type','Status'],'REQUESTS'),requests=new Map(),incoming=[];
  const quality={unknownVI:0,estimatedVI:0,unknownType:0,unknownDate:0,invalidVI:0,invalidDays:0,unmappedSessions:0,active:0,missingWeight:new Set(),missingArchive:!data.LONG_TERM_SESSIONS,excludedWorkers:new Set(),negativeDays:0,crawlDays:0,weekendVI:0};
  rt.rows.forEach(r=>{const v=n=>r[rt.h[n]],id=String(v('Request ID')||'').trim();if(!id)return;if(requests.has(id))throw Error('중복 Request ID: '+id);const q={id,node:String(v('Node')||'미지정').trim(),day:laDay_(v('Requested At')),vi:v('Total VI'),done2:v('2P Completed VI'),type:String(v('Request Type')||'').trim(),status:String(v('Status')||'').trim().toUpperCase()};requests.set(id,q);if(q.day>=start&&q.day<=end&&!['DROP','CANCELLED','CANCELED'].includes(q.status))incoming.push(q);});
  const known=incoming.filter(q=>laNumber_(q.vi)&&q.vi>0),average=p2rMean_(known.map(q=>q.vi))||o.referenceRequestVI;
  incoming.forEach(q=>{q.estimated=!(laNumber_(q.vi)&&q.vi>0);if(q.estimated){quality.unknownVI++;q.vi=average;if(average!==null)quality.estimatedVI++;}q.f3=q.type==='2P Lite 전환'?0:['3P Listing','3P Listing 후 2P Lite 전환'].includes(q.type)?1:null;q.f2=q.type==='3P Listing'?0:['2P Lite 전환','3P Listing 후 2P Lite 전환'].includes(q.type)?1:null;if(q.f3===null)quality.unknownType++;});
  const records=[],days=new Map(),crawlDays=new Set(),raw=new Set(),ids=new Set(),aggregateIds=new Set();
  const excluded=name=>name==='silver'||(c.external||new Set()).has(name),weight=name=>{if(!Object.prototype.hasOwnProperty.call(c.weights||{},name))quality.missingWeight.add(name);const w=Object.prototype.hasOwnProperty.call(c.weights||{},name)?c.weights[name]:1;if(!Number.isFinite(w)||w<=0||w>1)throw Error('CONFIG 근무비율 오류: '+name);return w;};
  function add(r,h,archive){
    const v=n=>r[h[n]],stage=String(v('Stage')||'').trim().toUpperCase(),status=String(v('Status')||'').trim().toUpperCase(),worker=String(v('Worker')||'').trim(),name=p2rName_(worker),id=String(v('Request ID')||'').trim();
    if(!['2P','3P','CRAWL'].includes(stage)||archive&&status!=='COMMITTED')return;if(!archive&&status==='ACTIVE'){quality.active++;return;}
    const day=archive?String(v('Work Date')||'').trim():laDay_(v('Ended At'))||(stage==='CRAWL'?laDay_(v('Started At')):'');if(!day||!/^\d{4}-\d{2}-\d{2}$/.test(day)){quality.unknownDate++;return;}if(day<start||day>end||!worker||!id)return;
    if(excluded(name)){quality.excludedWorkers.add(name);return;}const key=JSON.stringify([name,day]);if(stage==='CRAWL'){crawlDays.add(key);return;}
    const group=JSON.stringify([id,name,stage,day]);if(archive){const aid=String(v('Aggregate ID')||'');if(!aid||aggregateIds.has(aid))throw Error('장기 집계 ID 누락/중복: '+aid);aggregateIds.add(aid);if(raw.has(group))throw Error('원본/장기 집계 중첩: '+id+' '+stage+' '+day);}else{const sid=String(v('Session ID')||'');if(sid&&ids.has(sid))throw Error('중복 Session ID: '+sid);if(sid)ids.add(sid);raw.add(group);}
    const valid=laNumber_(v('Completed VI Delta')),vi=valid?v('Completed VI Delta'):0,w=weight(name),node=requests.has(id)?requests.get(id).node:'미지정';if(!valid)quality.invalidVI++;if(!requests.has(id))quality.unmappedSessions++;
    const s={id,node,stage,worker,name,day,vi,valid,weight:w};records.push(s);
    if(!days.has(key))days.set(key,{name,worker,day,weight:w,v3:0,v2:0,invalid:false,crawl:false,has2:false,nodes:new Map()});const d=days.get(key);d[stage==='3P'?'v3':'v2']+=vi;if(stage==='2P')d.has2=true;d.invalid=d.invalid||!valid;if(!d.nodes.has(node))d.nodes.set(node,{v3:0,v2:0});d.nodes.get(node)[stage==='3P'?'v3':'v2']+=vi;
  }
  const st=laTable_(data.WORK_SESSIONS,['Session ID','Worker','Request ID','Stage','Status','Ended At','Completed VI Delta'],'WORK_SESSIONS');st.rows.forEach(r=>add(r,st.h,false));
  if(data.LONG_TERM_SESSIONS){const t=laTable_(data.LONG_TERM_SESSIONS,['Aggregate ID','Worker','Request ID','Stage','Status','Work Date','Completed VI Delta'],'LONG_TERM_SESSIONS');t.rows.forEach(r=>add(r,t.h,true));}
  days.forEach((d,key)=>{d.crawl=crawlDays.has(key);if(d.invalid)quality.invalidDays++;if(d.v3<0||d.v2<0)quality.negativeDays++;if(d.crawl)quality.crawlDays++;});
  quality.missingWeight=Array.from(quality.missingWeight);quality.excludedWorkers=Array.from(quality.excludedWorkers);
  return {start,end,requests,incoming,records,days:Array.from(days.values()),quality,average};
}

function p2rBenchmark_(days,o){
  const valid=days.filter(d=>!d.invalid&&!d.crawl&&d.v2>=0&&d.v3>=0),pure=valid.filter(d=>d.v2>0&&d.v3===0),mixed=valid.filter(d=>d.v2>0&&d.v3>0);
  if(pure.length)return {rate:p2rMedian_(pure.map(d=>d.v2/d.weight)),source:'2P 단독일',n:pure.length};
  if(mixed.length)return {rate:p2rMedian_(mixed.map(d=>d.v2/d.weight/o.mixedTwoPShare)),source:'병행 2P '+Math.round(o.mixedTwoPShare*100)+'% 가정',n:mixed.length};
  return {rate:0,source:'2P 기록 없음',n:0};
}
function p2rEstimate_(own,monthDays,allDays,o){
  for(const [list,label] of [[own,'개인'],[monthDays,'해당 월 공통'],[allDays,'전체 기간 공통']]){const b=p2rBenchmark_(list,o);if(b.rate>0)return {...b,source:label+' '+b.source};}
  const r3=p2rMedian_(allDays.filter(d=>!d.invalid&&d.v3>0).map(d=>d.v3/d.weight));
  return r3>0?{rate:r3*o.noTwoPRateMultiplier,source:'2P 미기록 · 3P 속도×'+o.noTwoPRateMultiplier+' 가정',n:0}:{rate:o.referenceVIperD,source:'기록 없음 · 입력 기준 '+o.referenceVIperD+' VI/d 가정',n:0};
}
// A finite, single-stage FIFO planning scenario. It is not an observed lead time.
function p2rLead_(incoming,rate,crew,average,backlog,start,horizon){
  if(incoming<=0)return 0;const cap=rate*crew,count=Math.max(1,Math.round(incoming*horizon/average)),samples=Math.min(1000,count),dow=new Date(start+'T00:00:00Z').getUTCDay(),spacing=horizon/count,service=incoming*horizon/count/cap,initial=backlog/cap;
  let sum=0;for(let j=0;j<samples;j++){const i=Math.floor((j+0.5)*count/samples),arrival=(i+0.5)*spacing,finish=Math.max(initial+(i+1)*service,arrival+service,0.5*spacing+(i+1)*service);sum+=crhAdvanceWork_(0,finish,dow)-crhAdvanceWork_(0,arrival,dow);}return sum/samples;
}
function p2rBuild_(data,c,options){
  const o=Object.assign({asOf:'2026-11-27',septemberStart:'AUTO',currentListers:6.5,currentOperationalNodes:12,targetLeadCalendarDays:3},NOVEMBER_2P_REPORT_OPTIONS,options);
  for(const key of ['mixedTwoPShare','noTwoPRateMultiplier','referenceVIperD','referenceRequestVI','slowFactor','fastFactor','currentListers','currentOperationalNodes','targetLeadCalendarDays'])if(!Number.isFinite(o[key])||o[key]<=0)throw Error(key+'는 양수여야 합니다.');if(o.mixedTwoPShare>1||o.slowFactor>1||o.fastFactor<1||!Number.isInteger(o.currentOperationalNodes))throw Error('비율 또는 노드 수 설정 오류');
  const parsed=p2rRead_(data,c,o),sep=crhSeptemberWindow_(parsed.records.map(s=>({...s})),o.septemberStart),inside=d=>d.slice(0,7)!=='2026-09'||(sep.start&&d>=sep.start);
  const days=parsed.days.filter(d=>inside(d.day)),requests=parsed.incoming.filter(q=>inside(q.day)),names=new Map();days.forEach(d=>names.set(d.name,{name:d.name,worker:d.worker,weight:d.weight}));
  const months={},keys=['2026-09','2026-10','2026-11'];
  for(const m of keys){const md=days.filter(d=>d.day.slice(0,7)===m),rs=requests.filter(q=>q.day.slice(0,7)===m),start=m==='2026-09'?(sep.start||m+'-01'):m+'-01',end=m==='2026-11'?o.asOf:m==='2026-09'?'2026-09-30':'2026-10-31',wd=crhWeekdays_(start,end),workers=new Map();
    const active=Array.from(names.values()).filter(w=>md.some(d=>d.name===w.name)),composition=active.length?active:Array.from(names.values());
    for(const w of composition){const own=md.filter(d=>d.name===w.name),estimate=p2rEstimate_(own,md,days,o);workers.set(w.name,{...w,...estimate,days:own.length,d:p2rSum_(own,d=>d.weight),vi2:p2rSum_(own,d=>d.v2),vi3:p2rSum_(own,d=>d.v3)});}
    const estimates=Array.from(workers.values()),weight=p2rSum_(estimates,w=>w.weight),rate=weight>0?p2rSum_(estimates,w=>w.rate*w.weight)/weight:p2rEstimate_([],md,days,o).rate,d=p2rSum_(md,d=>d.weight),d2=p2rSum_(md.filter(d=>d.has2),d=>d.weight),vi2=p2rSum_(md,d=>d.v2),vi3=p2rSum_(md,d=>d.v3),incoming=p2rSum_(rs,q=>q.vi||0);
    months[m]={m,start,end,workdays:wd,workers,days:md,rate,capacity:rate*o.currentListers,periodVI:rate*o.currentListers*wd,d,d2,vi2,vi3,observedRate:d2>0?vi2/d2:0,requests:new Set(parsed.records.filter(s=>s.day>=start&&s.day<=end&&s.stage==='2P').map(s=>s.id)).size,incoming,incomingPerDay:wd>0?incoming/wd:0};
  }
  const nov=months['2026-11'],oct=months['2026-10'],people=Array.from(nov.workers.values()).map(w=>{const before=oct.workers.get(w.name)||{...w,...p2rEstimate_([],oct.days,days,o)};return {...w,before:before.rate,after:w.rate,ratio:w.rate/before.rate};}).sort((a,b)=>a.before-b.before||a.name.localeCompare(b.name));
  const split=Math.ceil(people.length/2),lower=people.slice(0,split),upper=people.slice(split),pooled=(xs,key)=>xs.length?p2rSum_(xs,w=>w[key]*w.weight)/p2rSum_(xs,w=>w.weight):nov.rate,lowBefore=pooled(lower,'before'),lowAfter=pooled(lower,'after'),highBefore=pooled(upper,'before'),highAfter=pooled(upper,'after');
  const equity={people,lower,upper,lowBefore,lowAfter,highBefore,highAfter,gapBefore:highBefore/lowBefore,gapAfter:highAfter/lowAfter,lowChange:lowAfter/lowBefore,highChange:highAfter/highBefore,rows:people.slice().sort((a,b)=>b.after-a.after).slice(0,5)};
  const sizes=Array.from(parsed.requests.values()).filter(q=>laNumber_(q.vi)&&q.vi>0).map(q=>q.vi),average=p2rMean_(sizes)||o.referenceRequestVI;
  let backlog=0,backlogCount=0,unknownBacklog=0;parsed.requests.forEach(q=>{if(!q.day||q.day>o.asOf||['DONE','DROP','CANCELLED','CANCELED','ON HOLD'].includes(q.status))return;const total=laNumber_(q.vi)&&q.vi>0?q.vi:average,done=laNumber_(q.done2)&&q.done2>=0?q.done2:0,remaining=Math.max(0,total-done);if(!laNumber_(q.vi)||!laNumber_(q.done2))unknownBacklog++;if(remaining>0){backlog+=remaining;backlogCount++;}});
  const perNode=nov.incomingPerDay/o.currentOperationalNodes,start=crhISOAdd_(o.asOf,1),horizon=20,target=o.targetLeadCalendarDays;
  const lead=(n,crew)=>p2rLead_(n*perNode,nov.rate,crew,average,backlog,start,horizon);
  const needed=n=>{const incoming=n*perNode;if(incoming===0)return 0;let lo=Math.max(0.001,incoming/nov.rate),hi=Math.max(lo,o.currentListers);for(let i=0;i<40&&lead(n,hi)>target;i++)hi*=2;for(let i=0;i<22;i++){const mid=(lo+hi)/2;if(lead(n,mid)<=target)hi=mid;else lo=mid;}return hi;};
  const scenarios=Array.from({length:Math.max(1,51-o.currentOperationalNodes)},(_,i)=>{const nodes=o.currentOperationalNodes+i,incoming=nodes*perNode,required=needed(nodes);return {nodes,incoming,required,add:Math.max(0,required-o.currentListers),predicted:lead(nodes,o.currentListers),goalLead:required>0?lead(nodes,required):0,idle:Math.max(0,o.currentListers-incoming/nov.rate),growing:Math.max(0,incoming-nov.capacity),utilization:incoming/nov.capacity,slowCapacity:nov.capacity*o.slowFactor,slowNeed:incoming/(nov.rate*o.slowFactor)};});
  let limit=0;if(perNode>0){let lo=0,hi=Math.max(o.currentOperationalNodes,Math.ceil(nov.capacity/perNode)+1);while(hi-lo>1){const mid=Math.floor((lo+hi)/2);if(mid*perNode<=nov.capacity&&lead(mid,o.currentListers)<=target)lo=mid;else hi=mid;}limit=lo;}
  const weeks=[];for(let startDay='2026-10-26',number=0;startDay<=o.asOf;startDay=crhISOAdd_(startDay,7),number++){const from=startDay<'2026-11-01'?'2026-11-01':startDay,to=[crhISOAdd_(startDay,6),o.asOf].sort()[0],list=nov.days.filter(d=>d.day>=from&&d.day<=to),bench=p2rEstimate_(list,list,days,o),wd=crhWeekdays_(from,to),d2=p2rSum_(list.filter(d=>d.has2),d=>d.weight),vi=p2rSum_(list,d=>d.v2);weeks.push({number,from,to,vi,d2,observed:d2>0?vi/d2:0,rate:bench.rate,capacity:bench.rate*o.currentListers,periodVI:bench.rate*o.currentListers*wd,requests:new Set(parsed.records.filter(s=>s.stage==='2P'&&s.day>=from&&s.day<=to).map(s=>s.id)).size});}
  return {asOf:o.asOf,options:o,september:sep,months,equity,average,averageAssumed:!sizes.length,backlog,backlogCount,unknownBacklog,perNode,scenarios,limit,capacity:nov.capacity,weeks,quality:parsed.quality};
}
function p2rRender_(ss,r){
  const name='11월 보고_2p',title='11월 보고 | 2P 전담 운영';let sheet=ss.getSheetByName(name);
  if(sheet&&!['',title,'11월 보고_2p | 2P 전담 운영 분석'].includes(String(sheet.getRange('A1').getValue()||'')))throw Error('동명 수기 시트 보호: '+name);if(!sheet)sheet=ss.insertSheet(name);
  const extra=Math.max(0,r.scenarios.length-6),rows=110+extra,cols=12,grid=Array.from({length:rows},()=>Array(cols).fill('')),merges=[],styles=[],heights=new Map(),navy='#15364a',pale='#eaf0f5';
  let offset=0;const setHeight=(y,h)=>heights.set(y+offset,h);
  const text=(y,x,w,v,bg,color,size,bold)=>{y+=offset;const value=typeof v==='string'?v:String(v);grid[y-1][x-1]=/^[=+@]/.test(value)?"'"+value:value;if(w>1)merges.push([y,x,1,w]);styles.push({y,x,w,bg,color,size,bold});};
  const f=(v,kind)=>{if(!Number.isFinite(v))throw Error('표시할 계산값이 유효하지 않습니다.');if(kind==='pct')return (v*100).toFixed(1)+'%';if(kind==='ratio')return v.toFixed(2)+'×';if(kind==='d')return v.toFixed(2)+'d';if(kind==='lead')return '약 '+v.toFixed(2)+'일';return v.toLocaleString('en-US',{maximumFractionDigits:kind==='int'?0:1});};
  const section=(y,label)=>{text(y,1,12,label,navy,'#ffffff',11,true);setHeight(y,26);};
  const labels=[r.september.start?'9/'+Number(r.september.start.slice(8,10))+'~30':'9월 참고','10월','11월 1~'+r.asOf.slice(8,10)+'일'],keys=['2026-09','2026-10','2026-11'],nov=r.months[keys[2]],oct=r.months[keys[1]],e=r.equity,o=r.options;
  function monthHeader(y){text(y,1,6,'지표');labels.forEach((v,i)=>text(y,7+i*2,2,v,'#dce9ed',null,9,true));}
  function monthRow(y,label,fn,kind){text(y,1,6,label);keys.forEach((m,i)=>text(y,7+i*2,2,f(fn(r.months[m]),kind),i===2?'#e2f0e9':y%2?'#ffffff':pale,null,10));}
  text(1,1,12,title,navy,'#ffffff',22,true);setHeight(1,38);
  text(2,1,12,labels.join(' · ')+' | 전체 유입이 2P만 필요하다고 가정 | d=CONFIG 보정 근무일',null,'#607087',9);
  const cards=[['11월 2P 전담 처리량 / 일',f(nov.capacity,'int'),o.currentListers+'d 유지 가정'],['10월 대비 전담 VI/d',f(nov.rate/oct.rate,'ratio'),'월별 기록·대체 기준 적용'],['현재 유입에 필요한 2P d',f(r.scenarios[0].required,'d'),'3일 목표 계획값'],['현재 인원 수용 노드 수',f(r.limit,'int')+'개',perNodeLabel()]];
  function perNodeLabel(){return r.perNode>0?'동일 노드당 유입 기준':'유입 0 기준 · 수용한계 미측정';}
  cards.forEach(([label,value,note],i)=>{const x=1+i*3;text(4,x,3,label,'#dce9ed','#33586a',9);text(5,x,3,value,'#ffffff',navy,23,true);text(6,x,3,note,null,'#38726c',9);});setHeight(5,38);
  section(8,'01  월별 물량·생산성·투입 d — 2P 전담 운영');monthHeader(9);
  const metrics=[['현재 2P 완료 VI (실측)',m=>m.vi2,'int'],['현재 2P VI/d (기록일 실측)',m=>m.observedRate,''],['2P 전담 예상 VI/d',m=>m.rate,''],['동일 '+o.currentListers+'d의 예상 VI / 일',m=>m.capacity,'int'],['동일 인력·해당 기간 예상 VI',m=>m.periodVI,'int'],['현재 3P 완료 VI (실측)',m=>m.vi3,'int'],['현재 2P 작업 요청 수 (실측)',m=>m.requests,'int'],['현재 3P·2P 합산 투입 d (실측)',m=>m.d,'d'],['전체 평균 유입 VI / 근무일',m=>m.incomingPerDay,'int'],['전체 유입의 2P 필요 d / 일',m=>m.incomingPerDay/m.rate,'d']];metrics.forEach(([label,fn,kind],i)=>monthRow(10+i,label,fn,kind));
  section(20,'02  작업자별 2P 전담 처리량과 작업자 간 격차');
  text(21,1,12,'기존 보고와 같은 월별 비교 · 없는 월/작업자 실적은 공통 기준으로 대체 추정 · Silver·외부 지원 제외','#dce9ed',null,9);
  [['지표',1,4],['10월 환산',5,2],['11월 환산',7,2],['변화',9,4]].forEach(([v,x,w])=>text(22,x,w,v,'#e7edf3'));
  [['기존 하위집단 2P VI/d',e.lowBefore,e.lowAfter,e.lowChange,''],['기존 상위집단 2P VI/d',e.highBefore,e.highAfter,e.highChange,''],['상위÷하위 예상 생산성 격차',e.gapBefore,e.gapAfter,e.gapAfter/e.gapBefore,'ratio']].forEach(([label,a,b,change,kind],i)=>{text(23+i,1,4,label);text(23+i,5,2,f(a,kind));text(23+i,7,2,f(b,kind),'#e2f0e9');text(23+i,9,4,f(change,'ratio'),'#e2f0e9',null,10,true);});
  text(26,1,6,'하위집단: '+(e.lower.map(w=>w.worker).join(', ')||'기록 없음'),'#dce9ed',null,9);text(26,7,6,'상위집단: '+(e.upper.map(w=>w.worker).join(', ')||'기록 없음'),'#dce9ed',null,9);setHeight(26,38);
  [['작업자',1,2],['10월 2P VI/d',3,2],['11월 2P VI/d',5,2],['본인 비율 VI/일',7,2],['11월 적용 기준',9,4]].forEach(([v,x,w])=>text(27,x,w,v,'#e7edf3',null,8));
  for(let i=0;i<5;i++){const w=e.rows[i],y=28+i,bg=i%2?'#ffffff':pale;if(w){[[w.worker,1,2],[f(w.before),3,2],[f(w.after),5,2],[f(w.after*w.weight,'int'),7,2],[w.source,9,4]].forEach(([v,x,width])=>text(y,x,width,v,bg,null,9));}else{text(y,1,2,'공통 기준 참고',bg,null,9);text(y,3,2,f(oct.rate),bg);text(y,5,2,f(nov.rate),bg);text(y,7,2,f(nov.rate,'int'),bg);text(y,9,4,'개인 기록 대체 · 1d 기준 가정',bg,null,9);}setHeight(y,27);}
  text(33,1,12,'10월 전담 환산값으로 집단을 나누고 동일 인원을 비교. 숫자는 관측된 개선 실적이 아닌 전담 운영 추정. 공통값으로 대체되면 개인차·월 차이가 줄어 보일 수 있음.',null,'#607087',8);setHeight(33,30);
  section(35,'03  2P 전담 운영 시 노드 확장·3일 목표 투입 d');
  text(36,1,12,'현재 '+o.currentListers+'d → 하루 약 '+f(nov.capacity,'int')+' VI / 현재 유입 '+f(nov.incomingPerDay,'int')+' VI / 3일 목표 수용 약 '+r.limit+'노드','#e2f0e9',navy,15,true);setHeight(36,34);
  text(37,1,12,'크롤링·3P는 0d. 동일 요청이 2P만 필요한 가정. 현재 노드당 유입 '+f(r.perNode,'int')+' VI/근무일로 확장.',null,'#607087',9);
  text(38,1,6,'현재 인원 예상 평균 '+f(r.scenarios[0].predicted,'lead'),'#dce9ed',null,11);text(38,7,6,'2P 필요 '+f(r.scenarios[0].required,'d')+' / 추가 '+f(r.scenarios[0].add,'d'),'#dce9ed',null,11);
  text(39,1,12,'잔량 '+f(r.backlog,'int')+' VI · '+r.backlogCount+'요청을 전담 2P로 처리하는 시나리오. 숫자는 계획 가정에 따른 예상값.',null,'#607087',9);
  text(40,1,12,'2P 전담 '+f(nov.rate)+' VI/d · 참고 범위 '+f(nov.rate*o.slowFactor)+'~'+f(nov.rate*o.fastFactor)+' VI/d (속도 ±'+Math.round((1-o.slowFactor)*100)+'% 가정)',null,'#607087',9);
  [['노드 수',1,2],['유입 VI / 근무일',3,2],['권장 2P d',5,2],['3일 목표 달성에 필요한 추가 d',7,3],['현재 인원 기준 예상 평균 리드타임',10,3]].forEach(([v,x,w])=>text(41,x,w,v,'#e7edf3',null,9));setHeight(41,38);
  r.scenarios.forEach((s,i)=>{[[s.nodes+'개'+(i===0?' (현재)':''),1,2],[f(s.incoming,'int'),3,2],[f(s.required,'d'),5,2],[f(s.add,'d'),7,3],[f(s.predicted,'lead'),10,3]].forEach(([v,x,w])=>text(42+i,x,w,v,i%2?'#ffffff':pale,null,10));setHeight(42+i,28);});offset=extra;
  text(48,1,12,'오른쪽은 현 '+o.currentListers+'d 유지·향후 20근무일 유입 요청의 평균. FIFO·균등 유입·평일 작업·홀드 없음 가정으로 끝날 때까지 계산.',null,'#607087',9);setHeight(48,30);
  text(49,1,12,'현재 물량 대비 배정 여유 '+f(Math.max(0,o.currentListers-r.scenarios[0].required),'d')+' / 현재 잔량만 처리 '+f(r.backlog/nov.capacity,'d')+'근무일분','#e2f0e9',null,11);
  section(50,'현재 운영 규모 — 3P 없이 2P만 처리할 경우');
  [['구분',1,4],['현재 '+o.currentOperationalNodes+'노드',5,4],['확장 '+r.scenarios[r.scenarios.length-1].nodes+'노드',9,4]].forEach(([v,x,w])=>text(51,x,w,v,'#dce9ed'));
  const ends=[r.scenarios[0],r.scenarios[r.scenarios.length-1]],balance=[['평균 유입 VI / 근무일',s=>s.incoming,'int'],['현재 인원의 2P 처리능력 VI / 근무일',()=>nov.capacity,'int'],['유입 부족으로 남는 2P d / 일',s=>s.idle,'d'],['처리 못하고 쌓이는 VI / 근무일',s=>s.growing,'int'],['유입량 / 처리능력',s=>s.utilization,'pct']];
  balance.forEach(([label,fn,kind],i)=>{text(52+i,1,4,label);ends.forEach((s,j)=>text(52+i,5+j*4,4,f(fn(s),kind),j?'#e2f0e9':pale));});
  section(58,'처리속도가 '+Math.round((1-o.slowFactor)*100)+'% 낮아지는 경우까지 비교');
  [['구분',1,4],['기준 속도',5,4],['보수 속도 (−'+Math.round((1-o.slowFactor)*100)+'%)',9,4]].forEach(([v,x,w])=>text(59,x,w,v,'#dce9ed'));
  [['현재 인원의 일일 처리능력',nov.capacity,nov.capacity*o.slowFactor,'int'],['현재 노드 유입에 필요한 d',r.scenarios[0].incoming/nov.rate,r.scenarios[0].slowNeed,'d'],['확장 '+r.scenarios[r.scenarios.length-1].nodes+'노드 유입에 필요한 d',r.scenarios[r.scenarios.length-1].incoming/nov.rate,r.scenarios[r.scenarios.length-1].slowNeed,'d']].forEach(([label,a,b,kind],i)=>{text(60+i,1,4,label);text(60+i,5,4,f(a,kind),pale);text(60+i,9,4,f(b,kind),'#e2f0e9');});
  section(65,'동일한 크기의 요청을 처리하는 데 필요한 총 d');monthHeader(66);
  monthRow(67,'요청 1개 평균 VI (전체 요청 동일 기준)',()=>r.average,'int');[1,5,10].forEach((count,i)=>monthRow(68+i,'2P 전담 · 요청 '+count+'개 필요 d',m=>r.average*count/m.rate,'d'));
  section(73,'전담 생산량을 채운 기준');
  text(74,1,12,'① 개인 2P 단독일 중앙값 → ② 병행 2P 물량 ÷ '+o.mixedTwoPShare+' → ③ 해당 월 공통값 → ④ 전체 기간 공통값',null,'#607087',9);
  text(75,1,12,'2P 기록이 전혀 없으면 3P 기록 속도×'+o.noTwoPRateMultiplier+' 가정. 3P도 없으면 입력 기준 '+o.referenceVIperD+' VI/d 사용. 실측이 아닌 대략적 운영 가정.',null,'#607087',9);
  text(76,1,12,'표본 수로 숫자를 비우지 않고 공통값을 적용. 예측 범위는 통계 신뢰구간이 아닌 설정된 속도 변화 시나리오. 시간 기록·회귀식은 사용하지 않음.',null,'#607087',9);
  text(77,1,12,'유입 VI 누락 평균 추정 '+r.quality.estimatedVI+'건 · 잔량 완료수 누락 등 추정 '+r.unknownBacklog+'건 · 평균 요청 크기 '+(r.averageAssumed?'입력 가정':'관측 전체 평균')+'.',null,'#607087',9);
  text(78,1,12,'실측 완료량·투입 d는 그대로 두고, 전담·권장·예상 항목만 가정으로 환산. 기록 없는 월의 완료 실적 0을 가짜 실적으로 채우지 않음.',null,'#607087',9);
  section(81,'04  11월 주별 비교 — 2P 실적과 전담 운영 예상');
  [['주차 · 월요일~일요일',1,3],['2P 요청',4,1],['실측 2P VI',5,2],['실측 VI/d',7,2],['전담 예상 VI/d',9,2],['현 인력 예상 VI/일',11,2]].forEach(([v,x,w])=>text(82,x,w,v,'#dce9ed',null,8));
  r.weeks.forEach((w,i)=>{const y=83+i,bg=i%2?'#ffffff':pale;[[w.number===0?'전월 연결주 (11/1)':'W'+w.number+' · '+w.from.slice(5)+'~'+w.to.slice(5),1,3],[f(w.requests,'int'),4,1],[f(w.vi,'int'),5,2],[f(w.observed),7,2],[f(w.rate),9,2],[f(w.capacity,'int'),11,2]].forEach(([v,x,width])=>text(y,x,width,v,bg,null,9));setHeight(y,28);});
  const notes=['11월 보고와 같은 12열·4개 파트 구성. 이 탭은 2P 전담 운영 시나리오이며 원본 11월 보고는 변경하지 않음.','월별 실적은 9월 유효 기록 시작~'+r.asOf+'. 2P 완료량은 선행 3P 유무와 관계없이 포함. 같은 작업자·날짜의 d는 중복 계산하지 않음.','기준 2P 비중 '+Math.round(o.mixedTwoPShare*100)+'%는 실측 시간이 아닌 편집 가능한 가정. 순수 2P로 보이는 날도 다른 업무를 했을 수 있으므로 전담 능력의 확정 실측은 아님.','노드 확장은 모든 신규 요청이 2P만 필요하고, 현재 노드당 유입과 작업자 구성을 유지하는 가정. 크롤링·3P 인원을 2P에 자동 합산하지 않음.','필요 d는 소수 근무배정량. 평균 리드타임은 단순 FIFO 계획 모형이며 실제 제출·승인·권한·휴일·업무 난이도·품질 검수는 포함하지 않음.'];
  notes.forEach((v,i)=>{text(91+i,1,12,v,null,'#607087',8);setHeight(91+i,28);});
  if(sheet.getMaxRows()<rows)sheet.insertRowsAfter(sheet.getMaxRows(),rows-sheet.getMaxRows());if(sheet.getMaxColumns()<cols)sheet.insertColumnsAfter(sheet.getMaxColumns(),cols-sheet.getMaxColumns());sheet.getRange(1,1,sheet.getMaxRows(),sheet.getMaxColumns()).getMergedRanges().forEach(r=>r.breakApart());sheet.clear();sheet.setHiddenGridlines(true);sheet.setFrozenRows(0);sheet.setTabColor('#276b73');sheet.setColumnWidths(1,cols,94);sheet.setRowHeights(1,rows,22);if(sheet.getMaxColumns()>cols)sheet.hideColumns(cols+1,sheet.getMaxColumns()-cols);
  const matrix=v=>Array.from({length:rows},()=>Array(cols).fill(v)),backgrounds=matrix('#f4f7fb'),colors=matrix('#23324b'),sizes=matrix(9),weights=matrix('normal');styles.forEach(s=>{for(let x=s.x-1;x<s.x+s.w-1;x++){if(s.bg)backgrounds[s.y-1][x]=s.bg;if(s.color)colors[s.y-1][x]=s.color;if(s.size)sizes[s.y-1][x]=s.size;if(s.bold)weights[s.y-1][x]='bold';}});
  sheet.getRange(1,1,rows,cols).setValues(grid).setNumberFormat('@').setBackgrounds(backgrounds).setFontColors(colors).setFontSizes(sizes).setFontWeights(weights).setFontFamily('Arial').setVerticalAlignment('middle').setWrap(true);merges.forEach(args=>sheet.getRange(...args).merge());heights.forEach((height,y)=>sheet.setRowHeight(y,height));ss.setActiveSheet(sheet);
}
