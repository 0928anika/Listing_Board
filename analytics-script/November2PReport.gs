/** Standalone counterfactual. No hours, triggers, source writes or changes to the 3P report. */
const NOVEMBER_2P_REPORT_OPTIONS={minWorkerDays:5,minTwoPDays:2,minFitDays:12,minPureDays:3,bootstrapRuns:200,seed:20261202};
function buildNovember2PReport(){
  const ss=SpreadsheetApp.getActiveSpreadsheet(),c=laConfig_(ss),o=Object.assign({},CRAWLER_HUB_REPORT_OPTIONS,NOVEMBER_2P_REPORT_OPTIONS);
  const lock=LockService.getDocumentLock();if(!lock.tryLock(1000))throw Error('다른 분석 실행이 끝난 후 다시 실행하세요.');
  try{const report=p2rBuild_(laRead_(c.id),c,o);p2rRender_(ss,report);console.log(JSON.stringify({report:'11월 보고_2p',period:[report.start,report.end],quality:report.quality,model:report.model.diagnostics,estimatedRate:report.model.rate,range:[report.model.low,report.model.high],coverage:report.model.coverage}));}finally{lock.releaseLock();}
}
function p2rName_(v){return String(v||'').trim().toLowerCase();}
function p2rSum_(xs,fn){return xs.reduce((n,x)=>n+fn(x),0);}
function p2rMean_(xs){return xs.length?p2rSum_(xs,x=>x)/xs.length:null;}
function p2rQuantile_(xs,q){const a=xs.filter(Number.isFinite).slice().sort((x,y)=>x-y);if(!a.length)return null;const n=(a.length-1)*q,i=Math.floor(n);return a[i]+(a[Math.min(i+1,a.length-1)]-a[i])*(n-i);}
function p2rRead_(data,c,o){
  const end=o.asOf,start='2026-11-01';if(!/^2026-11-(0[1-9]|[12]\d|30)$/.test(end))throw Error('asOf는 기존 11월 보고와 같은 2026-11-DD여야 합니다.');
  const rt=laTable_(data.REQUESTS,['Request ID','Node','Requested At','Total VI','Request Type','Status'],'REQUESTS'),requests=new Map(),incoming=[];
  const quality={unknownVI:0,estimatedVI:0,unknownType:0,unknownDate:0,invalidVI:0,invalidDays:0,unmappedSessions:0,active:0,missingWeight:new Set(),missingArchive:!data.LONG_TERM_SESSIONS,excludedWorkers:new Set(),negativeDays:0,crawlDays:0,weekendVI:0};
  rt.rows.forEach(r=>{const v=n=>r[rt.h[n]],id=String(v('Request ID')||'').trim();if(!id)return;if(requests.has(id))throw Error('중복 Request ID: '+id);const q={id,node:String(v('Node')||'미지정').trim(),day:laDay_(v('Requested At')),vi:v('Total VI'),type:String(v('Request Type')||'').trim(),status:String(v('Status')||'').trim().toUpperCase()};requests.set(id,q);if(q.day>=start&&q.day<=end&&!['DROP','CANCELLED','CANCELED'].includes(q.status))incoming.push(q);});
  const known=incoming.filter(q=>laNumber_(q.vi)&&q.vi>0),average=p2rMean_(known.map(q=>q.vi));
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
// Within-worker fixed effects: 2P VI/d = worker intercept - common trade-off * 3P VI/d.
function p2rFit_(groups,minFitDays){
  let xx=0,xy=0,yy=0,n=0;const means=new Map();groups.forEach((rows,name)=>{if(!rows.length)return;const x=p2rMean_(rows.map(d=>d.x)),y=p2rMean_(rows.map(d=>d.y));means.set(name,{x,y,n:rows.length});n+=rows.length;rows.forEach(d=>{xx+=d.weight*(d.x-x)*(d.x-x);xy+=d.weight*(d.x-x)*(d.y-y);yy+=d.weight*(d.y-y)*(d.y-y);});});
  const slope=xx>1e-9?xy/xx:null,valid=n>=minFitDays&&slope!==null&&slope< -1e-9;
  return {valid,b:valid?-slope:null,slope,n,workers:means.size,withinR2:xx>0&&yy>0?xy*xy/(xx*yy):null,means,reason:n<minFitDays?'표본일 부족':xx<=1e-9?'작업자 내 3P 물량 변화 없음':!valid?'3P 증가 시 2P 감소 관계가 확인되지 않음':'음의 관계 확인'};
}
function p2rModel_(days,o){
  const workers=new Map();days.forEach(d=>{if(!workers.has(d.name))workers.set(d.name,{name:d.name,worker:d.worker,weight:d.weight,days:[],v3:0,v2:0});const w=workers.get(d.name);w.days.push(d);w.v3+=d.v3;w.v2+=d.v2;});
  const groups=new Map();workers.forEach(w=>{w.samples=w.days.filter(d=>!d.invalid&&!d.crawl&&d.v3>=0&&d.v2>=0).map(d=>({x:d.v3/d.weight,y:d.v2/d.weight,weight:d.weight,week:laWeek_(d.day),pure:d.v3===0&&(d.has2||d.v2>0)}));w.twoDays=w.samples.filter(d=>d.y>0).length;w.eligible=w.days.length>=o.minWorkerDays;w.pure=w.samples.filter(d=>d.pure);if(w.eligible&&w.twoDays>=o.minTwoPDays)groups.set(w.name,w.samples);});
  const fit=p2rFit_(groups,o.minFitDays),estimates=[];
  workers.forEach(w=>{const m=fit.means.get(w.name);w.estimate=null;w.method='산출 제외';w.reason=!w.eligible?'최소 '+o.minWorkerDays+'기록일 미달':w.twoDays<o.minTwoPDays?'2P 실적일 부족':fit.reason;
    if(w.eligible&&w.twoDays>=o.minTwoPDays&&fit.valid&&m){const a=m.y+fit.b*m.x;if(a>0){w.estimate=a;w.method='3P=0 추정';w.reason='작업자별 기준값 + 공통 작업량 교환계수';}}
    if(w.estimate===null&&w.eligible&&w.pure.length>=o.minPureDays){w.estimate=p2rMean_(w.pure.map(d=>d.y));w.method='2P 단독일 평균';w.reason='음의 관계 미확인: 단독 작업일 표본으로 대체';}
    w.low=null;w.high=null;if(w.estimate!==null)estimates.push(w);
  });
  let seed=o.seed>>>0;const rand=()=>{seed=(1664525*seed+1013904223)>>>0;return seed/4294967296;},draws=new Map(estimates.map(w=>[w.name,[]])),teamDraws=[];
  for(let b=0;b<o.bootstrapRuns;b++){
    const sampled=new Map();groups.forEach((rows,name)=>{const blocks=new Map();rows.forEach(d=>{if(!blocks.has(d.week))blocks.set(d.week,[]);blocks.get(d.week).push(d);});const weeks=Array.from(blocks.values()),out=[];for(let k=0;k<weeks.length;k++)out.push(...weeks[Math.floor(rand()*weeks.length)]);sampled.set(name,out);});
    const f=p2rFit_(sampled,o.minFitDays),values=[];estimates.forEach(w=>{let a=null;const rows=sampled.get(w.name)||[],m=f.means.get(w.name);if(w.method==='3P=0 추정'&&f.valid&&m)a=m.y+f.b*m.x;else if(w.method==='2P 단독일 평균'){const pure=rows.filter(d=>d.pure);a=p2rMean_(pure.map(d=>d.y));}if(a>0&&Number.isFinite(a)){draws.get(w.name).push(a);values.push({a,weight:w.weight});}});
    if(values.length===estimates.length&&values.length)teamDraws.push(p2rSum_(values,v=>v.a*v.weight)/p2rSum_(values,v=>v.weight));
  }
  estimates.forEach(w=>{const a=draws.get(w.name);w.bootstrapValid=a.length;if(a.length>=Math.ceil(o.bootstrapRuns*0.7)){w.low=p2rQuantile_(a,0.1);w.high=p2rQuantile_(a,0.9);}w.confidence=w.samples.length>=12&&w.pure.length>=3&&w.low!==null&&w.high/w.low<=2?'보통':'낮음';});
  const eligible=Array.from(workers.values()).filter(w=>w.eligible),weight=p2rSum_(estimates,w=>w.weight),rate=weight>0?p2rSum_(estimates,w=>w.estimate*w.weight)/weight:null,low=teamDraws.length>=o.bootstrapRuns*0.7?p2rQuantile_(teamDraws,0.1):null,high=teamDraws.length>=o.bootstrapRuns*0.7?p2rQuantile_(teamDraws,0.9):null;
  return {workers:Array.from(workers.values()).sort((a,b)=>a.worker.localeCompare(b.worker)),estimates,rate,low,high,median:p2rQuantile_(estimates.map(w=>w.estimate),0.5),mean:p2rMean_(estimates.map(w=>w.estimate)),eligible:eligible.length,coverage:p2rSum_(eligible,w=>w.weight)>0?weight/p2rSum_(eligible,w=>w.weight):0,fit,diagnostics:{method:fit.valid?'작업자 고정효과 회귀':'2P 단독일 표본 대체',slope:fit.slope,tradeoff:fit.b,withinR2:fit.withinR2,fitDays:fit.n,fitWorkers:fit.workers,bootstrapValid:teamDraws.length,bootstrapRuns:o.bootstrapRuns,reason:fit.reason},confidence:estimates.length>=3&&low!==null&&p2rSum_(estimates,w=>w.pure.length)>=3&&(!fit.valid||fit.withinR2>=0.2)&&weight>=0.8*p2rSum_(eligible,w=>w.weight)?'보통':'낮음'};
}
function p2rBuild_(data,c,options){
  const o=Object.assign({asOf:'2026-11-27',currentListers:6.5,currentOperationalNodes:12},NOVEMBER_2P_REPORT_OPTIONS,options);
  ['minWorkerDays','minTwoPDays','minFitDays','minPureDays','bootstrapRuns'].forEach(k=>{if(!Number.isInteger(o[k])||o[k]<1)throw Error(k+'는 양의 정수여야 합니다.');});if(!Number.isFinite(o.currentListers)||o.currentListers<=0)throw Error('currentListers는 양수여야 합니다.');
  const parsed=p2rRead_(data,c,o),workdays=crhWeekdays_(parsed.start,parsed.end),monthDays=crhWeekdays_('2026-11-01','2026-11-30'),model=p2rModel_(parsed.days,o),nodes=new Map();
  const node=name=>{if(!nodes.has(name))nodes.set(name,{name,incomingVI:0,unknownVI:0,estimatedVI:0,requests:0,dailyIncoming:new Map(),v3:0,v2:0,observedD:0,workDates:new Set(),i3:0,i2:0,unknownType:0});return nodes.get(name);};
  parsed.incoming.forEach(q=>{const g=node(q.node);g.requests++;if(q.estimated)g.estimatedVI++;if(q.vi===null){g.unknownVI++;return;}g.incomingVI+=q.vi;g.dailyIncoming.set(q.day,(g.dailyIncoming.get(q.day)||0)+q.vi);if(q.f3===null)g.unknownType++;else{g.i3+=q.vi*q.f3;g.i2+=q.vi*q.f2;}if(!crhWeekdays_(q.day,q.day))parsed.quality.weekendVI+=q.vi;});
  // A worker/day is counted once. Node allocation is a transparent VI-share proxy, never recorded time.
  parsed.days.forEach(d=>{const total=p2rSum_(Array.from(d.nodes.values()),v=>Math.max(0,v.v3)+Math.max(0,v.v2));d.nodes.forEach((v,name)=>{const g=node(name),share=total>0?(Math.max(0,v.v3)+Math.max(0,v.v2))/total:1/d.nodes.size;g.observedD+=d.weight*share;g.workDates.add(d.day);g.v3+=v.v3;g.v2+=v.v2;});});
  const observedD=p2rSum_(parsed.days,d=>d.weight),observedHC=observedD/workdays,rate=model.rate,capacity=rate===null?null:rate*o.currentListers;
  const complete=(a,b)=>Number.isFinite(a)&&Number.isFinite(b)&&b>0?a/b:null;
  const rows=Array.from(nodes.values()).map(g=>{const incoming=g.unknownVI?null:g.incomingVI,avg=incoming===null?null:incoming/workdays,peak=incoming===null?null:Math.max(0,...g.dailyIncoming.values()),assignedHC=observedD>0?o.currentListers*g.observedD/observedD:null,required=complete(avg,rate),peakHC=complete(peak,rate),cap=rate!==null&&assignedHC!==null?rate*assignedHC:null,oldHC=model.fit.valid&&!g.unknownType&&!g.unknownVI?complete((g.i3*model.fit.b+g.i2)/workdays,rate):null;return {...g,avg,peak,observedHC:g.observedD/workdays,assignedHC,required,peakHC,requiredLow:complete(avg,model.high),requiredHigh:complete(avg,model.low),capacity:cap,spare:cap!==null&&avg!==null?cap-avg:null,coverage:complete(cap,avg),difference:required!==null&&assignedHC!==null?required-assignedHC:null,oldHC,saved:oldHC!==null&&required!==null?oldHC-required:null,reduction:oldHC>0&&required!==null?1-required/oldHC:null};}).sort((a,b)=>(b.avg||0)-(a.avg||0)||a.name.localeCompare(b.name));
  const totalVI=rows.some(g=>g.unknownVI)?null:p2rSum_(rows,g=>g.incomingVI),avg=totalVI===null?null:totalVI/workdays,arrivalDays=new Map();parsed.incoming.forEach(q=>{if(q.vi!==null)arrivalDays.set(q.day,(arrivalDays.get(q.day)||0)+q.vi);});const peak=totalVI===null?null:Math.max(0,...arrivalDays.values()),oldHC=rows.some(g=>g.oldHC===null)?null:p2rSum_(rows,g=>g.oldHC),required=complete(avg,rate);
  const v3=p2rSum_(parsed.days,d=>d.v3),v2=p2rSum_(parsed.days,d=>d.v2),measured2=v2/workdays,oldDaily=model.fit.valid&&rate!==null?o.currentListers*rate/(1+model.fit.b):null;
  const estimatedWeights=p2rSum_(model.estimates,w=>w.weight),matchedObservedRate=estimatedWeights>0?p2rSum_(model.estimates,w=>w.v2/w.days.length)/estimatedWeights:null,matchedGrowth=matchedObservedRate>0&&rate!==null?rate/matchedObservedRate-1:null;
  const total={name:'전체',incomingVI:totalVI,avg,peak,requests:parsed.incoming.length,v3,v2,avg3:v3/workdays,avg2:measured2,observedD,observedHC,assignedHC:o.currentListers,required,peakHC:complete(peak,rate),requiredLow:complete(avg,model.high),requiredHigh:complete(avg,model.low),capacity,spare:capacity!==null&&avg!==null?capacity-avg:null,coverage:complete(capacity,avg),difference:required===null?null:required-o.currentListers,oldHC,saved:oldHC!==null&&required!==null?oldHC-required:null,reduction:oldHC>0&&required!==null?1-required/oldHC:null};
  return {start:parsed.start,end:parsed.end,options:o,workdays,monthDays,model,matchedObservedRate,matchedGrowth,nodes:rows,total,quality:parsed.quality,periodCapacity:capacity===null?null:capacity*workdays,monthCapacity:capacity===null?null:capacity*monthDays,capacityLow:model.low===null?null:model.low*o.currentListers,capacityHigh:model.high===null?null:model.high*o.currentListers,growth:measured2>0&&capacity!==null?capacity/measured2-1:null,oldDaily,fullBothRequired:model.fit.valid?complete(avg*(1+model.fit.b),rate):null,parsed};
}
function p2rRender_(ss,r){
  const name='11월 보고_2p';let sheet=ss.getSheetByName(name);if(sheet){const title=String(sheet.getRange('A1').getValue()||'');if(title&&title!=='11월 보고_2p | 2P 전담 운영 분석')throw Error('동명 시트의 수기 내용을 보호하기 위해 중단: '+name);}else sheet=ss.insertSheet(name);
  const grid=[],merges=[],styles=[],headerRows=[];let row=0;const cols=16,navy='#15364a',pale='#eaf0f5';
  const next=()=>{grid.push(Array(cols).fill(''));return ++row;},cell=(y,x,w,value,format,color,bold)=>{grid[y-1][x-1]=value===null||value===undefined?'산출 불가':typeof value==='string'&&/^[=+@]/.test(value)?"'"+value:value;if(w>1)merges.push([y,x,1,w]);styles.push({y,x,w,format,color,bold});};
  const line=(value,color,size)=>{const y=next();cell(y,1,cols,value,null,color,false);styles[styles.length-1].size=size||10;return y;};
  const section=title=>{next();line(title,navy,12);};
  const fmt={vi:'#,##0;[Red]-#,##0;0',d:'0.00;[Red]-0.00;0',pct:'0.0%;[Red]-0.0%;0.0%',integer:'0'};
  function table(headers,rows){if(p2rSum_(headers,h=>h.w||1)!==cols)throw Error('표 열 너비 오류');const y=next();headerRows.push(y);let x=1;headers.forEach(h=>{cell(y,x,h.w||1,h.label,null,'#dce9ed',true);x+=h.w||1;});rows.forEach((values,i)=>{const y=next();let x=1;headers.forEach((h,j)=>{cell(y,x,h.w||1,values[j],fmt[h.f]||null,i%2?'#ffffff':pale,j===0);x+=h.w||1;});});}
  line('11월 보고_2p | 2P 전담 운영 분석',navy,20);
  line(r.start+'~'+r.end+' · '+r.workdays+'근무일 · 기존 보고 기준일 공유 · HC=CONFIG 보정 d/일 · 시간 기록 미사용',null,10);
  const cards=next(),numbers=next();[['2P 전담 VI / 1HC·일',r.model.rate,'vi'],['현 '+r.options.currentListers+'HC 일일 처리 VI',r.total.capacity,'vi'],['전체 유입에 필요한 HC',r.total.required,'d'],['추정 신뢰도 / 표본 적용',r.model.confidence+' / '+Math.round(r.model.coverage*100)+'%','']].forEach(([label,value,f],i)=>{cell(cards,1+i*4,4,label,null,'#dce9ed',true);cell(numbers,1+i*4,4,value,fmt[f],null,true);});
  line('파란 표=실측 집계 · 생산능력/필요 HC=추정. 현 '+r.options.currentListers+'HC 전망은 추정 가능한 작업자 구성 유지 가정이며 실제 전담 최대능력 실측이 아님.',null,10);
  section('01 현재 운영 실적 | 전체 및 노드별');
  const actualHeaders=[{label:'구분',w:2},{label:'기간 근무일',f:'integer'},{label:'유입 요청',f:'integer'},{label:'유입 VI',f:'vi'},{label:'평균 유입 VI/일',f:'vi'},{label:'최대 일 유입 VI',f:'vi'},{label:'3P 완료 VI',f:'vi'},{label:'2P 완료 VI',f:'vi'},{label:'평균 3P VI/일',f:'vi'},{label:'평균 2P VI/일',f:'vi'},{label:'관측 투입 d',f:'d'},{label:'일평균 관측 HC',f:'d'},{label:'계획 HC 배분 추정',f:'d'},{label:'VI 추정 요청',f:'integer'},{label:'관측 작업일',f:'integer'}];
  table(actualHeaders,[r.total,...r.nodes].map(g=>[g.name,r.workdays,g.requests,g.incomingVI,g.avg,g.peak,g.v3,g.v2,g.v3/r.workdays,g.v2/r.workdays,g.observedD,g.observedHC,g.assignedHC,g.name==='전체'?r.quality.estimatedVI:g.estimatedVI,g.name==='전체'?new Set(r.parsed.days.map(d=>d.day)).size:g.workDates.size]));
  line('근무일은 기존 보고와 같은 월~금. 주말 실적·유입도 분자에 포함하며 달력일 피크도 함께 표시. 노드 투입은 작업자·일별 VI 비중 배분 추정(시간·실제 배정 HC 아님). 모든 노드에 같은 전사 추정 속도 적용.',null,9);
  section('02 작업자 실측과 2P 전담 예상 | 3P=0 조건');
  const workerHeaders=[{label:'작업자',w:2},{label:'실제 기록일',f:'integer'},{label:'보정 d',f:'d'},{label:'3P VI',f:'vi'},{label:'2P VI',f:'vi'},{label:'3P VI/기록일',f:'vi'},{label:'2P VI/기록일',f:'vi'},{label:'CONFIG 비율',f:'d'},{label:'유효 표본일',f:'integer'},{label:'2P 단독일',f:'integer'},{label:'예상 VI/1HC·일',f:'vi'},{label:'본인 비율 예상 VI/일',f:'vi'},{label:'범위 하단',f:'vi'},{label:'범위 상단',f:'vi'},{label:'추정 상태'}];
  table(workerHeaders,r.model.workers.map(w=>[w.worker,w.days.length,w.days.length*w.weight,w.v3,w.v2,w.v3/w.days.length,w.v2/w.days.length,w.weight,w.samples.length,w.pure.length,w.estimate,w.estimate===null?null:w.estimate*w.weight,w.low,w.high,w.estimate===null?w.reason:w.method+' · '+w.confidence+(w.pure.length===0?' · 외삽':'')]));
  const eligible=r.model.estimates;
  table([{label:'작업자 추정값 요약',w:4},{label:'단순평균 VI/HC·일',w:3,f:'vi'},{label:'중앙값 VI/HC·일',w:3,f:'vi'},{label:'구성 가중평균 VI/HC·일',w:3,f:'vi'},{label:'산출 가능 인원',w:3,f:'integer'}],[['추정 가능한 작업자 기준',r.model.mean,r.model.median,r.model.rate,eligible.length]]);
  section('03 현 인력 유지 시 생산능력 | 실측과 추정 분리');
  table([{label:'지표',w:6},{label:'값',w:4,f:'vi'},{label:'기준',w:6}],[['실측 2P 완료 VI / 근무일',r.total.avg2,'내부 전체 실적 / '+r.workdays+'근무일'],['예상 2P 전담 VI / 근무일',r.total.capacity,r.options.currentListers+'HC × 추정 VI/HC·일'],['예상 일일 VI 범위 하단',r.capacityLow,'주 단위 재표집 80% 구간 · 인과/최대능력 보장 아님'],['예상 일일 VI 범위 상단',r.capacityHigh,'주 단위 재표집 80% 구간'],['동일 보고기간 예상 VI',r.periodCapacity,r.workdays+'근무일'],['11월 전체 월간 예상 VI',r.monthCapacity,r.monthDays+'근무일 · 기준일 이후도 같은 속도 가정']]);
  const normalized=next();cell(normalized,1,6,'동일 HC·작업자 구성 보정 증가율',null,pale,true);cell(normalized,7,4,r.matchedGrowth,fmt.pct,pale,false);cell(normalized,11,6,'표본의 병행 2P VI/보정 d와 전담 추정 비교',null,pale,false);
  const growth=next();cell(growth,1,6,'실측 2P 대비 전담 예상 증가율',null,pale,true);cell(growth,7,4,r.growth,fmt.pct,pale,false);cell(growth,11,6,'관측 HC와 계획 HC 차이 영향도 포함',null,pale,false);
  section('04 노드별 필요 인력 | 전체 요청이 2P만 필요하다고 가정');
  const staff=[{label:'노드',w:2},{label:'평균 유입 VI/일',f:'vi'},{label:'피크 유입 VI/일',f:'vi'},{label:'예상 VI/1HC·일',f:'vi'},{label:'평균 필요 HC',f:'d'},{label:'피크 필요 HC',f:'d'},{label:'관측 HC',f:'d'},{label:'계획 배분 HC',f:'d'},{label:'필요−계획 HC',f:'d'},{label:'계획 인력 처리 VI/일',f:'vi'},{label:'잉여/부족 VI/일',f:'vi'},{label:'처리/유입 비율',f:'pct'},{label:'필요 HC 하단',f:'d'},{label:'필요 HC 상단',f:'d'},{label:'필요 정수 HC',f:'integer'}];
  table(staff,[r.total,...r.nodes].map(g=>[g.name,g.avg,g.peak,r.model.rate,g.required,g.peakHC,g.observedHC,g.assignedHC,g.difference,g.capacity,g.spare,g.coverage,g.requiredLow,g.requiredHigh,g.required===null?null:Math.ceil(g.required)]));
  line('HC는 1일 1d 기준. 노드 정수 HC의 합은 전체 정수 HC와 다를 수 있음(노드 간 공유 시 전체값 사용). 피크는 노드별 실제 최대 유입일이며 전체 피크는 같은 날의 합계 최대값.',null,9);
  section('05 동일 유입량의 운영 모델 비교 | 크롤링 제외, 리스팅 업무만');
  table([{label:'노드',w:2},{label:'기존 필요 HC',w:2,f:'d'},{label:'2P 전담 필요 HC',w:2,f:'d'},{label:'감소 HC',w:2,f:'d'},{label:'감소율',w:2,f:'pct'},{label:'기존 동일인력 VI/일',w:3,f:'vi'},{label:'2P 전담 VI/일',w:3,f:'vi'}],[r.total,...r.nodes].map(g=>{const oldCapacity=g.oldHC>0&&g.avg!==null&&g.assignedHC!==null?g.avg*g.assignedHC/g.oldHC:null;return [g.name,g.oldHC,g.required,g.saved,g.reduction,oldCapacity,g.capacity];}));
  line('기존 모델은 유입 요청 유형별 필요 3P·2P 단계 구성 유지. 필요 HC=(3P 유입 VI×교환계수 + 2P 유입 VI) / 전담 2P 속도. 2P 실적은 선행 3P 유무와 무관하게 모두 포함.',null,9);
  table([{label:'모든 요청이 두 단계를 거치는 비교 가정',w:6},{label:'전량 3P+2P 필요 HC',w:3,f:'d'},{label:'전량 2P 필요 HC',w:3,f:'d'},{label:'동일 '+r.options.currentListers+'HC의 3P+2P VI/일',w:4,f:'vi'}],[['유입 구성 비교와 별도의 표준 조건',r.fullBothRequired,r.total.required,r.oldDaily]]);
  section('06 추정 근거와 적용 범위');
  const diag=r.model.diagnostics;
  table([{label:'확인 항목',w:6},{label:'값',w:4},{label:'해석',w:6}],[['추정 방식',diag.method,'작업자별 기준값 + 공통 3P·2P 교환계수'],['유효 표본',diag.fitWorkers+'명 / '+diag.fitDays+'기록일','VI 누락·음수 정정일·크롤링 겸업일은 회귀에서 제외'],['3P 1VI의 2P 환산량',diag.tradeoff===null?null:diag.tradeoff.toFixed(3),'음의 관계가 없으면 계수를 강제하지 않고 단독일로 대체'],['작업자 내 설명력',diag.withinR2===null?null:(diag.withinR2*100).toFixed(1)+'%','낮을수록 작업량 이외 요인 영향이 큼'],['80% 구간 유효 재표집',diag.bootstrapValid+' / '+diag.bootstrapRuns,'작업자별 주 블록 재표집 · 유효 반복 70% 미만이면 범위 산출 안 함'],['현재 작업자 구성 적용 범위',Math.round(r.model.coverage*100)+'%','최소 기록일을 충족한 작업자의 CONFIG 비율 중 추정 가능 비중'],['VI 누락 / 음수 일',r.quality.invalidDays+' / '+r.quality.negativeDays,'실측은 알려진 순증만 합산, 해당 날짜는 모형에서 제외'],['유입 VI 추정 / 유형 미확인',r.quality.estimatedVI+' / '+r.quality.unknownType,'VI 누락은 같은 기간 평균 요청 VI로 추정. 유형 미확인은 기존 모델 비교 제외'],['CONFIG 기본 1 적용',r.quality.missingWeight.join(', ')||'없음','근무비율 미설정 이름'],['조회 제외',r.quality.excludedWorkers.join(', ')||'없음','Silver 및 CONFIG 외부 지원. 근무일 미달도 실측표에는 포함']]);
  [
    '회귀식: 2P VI/보정 d = 작업자별 기준값 − 공통계수×3P VI/보정 d. 기준값이 3P=0일 때 예상 전담량. 작업자 간 원래 속도 차이는 별도 기준값으로 보정.',
    '범위는 관측 주를 재표집한 조건부 80% 추정구간. 자료 준비·난이도·업무 배정·미기록 업무의 교란을 제거한 인과효과 또는 최대 생산능력의 확정 범위가 아님.',
    '2P 단독일도 그날 하루를 2P에 전담했다는 보장은 없음. CONFIG 보정일 역시 출근시간 실측이 아님. 시간 기록은 어떤 생산성·추정 계산에도 쓰지 않음.',
    '관측 2P/일은 3P와 병행한 실적이며 전담 생산능력으로 직접 쓰지 않음. 현 '+r.options.currentListers+'HC 예측은 추정 가능한 작업자 비율 구성을 확대 적용한 시나리오. 적용 범위가 낮으면 전체 인력 전망 신뢰도가 낮음.',
    '요청 VI는 단계 합산하지 않고 요청당 한 번만 유입으로 계산. 전체 요청(2P 단독 포함)을 양 모델의 동일 수요로 사용하므로 기존 3P 전용 표의 2P 제외 유입 합계와는 다를 수 있음.',
    'Silver는 겸직 제외 정책 유지. 그 외 3P·2P 내부 실적은 전부 표에 표시하며, 모형은 최소 '+r.options.minWorkerDays+'기록일·2P 실적 '+r.options.minTwoPDays+'일 기준. 기존 11월 보고·정기 새로고침은 변경하지 않음.',
    '기존 계획의 크롤링 '+(r.options.currentCrawlers===undefined?2:r.options.currentCrawlers)+'d는 리스팅 '+r.options.currentListers+'HC와 별도. 크롤링 담당자의 2P 재배정은 이 생산능력에 자동 가산하지 않음.',
    '피크 대응·3일 리드타임·배정 권한·노드별 난이도는 이 처리량 비례 HC의 보장 조건이 아님. 출근 인원으로 바꾸려면 개인의 실제 가용 비율로 나눠야 함.',
    '원본: REQUESTS + WORK_SESSIONS + COMMITTED LONG_TERM_SESSIONS. 과거 노드/요청 유형은 현재 속성 기준. '+(r.quality.missingArchive?'장기 집계 시트 없음: 아카이브 누락 여부 확인.':'상세 아카이브와 장기 집계 중복 합산 안 함.')
  ].forEach(t=>line(t,null,9));
  const height=grid.length;if(sheet.getMaxRows()<height)sheet.insertRowsAfter(sheet.getMaxRows(),height-sheet.getMaxRows());if(sheet.getMaxColumns()<cols)sheet.insertColumnsAfter(sheet.getMaxColumns(),cols-sheet.getMaxColumns());
  sheet.getRange(1,1,sheet.getMaxRows(),sheet.getMaxColumns()).getMergedRanges().forEach(v=>v.breakApart());sheet.clear();sheet.setHiddenGridlines(true);sheet.setFrozenRows(2);sheet.setTabColor('#26756a');sheet.setColumnWidths(1,cols,96);sheet.setRowHeights(1,height,42);
  const matrix=value=>Array.from({length:height},()=>Array(cols).fill(value)),formats=matrix('General'),backgrounds=matrix('#ffffff'),weights=matrix('normal'),colors=matrix(navy),sizes=matrix(10);
  styles.forEach(s=>{for(let x=s.x-1;x<s.x-1+s.w;x++){if(s.format)formats[s.y-1][x]=s.format;if(s.color)backgrounds[s.y-1][x]=s.color;if(s.bold)weights[s.y-1][x]='bold';if(s.size)sizes[s.y-1][x]=s.size;if(s.color===navy)colors[s.y-1][x]='#ffffff';}});for(let x=0;x<cols;x++)sizes[numbers-1][x]=20;
  sheet.getRange(1,1,height,cols).setValues(grid).setFontFamily('Arial').setVerticalAlignment('middle').setWrap(true).setNumberFormats(formats).setBackgrounds(backgrounds).setFontWeights(weights).setFontColors(colors).setFontSizes(sizes);merges.forEach(args=>sheet.getRange(...args).merge());headerRows.forEach(y=>sheet.setRowHeight(y,64));sheet.setRowHeight(1,46);sheet.setRowHeight(numbers,42);ss.setActiveSheet(sheet);
}
