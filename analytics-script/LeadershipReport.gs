/** One-off November numeric dashboard. Never called by refreshListingAnalytics or a trigger. */
const CRAWLER_HUB_REPORT_OPTIONS={
  asOf:'2026-11-27',
  forecastStart:'2026-11-01',
  snapshotDay:'2026-11-27',
  minRecordedDays:2,
  septemberStart:'AUTO',
  excludedExampleWorkers:['Oberon','Igoon','Silver'],
  targetWorkdays:5,
  targetLeadCalendarDays:3,
  forecastCalendarDays:27,
  currentOperationalNodes:12,
  demandStressMultiplier:1.2,
  minCapacityListingDays:5,
  currentCrawlers:2,
  crawlerHeadcount:2,
  crawlCapableWorkers:4,
  currentListers:6.5,
  listerHeadcount:7,
  futureCrawlShare:1,
  utilization:1
};
function buildCrawlerHubLeadershipReport(){return buildNovemberReport();}
function buildNovemberReport(){
  const ss=SpreadsheetApp.getActiveSpreadsheet(),c=laConfig_(ss),o=Object.assign({},CRAWLER_HUB_REPORT_OPTIONS);
  o.asOf='2026-11-27';o.forecastStart='2026-11-01';o.forecastCalendarDays=27;o.snapshotDay='2026-11-27';
  const lock=LockService.getDocumentLock();if(!lock.tryLock(1000))throw Error('다른 갱신이 실행 중입니다. 끝난 뒤 보고서를 만드세요.');
  try{
    const data=laRead_(c.id),report=crhBuild_(data,c,o);
    crhAppendNodeForecast_(report,data,c,o);
    crhRender_(ss,report);
    console.log(JSON.stringify({report:'11월 보고',asOf:o.asOf,matchedWorkers:report.paired.count,quality:report.quality,capacityCheck:{nodes:report.capacity.rows.length,currentC:report.capacity.currentC,currentL:report.capacity.currentL,modelC:report.capacity.actualC,modelL:report.capacity.actualL,incomingVI:report.capacity.incomingVI,listingVI:report.capacity.listingHandledVI,rates:report.capacity.rates},leadCheck:{target:report.capacity.leadTime.target,sampleCount:report.capacity.leadTime.sampleCount,observedMean:report.capacity.leadTime.observedMean,method:report.capacity.leadTime.forecastMethod,horizon:report.capacity.leadTime.horizon,limit:report.capacity.leadTime.limit,normalisedLimit:report.capacity.leadTime.normalisedLimit,crawlRate:report.capacity.supply.crawlRate,readyVI:report.capacity.supply.readyVI,pendingVI:report.capacity.supply.pendingVI}}));
  }finally{lock.releaseLock();}
}
function crhMedian_(values){const a=values.filter(v=>typeof v==='number'&&Number.isFinite(v)).sort((a,b)=>a-b),n=a.length;return n?(a[Math.floor((n-1)/2)]+a[Math.floor(n/2)])/2:null;}
function crhRatio_(a,b){return typeof a==='number'&&typeof b==='number'&&a>0&&b>0?a/b:null;}
function crhRate_(vi,days){return days>0?vi/days:null;}
function crhName_(v){return String(v||'').trim().toLowerCase();}
function crhWeight_(c,name){return Object.prototype.hasOwnProperty.call(c.weights||{},crhName_(name))?c.weights[crhName_(name)]:1;}
function crhDays_(keys,c){let n=0;keys.forEach(key=>{n+=crhWeight_(c,JSON.parse(key)[0]);});return n;}
function crhNewMonth_(){return {vi:0,crawlVi:0,unknownVi:0,unknownWorked:new Set(),listingDays:new Set(),crawlDays:new Set(),union:new Set(),worked:new Set(),crawlWorked:new Set(),linkedWorked:new Set(),prepared:0,preparedRequests:0,fallbackVi:0,fallbackRequests:0,estimatedCrawlD:0,estimatedRequests:0,unestimatedRequests:0,crawlerNames:new Set(),invalidVi:0,missingWeight:new Set()};}
function crhRead_(data,c,o){
  if(!/^2026-11-(0[1-9]|[12]\d|30)$/.test(o.asOf))throw Error('이 일회용 보고서는 2026년 9·10·11월용입니다. asOf를 2026-11-DD로 입력하세요.');
  if(!Number.isInteger(o.minRecordedDays)||o.minRecordedDays<1)throw Error('minRecordedDays는 1 이상의 정수여야 합니다.');
  const requests=Object.create(null),rt=laTable_(data.REQUESTS,['Request ID','Node','크롤링 단계','크롤링 작업자','Total VI'],'REQUESTS');
  rt.rows.forEach(r=>{const v=n=>r[rt.h[n]],id=String(v('Request ID')||'').trim();if(!id)return;if(requests[id])throw Error('중복 Request ID: '+id);requests[id]={id:id,node:String(v('Node')||'미지정'),brand:String(v('Brand')||'미지정'),stage:String(v('크롤링 단계')||'').trim().toUpperCase(),creator:String(v('크롤링 작업자')||'').trim(),total:v('Total VI'),listingDone:v('3P Completed VI'),crawlRequired:v('크롤링 필요')===true,workStart:v('Started At'),status:v('Status'),start:v('Requested At'),end:v('Completed At'),blocked:v('Blocked Time (Hours)'),blockedAt:v('Blocked At'),resumedAt:v('Resumed At'),holdMarkersAvailable:rt.h['Blocked At']!==undefined&&rt.h['Resumed At']!==undefined,type:String(v('Request Type')||'')};});
  const records=[],crawlRecords=[],crawlEvidenceAll=[],seen=new Set(),rawGroups=new Set(),aggregates=new Set(),quality={invalidListing:0,missingCrawlDate:0,unknownPreparedVi:0,missingRatio:new Set(),missingCreator:new Set()};
  const inside=day=>day>='2026-09-01'&&day<=o.asOf;
  const external=name=>(c.external||new Set()).has(crhName_(name));
  const st=laTable_(data.WORK_SESSIONS,['Worker','Request ID','Stage','Status','Ended At','Completed VI Delta'],'WORK_SESSIONS');
  st.rows.forEach(r=>{
    const v=n=>r[st.h[n]],stage=String(v('Stage')||'').trim().toUpperCase(),name=String(v('Worker')||'').trim(),id=String(v('Request ID')||'').trim();
    if(!name||external(name)||!id)return;
    if(stage==='CRAWL'){
      const day=laDay_(v('Ended At'))||laDay_(v('Started At'));if(!day){quality.missingCrawlDate++;return;}
      crawlEvidenceAll.push({worker:name,name:crhName_(name),id:id,day:day});if(day<=o.asOf)crawlRecords.push({worker:name,name:crhName_(name),id:id,day:day});return;
    }
    if(stage!=='3P'||String(v('Status')||'').toUpperCase()==='ACTIVE')return;
    const day=laDay_(v('Ended At'));if(!day||!inside(day))return;
    const key=String(v('Session ID')||'');if(key){if(seen.has(key))throw Error('중복 Session ID: '+key);seen.add(key);}
    rawGroups.add(JSON.stringify([id,crhName_(name),day]));
    const valid=laNumber_(v('Completed VI Delta'));if(!valid)quality.invalidListing++;
    records.push({worker:name,name:crhName_(name),id:id,day:day,vi:valid?v('Completed VI Delta'):0,valid:valid});
  });
  if(data.LONG_TERM_SESSIONS){const lt=laTable_(data.LONG_TERM_SESSIONS,['Aggregate ID','Status','Request ID','Worker','Stage','Work Date','Completed VI Delta'],'LONG_TERM_SESSIONS');lt.rows.forEach(r=>{
    const v=n=>r[lt.h[n]],name=String(v('Worker')||'').trim(),id=String(v('Request ID')||'').trim(),day=String(v('Work Date')||'');
    if(v('Status')!=='COMMITTED'||v('Stage')!=='3P'||!name||external(name)||!id||!/^\d{4}-\d{2}-\d{2}$/.test(day)||!inside(day))return;
    const key=String(v('Aggregate ID')||'');if(!key||aggregates.has(key))throw Error('장기 집계 ID 누락/중복: '+key);aggregates.add(key);
    if(rawGroups.has(JSON.stringify([id,crhName_(name),day])))throw Error('원본/장기 집계 중첩: '+id+' '+day);
    const valid=laNumber_(v('Completed VI Delta'));if(!valid)quality.invalidListing++;
    records.push({worker:name,name:crhName_(name),id:id,day:day,vi:valid?v('Completed VI Delta'):0,valid:valid});
  });}
  records.concat(crawlRecords).forEach(s=>{if(!Object.prototype.hasOwnProperty.call(c.weights||{},s.name))quality.missingRatio.add(s.name);});
  return {requests:requests,records:records,crawlRecords:crawlRecords,crawlEvidenceAll:crawlEvidenceAll,quality:quality,inside:inside};
}
function crhBucket_(){return {vi:0,days:new Set(),requests:new Set()};}
function crhAdd_(bucket,s){bucket.vi+=s.vi;bucket.days.add(JSON.stringify([s.name,s.day]));bucket.requests.add(s.id);}
function crhPure_(records,requests,classifier){
  const days=new Map(),groups=new Map();
  records.forEach(s=>{const dayKey=JSON.stringify([s.name,s.day]);if(!days.has(dayKey))days.set(dayKey,[]);days.get(dayKey).push(s);});
  let mixed=0;
  days.forEach(list=>{
    const classes=new Set(list.map(s=>classifier(s,requests[s.id])));if(classes.size!==1||classes.has(null)||list.some(s=>!s.valid)){mixed+=list.length;return;}
    const label=Array.from(classes)[0];list.forEach(s=>{const key=JSON.stringify([s.day.slice(0,7),s.name,label]);if(!groups.has(key))groups.set(key,crhBucket_());crhAdd_(groups.get(key),s);});
  });return {groups:groups,mixed:mixed};
}
function crhWorkerEffects_(records,requests,c,minDays){
  const pure=crhPure_(records,requests,(_,r)=>r&&r.stage==='CRAWL_COMPLETED'?'crawl':r&&r.stage==='N/A'?'manual':null),workers=new Map();
  pure.groups.forEach((bucket,key)=>{const [month,name,mode]=JSON.parse(key),k=JSON.stringify([month,name]);if(!workers.has(k))workers.set(k,{});workers.get(k)[mode]=bucket;});
  const monthly=new Map(),byWorker=new Map();
  workers.forEach((g,key)=>{
    if(!g.crawl||!g.manual||g.crawl.days.size<minDays||g.manual.days.size<minDays)return;
    const a=crhRate_(g.crawl.vi,crhDays_(g.crawl.days,c)),b=crhRate_(g.manual.vi,crhDays_(g.manual.days,c)),ratio=crhRatio_(a,b);if(ratio===null)return;
    const [month,name]=JSON.parse(key);byWorker.set(key,ratio);if(!monthly.has(month))monthly.set(month,[]);monthly.get(month).push(ratio);
  });
  const pairs=[];byWorker.forEach((nov,key)=>{const [month,name]=JSON.parse(key);if(month!=='2026-11')return;const oct=byWorker.get(JSON.stringify(['2026-10',name]));if(oct)pairs.push({name:name,oct:oct,nov:nov,change:nov/oct});});
  return {monthly:monthly,paired:{count:pairs.length,oct:crhMedian_(pairs.map(p=>p.oct)),nov:crhMedian_(pairs.map(p=>p.nov)),change:crhMedian_(pairs.map(p=>p.change))},mixed:pure.mixed};
}
function crhBuild_(data,c,o){
  o=Object.assign({minRecordedDays:2,septemberStart:'AUTO'},o);const parsed=crhRead_(data,c,o);const september=crhSeptemberWindow_(parsed.records,o.septemberStart);const originalInside=parsed.inside;parsed.inside=day=>originalInside(day)&&(day.slice(0,7)!=='2026-09'||(september.start!==null&&day>=september.start));parsed.records=parsed.records.filter(s=>parsed.inside(s.day));const months=['2026-09','2026-10','2026-11'],stats={},comparable={},latest=new Map(),anyCrawl=new Map(),coveredCrawl=new Set();
  months.forEach(m=>{stats[m]=crhNewMonth_();comparable[m]=crhNewMonth_();});
  const dayLimit=Number(o.asOf.slice(8,10));
  parsed.crawlRecords.forEach(s=>{
    if(!anyCrawl.has(s.id)||anyCrawl.get(s.id)<s.day)anyCrawl.set(s.id,s.day);coveredCrawl.add(s.id);const key=JSON.stringify([s.id,s.name]);if(!latest.has(key)||latest.get(key)<s.day)latest.set(key,s.day);
    if(!parsed.inside(s.day))return;const m=s.day.slice(0,7),d=JSON.stringify([s.name,s.day]);stats[m].crawlDays.add(d);stats[m].union.add(d);stats[m].crawlerNames.add(s.name);
    if(Number(s.day.slice(8,10))<=dayLimit){comparable[m].crawlDays.add(d);comparable[m].union.add(d);}
  });
  Object.values(parsed.requests).forEach(r=>{
    if(r.stage!=='CRAWL_COMPLETED')return;
    if((c.external||new Set()).has(crhName_(r.creator)))return;
    if(!r.creator)parsed.quality.missingCreator.add(r.id);
    const sessionDay=latest.get(JSON.stringify([r.id,crhName_(r.creator)]))||anyCrawl.get(r.id),day=sessionDay||laDay_(r.workStart);if(!day){parsed.quality.unknownPreparedVi+=laNumber_(r.total)&&r.total>0?r.total:0;return;}
    if(!parsed.inside(day))return;const m=day.slice(0,7);
    if(laNumber_(r.total)&&r.total>=0){stats[m].prepared+=r.total;stats[m].preparedRequests++;if(r.creator)stats[m].crawlerNames.add(crhName_(r.creator));if(!sessionDay){stats[m].fallbackVi+=r.total;stats[m].fallbackRequests++;if(r.creator){if(!Object.prototype.hasOwnProperty.call(c.weights||{},crhName_(r.creator)))parsed.quality.missingRatio.add(crhName_(r.creator));const estimate=crhWeight_(c,r.creator);stats[m].estimatedCrawlD+=estimate;stats[m].estimatedRequests++;coveredCrawl.add(r.id);if(Number(day.slice(8,10))<=dayLimit)comparable[m].estimatedCrawlD+=estimate;}else stats[m].unestimatedRequests++;}}
  });
  function add(g,s){const d=JSON.stringify([s.name,s.day]),r=parsed.requests[s.id];g.vi+=s.vi;g.listingDays.add(d);g.union.add(d);g.worked.add(s.id);if(!s.valid)g.invalidVi++;
    if(r&&r.stage==='CRAWL_COMPLETED'){g.crawlVi+=s.vi;g.crawlWorked.add(s.id);if(coveredCrawl.has(r.id))g.linkedWorked.add(s.id);}else if(!r||r.stage!=='N/A'){g.unknownVi+=s.vi;g.unknownWorked.add(s.id);}}
  parsed.records.forEach(s=>{const m=s.day.slice(0,7);add(stats[m],s);if(Number(s.day.slice(8,10))<=dayLimit)add(comparable[m],s);});
  const effects=crhWorkerEffects_(parsed.records,parsed.requests,c,o.minRecordedDays),cohort=crhFixedCohort_(parsed.records,c),examples=crhExamples_(parsed.records,parsed.requests,c);
  function summarize(g){const d=crhDays_(g.listingDays,c),cd=crhDays_(g.crawlDays,c),observedUnion=crhDays_(g.union,c),union=observedUnion+g.estimatedCrawlD;return {complete:g.unestimatedRequests===0&&g.unknownWorked.size===0&&g.invalidVi===0&&(g.crawlWorked.size===0||g.crawlWorked.size===g.linkedWorked.size),vi:g.vi,crawlers:g.crawlerNames.size,listers:new Set(Array.from(g.listingDays,k=>JSON.parse(k)[0])).size,listingD:d,observedCrawlD:cd,estimatedCrawlD:g.estimatedCrawlD,estimatedRequests:g.estimatedRequests,crawlD:cd+g.estimatedCrawlD,observedTotalD:observedUnion,totalD:union,listingRate:crhRate_(g.vi,d),totalRate:crhRate_(g.vi,union),share:g.vi>0&&g.crawlVi>=0&&g.crawlVi<=g.vi?g.crawlVi/g.vi:null,prepared:g.prepared,preparedRequests:g.preparedRequests,fallbackVi:g.fallbackVi,fallbackRequests:g.fallbackRequests,crawlRate:g.unestimatedRequests===0?crhRate_(g.prepared,cd+g.estimatedCrawlD):null,coverage:g.crawlWorked.size?g.linkedWorked.size/g.crawlWorked.size:null,unknownVi:g.unknownVi,invalidVi:g.invalidVi,requests:g.worked.size,unknownRequests:g.unknownWorked.size,uncoveredCrawls:g.crawlWorked.size-g.linkedWorked.size,unestimatedRequests:g.unestimatedRequests,requestShare:g.worked.size?g.crawlWorked.size/g.worked.size:null};}
  const hold={};months.forEach(m=>hold[m]=[]);Object.values(parsed.requests).forEach(r=>{if(r.status!=='DONE'||!laNumber_(r.start)||!laNumber_(r.end)||r.end<r.start||!laNumber_(r.blocked)||r.blocked<0||r.blocked>(r.end-r.start)*24)return;const day=laDay_(r.end);if(!parsed.inside(day)||!hold[day.slice(0,7)])return;hold[day.slice(0,7)].push(r.end-r.start-r.blocked/24);});
  const summary={},matchedPeriod={};months.forEach(m=>{summary[m]=summarize(stats[m]);matchedPeriod[m]=summarize(comparable[m]);});
  const monthlyRows=[
    ['3P 리스팅 VI',...months.map(m=>summary[m].vi)],['리스팅 VI/d',...months.map(m=>summary[m].listingRate)],
    ['크롤링 물량 비중',...months.map(m=>summary[m].share)],['크롤링 VI (귀속월 추정)',...months.map(m=>summary[m].prepared)],
    ['크롤링 참여 인원',...months.map(m=>summary[m].crawlers)],['크롤링 d',...months.map(m=>summary[m].crawlD)],['크롤링 VI/d',...months.map(m=>summary[m].crawlRate)],
    ['크롤링+리스팅 d (관측+추정)',...months.map(m=>summary[m].totalD)],['공정 합산 모형 VI/d',...months.map(m=>summary[m].totalRate)],
    ['같은 집단 내 크롤링 효과 배수',...months.map(m=>crhMedian_(effects.monthly.get(m)||[]))],
    ['각 월 1~'+dayLimit+'일 리스팅 VI/d',...months.map(m=>matchedPeriod[m].listingRate)],
    ['CRAWL 기록 연결률 (관련 요청)',...months.map(m=>summary[m].coverage)],
    ['크롤링 분류 확인 VI 비중',...months.map(m=>summary[m].vi>0&&summary[m].unknownVi>=0&&summary[m].unknownVi<=summary[m].vi?(summary[m].vi-summary[m].unknownVi)/summary[m].vi:null)],
    ['전체 완료요청 홀드제외일 (달력일)',...months.map(m=>crhMedian_(hold[m]))]
  ];
  const growth=crhRatio_(summary['2026-11'].listingRate,summary['2026-10'].listingRate),totalGrowth=crhRatio_(summary['2026-11'].totalRate,summary['2026-10'].totalRate);
  const quality={invalidListing:parsed.quality.invalidListing,missingCrawlDate:parsed.quality.missingCrawlDate,unknownPreparedVi:parsed.quality.unknownPreparedVi,missingRatio:Array.from(parsed.quality.missingRatio),missingCreator:Array.from(parsed.quality.missingCreator),mixedComparisonRecords:effects.mixed};
  const equity=crhEquity_(parsed,c,o),capacity=crhCapacity_(parsed,c,o,summary,equity);
  return {equity,capacity,asOf:o.asOf,september:september,examples:examples,effectCounts:Object.fromEntries(months.map(m=>[m,(effects.monthly.get(m)||[]).length])),summary:summary,matchedPeriod:matchedPeriod,monthlyRows:monthlyRows,paired:effects.paired,cohort:cohort,requestCosts:crhRequestCosts_(parsed,stats,summary,c,examples),november:crhNovember_(parsed,c,o),holdCounts:months.map(m=>hold[m].length),growth:growth,totalGrowth:totalGrowth,quality:quality};
}
function crhText_(value,style){if(value===null||value===undefined||!Number.isFinite(value))return '표본 없음';if(style==='percent')return (value*100).toFixed(1)+'%';if(style==='ratio')return value.toFixed(2)+'×';return value.toLocaleString('en-US',{maximumFractionDigits:style==='integer'?0:style==='days'?2:1});}
function crhFixedCohort_(records,c){
  const groups=new Map();records.forEach(s=>{const month=s.day.slice(0,7);if(!['2026-10','2026-11'].includes(month))return;const key=JSON.stringify([month,s.name]);if(!groups.has(key))groups.set(key,crhBucket_());crhAdd_(groups.get(key),s);});
  const oct=[],nov=[],ratios=[];groups.forEach((g,key)=>{const [month,name]=JSON.parse(key);if(month!=='2026-11')return;const previous=groups.get(JSON.stringify(['2026-10',name]));if(!previous)return;const a=crhRate_(previous.vi,crhDays_(previous.days,c)),b=crhRate_(g.vi,crhDays_(g.days,c)),ratio=crhRatio_(b,a);if(ratio===null)return;oct.push(a);nov.push(b);ratios.push(ratio);});
  return {count:ratios.length,oct:crhMedian_(oct),nov:crhMedian_(nov),change:crhMedian_(ratios)};
}
function crhSeptemberWindow_(records,setting){
  const daily=new Map();records.filter(s=>s.valid).forEach(s=>{if(!daily.has(s.day))daily.set(s.day,new Set());daily.get(s.day).add(s.name);});
  const september=Array.from(daily.keys()).filter(d=>d.slice(0,7)==='2026-09').sort();
  if(setting&&setting!=='AUTO'){
    if(!/^2026-09-(0[1-9]|[12]\d|30)$/.test(setting))throw Error('septemberStart는 AUTO 또는 2026-09-DD이어야 합니다.');
    return {start:setting,method:'사용자 지정',activeDays:september.filter(d=>d>=setting).length};
  }
  const october=Array.from(daily.keys()).filter(d=>d.slice(0,7)==='2026-10').map(d=>daily.get(d).size),threshold=Math.max(1,(crhMedian_(october)||1)*0.5);
  for(const start of september){
    const end=new Date(Date.parse(start+'T00:00:00Z')+6*86400000).toISOString().slice(0,10),window=september.filter(d=>d>=start&&d<=end);
    if(window.length>=3&&window.reduce((n,d)=>n+daily.get(d).size,0)/window.length>=threshold)return {start:start,method:'7일 중 3일 이상 기록·10월 중앙 참여인원 50% 이상',activeDays:september.filter(d=>d>=start).length};
  }
  return {start:september[0]||null,method:'연속 기록 기준 미충족·첫 유효 기록부터 참고',activeDays:september.length};
}
function crhRequestCosts_(parsed,stats,summary,c,examples){
  const all=Object.values(parsed.requests),sizes=all.filter(r=>laNumber_(r.total)&&r.total>=0).map(r=>r.total),average=sizes.length?sizes.reduce((n,v)=>n+v,0)/sizes.length:null,result={};
  Object.keys(stats).forEach(month=>{
    const rates=examples[month],crawlRate=summary[month].crawlRate,listingRate=rates.totalCRate,manualRate=rates.totalNRate;
    const without=average!==null&&manualRate>0?average/manualRate:null,crawl=average!==null&&crawlRate>0?average/crawlRate:null,listing=average!==null&&listingRate>0?average/listingRate:null,total=crawl!==null&&listing!==null?crawl+listing:null;
    result[month]={averageVi:average,sizeSample:sizes.length,sourceRequests:all.length,workedRequests:stats[month].worked.size,withoutCrawlRate:manualRate,withoutCrawlD:rates.totalND,withoutCrawlRequests:rates.totalNRequests,withoutCrawlPerRequest:without,withoutCrawlFive:without!==null?without*5:null,crawlRate,listingRate,crawlPerRequest:crawl,listingPerRequest:listing,totalPerRequest:total,five:total!==null?total*5:null,ten:total!==null?total*10:null};
  });return result;
}
function crhExamples_(records,requests,c){
  const mode=(_,r)=>r&&r.stage==='CRAWL_COMPLETED'?'crawl':r&&r.stage==='N/A'?'manual':null,pure=crhPure_(records,requests,mode),groups=new Map(),all=new Map(),display=new Map(),rawModes=new Map(),result={};
  records.forEach(s=>{display.set(s.name,s.worker);const key=JSON.stringify([s.day.slice(0,7),s.name]);if(!all.has(key))all.set(key,crhBucket_());crhAdd_(all.get(key),s);if(!rawModes.has(key))rawModes.set(key,new Set());const k=mode(s,requests[s.id]);if(k)rawModes.get(key).add(k);});
  pure.groups.forEach((bucket,key)=>{const [month,name,k]=JSON.parse(key),group=JSON.stringify([month,name]);if(!groups.has(group))groups.set(group,{});groups.get(group)[k]=bucket;});
  const mean=a=>a.length?a.reduce((n,v)=>n+v,0)/a.length:null;
  ['2026-09','2026-10','2026-11'].forEach(month=>result[month]={eligible:0,improved:0,totalCVi:0,totalNVi:0,totalCD:0,totalND:0,nRequestIds:new Set(),workerCount:0,oneMode:0,mixedExcluded:0,rows:[],rates:[],ratios:[],candidates:[],allWorkers:[]});
  all.forEach((g,key)=>{const [month,name]=JSON.parse(key),rate=crhRate_(g.vi,crhDays_(g.days,c)),out=result[month];out.workerCount++;if(rate!==null){out.rates.push(rate);out.allWorkers.push({worker:display.get(name),name,rate,d:crhDays_(g.days,c)});}const kinds=rawModes.get(key),pair=groups.get(key);if(kinds.size<2)out.oneMode++;else if(!pair||!pair.crawl||!pair.manual)out.mixedExcluded++;});
  groups.forEach((g,key)=>{
    if(!g.crawl||!g.manual||g.crawl.days.size<2||g.manual.days.size<2)return;const [month,name]=JSON.parse(key),manualD=crhDays_(g.manual.days,c),crawlD=crhDays_(g.crawl.days,c),manualRate=crhRate_(g.manual.vi,manualD),crawlRate=crhRate_(g.crawl.vi,crawlD),ratio=crhRatio_(crawlRate,manualRate);if(ratio===null)return;
    const out=result[month];out.eligible++;out.ratios.push(ratio);out.totalCVi+=g.crawl.vi;out.totalNVi+=g.manual.vi;out.totalCD+=crawlD;out.totalND+=manualD;g.manual.requests.forEach(id=>out.nRequestIds.add(id));
    if(ratio>1)out.improved++;out.candidates.push({worker:display.get(name),name,kind:'C/N',manualRate,crawlRate,ratio,manualD,crawlD,manualVi:g.manual.vi,crawlVi:g.crawl.vi});
  });
  Object.keys(result).forEach(month=>{
    const out=result[month];out.candidates.sort((a,b)=>b.ratio-a.ratio||b.crawlVi-a.crawlVi||a.worker.localeCompare(b.worker));out.rows=out.candidates.slice(0,5);
    out.totalNRequests=out.nRequestIds.size;delete out.nRequestIds;out.totalCRate=crhRate_(out.totalCVi,out.totalCD);out.totalNRate=crhRate_(out.totalNVi,out.totalND);out.totalRatio=crhRatio_(out.totalCRate,out.totalNRate);out.medianRate=crhMedian_(out.rates);out.meanRate=mean(out.rates);out.medianRatio=crhMedian_(out.ratios);out.meanRatio=mean(out.ratios);delete out.candidates;delete out.allWorkers;
  });return result;
}
function crhNovember_(parsed,c,o){
  const weeks=[],asOf=o.asOf,first='2026-11-02';
  function build(number,start,end,observedStart){
    const through=asOf<end?asOf:end,requests=new Set(),crawlRequests=new Set(),days=new Set(),workers=new Set(),workDates=new Set();let vi=0,crawlVi=0;
    parsed.records.filter(s=>s.day.slice(0,7)==='2026-11'&&s.day>=observedStart&&s.day<=through).forEach(s=>{vi+=s.vi;requests.add(s.id);days.add(JSON.stringify([s.name,s.day]));workers.add(s.name);workDates.add(s.day);const req=parsed.requests[s.id];if(req&&req.stage==='CRAWL_COMPLETED'){crawlRequests.add(s.id);crawlVi+=s.vi;}});
    const d=crhDays_(days,c);return {number,start,end,through,partial:through<end,vi,d,rate:crhRate_(vi,d),requests:requests.size,crawlRequests:crawlRequests.size,requestShare:requests.size?crawlRequests.size/requests.size:null,viShare:vi>0&&crawlVi>=0&&crawlVi<=vi?crawlVi/vi:null,workers:workers.size,workDays:workDates.size};
  }
  const rollover=build(0,'2026-10-26','2026-11-01','2026-11-01');if(rollover.requests>0)weeks.push(rollover);
  for(let day=first,number=1;day<=asOf;number++,day=new Date(Date.parse(day+'T00:00:00Z')+7*86400000).toISOString().slice(0,10)){
    const end=new Date(Date.parse(day+'T00:00:00Z')+6*86400000).toISOString().slice(0,10);weeks.push(build(number,day,end,day));
  }
  const current=weeks.filter(w=>w.number>0),a=current[0]||null,b=current[current.length-1]||null;return {weeks,first:a,last:b,growth:a&&b?crhRatio_(b.rate,a.rate):null,shareChange:a&&b&&a.requestShare!==null&&b.requestShare!==null?b.requestShare-a.requestShare:null};
}
function crhRender_(ss,r){
  const name='11월 보고';let sheet=ss.getSheetByName(name);
  if(!sheet){const named=ss.getSheetByName('11월 운영 현황');if(named&&named.getRange('A1').getValue()==='11월 운영 현황')sheet=named;}
  if(!sheet){const old=ss.getSheetByName('Crawler Hub 리더 보고');if(old&&old.getRange('A1').getValue()==='CRAWLER HUB | IMPACT REVIEW'){old.setName(name);sheet=old;}}
  if(sheet&&!['CRAWLER HUB | IMPACT REVIEW','11월 보고 | CRAWLER HUB','11월 운영 현황'].includes(sheet.getRange('A1').getValue()))throw Error('동일 이름의 기존 탭이 있습니다. 이름을 바꿔 보존한 뒤 다시 실행하세요.');
  if(!sheet)sheet=ss.insertSheet(name);
  const extension=r.capacity.leadTime.extensionRows||[],height=110+(extension.length?extension.length+3:0);if(sheet.getMaxRows()<height)sheet.insertRowsAfter(sheet.getMaxRows(),height-sheet.getMaxRows());if(sheet.getMaxColumns()<12)sheet.insertColumnsAfter(sheet.getMaxColumns(),12-sheet.getMaxColumns());
  sheet.getRange(1,1,sheet.getMaxRows(),sheet.getMaxColumns()).getMergedRanges().forEach(x=>x.breakApart());sheet.clear();sheet.getRange(1,1,height,12).setBackground('#f4f7fb').setFontFamily('Arial').setFontSize(9).setFontColor('#23324b').setVerticalAlignment('middle');sheet.setColumnWidths(1,12,94);sheet.setRowHeights(1,height,19);sheet.setHiddenGridlines(true);sheet.setFrozenRows(0);sheet.setTabColor('#276b73');
  const grid=Array.from({length:height},()=>Array(12).fill('')),merges=[];sheet.getRange(1,1,height,12).setNumberFormat('@');
  function text(row,col,width,value,bg,color,size){const cell=sheet.getRange(row,col,1,width);if(width>1)merges.push([row,col,1,width]);grid[row-1][col-1]=laReportValue_(String(value),'');cell.setWrap(true);if(bg)cell.setBackground(bg);if(color)cell.setFontColor(color);if(size)cell.setFontSize(size);return cell;}
  function section(row,title){text(row,1,12,title,'#15364a','#ffffff',11).setFontWeight('bold');sheet.setRowHeight(row,24);}
  const f=crhText_,months=['2026-09','2026-10','2026-11'],sep=r.september.start?'9/'+Number(r.september.start.slice(8,10))+'~30':'9월 기록 없음',nov=r.summary['2026-11'],oct=r.summary['2026-10'],labels=[sep,'10월','11월 1~'+r.asOf.slice(8,10)+'일'];
  const change=x=>x===null?'비교 없음':(x>=1?'+':'')+((x-1)*100).toFixed(1)+'%',value=(v,style)=>typeof v==='string'?v:f(v,style);
  function monthHeader(row,label){text(row,1,6,label);labels.forEach((m,j)=>text(row,7+j*2,2,m,'#dce9ed').setFontWeight('bold'));}
  function monthRow(row,label,fn,style,bold){text(row,1,6,label);months.forEach((m,j)=>text(row,7+j*2,2,value(fn(m),style),j===2?'#e2f0e9':row%2?'#ffffff':'#eaf0f5').setHorizontalAlignment('right').setFontWeight(bold?'bold':'normal'));}
  text(1,1,12,'11월 보고 | CRAWLER HUB','#15364a','#ffffff',22).setFontWeight('bold');sheet.setRowHeight(1,38);
  text(2,1,12,sep+' · 10월 전체 · 11월 기준일 '+r.asOf+' | 내부 3P | d=CONFIG 근무비율 보정 근무일',null,'#607087',9);
  const cards=[['11월 리스팅 VI',f(nov.vi,'integer'),'완료 물량'],['10월 대비 VI/d',f(r.growth,'ratio'),change(r.growth)],['상위·하위 생산성 격차',r.equity.groupGapReduction===null?'비교 불가':(r.equity.groupGapReduction>=0?'감소 ':'증가 ')+f(Math.abs(r.equity.groupGapReduction),'percent'),r.equity.count+'명 고정 비교'],['기존 저생산성 집단 변화',f(r.equity.lowGrowth,'ratio'),r.equity.improved+'/'+r.equity.lowerCount+'명 개선']];
  cards.forEach((card,i)=>{const col=1+i*3;text(4,col,3,card[0],'#dce9ed','#33586a',9);text(5,col,3,card[1],'#ffffff','#15364a',24).setFontWeight('bold');text(6,col,3,card[2],'#ffffff','#38726c',9);});sheet.setRowHeight(5,37);
  section(8,'01  월별 물량·생산성·투입 d');monthHeader(9,'지표');
  const matrix=[['리스팅 VI',m=>r.summary[m].vi,'integer'],['리스팅 VI/d',m=>r.summary[m].listingRate,''],['크롤링+리스팅 통합 VI/d',m=>r.summary[m].totalRate,''],['크롤링 VI',m=>r.summary[m].prepared,'integer'],['크롤링 비중 (리스팅 VI 기준)',m=>r.summary[m].share,'percent'],['전체 비교대상 C/N 배수',m=>r.examples[m].totalRatio,'ratio'],['작업한 요청 수',m=>r.summary[m].requests,'integer'],['크롤링+리스팅 총 d',m=>r.summary[m].totalD,'days'],['크롤링 VI/d',m=>r.summary[m].crawlRate,''],['크롤링 비중 (작업 요청 건수)',m=>r.summary[m].requestShare,'percent']];
  matrix.forEach((row,i)=>monthRow(10+i,row[0],row[1],row[2],[1,2,5,7].includes(i)));
  const e=r.equity,p=r.capacity;
  section(20,'02  기존 저생산성 작업자의 변화와 작업자 간 격차');
  text(21,1,12,'10월·11월 각각 '+e.minDays+'기록일 이상 동일 '+e.count+'명 / 집단 비교는 Silver만 제외 / 중앙값 이하 '+e.lowerCount+'명·초과 '+e.upperCount+'명 (중앙값 작업자는 하위 포함)','#dce9ed',null,9);
  [['지표',1,4],['10월',5,2],['11월 1~'+r.asOf.slice(8,10)+'일',7,2],['변화',9,4]].forEach(([v,c,w])=>text(22,c,w,v,'#e7edf3'));
  const equityRows=[['기존 하위집단 ('+e.lowerCount+'명) VI/d',e.lowOct,e.lowNov,e.lowGrowth===null?'비교 불가':f(e.lowGrowth,'ratio'),''],['기존 상위집단 ('+e.upperCount+'명) VI/d',e.highOct,e.highNov,e.highGrowth===null?'비교 불가':f(e.highGrowth,'ratio'),''],['상위÷하위 생산성 격차',e.groupGapBefore,e.groupGapAfter,e.groupGapReduction===null?'비교 불가':(e.groupGapReduction>=0?'격차 감소 ':'격차 증가 ')+f(Math.abs(e.groupGapReduction),'percent'),'ratio']];
  equityRows.forEach(([label,before,after,delta,style],i)=>{const row=23+i;text(row,1,4,label);text(row,5,2,f(before,style));text(row,7,2,f(after,style),'#e2f0e9');text(row,9,4,delta,'#e2f0e9').setFontWeight('bold');});
  text(26,1,6,'하위집단: '+(e.lowerNames.join(', ')||'없음')+' ('+e.improved+'/'+e.lowerCount+'명 개선)','#dce9ed',null,9);text(26,7,6,'상위집단: '+(e.upperNames.join(', ')||'없음'),'#dce9ed',null,9);sheet.setRowHeight(26,42);
  [['작업자',1,2],['10월 VI/d',3,2],['11월 VI/d',5,2],['변화 배수',7,2],['C VI 비중 (10월 → 11월)',9,4]].forEach(([v,c,w])=>text(27,c,w,v,'#e7edf3',null,8));
  for(let i=0;i<5;i++){const row=28+i,item=e.rows[i];if(!item){text(row,1,12,'추가 기준 충족 사례 없음','#ffffff','#9aa7b6',8);continue;}[[item.worker,1,2],[f(item.oct),3,2],[f(item.nov),5,2],[f(item.ratio,'ratio'),7,2],[f(item.cShareBefore,'percent')+' → '+f(item.cShare,'percent'),9,4]].forEach(([v,c,w])=>text(row,c,w,v,i%2?'#ffffff':'#eaf0f5'));sheet.setRowHeight(row,23);}
  text(33,1,12,'상·하위는 10월 기준으로 나눈 뒤 11월에도 같은 사람을 유지. 집단 생산성=합계 VI÷합계 d. 상위÷하위가 1배에 가까워질수록 격차가 작음. 집단 비교는 Silver만 제외하고, 아래 개선 사례에서만 크롤링 담당자를 제외. 시기·난이도 영향은 남아 있음.',null,'#607087',8);sheet.setRowHeight(33,30);
  section(35,'03  홀드 제외 평균 리드타임 3일 목표 — 12~17노드와 크롤링 공급 검토');
  const lm=p.leadTime,sp=p.supply,dayText=v=>v===null||v===undefined?'계산 불가':f(v,'days')+'d',leadText=v=>v===null||v===undefined?'계산 불가':Number.isFinite(v)?'약 '+f(v,'days')+'일':'가용 배정 0d로 완료 불가';
  const current=lm.valid?lm.current:null;
  text(36,1,12,!lm.valid?'요청 규모·생산성 표본 확인 필요':'3일 목표 노드 상한: 현재 대기 포함 '+lm.limit+'개 / 대기 해소·정상 유입 시 '+lm.normalisedLimit+'개','#e2f0e9','#15364a',16).setFontWeight('bold');sheet.setRowHeight(36,34);
  text(37,1,12,'예측 범위 '+lm.forecastStart+'~2026-11-27 ('+lm.horizon+'달력일) 유입 요청. 각 요청을 완료될 때까지 계산한 평균. 실제 완료 '+lm.sampleCount+'건 홀드 제외 평균 '+leadText(lm.observedMean)+'는 비교 참고.',null,'#607087',9);sheet.setRowHeight(37,30);
  text(38,1,6,'현재 '+lm.currentNodes+'노드 · 예상 평균 '+leadText(current?.predictedDays),'#dce9ed',null,11);text(38,7,6,!current?'계산 표본 부족':current.predictedDays<=lm.target?'3일 목표 이내':'현재 배정으로 3일 목표 초과','#dce9ed',null,11);
  text(39,1,12,'현재 2d·6.5d / 3일 목표·공급 회복을 반영한 배정: 크롤링 '+dayText(current?.crawlD)+' · 리스팅 '+dayText(current?.listingD),null,'#33586a',10);
  text(40,1,12,'크롤링 속도 '+f(sp.crawlRate)+' VI/d ('+sp.rateSource+') / 리스팅 '+f(sp.listingRate)+' VI/d. 공통 속도 상향 보정 없이 사용.',null,'#607087',9);
  [['노드 수',1,2],['권장 크롤링 d',3,2],['권장 리스팅 d',5,2],['3일 목표 달성에 필요한 추가 d',7,3],['현재 인원 기준 예상 평균 리드타임',10,3]].forEach(([v,c,w])=>text(41,c,w,v,'#e7edf3',null,9));sheet.setRowHeight(41,38);
  const additions=v=>v.reallocated?'리스팅→크롤링 '+dayText(v.movedToC)+' / 총 추가 0d':v.addC===null||v.addL===null?'계산 불가':v.addC<=1e-6&&v.addL<=1e-6?'추가 0d':'크롤링 +'+dayText(v.addC)+' / 리스팅 +'+dayText(v.addL);
  for(let i=0;i<6;i++){const v=lm.rows[i],row=42+i;if(!v){text(row,1,12,'생산성·요청 규모를 확인해야 계산 가능','#ffffff','#9aa7b6',8);continue;}[[v.nodes+'개'+(i===0?' (현재)':' (+'+i+')'),1,2],[dayText(v.crawlD),3,2],[dayText(v.listingD),5,2],[additions(v),7,3],[leadText(v.predictedDays)+(v.predictedDays>lm.target?' (3일 초과)':''),10,3]].forEach(([x,c,w])=>text(row,c,w,x,i%2?'#ffffff':'#eaf0f5'));sheet.setRowHeight(row,28);}
  text(48,1,12,'오른쪽은 증원 없는 현재 2d·6.5d의 11/1~27 유입분 평균. 왼쪽은 3일 목표·정상 유입·현재 크롤링 공급 회복을 모두 반영한 권장 d. 홀드 요청은 현재 작업 대기에서 제외.',null,'#607087',9);sheet.setRowHeight(48,30);
  text(49,1,12,!lm.valid?'배정 여유 계산 불가':lm.spareRatio>0?'3일 목표 대비 모형상 배정 여유: 크롤링 '+dayText(lm.spareC)+' / 리스팅 '+dayText(lm.spareL):'현재 대기·유입 기준으로 3일 목표 대비 배정 여유 없음',lm.spareRatio>0?'#e2f0e9':'#fff0dc',null,10);sheet.setRowHeight(49,28);
  text(50,1,12,'현재 대기와 정상 유입을 나누어 확인','#15364a','#ffffff',11).setFontWeight('bold');
  text(51,1,12,'크롤링 대기 '+f(sp.pendingVI,'integer')+' VI / 크롤링 완료·미리스팅 '+f(sp.readyVI,'integer')+' VI / 홀드 잔량 '+f(sp.heldVI,'integer')+' VI','#eaf0f5');
  text(52,1,12,'정상 유입 가정: 10월 관측 '+sp.octNodeCount+'노드 평균 '+f(sp.octPerNodeVI)+' VI/노드/근무일 vs 현재 '+f(sp.forecastPerNodeVI)+' → '+f(sp.normalDemandMultiplier,'ratio')+' 물량 (더 큰 쪽 사용)',null,'#607087',9);sheet.setRowHeight(52,30);
  text(54,1,12,'하단 공급 표는 평균 유입·역할별 속도로 일감 부족과 크롤링 능력 부족을 분리. 요청 리드타임 시뮬레이션의 대기 비율을 실제 유휴시간으로 사용하지 않음.',null,'#607087',8);sheet.setRowHeight(54,26);
  text(55,1,12,'오른쪽 평균은 정확한 미래 실측값이 아닌 예상값. 현재 스냅샷 잔량·평균 요청 크기·관측 VI/d와 균등 유입을 가정. 미확정 물량은 평균으로 추정.',null,'#607087',8);sheet.setRowHeight(55,26);
  text(56,1,12,current?'현재 노드 예측 전반 평균 '+leadText(current.firstHalfDays)+' → 후반 평균 '+leadText(current.lastHalfDays)+' / 월말 이후 요청도 모두 완료될 때까지 추적':'예측 입력 표본 확인 필요',null,'#607087',9);
  section(57,'최근 5근무일 공급 실적 — 실제 완료 물량이 소진을 따라갔는가?');
  const balance=p.supplyBalance||crhSupplyBalance_(p),num=v=>Number.isFinite(v)?f(v,'integer'):'—',dnum=v=>Number.isFinite(v)?f(v,'days')+'d':'—';
  [['확인 항목',1,4],['최근 5일 평균',5,3],['해석',8,5]].forEach(([v,col,w])=>text(58,col,w,v,'#dce9ed',null,10));
  const empirical=[
    ['크롤링 완료 VI / 근무일',num(balance.recentCrawlVI),'요청 전체 VI를 마지막 크롤링 기록일에 귀속'],
    ['C 리스팅 소진 VI / 근무일',num(balance.recentListingVI),'실제로 리스팅한 크롤링 완료 타겟의 VI'],
    ['완료 − 소진 VI / 근무일',num(balance.recentNetVI),balance.recentNetVI<0?'소진이 더 빠름: 완료 물량 보충 부족':'완료 물량이 소진 이상 (일별 배정 가능성은 별도)'],
    ['크롤링 세션 기록 d / 근무일',dnum(balance.recordedCrawlD),'계획 '+dnum(p.currentC)+'와 비교 · 전담시간 실측 아님'],
    ['현재 크롤링 대기 / 완료 잔량',num(balance.pendingVI)+' / '+num(balance.readyVI)+' VI','완료 재고 = 리스팅 '+dnum(balance.readyDays)+'근무일분']
  ];
  empirical.forEach(([label,value,note],i)=>{const row=59+i,color=i%2?'#ffffff':'#eaf0f5';text(row,1,4,label,color,null,9);text(row,5,3,value,color,null,11);text(row,8,5,note,color,null,9);sheet.setRowHeight(row,28);});
  text(64,1,12,'크롤링 집계 '+sp.recentFrom+'~'+sp.recentTo+' · 완료 귀속 중 Started At 추정 '+balance.recentFallback+'건. 세션 날짜는 정확한 제출시각이 아니므로 공급 시차를 완전히 복원하지 못함.',null,'#607087',8);sheet.setRowHeight(64,28);
  text(65,1,12,balance.recentNetVI<0?(balance.pendingVI>0?'현재는 소진 > 완료 + 크롤링 대기 있음: 최근 공급 부족. 아래 2d 처리능력과 실제 세션 d를 대조해 투입·제출 시차 확인.':'현재는 소진 > 완료 + 크롤링 대기 없음: 일감 유입 부족 징후. 크롤링 담당 증원만으로 일감이 늘지는 않음.'):'최근 완료량은 소진 이상. 작업자 대기가 있으면 날짜별 제출·배정 가능한 재고를 확인.',null,'#33586a',9);sheet.setRowHeight(65,32);
  section(66,'노드 확장 후 공급·소진 균형 — 일감 부족과 크롤링 부족을 분리');
  const comparisons=balance.valid?[balance.rows[0],balance.rows[1],balance.rows[5]]:[];
  [['비교 지표',1],['현재 '+lm.currentNodes+'노드',4],['확장 '+(lm.currentNodes+1)+'노드',7],['확장 '+(lm.currentNodes+5)+'노드',10]].forEach(([v,col])=>text(67,col,3,v,'#dce9ed',null,10));
  const metrics=[
    ['평균 유입 VI / 근무일','incoming','vi'],
    ['2d 크롤링 처리능력 VI / 근무일','crawlCapacity','vi'],
    ['6.5d 리스팅 처리능력 VI / 근무일','listingCapacity','vi'],
    ['양 공정이 함께 처리 가능 VI / 근무일','throughput','vi'],
    ['유입 부족으로 남는 리스팅 d / 일','demandIdleD','d'],
    ['크롤링 능력 부족으로 남는 리스팅 d / 일','crawlIdleD','d'],
    ['처리 못하고 쌓이는 VI / 근무일','backlogGrowthVI','vi'],
    ['유입을 모두 크롤링하는 데 필요한 d / 일','crawlDForIncoming','d'],
    ['유입을 모두 리스팅하는 데 필요한 d / 일','listingDForIncoming','d'],
    ['보수 속도 적용 시 크롤링 부족 VI / 일','slowCrawlGapVI','vi']
  ];
  metrics.forEach(([label,key,style],i)=>{const row=68+i,color=i%2?'#ffffff':'#eaf0f5';text(row,1,3,label,color,null,9);for(let j=0;j<3;j++){const v=comparisons[j]?.[key];text(row,4+j*3,3,style==='d'?dnum(v):num(v),color,null,11);}sheet.setRowHeight(row,32);});
  text(78,1,3,'평균 물량 기준 판정','#dce9ed',null,9);
  comparisons.forEach((v,j)=>text(78,4+j*3,3,v.crawlGapVI>1e-6?'크롤링 능력 부족':v.demandGapVI>1e-6?'일감 유입 부족':v.backlogGrowthVI>1e-6?'리스팅 능력 부족':'공급·소진 균형',v.crawlGapVI>1e-6?'#fff0dc':'#e2f0e9',null,10));sheet.setRowHeight(78,30);
  text(79,1,12,balance.valid?'리스팅 6.5d를 채울 물량: 약 '+f(balance.fullListingNodes,'days')+'노드부터 / 그 물량을 크롤링하는 데 '+dnum(balance.crawlDForFullListing)+' 필요 (현재 '+dnum(p.currentC)+') / 크롤링만의 평균 유입 한계 약 '+f(balance.crawlLimitNodes,'days')+'노드':'생산성·노드 유입 표본 확인 필요',null,'#15364a',10);sheet.setRowHeight(79,32);
  text(80,1,12,'공식: 함께 처리량=min(유입, 크롤링, 리스팅). 미래 전량 크롤링·현재 노드당 유입 유지 가정. 보수 속도=min(선택 실적, 11월 실적). 평균 균형이며 무대기 보장·대기시간 추정이 아님.',null,'#607087',8);sheet.setRowHeight(80,30);
  section(81,'04  주간 리스팅 작업 요청 기준 — 크롤링 비중·처리 VI·VI/d');
  const headers=[['주차 · 월요일~일요일',1,4],['작업 요청',5,1],['그중 크롤링',6,1],['요청 비중',7,1],['주간 처리 VI',8,2],['d',10,1],['VI/d',11,2]];
  headers.forEach(([label,col,width])=>text(82,col,width,label,'#dce9ed',null,8));
  const weeks=r.november.weeks,df=(v,style)=>v===null?'—':f(v,style);
  weeks.forEach((w,i)=>{const row=83+i,label=w.number===0?'전월 연결주 (11/1만)':('W'+w.number+' · '+w.start.slice(5).replace('-','/')+'~'+w.end.slice(5).replace('-','/')+(w.partial?' ('+w.through.slice(5).replace('-','/')+'까지)':''));
    text(row,1,4,label,i%2?'#ffffff':'#eaf0f5',null,9);[[w.requests,5,1,'integer'],[w.crawlRequests,6,1,'integer'],[w.requestShare,7,1,'percent'],[w.vi,8,2,'integer'],[w.d,10,1,'days'],[w.rate,11,2,'']].forEach(([v,col,width,style])=>text(row,col,width,df(v,style),i%2?'#ffffff':'#eaf0f5'));sheet.setRowHeight(row,26);
  });
  const end=84+weeks.length,n=r.november;
  text(end,1,12,n.first&&n.last?'W1→W'+n.last.number+': 요청 크롤링 비중 '+(n.shareChange===null?'—':(n.shareChange*100).toFixed(1)+'%p')+' / VI/d '+df(n.growth,'ratio'):'11월 W1은 11/2부터 집계',null,'#15364a',11).setFontWeight('bold');sheet.setRowHeight(end,26);
  const notes=[
    '9월 '+(r.september.start||'없음')+'부터 ('+r.september.method+'). C/N은 같은 날 혼합일 제외. 전체 C/N은 양쪽 2일 기준 통과 인원 전체의 각각 VI 합계÷각각 d 합계. 개인별 평균·중앙값이 아님.',
    '3번은 3달력일 목표. 현재 잔량과 역할별 실제 속도로 11/1~27 유입 요청을 모두 완료할 때까지 추적. 무한기간 평균이나 주간 물량 소요일이 아닌 요청별 완료 예상 평균.',
    '노드 확장은 새 요청을 모두 크롤링하는 가정. 11월 유입 관측 노드 기준으로 노드당 기간 유입량을 계산하며 운영 노드 목록의 확정 정원이 아님. 물량 미확정 요청은 유입 평균으로 추정. 현재 요청 속성은 기준일 스냅샷이 아님.',
    '크롤링 세션이 없으면 요청당 1일×현재 작업자 근무비율을 적용. 세션에서 계산한 값과 합쳐 총 d 하나로 표시. 작업시간이 아닌 근무일 기준 계획값.',
    'W1=11/2~11/8, 이후 월~일 단위. 진행 중 주는 기준일까지. 크롤링 비중=그중 CRAWL_COMPLETED 요청 수÷작업 요청 수. 주간 VI/d=주간 처리 VI÷주간 d. 같은 요청은 여러 날짜·작업자에 걸쳐도 주 내 1건. 주가 바뀌면 다시 셈.',
    '주간 작업 요청은 그 주에 3P 리스팅 기록이 있는 고유 요청 수이며 완료 요청 수가 아님. 미완료·다음 달 완료 요청도 그 주 작업하면 포함. 처리 VI는 그 주 세션의 순증 VI로 요청 전체 VI가 아님.',
    '월별 자료 점검: '+months.map(m=>m.slice(5)+'월 속성 확인 '+r.summary[m].unknownRequests+'건, VI 누락 '+r.summary[m].invalidVi+'행, 크롤링 연결 확인 '+r.summary[m].uncoveredCrawls+'건').join(' / ')+'. 월 전체 차단 없이 집계 가능한 기록 기준으로 계산.',
    '점검: VI 누락 '+r.quality.invalidListing+'행, 월 미귀속 크롤링 VI '+f(r.quality.unknownPreparedVi,'integer')+', 비율 미설정 '+r.quality.missingRatio.length+'명(기본 1). 개인 크롤링 제공자 비교 없음. 별도 실행 시만 갱신.'
  ];notes.forEach((note,i)=>{text(end+3+i,1,12,note,null,'#607087',8);sheet.setRowHeight(end+3+i,26);});if(extension.length){section(111,extension[0].nodes+'~50노드 추가 예측 — 기존 계산 기준');[['노드 수',1,2],['권장 크롤링 d',3,2],['권장 리스팅 d',5,2],['3일 목표 달성에 필요한 추가 d',7,3],['현재 인원 기준 예상 평균 리드타임',10,3]].forEach(([v,c,w])=>text(112,c,w,v,'#e7edf3',null,9));sheet.setRowHeight(112,38);extension.forEach((v,i)=>{const row=113+i;[[v.nodes+'개',1,2],[dayText(v.crawlD),3,2],[dayText(v.listingD),5,2],[additions(v),7,3],[leadText(v.predictedDays)+(v.predictedDays>lm.target?' (3일 초과)':''),10,3]].forEach(([x,c,w])=>text(row,c,w,x,i%2?'#ffffff':'#eaf0f5'));sheet.setRowHeight(row,28);});}sheet.getRange(1,1,height,12).setValues(grid);merges.forEach(args=>sheet.getRange(...args).merge());ss.setActiveSheet(sheet);
}
function crhQuantile_(values,p){const a=values.filter(Number.isFinite).slice().sort((a,b)=>a-b);if(!a.length)return null;const pos=(a.length-1)*p,i=Math.floor(pos);return a[i]+(a[Math.min(i+1,a.length-1)]-a[i])*(pos-i);}
function crhDispersion_(values){const a=values.filter(Number.isFinite),n=a.length,mean=n?a.reduce((x,y)=>x+y,0)/n:null,p25=crhQuantile_(a,0.25),p75=crhQuantile_(a,0.75);return {n,mean,cv:n>=2&&mean>0?Math.sqrt(a.reduce((s,x)=>s+(x-mean)*(x-mean),0)/n)/mean:null,p25,p75,gap:p25>0?p75/p25:null};}
function crhEquity_(parsed,c,o){
  const excluded=new Set(['silver']),exampleExcluded=new Set(['silver',...(o.excludedExampleWorkers||['Oberon','Igoon']).map(crhName_)]);parsed.crawlRecords.forEach(s=>exampleExcluded.add(s.name));Object.values(parsed.requests).forEach(r=>{if(r.creator)exampleExcluded.add(crhName_(r.creator));});
  const groups=new Map(),display=new Map();parsed.records.forEach(s=>{const m=s.day.slice(0,7);if(!['2026-10','2026-11'].includes(m)||excluded.has(s.name))return;display.set(s.name,s.worker);const key=JSON.stringify([s.name,m]);if(!groups.has(key))groups.set(key,{...crhBucket_(),bad:false,cvi:0});const g=groups.get(key);crhAdd_(g,s);g.bad=g.bad||!s.valid;if(parsed.requests[s.id]?.stage==='CRAWL_COMPLETED')g.cvi+=s.vi;});
  const people=[];display.forEach((worker,name)=>{const a=groups.get(JSON.stringify([name,'2026-10'])),b=groups.get(JSON.stringify([name,'2026-11']));if(!a||!b||a.bad||b.bad||a.days.size<(o.minRecordedDays||2)||b.days.size<(o.minRecordedDays||2))return;const oct=crhRate_(a.vi,crhDays_(a.days,c)),nov=crhRate_(b.vi,crhDays_(b.days,c));if(oct===null||nov===null||oct<0||nov<0)return;people.push({name,worker,oct,nov,ratio:crhRatio_(nov,oct),a,b,cShare:b.vi>0?b.cvi/b.vi:null});});
  people.sort((a,b)=>a.oct-b.oct||a.name.localeCompare(b.name));const cut=crhMedian_(people.map(p=>p.oct)),lower=people.filter(p=>p.oct<=cut),upper=people.filter(p=>p.oct>cut),pool=(ps,key)=>{let vi=0,d=0;ps.forEach(p=>{vi+=p[key].vi;d+=crhDays_(p[key].days,c);});return crhRate_(vi,d);};
  const before=crhDispersion_(people.map(p=>p.oct)),after=crhDispersion_(people.map(p=>p.nov)),lowOct=pool(lower,'a'),lowNov=pool(lower,'b'),highOct=pool(upper,'a'),highNov=pool(upper,'b');
  const groupGapBefore=crhRatio_(highOct,lowOct),groupGapAfter=crhRatio_(highNov,lowNov);
  return {upperNames:upper.map(p=>p.worker),lowerNames:lower.map(p=>p.worker),upperCount:upper.length,highGrowth:crhRatio_(highNov,highOct),groupGapBefore,groupGapAfter,groupGapReduction:groupGapBefore>0&&groupGapAfter!==null?1-groupGapAfter/groupGapBefore:null,minDays:o.minRecordedDays||2,exampleExcluded:Array.from(exampleExcluded),excluded:Array.from(excluded),count:people.length,cut,lowerCount:lower.length,improved:lower.filter(p=>p.nov>p.oct).length,lowOct,lowNov,lowGrowth:crhRatio_(lowNov,lowOct),highOct,highNov,before,after,cvReduction:before.cv>0&&after.cv!==null?1-after.cv/before.cv:null,rows:lower.filter(p=>!exampleExcluded.has(p.name)).slice(0,5).map(p=>({worker:p.worker,oct:p.oct,nov:p.nov,ratio:p.ratio,cShare:p.cShare,cShareBefore:p.a.vi>0?p.a.cvi/p.a.vi:null,octDays:p.a.days.size,novDays:p.b.days.size})),all:people};
}
function crhWeekdays_(start,end){if(!start||!end||start>end)return 0;let n=0;const d=new Date(start+'T00:00:00Z'),last=new Date(end+'T00:00:00Z');for(;d<=last;d.setUTCDate(d.getUTCDate()+1)){if(d.getUTCDay()!==0&&d.getUTCDay()!==6)n++;}return n;}
function crhCapacity_(parsed,c,o,summary,equity){
  const target=o.targetWorkdays===undefined?5:o.targetWorkdays,share=o.futureCrawlShare===undefined?1:o.futureCrawlShare,u=o.utilization===undefined?1:o.utilization;
  if(!(target>0)||!Number.isFinite(target)||!(share>=0&&share<=1)||!(u>0&&u<=1))throw Error('targetWorkdays>0, futureCrawlShare=0~1, utilization=0 초과 1 이하로 입력하세요.');
  for(const key of ['crawlerHeadcount','listerHeadcount'])if(o[key]!==null&&o[key]!==undefined&&(!Number.isInteger(o[key])||o[key]<1))throw Error(key+'는 1 이상의 인원 정수여야 합니다.');
  for(const key of ['currentCrawlers','currentListers'])if(o[key]!==null&&o[key]!==undefined&&(!Number.isFinite(o[key])||o[key]<0))throw Error(key+'는 0 이상의 전담 가능 인원(FTE)이어야 합니다.');
  const first='2026-11-01',workdays=crhWeekdays_(first,o.asOf),excluded=new Set(['silver']),cb=crhBucket_(),nb=crhBucket_(),all=crhBucket_();
  const minListingDays=o.minCapacityListingDays===undefined?5:o.minCapacityListingDays;if(!Number.isInteger(minListingDays)||minListingDays<1)throw Error('minCapacityListingDays는 1 이상의 정수여야 합니다.');
  const listingDates=new Map();parsed.records.filter(s=>s.day>=first&&s.day<=o.asOf&&!excluded.has(s.name)).forEach(s=>{if(!listingDates.has(s.name))listingDates.set(s.name,new Set());listingDates.get(s.name).add(s.day);});const eligibleListers=new Set(Array.from(listingDates).filter(([name,days])=>days.size>=minListingDays).map(([name])=>name));
  parsed.records.filter(s=>s.day>=first&&s.day<=o.asOf&&eligibleListers.has(s.name)).forEach(s=>{crhAdd_(all,s);crhAdd_(parsed.requests[s.id]?.stage==='CRAWL_COMPLETED'?cb:nb,s);});
  const cr=summary['2026-11'].crawlRate,lr=cb.days.size>=(o.minRecordedDays||2)?crhRate_(cb.vi,crhDays_(cb.days,c)):null,nr=nb.days.size>=(o.minRecordedDays||2)?crhRate_(nb.vi,crhDays_(nb.days,c)):null;
  const need=(q,speed)=>q===0?0:Number.isFinite(q)&&q>0&&speed>0?q/speed:null,add=(a,b)=>a===null||b===null?null:a+b;
  function effort(vi){return {crawl:need(vi===null?null:vi*share,cr),listing:add(need(vi===null?null:vi*share,lr),need(vi===null?null:vi*(1-share),nr))};}
  const known=Object.values(parsed.requests).filter(r=>{const d=laDay_(r.start);return d&&d<=o.asOf&&r.type!=='2P Lite 전환'&&!['DROP','CANCELLED','CANCELED'].includes(String(r.status||'').toUpperCase());}),incoming=known.filter(r=>laDay_(r.start)>=first&&r.node&&r.node!=='미지정'),sizes=incoming.filter(r=>laNumber_(r.total)&&r.total>0),average=sizes.length?sizes.reduce((n,r)=>n+r.total,0)/sizes.length:null;
  const map=new Map();incoming.forEach(r=>{if(!map.has(r.node))map.set(r.node,{node:r.node,count:0,vi:0,estimated:0,missing:0});const g=map.get(r.node);g.count++;if(laNumber_(r.total)&&r.total>0)g.vi+=r.total;else if(average!==null){g.vi+=average;g.estimated++;}else g.missing++;});
  const rows=Array.from(map.values()).map(g=>{const start=first,days=workdays,vi=g.missing?null:g.vi,demand=days>0&&vi!==null?vi/days:null,e=effort(demand);return {...g,start,days,vi,requestsPerDay:days>0?g.count/days:null,viPerDay:demand,crawlFte:e.crawl===null?null:e.crawl/u,listingFte:e.listing===null?null:e.listing/u};}).sort((a,b)=>(b.viPerDay||0)-(a.viPerDay||0)||a.node.localeCompare(b.node));
  const nodeDays=rows.reduce((n,r)=>n+r.days,0),valid=rows.every(r=>r.vi!==null&&r.days>0),volume=valid?rows.reduce((n,r)=>n+r.vi,0):null,perNodeVI=nodeDays>0&&volume!==null?volume/nodeDays:null,totalRequests=rows.reduce((n,r)=>n+r.count,0),perNodeRequests=nodeDays>0?totalRequests/nodeDays:null;
  const unit=effort(perNodeVI),cPer=unit.crawl===null?null:unit.crawl/u,lPer=unit.listing===null?null:unit.listing/u,observedC=workdays>0?summary['2026-11'].crawlD/workdays:null,observedL=workdays>0?crhDays_(all.days,c)/workdays:null,currentC=o.currentCrawlers===null||o.currentCrawlers===undefined?observedC:o.currentCrawlers,currentL=o.currentListers===null||o.currentListers===undefined?observedL:o.currentListers;
  const capacity=(available,unit)=>unit===0?Infinity:available!==null&&unit>0?available/unit:null,cCapacity=capacity(currentC,cPer),lCapacity=capacity(currentL,lPer),limit=cCapacity===null||lCapacity===null?null:Number.isFinite(Math.min(cCapacity,lCapacity))?Math.max(0,Math.floor(Math.min(cCapacity,lCapacity)+1e-9)):null;
  const hardC=capacity(currentC,cPer===null?null:cPer*u),hardL=capacity(currentL,lPer===null?null:lPer*u),hardLimit=hardC===null||hardL===null?null:Number.isFinite(Math.min(hardC,hardL))?Math.max(0,Math.floor(Math.min(hardC,hardL)+1e-9)):null;
  const crawlerPerson=o.crawlerHeadcount>0&&currentC>0?currentC/o.crawlerHeadcount:1,listerPerson=o.listerHeadcount>0&&currentL>0?currentL/o.listerHeadcount:1;
  const batches=[1,5,10].map(count=>{const e=effort(average===null?null:average*count);return {count,crawlD:e.crawl,listingD:e.listing,crawlers:e.crawl===null?null:e.crawl/(target*u),listers:e.listing===null?null:e.listing/(target*u)};});
  const actualC=rows.every(r=>r.crawlFte!==null)?rows.reduce((n,r)=>n+r.crawlFte,0):null,actualL=rows.every(r=>r.listingFte!==null)?rows.reduce((n,r)=>n+r.listingFte,0):null,spareC=actualC===null||currentC===null?null:currentC-actualC,spareL=actualL===null||currentL===null?null:currentL-actualL,extraC=capacity(spareC,cPer),extraL=capacity(spareL,lPer),extra=extraC===null||extraL===null?null:Number.isFinite(Math.min(extraC,extraL))?Math.max(0,Math.floor(Math.min(extraC,extraL)+1e-9)):null;
  const stageDays=(d,capacity)=>d===0?0:d!==null&&capacity>0?d*target/capacity:null;
  const nodeStaffing=nodes=>{const cf=cPer===null?null:nodes*cPer,lf=lPer===null?null:nodes*lPer;const crawlProcessingDays=stageDays(cf,currentC),listingProcessingDays=stageDays(lf,currentL),processingDays=crawlProcessingDays===null||listingProcessingDays===null?null:Math.max(crawlProcessingDays,listingProcessingDays);return {nodes,crawlers:cf,listers:lf,crawlProcessingDays,listingProcessingDays,processingDays,addC:cf===null||currentC===null?null:Math.max(0,cf-currentC),addL:lf===null||currentL===null?null:Math.max(0,lf-currentL)};};
  const scenarios=Array.from(new Set([rows.length,rows.length+1,...(extra!==null?[rows.length+extra,rows.length+extra+1]:[]),rows.length+3,rows.length+5])).slice(0,4).map(nodeStaffing),nodeSteps=Array.from({length:6},(_,i)=>nodeStaffing(rows.length+i)),boundary=extra!==null&&spareC>=0&&spareL>=0?[nodeStaffing(rows.length+extra),nodeStaffing(rows.length+extra+1)]:[];
  const expansionSteps=limit!==null?Array.from({length:6},(_,i)=>nodeStaffing(limit+i)):nodeSteps;
  const result={crawlNodeLimit:cCapacity,listingNodeLimit:lCapacity,listingHandledVI:all.vi,listingRequestIds:Array.from(all.requests),listingWorkers:Array.from(eligibleListers),incomingVI:volume,target,share,u,workdays,expansionSteps,minListingDays,eligibleListerCount:eligibleListers.size,excludedListerCount:listingDates.size-eligibleListers.size,crawlerHeadcount:o.crawlerHeadcount||null,listerHeadcount:o.listerHeadcount||null,crawlerPerson,listerPerson,hardLimit,average,rates:{crawl:cr,listing:lr,manual:nr},nodeSteps,boundary,rows,totalRequests,nodeDays,perNodeRequests,perNodeVI,cPer,lPer,currentC,currentL,inferredC:o.currentCrawlers===null||o.currentCrawlers===undefined,inferredL:o.currentListers===null||o.currentListers===undefined,limit,extra,overloaded:spareC!==null&&spareL!==null&&(spareC<0||spareL<0),actualC,actualL,batches,scenarios,excludedIncoming:Object.values(parsed.requests).filter(r=>{const d=laDay_(r.start);return !d||d>o.asOf;}).length};
  result.observedLead=crhObservedLead_(parsed,result,o);result.supply=crhSupply_(parsed,result,c,o);result.leadTime=crhFlowLead_(parsed,result,o);result.supplyBalance=crhSupplyBalance_(result);return result;
}
// Observed completed-request lead times. Never used to inflate forecast service rates.
function crhObservedLead_(parsed,p,o){
  const first='2026-11-01',samples=[],requestScope=Array.isArray(p.listingRequestIds)?new Set(p.listingRequestIds):null;
  let rejected=0,blankNoHold=0;
  Object.values(parsed.requests).forEach(r=>{
    if(requestScope&&!requestScope.has(r.id))return;
    const end=laDay_(r.end);if(String(r.status||'').trim().toUpperCase()!=='DONE'||r.type==='2P Lite 전환'||!end||end<first||end>o.asOf)return;
    if(!laNumber_(r.start)||!laNumber_(r.end)||r.start<=0||r.end<r.start){rejected++;return;}
    const elapsed=r.end-r.start;let hold=r.blocked;
    const empty=v=>v===''||v===null||v===undefined;
    // The operation script leaves this field blank for requests never put on hold.
    if(empty(hold)&&r.holdMarkersAvailable&&empty(r.blockedAt)&&empty(r.resumedAt)){hold=0;blankNoHold++;}
    if(!laNumber_(hold)||hold<0||hold>elapsed*24+1e-8){rejected++;return;}
    samples.push(Math.max(0,elapsed-hold/24));
  });
  return {sampleCount:samples.length,observedMean:samples.length?samples.reduce((a,b)=>a+b,0)/samples.length:null,rejected,blankNoHold};
}
// Legacy stationary queue reference retained for regression, not called by the report.
function crhLeadTime_(parsed,p,o){
  const target=o.targetLeadCalendarDays===undefined?7:o.targetLeadCalendarDays;
  if(!Number.isFinite(target)||target<=0)throw Error('targetLeadCalendarDays는 0보다 커야 합니다.');
  const calendarDays=Number(o.asOf.slice(8,10)),stats=crhObservedLead_(parsed,p,o),observed=stats.observedMean,rejected=stats.rejected,blankNoHold=stats.blankNoHold;
  const n=p.rows.length,perNodeArrival=n>0&&calendarDays>0?p.totalRequests/n/calendarDays:null;
  const availability=calendarDays>0?p.workdays/calendarDays:null,share=p.share,average=p.average;
  const listingWork=average>0?(share===0?0:p.rates.listing>0?share*average/p.rates.listing:null):null;
  const manualWork=average>0?(share===1?0:p.rates.manual>0?(1-share)*average/p.rates.manual:null):null;
  const totalListingWork=listingWork===null||manualWork===null?null:listingWork+manualWork;
  const rawC=share===0?0:average>0&&p.rates.crawl>0?availability*p.rates.crawl/average:null;
  const rawL=totalListingWork>0?availability/totalListingWork:null;
  const base={target,sampleCount:stats.sampleCount,observedMean:observed,rejected,blankNoHold,calendarDays,availability,perNodeArrival,currentNodes:n,currentC:p.currentC,currentL:p.currentL};
  if(!(perNodeArrival>0)||!(rawL>0)||share>0&&!(rawC>0)||p.currentC===null||p.currentL===null)return {...base,valid:false,reason:'유입·요청 크기·역할별 생산성 표본 부족',rows:[],limit:null};
  function wait(nodes,dc,dl,kc,kl){
    if(dc===null||dl===null||dc<0||dl<0)return null;
    const arrival=nodes*perNodeArrival,gapC=share===0?Infinity:kc*dc-share*arrival,gapL=kl*dl-arrival;
    if(gapC<=0||gapL<=0)return Infinity;
    return (share===0?0:share/gapC)+1/gapL;
  }
  let factor=1,calibrated=false,fixedDelayDays=0,calibrationMode='raw';
  const rawBaseline=wait(n,p.currentC,p.currentL,rawC,rawL);
  if(observed>0&&Number.isFinite(rawBaseline)&&rawBaseline<=observed){fixedDelayDays=observed-rawBaseline;calibrated=true;calibrationMode='delay-offset';}
  else if(observed>0&&p.currentL>0&&(share===0||p.currentC>0)){
    const arrival=n*perNodeArrival,minFactor=Math.max(share===0?0:share*arrival/(rawC*p.currentC),arrival/(rawL*p.currentL));
    let lo=minFactor*(1+1e-10),hi=Math.max(1,lo*2);
    for(let i=0;i<80&&wait(n,p.currentC,p.currentL,rawC*hi,rawL*hi)>observed;i++)hi*=2;
    if(Number.isFinite(hi)&&wait(n,p.currentC,p.currentL,rawC*hi,rawL*hi)<=observed){
      for(let i=0;i<90;i++){const mid=(lo+hi)/2;if(wait(n,p.currentC,p.currentL,rawC*mid,rawL*mid)>observed)lo=mid;else hi=mid;}
      factor=hi;calibrated=true;calibrationMode='capacity-scale';
    }
  }
  const kc=rawC*factor,kl=rawL*factor,lead=(nodes,dc=p.currentC,dl=p.currentL)=>{const value=wait(nodes,dc,dl,kc,kl);return value===null?null:fixedDelayDays+value;};
  // Maximum nodes at fixed current d with E[hold-excluded request lead time] <= target.
  let continuousLimit=0,limit=0;
  if(lead(0)<=target){
    let lo=0,hi=Math.min(share===0?Infinity:kc*p.currentC/(share*perNodeArrival),kl*p.currentL/perNodeArrival);
    for(let i=0;i<90;i++){const mid=(lo+hi)/2;if(lead(mid)<=target)lo=mid;else hi=mid;}
    continuousLimit=lo;limit=Math.max(0,Math.floor(lo+1e-9));
    while(limit>0&&lead(limit)>target+1e-8)limit--;
    while(lead(limit+1)<=target+1e-9)limit++;
  }
  function proportional(nodes){
    if(!(p.currentL>0)||share>0&&!(p.currentC>0))return null;
    let lo=0,hi=1;
    for(let i=0;i<80&&lead(nodes,p.currentC*hi,p.currentL*hi)>target;i++)hi*=2;
    if(!Number.isFinite(hi)||lead(nodes,p.currentC*hi,p.currentL*hi)>target)return null;
    for(let i=0;i<90;i++){const mid=(lo+hi)/2;if(lead(nodes,p.currentC*mid,p.currentL*mid)>target)lo=mid;else hi=mid;}
    return hi;
  }
  // Minimize added d, keeping each current role's allocation as a lower bound.
  // Convex optimum: excess service gap x_i = sqrt(p_i*k_i) * sum(sqrt(p_j/k_j)) / T.
  function minimumAdded(nodes){
    const arrival=nodes*perNodeArrival,roles=[];
    if(share>0)roles.push({key:'crawl',visit:share,k:kc,lambda:share*arrival,floor:p.currentC});
    roles.push({key:'listing',visit:1,k:kl,lambda:arrival,floor:p.currentL});
    const fixed=new Map();let allocation=new Map();
    for(let iteration=0;iteration<roles.length+1;iteration++){
      const free=roles.filter(r=>!fixed.has(r.key));
      const fixedDelay=roles.filter(r=>fixed.has(r.key)).reduce((s,r)=>s+r.visit/(r.k*r.floor-r.lambda),0),remaining=target-fixedDelayDays-fixedDelay;
      if(!(remaining>0))return null;
      const total=free.reduce((s,r)=>s+Math.sqrt(r.visit/r.k),0);allocation=new Map(fixed);
      free.forEach(r=>allocation.set(r.key,r.lambda/r.k+(total/remaining)*Math.sqrt(r.visit/r.k)));
      const violations=free.filter(r=>allocation.get(r.key)<r.floor-1e-10);
      if(!violations.length)break;
      violations.forEach(r=>fixed.set(r.key,r.floor));
    }
    return {crawl:share===0?0:Math.max(p.currentC,allocation.get('crawl')),listing:Math.max(p.currentL,allocation.get('listing'))};
  }
  function scenario(nodes){
    if(nodes===0)return {nodes:0,predictedDays:null,crawlD:0,listingD:0,addC:0,addL:0,achievedDays:null};
    const predicted=lead(nodes),scale=predicted<=target?proportional(nodes):null;
    const allocation=scale!==null?{crawl:share===0?0:p.currentC*scale,listing:p.currentL*scale}:minimumAdded(nodes);
    return {nodes,predictedDays:predicted,crawlD:allocation?allocation.crawl:null,listingD:allocation?allocation.listing:null,
      addC:allocation?Math.max(0,allocation.crawl-p.currentC):null,addL:allocation?Math.max(0,allocation.listing-p.currentL):null,
      achievedDays:allocation?lead(nodes,allocation.crawl,allocation.listing):null};
  }
  const current=scenario(n),currentScale=proportional(n),spareRatio=currentScale===null?null:Math.max(0,1-currentScale);
  const counts=Array.from(new Set([n,limit,limit+1,limit+2,limit+3,limit+4,limit+5])).slice(0,6);
  return {...base,valid:true,calibrated,calibrationMode,fixedDelayDays,goalFloorExceeded:fixedDelayDays>=target,calibrationFactor:factor,calibrationSource:calibrationMode==='delay-offset'?'실제 홀드 제외 평균과의 차이를 기본 지연으로 보정':calibrationMode==='capacity-scale'?'실제 홀드 제외 평균에 유효 처리 속도를 보정':'실제 평균 보정 없는 VI/d 대기모형',
    rawRates:{crawl:rawC,listing:rawL},effectiveRates:{crawl:kc,listing:kl},current,continuousLimit,limit,extraNodes:Math.max(0,limit-n),
    spareC:share===0?p.currentC:spareRatio===null?null:p.currentC*spareRatio,spareL:spareRatio===null?null:p.currentL*spareRatio,spareRatio,
    daysBelowTarget:Number.isFinite(current.predictedDays)?Math.max(0,target-current.predictedDays):0,rows:counts.map(scenario)};
}
function crhISOAdd_(day,n){return new Date(Date.parse(day+'T00:00:00Z')+n*86400000).toISOString().slice(0,10);}
function crhSupply_(parsed,p,c,o){
  const snapshot=o.snapshotDay||o.asOf,start=o.forecastStart||crhISOAdd_(o.asOf,1),asOf=o.asOf,first='2026-11-01';
  const dates=[];for(let day=asOf;dates.length<5;day=crhISOAdd_(day,-1)){if(crhWeekdays_(day,day))dates.unshift(day);}
  const recent=new Set(dates),latest=new Map(),actualDays=new Map(),daysByRequest=new Map(),monthlyDays=new Map(),recentDays=new Map();
  (parsed.crawlEvidenceAll||parsed.crawlRecords).filter(s=>s.name!=='silver').forEach(s=>{const old=latest.get(s.id);if(!old||old.day<s.day)latest.set(s.id,s);if(s.day<=asOf){if(!daysByRequest.has(s.id))daysByRequest.set(s.id,[]);daysByRequest.get(s.id).push(s);}if(s.day>=first&&s.day<=asOf){const key=JSON.stringify([s.name,s.day]);actualDays.set(key,{day:s.day,weight:crhWeight_(c,s.name)});}});
  let recentVI=0,recentRequests=0,recentFallback=0,recentFallbackD=0,recentD=0,monthlyVI=0,monthlyFallbackD=0;const recentDates=new Set();actualDays.forEach(v=>{if(recent.has(v.day)){recentD+=v.weight;recentDates.add(v.day);}});
  Object.values(parsed.requests).forEach(r=>{if(r.stage!=='CRAWL_COMPLETED'||crhName_(r.creator)==='silver'||(c.external||new Set()).has(crhName_(r.creator)))return;const session=latest.get(r.id),day=session?session.day:laDay_(r.workStart);if(day&&day>=first&&day<=asOf&&laNumber_(r.total)&&r.total>=0){monthlyVI+=r.total;if(session)(daysByRequest.get(r.id)||[]).forEach(d=>monthlyDays.set(JSON.stringify([d.name,d.day]),crhWeight_(c,d.name)));else monthlyFallbackD+=crhWeight_(c,r.creator);}if(recent.has(day)&&session)(daysByRequest.get(r.id)||[]).forEach(d=>recentDays.set(JSON.stringify([d.name,d.day]),crhWeight_(c,d.name)));if(!recent.has(day)||!laNumber_(r.total)||r.total<0)return;recentVI+=r.total;recentRequests++;if(!session){recentFallback++;recentFallbackD+=crhWeight_(c,r.creator);recentDates.add(day);}});
  const recentRecordedD=recentD;actualDays.forEach((v,key)=>{monthlyDays.set(key,v.weight);if(recent.has(v.day))recentDays.set(key,v.weight);});recentD=Array.from(recentDays.values()).reduce((n,v)=>n+v,0)+recentFallbackD;
  const monthlyD=Array.from(monthlyDays.values()).reduce((n,v)=>n+v,0)+monthlyFallbackD,monthlyRate=monthlyD>0?monthlyVI/monthlyD:null;
  const recentRate=recentD>0?recentVI/recentD:null,credibleRecent=recentRate>0&&recentRequests>=3&&recentDates.size>=3&&recentFallback===0;
  const crawlRate=credibleRecent?recentRate:monthlyRate,listingRate=p.rates.listing,manualRate=p.rates.manual>0?p.rates.manual:listingRate;
  const recentListingVI=parsed.records.filter(s=>recent.has(s.day)&&s.name!=='silver'&&parsed.requests[s.id]?.stage==='CRAWL_COMPLETED').reduce((n,s)=>n+s.vi,0);
  const doneByRequest=new Map();parsed.records.forEach(s=>doneByRequest.set(s.id,(doneByRequest.get(s.id)||0)+s.vi));
  const pending=[],ready=[];let pendingVI=0,readyVI=0,manualVI=0,heldVI=0,estimatedTotal=0,estimatedDone=0,invalid=0;
  Object.values(parsed.requests).forEach(r=>{
    const status=String(r.status||'').trim().toUpperCase();if(!status||['DONE','DROP','CANCELLED','CANCELED'].includes(status)||r.type==='2P Lite 전환')return;
    const requested=laDay_(r.start);if(requested&&requested>snapshot)return;
    const total=laNumber_(r.total)&&r.total>0?r.total:p.average;if(!(total>0)){invalid++;return;}if(!(laNumber_(r.total)&&r.total>0))estimatedTotal++;
    const knownDone=laNumber_(r.listingDone)&&r.listingDone>=0,done=knownDone?r.listingDone:Math.max(0,doneByRequest.get(r.id)||0);if(!knownDone)estimatedDone++;
    if(done>total){invalid++;return;}const remaining=total-done;if(remaining<=0)return;if(status==='ON HOLD'){heldVI+=remaining;return;}
    const job={id:r.id,listingVI:remaining,order:laNumber_(r.start)?r.start:0};
    if(r.stage!=='CRAWL_COMPLETED'&&(r.crawlRequired||r.stage.startsWith('CRAWL_'))){pending.push({...job,crawlVI:total});pendingVI+=total;}
    else{const crawled=r.stage==='CRAWL_COMPLETED';ready.push({...job,crawled});if(crawled)readyVI+=remaining;else manualVI+=remaining;}
  });
  pending.sort((a,b)=>a.order-b.order||a.id.localeCompare(b.id));ready.sort((a,b)=>a.order-b.order||a.id.localeCompare(b.id));
  const listingCapacity=listingRate>0?p.currentL*listingRate:null,crawlCapacity=crawlRate>0?p.currentC*crawlRate:null;
  const operationalNodes=o.currentOperationalNodes===undefined?Math.max(1,p.rows.length):o.currentOperationalNodes;
  if(!Number.isInteger(operationalNodes)||operationalNodes<1)throw Error('currentOperationalNodes는 1 이상의 정수여야 합니다.');
  const perNodeVI=p.workdays>0&&p.incomingVI!==null?p.incomingVI/p.workdays/operationalNodes:null;
  const stress=o.demandStressMultiplier===undefined?1.2:o.demandStressMultiplier;if(!Number.isFinite(stress)||stress<1)throw Error('demandStressMultiplier는 1 이상이어야 합니다.');
  const readyDays=listingCapacity>0?readyVI/listingCapacity:null;
  const forecastWorkdays=crhWeekdays_(start,crhISOAdd_(start,(o.forecastCalendarDays||28)-1)),forecastPerNodeVI=forecastWorkdays>0&&p.average>0?p.totalRequests/operationalNodes/Number(asOf.slice(8,10))*(o.forecastCalendarDays||28)*p.average/forecastWorkdays:null;
  const normal=nodes=>({nodes,incomingVI:forecastPerNodeVI===null?null:nodes*forecastPerNodeVI,steadyC:forecastPerNodeVI!==null&&crawlRate>0?nodes*forecastPerNodeVI*p.share/crawlRate:null,stressC:forecastPerNodeVI!==null&&crawlRate>0?nodes*forecastPerNodeVI*p.share*stress/crawlRate:null});
  const octNodes=new Set();let octVI=0,octCount=0,octEstimated=0;
  Object.values(parsed.requests).forEach(r=>{const day=laDay_(r.start);if(!day||day<'2026-10-01'||day>'2026-10-31'||!r.node||r.node==='미지정'||r.type==='2P Lite 전환'||['DROP','CANCELLED','CANCELED'].includes(String(r.status||'').toUpperCase()))return;octNodes.add(r.node.trim().toLowerCase());octCount++;if(laNumber_(r.total)&&r.total>0)octVI+=r.total;else if(p.average>0){octVI+=p.average;octEstimated++;}});
  const octPerNodeVI=octNodes.size&&octVI>0?octVI/octNodes.size/crhWeekdays_('2026-10-01','2026-10-31'):null;
  return {octPerNodeVI,octNodeCount:octNodes.size,octCount,octEstimated,snapshot,start,recentFrom:dates[0],recentTo:dates[4],recentVI,recentListingVI,recentRequests,recentFallback,recentD,recentRecordedD,recentRate,crawlRate,monthlyCrawlRate:monthlyRate,monthlyVI,monthlyD,rateSource:credibleRecent?'최근 5근무일 실적':'11월 실적 (최근 표본 부족/귀속 추정)',listingRate,manualRate,manualRateFallback:!(p.rates.manual>0),pending,ready,pendingVI,readyVI,manualVI,heldVI,estimatedTotal,estimatedDone,invalid,operationalNodes,observedNodeLabels:p.rows.length,perNodeVI,forecastPerNodeVI,crawlCapacity,listingCapacity,readyDays,feedCoverage:listingCapacity>0&&crawlCapacity!==null?crawlCapacity/listingCapacity:null,stress,normal12:normal(12),normal17:normal(17)};
}
// Flow balance, not a request-delay simulation. All future targets must be crawled.
function crhSupplyBalance_(p){
  const s=p.supply,positive=v=>Number.isFinite(v)&&v>0;
  const base={valid:false,rows:[],recentCrawlVI:s.recentVI/5,recentListingVI:s.recentListingVI/5,recentNetVI:(s.recentVI-s.recentListingVI)/5,recordedCrawlD:s.recentRecordedD/5,readyVI:s.readyVI,pendingVI:s.pendingVI,readyDays:s.readyDays,recentFallback:s.recentFallback};
  if(p.share!==1||!positive(s.forecastPerNodeVI)||!positive(s.crawlRate)||!positive(s.listingRate)||!positive(p.currentC)||!positive(p.currentL))return base;
  const c=p.currentC*s.crawlRate,l=p.currentL*s.listingRate;
  const slowC=positive(s.monthlyCrawlRate)?Math.min(s.crawlRate,s.monthlyCrawlRate):s.crawlRate;
  const rows=Array.from({length:6},(_,i)=>{
    const nodes=s.operationalNodes+i,incoming=nodes*s.forecastPerNodeVI,throughput=Math.min(incoming,c,l),demandGap=Math.max(0,l-incoming),crawlGap=Math.max(0,Math.min(incoming,l)-c);
    return {nodes,incoming,crawlCapacity:c,listingCapacity:l,throughput,demandGapVI:demandGap,crawlGapVI:crawlGap,demandIdleD:demandGap/s.listingRate,crawlIdleD:crawlGap/s.listingRate,backlogGrowthVI:Math.max(0,incoming-throughput),crawlDForIncoming:incoming/s.crawlRate,listingDForIncoming:incoming/s.listingRate,crawlDForFullListing:l/s.crawlRate,crawlMarginVI:c-Math.min(incoming,l),slowCrawlCapacity:p.currentC*slowC,slowCrawlGapVI:Math.max(0,Math.min(incoming,l)-p.currentC*slowC),slowCrawlDForIncoming:incoming/slowC};
  });
  return {...base,valid:true,rows,crawlRate:s.crawlRate,listingRate:s.listingRate,slowCrawlRate:slowC,crawlCapacity:c,listingCapacity:l,crawlDForFullListing:l/s.crawlRate,fullListingNodes:l/s.forecastPerNodeVI,crawlLimitNodes:c/s.forecastPerNodeVI,observedSupplyCoverage:s.recentListingVI>0?s.recentVI/s.recentListingVI:null,rateSource:s.rateSource};
}
// Add workdays to fractional calendar-day time; weekends have zero capacity.
function crhAdvanceWork_(time,work,startWeekday){
  if(!Number.isFinite(time)||!Number.isFinite(work))return Infinity;if(work<=1e-12)return time;
  let t=time,left=work;
  while(left>1e-10){
    const whole=Math.floor(t+1e-12),fraction=Math.max(0,t-whole),weekday=(startWeekday+whole)%7;
    if(weekday===0||weekday===6){t=whole+(weekday===6?2:1);continue;}
    if(fraction<1e-10&&left>5){const weeks=Math.floor((left-1e-10)/5);if(weeks>0){t+=weeks*7;left-=weeks*5;continue;}}
    const available=1-fraction;if(left<=available+1e-10)return t+left;left-=available;t=whole+1;
  }return t;
}
function crhWorkClock_(time,startWeekday){const whole=Math.floor(time),weeks=Math.floor(whole/7);let days=weeks*5;for(let i=weeks*7;i<whole;i++){const w=(startWeekday+i)%7;if(w!==0&&w!==6)days++;}const w=(startWeekday+whole)%7;return days+(w!==0&&w!==6?time-whole:0);}
function crhFlowLead_(parsed,p,o){
  const s=p.supply,anchor=p.observedLead||p.stationaryLeadTime||crhObservedLead_(parsed,p,o),target=o.targetLeadCalendarDays===undefined?3:o.targetLeadCalendarDays,horizon=o.forecastCalendarDays===undefined?28:o.forecastCalendarDays;
  if(!Number.isFinite(target)||target<=0||!Number.isInteger(horizon)||horizon<7||horizon>90)throw Error('리드타임 목표는 양수, forecastCalendarDays는 7~90 정수여야 합니다.');
  const n=s.operationalNodes,calendarDays=Number(o.asOf.slice(8,10)),arrivalPerNode=calendarDays>0?p.totalRequests/n/calendarDays:null;
  const base={target,horizon,currentNodes:n,currentC:p.currentC,currentL:p.currentL,sampleCount:anchor.sampleCount,observedMean:anchor.observedMean,calibrated:false,calibrationFactor:1,snapshot:s.snapshot,forecastStart:s.start};
  if(!(arrivalPerNode>0)||!(p.average>0)||!(s.listingRate>0)||p.share>0&&!(s.crawlRate>0))return {...base,valid:false,rows:[],limit:null,reason:'유입·생산성 표본 부족'};
  const weekdayCounts=Array(7).fill(0),weekdayExposure=Array(7).fill(0);
  for(let day='2026-11-01';day<=o.asOf;day=crhISOAdd_(day,1))weekdayExposure[new Date(day+'T00:00:00Z').getUTCDay()]++;
  Object.values(parsed.requests).forEach(r=>{const day=laDay_(r.start);if(day&&day>='2026-11-01'&&day<=o.asOf&&r.node&&r.node!=='미지정'&&r.type!=='2P Lite 전환'&&!['DROP','CANCELLED','CANCELED'].includes(String(r.status||'').toUpperCase()))weekdayCounts[new Date(day+'T00:00:00Z').getUTCDay()]++;});
  const hasWeekdayProfile=weekdayCounts.some(v=>v>0),startDow=new Date(s.start+'T00:00:00Z').getUTCDay(),dayMass=Array.from({length:horizon},(_,i)=>{const w=(startDow+i)%7;return hasWeekdayProfile?weekdayCounts[w]/Math.max(1,weekdayExposure[w])/n:arrivalPerNode;}),forecastMass=dayMass.reduce((a,b)=>a+b,0);
  const forecastWorkdays=crhWeekdays_(s.start,crhISOAdd_(s.start,horizon-1));s.forecastPerNodeVI=forecastMass*p.average/forecastWorkdays;
  const normalDemandMultiplier=s.octPerNodeVI>0&&s.forecastPerNodeVI>0?Math.max(1,s.octPerNodeVI/s.forecastPerNodeVI):1;s.normalDemandMultiplier=normalDemandMultiplier;s.normalPerNodeVI=s.forecastPerNodeVI*normalDemandMultiplier;
  for(const nodes of [12,17]){const row=s['normal'+nodes]||(s['normal'+nodes]={nodes});row.incomingVI=nodes*s.normalPerNodeVI;row.steadyC=p.share===0?0:row.incomingVI*p.share/s.crawlRate;row.stressC=row.steadyC*s.stress;}
  const startWeekday=new Date(s.start+'T00:00:00Z').getUTCDay(),cache=new Map();
  const simulate=(nodes,dc,dl,normalised=false)=>{
    const key=[nodes,dc.toPrecision(12),dl.toPrecision(12),normalised].join('|');if(cache.has(key))return cache.get(key);
    if(nodes===0)return {mean:null,firstMean:null,lastMean:null,meanWaitForCrawl:null};
    const expected=nodes*forecastMass*(normalised?normalDemandMultiplier:1),count=Math.max(1,Math.round(expected)),vi=p.average,arrivals=[];
    let order=0,vc=0,vl=0,t=0,nextArrival=0,completed=0,feedIdle=0,noWorkIdle=0;
    const cHeap=[],lHeap=[],leads=Array(count),cWait=Array(count),first=[],last=[];
    function push(heap,item){heap.push(item);let i=heap.length-1;while(i>0){const parent=(i-1)>>1;if(heap[parent].threshold<=item.threshold)break;heap[i]=heap[parent];i=parent;}heap[i]=item;}
    function pop(heap){const top=heap[0],tail=heap.pop();if(heap.length){let i=0;while(i*2+1<heap.length){let child=i*2+1;if(child+1<heap.length&&heap[child+1].threshold<heap[child].threshold)child++;if(tail.threshold<=heap[child].threshold)break;heap[i]=heap[child];i=child;}heap[i]=tail;}return top;}
    const list=job=>push(lHeap,{...job,threshold:vl+job.listWork});
    const crawl=job=>job.crawlWork>0?push(cHeap,{...job,threshold:vc+job.crawlWork}):list({...job,crawlWait:0});
    if(!normalised){s.pending.forEach(job=>crawl({arrival:0,forecast:false,crawlWork:job.crawlVI/s.crawlRate,listWork:job.listingVI/s.listingRate,order:order++}));s.ready.forEach(job=>list({arrival:0,forecast:false,listWork:job.listingVI/(job.crawled?s.listingRate:s.manualRate),order:order++}));}
    let arrivalDay=0,cumulative=0;for(let i=0;i<count;i++){const quantile=(i+0.5)*forecastMass/count;while(arrivalDay<horizon-1&&cumulative+dayMass[arrivalDay]<=quantile){cumulative+=dayMass[arrivalDay];arrivalDay++;}const arrival=arrivalDay+(dayMass[arrivalDay]>0?(quantile-cumulative)/dayMass[arrivalDay]:0.5);arrivals.push({arrival,forecast:true,index:i,crawlWork:p.share===0?0:vi*p.share/s.crawlRate,listWork:vi*(p.share/s.listingRate+(1-p.share)/s.manualRate),order:order++});}
    while(completed<count||t<horizon-1e-10){
      const ca=cHeap.length&&dc>0?crhAdvanceWork_(t,Math.max(0,cHeap[0].threshold-vc)*cHeap.length/dc,startWeekday):Infinity;
      const la=lHeap.length&&dl>0?crhAdvanceWork_(t,Math.max(0,lHeap[0].threshold-vl)*lHeap.length/dl,startWeekday):Infinity;
      const next=Math.min(nextArrival<count?arrivals[nextArrival].arrival:Infinity,ca,la,t<horizon-1e-10?horizon:Infinity);
      if(!Number.isFinite(next)){for(let i=0;i<count;i++)if(leads[i]===undefined){leads[i]=Infinity;cWait[i]=Infinity;}break;}
      const work=crhWorkClock_(next,startWeekday)-crhWorkClock_(t,startWeekday),within=crhWorkClock_(Math.min(next,horizon),startWeekday)-crhWorkClock_(Math.min(t,horizon),startWeekday);
      if(!lHeap.length){if(cHeap.length)feedIdle+=within;else noWorkIdle+=within;}
      if(cHeap.length)vc+=dc*work/cHeap.length;if(lHeap.length)vl+=dl*work/lHeap.length;if(cHeap.length&&ca===next)vc=Math.max(vc,cHeap[0].threshold);if(lHeap.length&&la===next)vl=Math.max(vl,lHeap[0].threshold);t=next;
      while(cHeap.length&&cHeap[0].threshold<=vc+1e-8){const job=pop(cHeap);list({...job,crawlWait:t-job.arrival});}
      while(lHeap.length&&lHeap[0].threshold<=vl+1e-8){const job=pop(lHeap);if(job.forecast&&leads[job.index]===undefined){leads[job.index]=Math.max(0,t-job.arrival);cWait[job.index]=job.crawlWait||0;completed++;}}
      while(nextArrival<count&&arrivals[nextArrival].arrival<=t+1e-10)crawl(arrivals[nextArrival++]);
    }
    for(let i=0;i<count;i++){if(arrivals[i].arrival<horizon/2)first.push(leads[i]);else last.push(leads[i]);}
    const average=a=>a.length?a.reduce((n,v)=>n+v,0)/a.length:null,workdays=crhWorkClock_(horizon,startWeekday);
    const result={mean:average(leads),firstMean:average(first),lastMean:average(last),meanWaitForCrawl:average(cWait),expectedRequests:expected,simulatedRequests:count,listingFeedWaitRatio:workdays>0?feedIdle/workdays:null,listingNoWorkRatio:workdays>0?noWorkIdle/workdays:null};cache.set(key,result);return result;
  };
  const need=(nodes,normalised=false)=>{const incoming=nodes*s.forecastPerNodeVI*(normalised?normalDemandMultiplier:1);return {crawl:p.share===0?0:incoming*p.share/s.crawlRate,listing:incoming*(p.share/s.listingRate+(1-p.share)/s.manualRate)};};
  const feedFloor=nodes=>{if(!(s.pendingVI>0)||!(s.readyDays<1)||p.share===0)return 0;const incoming=nodes*forecastMass*p.average,cIncoming=incoming*p.share,listerWork=Math.max(0,p.currentL*forecastWorkdays-(s.manualVI+incoming*(1-p.share))/s.manualRate),cAbsorption=listerWork*s.listingRate,available=s.pendingVI+s.readyVI+cIncoming;return Math.max(0,Math.min(cAbsorption,available)-s.readyVI)/(forecastWorkdays*s.crawlRate);};
  const stable=(nodes,dc,dl,normalised=false)=>{const w=need(nodes,normalised);return dc+1e-9>=w.crawl&&dl+1e-9>=w.listing;};
  function allocation(nodes,normalised=false){
    const w=need(nodes,normalised),supplyFloor=normalised?0:feedFloor(nodes),cf=Math.max(p.currentC,w.crawl*1.001,supplyFloor),lf=Math.max(p.currentL,w.listing*1.001),now=simulate(nodes,p.currentC,p.currentL,normalised);
    const evaluate=(c,l)=>simulate(nodes,c,l,normalised).mean;
    if(now.mean<=target&&stable(nodes,p.currentC,p.currentL,normalised)&&supplyFloor<=p.currentC){
      let lo=Math.max(p.share===0?0:w.crawl/p.currentC,w.listing/p.currentL,(p.currentC>0?supplyFloor/p.currentC:0))*1.001,hi=1;lo=Math.min(lo,1);
      for(let i=0;i<23;i++){const m=(lo+hi)/2;if(evaluate(p.currentC*m,p.currentL*m)<=target)hi=m;else lo=m;}
      return {crawl:p.share===0?0:p.currentC*hi,listing:p.currentL*hi};
    }
    // Prioritise crawler supply if listing can meet the target when feed is ample.
    if(evaluate(Math.max(cf,1)*1e6,lf)<=target){let lo=cf,hi=cf;for(let i=0;i<40&&evaluate(hi,lf)>target;i++)hi*=2;for(let i=0;i<24;i++){const m=(lo+hi)/2;if(evaluate(m,lf)<=target)hi=m;else lo=m;}return {crawl:hi,listing:lf};}
    let lo=1,hi=1;for(let i=0;i<40&&evaluate(cf*hi,lf*hi)>target;i++)hi*=2;
    for(let i=0;i<23;i++){const m=(lo+hi)/2;if(evaluate(cf*m,lf*m)<=target)hi=m;else lo=m;}
    let dc=cf*hi,dl=lf*hi;
    for(let pass=0;pass<2;pass++){let low=cf,high=dc;for(let i=0;i<20;i++){const m=(low+high)/2;if(evaluate(m,dl)<=target)high=m;else low=m;}dc=high;low=lf;high=dl;for(let i=0;i<20;i++){const m=(low+high)/2;if(evaluate(dc,m)<=target)high=m;else low=m;}dl=high;}
    return {crawl:dc,listing:dl};
  }
  function reallocate(nodes,proposed){
    if(!(o.crawlCapableWorkers>p.currentC)||proposed.crawl<=p.currentC+1e-6)return null;
    const total=p.currentC+p.currentL,maxC=Math.min(o.crawlCapableWorkers,total-0.1);
    for(let c=Math.ceil((p.currentC+1e-8)*10)/10;c<=maxC+1e-9;c+=0.1){const dc=Math.round(c*10)/10,dl=total-dc;
      if(dc>p.currentC&&stable(nodes,dc,dl)&&stable(nodes,dc,dl,true)&&simulate(nodes,dc,dl).mean<=target&&simulate(nodes,dc,dl,true).mean<=target)return {crawl:dc,listing:dl};
    }return null;
  }
  const scenario=nodes=>{const before=simulate(nodes,p.currentC,p.currentL),normalised=simulate(nodes,p.currentC,p.currentL,true),a0=allocation(nodes),a1=allocation(nodes,true),a={crawl:Math.max(a0.crawl,a1.crawl),listing:Math.max(a0.listing,a1.listing)},w=need(nodes,true),reuse=reallocate(nodes,a);if(reuse){a.crawl=reuse.crawl;a.listing=reuse.listing;}return {reallocated:!!reuse,movedToC:reuse?a.crawl-p.currentC:0,totalAddD:Math.max(0,a.crawl+a.listing-p.currentC-p.currentL),normalisedAchievedDays:simulate(nodes,a.crawl,a.listing,true).mean,normalisedCrawlD:a1.crawl,normalisedListingD:a1.listing,normalisedAddC:Math.max(0,a1.crawl-p.currentC),normalisedAddL:Math.max(0,a1.listing-p.currentL),nodes,predictedDays:before.mean,normalisedDays:normalised.mean,normalisedFeedWaitRatio:normalised.listingFeedWaitRatio,normalisedNoWorkRatio:normalised.listingNoWorkRatio,recommendedFeedWaitRatio:simulate(nodes,a.crawl,a.listing,true).listingFeedWaitRatio,currentRecommendedFeedWaitRatio:simulate(nodes,a.crawl,a.listing).listingFeedWaitRatio,firstHalfDays:before.firstMean,lastHalfDays:before.lastMean,crawlWaitDays:before.meanWaitForCrawl,listingFeedWaitRatio:before.listingFeedWaitRatio,listingNoWorkRatio:before.listingNoWorkRatio,crawlD:a.crawl,listingD:a.listing,addC:Math.max(0,a.crawl-p.currentC),addL:Math.max(0,a.listing-p.currentL),achievedDays:simulate(nodes,a.crawl,a.listing).mean,steadyC:w.crawl,steadyL:w.listing,stressC:w.crawl*s.stress,supplyFloorC:feedFloor(nodes),stableCurrent:stable(nodes,p.currentC,p.currentL)};};
  function nodeLimit(normalised){let lo=0,hi=Math.max(n,1);const fits=count=>stable(count,p.currentC,p.currentL,normalised)&&simulate(count,p.currentC,p.currentL,normalised).mean<=target;for(let i=0;i<30&&fits(hi);i++)hi*=2;while(hi-lo>1){const m=Math.floor((lo+hi)/2);if(fits(m))lo=m;else hi=m;}return lo;}
  const limit=nodeLimit(false),normalisedLimit=nodeLimit(true),rows=Array.from({length:6},(_,i)=>scenario(n+i)),current=rows[0];
  return {...base,valid:true,forecastMethod:'finite-calendar-sharing',forecastWorkdays,hasWeekdayProfile,normalDemandMultiplier,calibrationSource:'보정 전 실적·현재 잔량 기반 4주 유입 요청 병렬 처리 추정',current,limit,normalisedLimit,rows,spareC:Math.max(0,p.currentC-current.crawlD),spareL:Math.max(0,p.currentL-current.listingD),spareRatio:Math.max(0,1-(current.crawlD+current.listingD)/(p.currentC+p.currentL)),modelAssumptions:'요일별 관측 유입·평균 요청 VI·업무일 역할별 병렬 균등 처리·미래 홀드 없음'};
}

// Add forecasts separately; the original six scenarios, summary and row positions stay untouched.
function crhAppendNodeForecast_(report,data,c,o){
  const original=report.capacity.leadTime;if(!original.valid||original.currentNodes+6>50)return;
  const parsed=crhRead_(data,c,o),p=Object.assign({},report.capacity,{supply:Object.assign({},report.capacity.supply)});
  original.extensionRows=crhFlowLeadExtension_(parsed,p,o).rows;
}
function crhFlowLeadExtension_(parsed,p,o){
  const s=p.supply,anchor=p.observedLead||p.stationaryLeadTime||crhObservedLead_(parsed,p,o),target=o.targetLeadCalendarDays===undefined?3:o.targetLeadCalendarDays,horizon=o.forecastCalendarDays===undefined?28:o.forecastCalendarDays;
  if(!Number.isFinite(target)||target<=0||!Number.isInteger(horizon)||horizon<7||horizon>90)throw Error('리드타임 목표는 양수, forecastCalendarDays는 7~90 정수여야 합니다.');
  const n=s.operationalNodes,calendarDays=Number(o.asOf.slice(8,10)),arrivalPerNode=calendarDays>0?p.totalRequests/n/calendarDays:null;
  const base={target,horizon,currentNodes:n,currentC:p.currentC,currentL:p.currentL,sampleCount:anchor.sampleCount,observedMean:anchor.observedMean,calibrated:false,calibrationFactor:1,snapshot:s.snapshot,forecastStart:s.start};
  if(!(arrivalPerNode>0)||!(p.average>0)||!(s.listingRate>0)||p.share>0&&!(s.crawlRate>0))return {...base,valid:false,rows:[],limit:null,reason:'유입·생산성 표본 부족'};
  const weekdayCounts=Array(7).fill(0),weekdayExposure=Array(7).fill(0);
  for(let day='2026-11-01';day<=o.asOf;day=crhISOAdd_(day,1))weekdayExposure[new Date(day+'T00:00:00Z').getUTCDay()]++;
  Object.values(parsed.requests).forEach(r=>{const day=laDay_(r.start);if(day&&day>='2026-11-01'&&day<=o.asOf&&r.node&&r.node!=='미지정'&&r.type!=='2P Lite 전환'&&!['DROP','CANCELLED','CANCELED'].includes(String(r.status||'').toUpperCase()))weekdayCounts[new Date(day+'T00:00:00Z').getUTCDay()]++;});
  const hasWeekdayProfile=weekdayCounts.some(v=>v>0),startDow=new Date(s.start+'T00:00:00Z').getUTCDay(),dayMass=Array.from({length:horizon},(_,i)=>{const w=(startDow+i)%7;return hasWeekdayProfile?weekdayCounts[w]/Math.max(1,weekdayExposure[w])/n:arrivalPerNode;}),forecastMass=dayMass.reduce((a,b)=>a+b,0);
  const forecastWorkdays=crhWeekdays_(s.start,crhISOAdd_(s.start,horizon-1));s.forecastPerNodeVI=forecastMass*p.average/forecastWorkdays;
  const normalDemandMultiplier=s.octPerNodeVI>0&&s.forecastPerNodeVI>0?Math.max(1,s.octPerNodeVI/s.forecastPerNodeVI):1;s.normalDemandMultiplier=normalDemandMultiplier;s.normalPerNodeVI=s.forecastPerNodeVI*normalDemandMultiplier;
  for(const nodes of [12,17]){const row=s['normal'+nodes]||(s['normal'+nodes]={nodes});row.incomingVI=nodes*s.normalPerNodeVI;row.steadyC=p.share===0?0:row.incomingVI*p.share/s.crawlRate;row.stressC=row.steadyC*s.stress;}
  const startWeekday=new Date(s.start+'T00:00:00Z').getUTCDay(),cache=new Map();
  const simulate=(nodes,dc,dl,normalised=false)=>{
    const key=[nodes,dc.toPrecision(12),dl.toPrecision(12),normalised].join('|');if(cache.has(key))return cache.get(key);
    if(nodes===0)return {mean:null,firstMean:null,lastMean:null,meanWaitForCrawl:null};
    const expected=nodes*forecastMass*(normalised?normalDemandMultiplier:1),count=Math.max(1,Math.round(expected)),vi=p.average,arrivals=[];
    let order=0,vc=0,vl=0,t=0,nextArrival=0,completed=0,feedIdle=0,noWorkIdle=0;
    const cHeap=[],lHeap=[],leads=Array(count),cWait=Array(count),first=[],last=[];
    function push(heap,item){heap.push(item);let i=heap.length-1;while(i>0){const parent=(i-1)>>1;if(heap[parent].threshold<=item.threshold)break;heap[i]=heap[parent];i=parent;}heap[i]=item;}
    function pop(heap){const top=heap[0],tail=heap.pop();if(heap.length){let i=0;while(i*2+1<heap.length){let child=i*2+1;if(child+1<heap.length&&heap[child+1].threshold<heap[child].threshold)child++;if(tail.threshold<=heap[child].threshold)break;heap[i]=heap[child];i=child;}heap[i]=tail;}return top;}
    const list=job=>push(lHeap,{...job,threshold:vl+job.listWork});
    const crawl=job=>job.crawlWork>0?push(cHeap,{...job,threshold:vc+job.crawlWork}):list({...job,crawlWait:0});
    if(!normalised){s.pending.forEach(job=>crawl({arrival:0,forecast:false,crawlWork:job.crawlVI/s.crawlRate,listWork:job.listingVI/s.listingRate,order:order++}));s.ready.forEach(job=>list({arrival:0,forecast:false,listWork:job.listingVI/(job.crawled?s.listingRate:s.manualRate),order:order++}));}
    let arrivalDay=0,cumulative=0;for(let i=0;i<count;i++){const quantile=(i+0.5)*forecastMass/count;while(arrivalDay<horizon-1&&cumulative+dayMass[arrivalDay]<=quantile){cumulative+=dayMass[arrivalDay];arrivalDay++;}const arrival=arrivalDay+(dayMass[arrivalDay]>0?(quantile-cumulative)/dayMass[arrivalDay]:0.5);arrivals.push({arrival,forecast:true,index:i,crawlWork:p.share===0?0:vi*p.share/s.crawlRate,listWork:vi*(p.share/s.listingRate+(1-p.share)/s.manualRate),order:order++});}
    while(completed<count||t<horizon-1e-10){
      const ca=cHeap.length&&dc>0?crhAdvanceWork_(t,Math.max(0,cHeap[0].threshold-vc)*cHeap.length/dc,startWeekday):Infinity;
      const la=lHeap.length&&dl>0?crhAdvanceWork_(t,Math.max(0,lHeap[0].threshold-vl)*lHeap.length/dl,startWeekday):Infinity;
      const next=Math.min(nextArrival<count?arrivals[nextArrival].arrival:Infinity,ca,la,t<horizon-1e-10?horizon:Infinity);
      if(!Number.isFinite(next)){for(let i=0;i<count;i++)if(leads[i]===undefined){leads[i]=Infinity;cWait[i]=Infinity;}break;}
      const work=crhWorkClock_(next,startWeekday)-crhWorkClock_(t,startWeekday),within=crhWorkClock_(Math.min(next,horizon),startWeekday)-crhWorkClock_(Math.min(t,horizon),startWeekday);
      if(!lHeap.length){if(cHeap.length)feedIdle+=within;else noWorkIdle+=within;}
      if(cHeap.length)vc+=dc*work/cHeap.length;if(lHeap.length)vl+=dl*work/lHeap.length;if(cHeap.length&&ca===next)vc=Math.max(vc,cHeap[0].threshold);if(lHeap.length&&la===next)vl=Math.max(vl,lHeap[0].threshold);t=next;
      while(cHeap.length&&cHeap[0].threshold<=vc+1e-8){const job=pop(cHeap);list({...job,crawlWait:t-job.arrival});}
      while(lHeap.length&&lHeap[0].threshold<=vl+1e-8){const job=pop(lHeap);if(job.forecast&&leads[job.index]===undefined){leads[job.index]=Math.max(0,t-job.arrival);cWait[job.index]=job.crawlWait||0;completed++;}}
      while(nextArrival<count&&arrivals[nextArrival].arrival<=t+1e-10)crawl(arrivals[nextArrival++]);
    }
    for(let i=0;i<count;i++){if(arrivals[i].arrival<horizon/2)first.push(leads[i]);else last.push(leads[i]);}
    const average=a=>a.length?a.reduce((n,v)=>n+v,0)/a.length:null,workdays=crhWorkClock_(horizon,startWeekday);
    const result={mean:average(leads),firstMean:average(first),lastMean:average(last),meanWaitForCrawl:average(cWait),expectedRequests:expected,simulatedRequests:count,listingFeedWaitRatio:workdays>0?feedIdle/workdays:null,listingNoWorkRatio:workdays>0?noWorkIdle/workdays:null};cache.set(key,result);return result;
  };
  const need=(nodes,normalised=false)=>{const incoming=nodes*s.forecastPerNodeVI*(normalised?normalDemandMultiplier:1);return {crawl:p.share===0?0:incoming*p.share/s.crawlRate,listing:incoming*(p.share/s.listingRate+(1-p.share)/s.manualRate)};};
  const feedFloor=nodes=>{if(!(s.pendingVI>0)||!(s.readyDays<1)||p.share===0)return 0;const incoming=nodes*forecastMass*p.average,cIncoming=incoming*p.share,listerWork=Math.max(0,p.currentL*forecastWorkdays-(s.manualVI+incoming*(1-p.share))/s.manualRate),cAbsorption=listerWork*s.listingRate,available=s.pendingVI+s.readyVI+cIncoming;return Math.max(0,Math.min(cAbsorption,available)-s.readyVI)/(forecastWorkdays*s.crawlRate);};
  const stable=(nodes,dc,dl,normalised=false)=>{const w=need(nodes,normalised);return dc+1e-9>=w.crawl&&dl+1e-9>=w.listing;};
  function allocation(nodes,normalised=false){
    const w=need(nodes,normalised),supplyFloor=normalised?0:feedFloor(nodes),cf=Math.max(p.currentC,w.crawl*1.001,supplyFloor),lf=Math.max(p.currentL,w.listing*1.001),now=simulate(nodes,p.currentC,p.currentL,normalised);
    const evaluate=(c,l)=>simulate(nodes,c,l,normalised).mean;
    if(now.mean<=target&&stable(nodes,p.currentC,p.currentL,normalised)&&supplyFloor<=p.currentC){
      let lo=Math.max(p.share===0?0:w.crawl/p.currentC,w.listing/p.currentL,(p.currentC>0?supplyFloor/p.currentC:0))*1.001,hi=1;lo=Math.min(lo,1);
      for(let i=0;i<23;i++){const m=(lo+hi)/2;if(evaluate(p.currentC*m,p.currentL*m)<=target)hi=m;else lo=m;}
      return {crawl:p.share===0?0:p.currentC*hi,listing:p.currentL*hi};
    }
    // Prioritise crawler supply if listing can meet the target when feed is ample.
    if(evaluate(Math.max(cf,1)*1e6,lf)<=target){let lo=cf,hi=cf;for(let i=0;i<40&&evaluate(hi,lf)>target;i++)hi*=2;for(let i=0;i<24;i++){const m=(lo+hi)/2;if(evaluate(m,lf)<=target)hi=m;else lo=m;}return {crawl:hi,listing:lf};}
    let lo=1,hi=1;for(let i=0;i<40&&evaluate(cf*hi,lf*hi)>target;i++)hi*=2;
    for(let i=0;i<23;i++){const m=(lo+hi)/2;if(evaluate(cf*m,lf*m)<=target)hi=m;else lo=m;}
    let dc=cf*hi,dl=lf*hi;
    for(let pass=0;pass<2;pass++){let low=cf,high=dc;for(let i=0;i<20;i++){const m=(low+high)/2;if(evaluate(m,dl)<=target)high=m;else low=m;}dc=high;low=lf;high=dl;for(let i=0;i<20;i++){const m=(low+high)/2;if(evaluate(dc,m)<=target)high=m;else low=m;}dl=high;}
    return {crawl:dc,listing:dl};
  }
  function reallocate(nodes,proposed){
    if(!(o.crawlCapableWorkers>p.currentC)||proposed.crawl<=p.currentC+1e-6)return null;
    const total=p.currentC+p.currentL,maxC=Math.min(o.crawlCapableWorkers,total-0.1);
    for(let c=Math.ceil((p.currentC+1e-8)*10)/10;c<=maxC+1e-9;c+=0.1){const dc=Math.round(c*10)/10,dl=total-dc;
      if(dc>p.currentC&&stable(nodes,dc,dl)&&stable(nodes,dc,dl,true)&&simulate(nodes,dc,dl).mean<=target&&simulate(nodes,dc,dl,true).mean<=target)return {crawl:dc,listing:dl};
    }return null;
  }
  const scenario=nodes=>{const before=simulate(nodes,p.currentC,p.currentL),normalised=simulate(nodes,p.currentC,p.currentL,true),a0=allocation(nodes),a1=allocation(nodes,true),a={crawl:Math.max(a0.crawl,a1.crawl),listing:Math.max(a0.listing,a1.listing)},w=need(nodes,true),reuse=reallocate(nodes,a);if(reuse){a.crawl=reuse.crawl;a.listing=reuse.listing;}return {reallocated:!!reuse,movedToC:reuse?a.crawl-p.currentC:0,totalAddD:Math.max(0,a.crawl+a.listing-p.currentC-p.currentL),normalisedAchievedDays:simulate(nodes,a.crawl,a.listing,true).mean,normalisedCrawlD:a1.crawl,normalisedListingD:a1.listing,normalisedAddC:Math.max(0,a1.crawl-p.currentC),normalisedAddL:Math.max(0,a1.listing-p.currentL),nodes,predictedDays:before.mean,normalisedDays:normalised.mean,normalisedFeedWaitRatio:normalised.listingFeedWaitRatio,normalisedNoWorkRatio:normalised.listingNoWorkRatio,recommendedFeedWaitRatio:simulate(nodes,a.crawl,a.listing,true).listingFeedWaitRatio,currentRecommendedFeedWaitRatio:simulate(nodes,a.crawl,a.listing).listingFeedWaitRatio,firstHalfDays:before.firstMean,lastHalfDays:before.lastMean,crawlWaitDays:before.meanWaitForCrawl,listingFeedWaitRatio:before.listingFeedWaitRatio,listingNoWorkRatio:before.listingNoWorkRatio,crawlD:a.crawl,listingD:a.listing,addC:Math.max(0,a.crawl-p.currentC),addL:Math.max(0,a.listing-p.currentL),achievedDays:simulate(nodes,a.crawl,a.listing).mean,steadyC:w.crawl,steadyL:w.listing,stressC:w.crawl*s.stress,supplyFloorC:feedFloor(nodes),stableCurrent:stable(nodes,p.currentC,p.currentL)};};
  function nodeLimit(normalised){let lo=0,hi=Math.max(n,1);const fits=count=>stable(count,p.currentC,p.currentL,normalised)&&simulate(count,p.currentC,p.currentL,normalised).mean<=target;for(let i=0;i<30&&fits(hi);i++)hi*=2;while(hi-lo>1){const m=Math.floor((lo+hi)/2);if(fits(m))lo=m;else hi=m;}return lo;}
  const limit=nodeLimit(false),normalisedLimit=nodeLimit(true),rows=Array.from({length:Math.max(0,45-n)},(_,i)=>scenario(n+6+i)),current=rows[0];
  return {...base,valid:true,forecastMethod:'finite-calendar-sharing',forecastWorkdays,hasWeekdayProfile,normalDemandMultiplier,calibrationSource:'보정 전 실적·현재 잔량 기반 4주 유입 요청 병렬 처리 추정',current,limit,normalisedLimit,rows,spareC:Math.max(0,p.currentC-current.crawlD),spareL:Math.max(0,p.currentL-current.listingD),spareRatio:Math.max(0,1-(current.crawlD+current.listingD)/(p.currentC+p.currentL)),modelAssumptions:'요일별 관측 유입·평균 요청 VI·업무일 역할별 병렬 균등 처리·미래 홀드 없음'};
}
