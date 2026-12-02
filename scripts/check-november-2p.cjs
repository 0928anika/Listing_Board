const fs=require('fs'),vm=require('vm'),assert=require('node:assert/strict');
const ctx=vm.createContext({console});for(const f of ['Code.gs','Layout.gs','LeadershipReport.gs','November2PReport.gs'])vm.runInContext(fs.readFileSync('analytics-script/'+f,'utf8'),ctx);
let count=0;const check=fn=>{fn();count++;},close=(a,b)=>assert.ok(Number.isFinite(a)&&Math.abs(a-b)<1e-6,`${a} != ${b}`),serial=d=>Date.parse(d+'T00:00:00Z')/86400000+25569;
const o={asOf:'2026-11-27',currentListers:6.5,currentOperationalNodes:12,bootstrapRuns:100},c={weights:{a:1,b:0.5,c:1,silver:1,external:1},external:new Set(['external'])};
function fixture(){const data={REQUESTS:[['Request ID','Node','Requested At','Total VI','Request Type','Status'],['T1','N1',serial('2026-11-02'),1000,'3P Listing 후 2P Lite 전환','ONGOING'],['T2','N2',serial('2026-11-03'),500,'2P Lite 전환','DONE'],['T3','N3',serial('2026-11-03'),1000,'3P Listing','DONE']],WORK_SESSIONS:[['Session ID','Worker','Request ID','Stage','Status','Ended At','Completed VI Delta','Duration Minutes','Started At']],LONG_TERM_SESSIONS:[['Aggregate ID','Worker','Request ID','Stage','Status','Work Date','Completed VI Delta']]};
const dates=['02','03','04','05','06','09','10','11','12','13'];for(const [worker,a,weight] of [['A',1000,1],['B',2000,0.5],['C',1500,1]])dates.forEach((d,i)=>{const x=(i%5)*100,y=a-2*x;for(const [stage,vi] of [['3P',x*weight],['2P',y*weight]])data.WORK_SESSIONS.push([worker+d+stage,worker,stage==='2P'&&i%2===0?'T2':'T1',stage,'PAUSED',serial('2026-11-'+d),vi,'broken hours',serial('2026-11-'+d)]);});
for(const worker of ['Silver','External'])for(const d of dates)data.WORK_SESSIONS.push([worker+d,worker,'T1','2P','PAUSED',serial('2026-11-'+d),999999]);return data;}

const data=fixture(),r=ctx.p2rBuild_(data,c,o),nov=r.months['2026-11'];
check(()=>{assert.equal(r.asOf,'2026-11-27');assert.equal(nov.workdays,20);assert.deepEqual(Object.keys(r.months),['2026-09','2026-10','2026-11']);});
check(()=>{close(nov.vi2,25000);close(nov.vi3,5000);close(nov.d,25);close(nov.incoming,2500);close(nov.rate,1400);close(r.capacity,9100);});
check(()=>{for(const [name,rate] of [['a',1000],['b',2000],['c',1500]]){const w=nov.workers.get(name);close(w.rate,rate);assert.ok(w.source.includes('단독일'));}close(nov.workers.get('b').rate*nov.workers.get('b').weight,1000);});
check(()=>assert.ok(Object.values(r.months).every(m=>m.rate>0&&m.capacity>0)));
check(()=>{const a=ctx.p2rBuild_(data,c,{...o,currentListers:3.25});close(a.capacity,4550);close(a.months['2026-11'].rate,1400);});
check(()=>{const d=structuredClone(data);d.WORK_SESSIONS.forEach((q,i)=>{if(i&&q[3]==='3P')q[6]=Math.max(1,q[6]);});const a=ctx.p2rBuild_(d,c,o),w=a.months['2026-11'].workers.get('a');close(w.rate,1200);assert.ok(w.source.includes('50%'));});
check(()=>{const sample=[{invalid:false,crawl:false,v2:100,v3:10,weight:0.5}];close(ctx.p2rBenchmark_(sample,{mixedTwoPShare:0.5}).rate,400);close(ctx.p2rBenchmark_(sample,{mixedTwoPShare:0.25}).rate,800);});
check(()=>{const d=structuredClone(data);d.WORK_SESSIONS.forEach((q,i)=>{if(i&&q[3]==='2P')q[6]=0;});const a=ctx.p2rBuild_(d,c,o);assert.ok(a.capacity>0);assert.ok(Array.from(a.months['2026-11'].workers.values()).every(w=>w.source.includes('3P 속도')));close(a.months['2026-11'].vi2,0);});
check(()=>{const d=structuredClone(data);d.WORK_SESSIONS=[d.WORK_SESSIONS[0]];const a=ctx.p2rBuild_(d,c,o);close(a.months['2026-11'].rate,1000);close(a.capacity,6500);close(a.months['2026-11'].vi2,0);assert.equal(a.equity.people.length,0);});
check(()=>{const d=structuredClone(data);d.WORK_SESSIONS.push(['X','Sparse','T1','2P','PAUSED',serial('2026-11-02'),300]);const a=ctx.p2rBuild_(d,c,o);assert.ok(a.months['2026-11'].workers.get('sparse').rate>0);});
check(()=>{const d=structuredClone(data);d.WORK_SESSIONS.push(['ACTIVE','A','T1','2P','ACTIVE',serial('2026-11-02'),999999]);const a=ctx.p2rBuild_(d,c,o);close(a.months['2026-11'].vi2,25000);});
check(()=>{const d=structuredClone(data);d.WORK_SESSIONS.push(['FUTURE','A','T1','2P','PAUSED',serial('2026-11-28'),999999]);close(ctx.p2rBuild_(d,c,o).months['2026-11'].vi2,25000);});
check(()=>{const d=structuredClone(data);d.WORK_SESSIONS.forEach(q=>{q[7]=1e99;});close(ctx.p2rBuild_(d,c,o).capacity,r.capacity);});
check(()=>{const d=structuredClone(data),q=d.WORK_SESSIONS.splice(2,1)[0];d.LONG_TERM_SESSIONS.push(['AGG',q[1],q[2],q[3],'COMMITTED',ctx.laDay_(q[5]),q[6]]);close(ctx.p2rBuild_(d,c,o).capacity,r.capacity);});
check(()=>{const d=structuredClone(data),q=d.WORK_SESSIONS[2];d.LONG_TERM_SESSIONS.push(['AGG',q[1],q[2],q[3],'COMMITTED',ctx.laDay_(q[5]),q[6]]);assert.throws(()=>ctx.p2rBuild_(d,c,o),/중첩/);});
check(()=>{const d=structuredClone(data);d.WORK_SESSIONS.push(d.WORK_SESSIONS[2].slice());assert.throws(()=>ctx.p2rBuild_(d,c,o),/중복 Session/);});
check(()=>{const d=structuredClone(data);d.REQUESTS.forEach((q,i)=>{if(i)q[3]='';});const a=ctx.p2rBuild_(d,c,o);close(a.months['2026-11'].incoming,1500);close(a.average,500);assert.ok(a.scenarios.every(s=>Number.isFinite(s.required)));});
check(()=>{const d=structuredClone(data);d.REQUESTS.push(['CANCEL','N1',serial('2026-11-04'),1e9,'2P Lite 전환','CANCELLED']);close(ctx.p2rBuild_(d,c,o).months['2026-11'].incoming,2500);});
check(()=>{const d=structuredClone(data);for(const day of ['16','17','18'])d.WORK_SESSIONS.push(['SEP'+day,'A','T1','2P','PAUSED',serial('2026-09-'+day),100]);const a=ctx.p2rBuild_(d,c,o);assert.equal(a.september.start,'2026-09-16');close(a.months['2026-09'].vi2,300);assert.ok(a.months['2026-09'].workdays<22);});
check(()=>{const a=r.scenarios;assert.deepEqual(Array.from(a,s=>s.nodes),Array.from({length:39},(_,i)=>12+i));assert.ok(a.every(s=>s.goalLead<=3+1e-5));assert.ok(a.every(s=>Number.isFinite(s.predicted)&&Number.isFinite(s.required)));assert.ok(a[5].incoming>a[0].incoming);});
check(()=>{const a=ctx.p2rLead_(10000,1000,2,500,1000,'2026-11-30',20),b=ctx.p2rLead_(10000,1000,4,500,1000,'2026-11-30',20);assert.ok(Number.isFinite(a)&&a>b);});
check(()=>close(ctx.p2rLead_(0,1000,6.5,500,1000,'2026-11-30',20),0));
check(()=>{const a=ctx.p2rLead_(1e9,1000,2,500,1000,'2026-11-30',20);assert.ok(Number.isFinite(a)&&a>0);});
check(()=>{assert.equal(r.weeks[1].from,'2026-11-02');assert.equal(r.weeks[1].to,'2026-11-08');assert.ok(r.weeks.every(w=>w.rate>0));close(r.weeks.reduce((s,w)=>s+w.vi,0),25000);});
check(()=>{const d=structuredClone(data);d.REQUESTS[1][5]='ON HOLD';const a=ctx.p2rBuild_(d,c,o);close(a.backlog,0);assert.ok(r.backlog>0);});
check(()=>assert.throws(()=>ctx.p2rBuild_(data,c,{...o,mixedTwoPShare:0}),/양수/));
check(()=>assert.throws(()=>ctx.p2rBuild_(data,c,{...o,mixedTwoPShare:2}),/비율/));
check(()=>assert.throws(()=>ctx.p2rBuild_(data,{...c,weights:{...c.weights,a:0}},o),/근무비율/));
function render(report,title='11월 보고_2p | 2P 전담 운영 분석'){
 let grid;const occupied=new Set(),sheet={getMaxRows:()=>150,getMaxColumns:()=>16,getRange(y,x,n=1,m=1){if(typeof y==='string')return {getValue:()=>title};assert.ok(y+n-1<=150&&x+m-1<=16);let rg;rg=new Proxy({}, {get(_,k){if(k==='getMergedRanges')return ()=>[];if(k==='setValues')return v=>{grid=v;return rg;};if(k==='merge')return ()=>{for(let a=y;a<y+n;a++)for(let b=x;b<x+m;b++){const key=a+':'+b;assert.ok(!occupied.has(key));occupied.add(key);}return rg;};return ()=>rg;}});return rg;},clear(){occupied.clear();},setHiddenGridlines(){},setFrozenRows(){},setTabColor(){},setColumnWidths(){},setRowHeights(){},setRowHeight(){},hideColumns(){}};
 const ss={getSheetByName:n=>{assert.equal(n,'11월 보고_2p');return sheet;},setActiveSheet(){}};ctx.p2rRender_(ss,report);return {grid,ss};
}
check(()=>{const {grid}=render(r);assert.equal(grid.length,143);assert.ok(grid.every(row=>row.length===12));assert.ok(grid[7][0].startsWith('01'));assert.ok(grid[19][0].startsWith('02'));assert.ok(grid[34][0].startsWith('03'));assert.ok(grid[113][0].startsWith('04'));const text=grid.flat().join(' ');assert.ok(!/산출 불가|산출불가|표본 없음|계산 불가/.test(text));assert.ok(text.includes('50%')||text.includes('0.5'));assert.ok(text.includes('가정'));assert.equal(grid[0][0],'11월 보고 | 2P 전담 운영');assert.ok(grid[79][0].startsWith('50개'));assert.ok(grid[80][0].includes('오른쪽'));assert.ok(grid[83][8].includes('50노드'));});
check(()=>{const d=structuredClone(data);d.WORK_SESSIONS=[d.WORK_SESSIONS[0]];const a=ctx.p2rBuild_(d,c,o),{grid}=render(a);assert.ok(!/산출 불가|표본 없음|NaN|Infinity/.test(grid.flat().join(' ')));assert.ok(grid.flat().join(' ').includes('실측'));close(a.months['2026-11'].vi2,0);});
check(()=>assert.throws(()=>render(r,'수기 자료'),/수기 시트 보호/));
check(()=>{const d=structuredClone(data);d.WORK_SESSIONS.forEach(q=>{if(q[1]==='A')q[1]='=BAD';});const a=ctx.p2rBuild_(d,c,o),{grid}=render(a);assert.ok(grid.flat().every(v=>!String(v).startsWith('=')));});
check(()=>{const a=render(r);let calls=0,releases=0;ctx.SpreadsheetApp={getActiveSpreadsheet:()=>a.ss};ctx.LockService={getDocumentLock:()=>({tryLock:()=>true,releaseLock:()=>releases++})};ctx.laConfig_=()=>c;ctx.laRead_=()=>{calls++;return data;};ctx.buildNovember2PReport();assert.equal(calls,1);assert.equal(releases,1);});
console.log(JSON.stringify({passed:count,failed:0,scope:'2P operating scenario in the original four-section 12-column November layout; explicit fallbacks, sparse/no-2P data, mixed-share assumptions, monthly/weekly totals, finite role planning and read-only sources; synthetic only'}));
