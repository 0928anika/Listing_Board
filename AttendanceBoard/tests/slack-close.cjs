'use strict';
const assert=require('node:assert/strict'),crypto=require('node:crypto'),{context}=require('./verify.cjs');
const f=context({standalone:true}),a=f.api,b=f.book;
const day='2026-12-07',next='2026-12-08',at=(d,t)=>Date.parse(d+'T'+t+':00+09:00');
let now=at(day,'09:25');
a.Date=class extends Date{static now(){return now;}};
const cfg=b.getSheetByName('SETTINGS'),roster=b.getSheetByName('MEMBERS'),schedules=b.getSheetByName('SCHEDULE');
const set=(key,value)=>{cfg.data.find(r=>r[0]===key)[1]=value;};
for(const [k,v] of Object.entries({AUTO_CLOSE_FROM:day,DEFAULT_DAYS:'1,2,3,4,5',DEFAULT_END:'18:00',DEFAULT_BREAK:'60',SLACK_IN_ENABLED:'TRUE',SLACK_OUT_ENABLED:'TRUE'}))set(k,v);
roster.data[1].splice(7,3,'WORKER','U00000001',true);
for(let i=2;i<=8;i++)roster.data.push(['M00'+i,i,'팀원'+i,'w'+i+'@corp.test','worker'+i,'WORKER',true,i===3?'AM':'WORKER',i===4?'invalid':'U0000000'+i,i!==6]);
schedules.data.push([day,'M005','','','','','휴가','',''],[day,'M007','','','','','휴무','',''],[day,'M008','22:00','02:00','0','60','승인 야간근무','','']);
const members=a.roster_(b),ctx=i=>({...a.context_(false),member:members[i-1]});
function punch(i,d,k,t){now=at(d,t);return a.savePunch_(ctx(i),{day:d,kind:k,id:d+'/'+k+'/'+crypto.randomUUID()},now);}
function checkoutPrior(i,t){now=at(next,t);return a.savePunch_(ctx(i),{day,kind:'OUT',id:day+'/OUT/'+crypto.randomUUID()},now);}
function tick(d,t){now=at(d,t);a.recoverMissingOuts_();}
const serial=t=>25569+(t+32400000)/86400000;
const resolve=(formula,date,time,verified=time)=>{
  if(typeof formula==='boolean')return formula;
  const expr=formula.slice(1).replaceAll('$L$2','verified').replace(/C\d+=TEXT/g,'date===TEXT').replaceAll('FALSE','false');
  const TEXT=n=>new Date((Math.floor(n)-25569)*86400000).toISOString().slice(0,10);
  return Function('date','verified','NOW','TEXT','AND','OR','ISNUMBER','IFERROR','return '+expr)(date,serial(verified),()=>serial(time),TEXT,(...x)=>x.every(Boolean),(...x)=>x.some(Boolean),Number.isFinite,v=>v);
};
const project=()=>a.slackProjection_(b,null,now);
let rows=project();
assert.deepEqual([...rows.values()].filter(r=>resolve(r[8],day,now)).map(r=>r[1]),['U00000001','U00000002']);
for(const minute of ['09:24','09:30','09:34','09:40'])assert.equal(resolve(rows.get(2)[8],day,at(day,minute)),false);
assert(resolve(rows.get(2)[8],day,at(day,'09:35')));
assert.equal(resolve(rows.get(2)[8],day,at(day,'09:35'),at(day,'09:20')),false);
assert.equal(resolve(rows.get(2)[8],day,at(next,'09:25')),false);
assert.equal(rows.get(4)[7],'근무 대상 아님');assert.equal(rows.get(6)[7],'휴가');assert.equal(rows.get(8)[7],'휴무');
roster.data[2][8]=roster.data[1][8];assert(![...project().values()].some(r=>r[8]&&resolve(r[8],day,now)));roster.data[2][8]='U00000002';
console.log('PASS individual IDs, two time windows, no recipients, stale date and stale heartbeat, AM/leave/off/opt-out/invalid/duplicate ID');

// Use the same installer and publisher as the deployed project, with fake Google services only.
const originalCreate=a.SpreadsheetApp.create,originalBatch=a.Sheets.Spreadsheets.batchUpdate;
let out,lockRecord=null,writes=[],triggers=['repairAttendance_'];
a.SpreadsheetApp.create=()=>{out=originalCreate();out.insertSheet('Sheet1');return out;};
a.SpreadsheetApp.RecalculationInterval={MINUTE:'MINUTE'};
const cache=new Map();a.CacheService={getScriptCache:()=>({get:k=>cache.get(k),put:(k,v)=>cache.set(k,v),remove:k=>cache.delete(k)})};
a.Sheets.Spreadsheets.DeveloperMetadata={get:()=>lockRecord};
a.Sheets.Spreadsheets.batchUpdate=(body,id)=>{
  const cmd=body.requests[0];
  if(cmd.createDeveloperMetadata){if(lockRecord)throw Error('occupied');lockRecord=cmd.createDeveloperMetadata.developerMetadata;return;}
  if(cmd.deleteDeveloperMetadata){if(cmd.deleteDeveloperMetadata.dataFilter.developerMetadataLookup.metadataValue===lockRecord?.metadataValue)lockRecord=null;return;}
  writes.push({id,requests:body.requests});return originalBatch(body,id);
};
a.ScriptApp.getProjectTriggers=()=>triggers.map(name=>({getHandlerFunction:()=>name}));
a.ScriptApp.newTrigger=name=>{const t={create(){triggers.push(name);}};for(const m of ['timeBased','everyMinutes','forSpreadsheet','onEdit'])t[m]=()=>t;return t;};
a.setupSlackWorkflow();a.setupSlackWorkflow();
assert.equal(out.getSheets().length,1);assert.equal(new Set(triggers).size,triggers.length);
assert.equal(out.getSheets()[0].data[0][10],'Updated At');assert.equal(out.getSheets()[0].data[0][11],'Last full sync');
assert(!JSON.stringify(out.getSheets()[0].data).includes('@corp.test'));
writes=[];a.refreshSlackWorkflow();assert(writes.every(x=>x.requests.length===1&&x.requests[0].updateCells.start.columnIndex===11));
assert(punch(1,day,'IN','09:26').ok);writes=[];a.refreshMySlackStatus('IN');
assert.equal(out.getSheets()[0].data[1][7],'근무 중');assert.equal(out.getSheets()[0].data[1][8],false);
assert(writes.every(x=>x.requests.length===1&&x.requests[0].updateCells.start.rowIndex===1));
assert(resolve(out.getSheets()[0].data[1][9],day,at(day,'18:05')));
assert(punch(2,day,'IN','09:30').ok);assert(punch(2,day,'OUT','18:02').ok);
a.slackStatusTick_();assert.equal(out.getSheets()[0].data[2][7],'퇴근 완료');assert.equal(out.getSheets()[0].data[2][9],false);
console.log('PASS idempotent install, separate connector book, single-row publish, periodic repair after page close, no change rewrites only heartbeat');

assert(punch(8,day,'IN','22:00').ok);
tick(day,'23:49');assert(!a.eventsAt_(ctx(1),day,false).closed);
const schedule=a.settings_(b);assert.equal(a.closeDue_(members[7],day,schedules.data[3],schedule),at(next,'03:30'));
now=at(day,'23:51');assert.equal(a.workerDay_(ctx(1),now).closed,true);
assert.equal(a.monthlyReport(day.slice(0,7)).rows.find(r=>r.member==='M001'&&r.day===day).elapsed,null);
// Timer missed the boundary (and midnight): store the actual recovery time separately.
tick(next,'00:17');const closed=a.eventsAt_(ctx(1),day,false);
assert.equal(closed.OUT,null);assert.equal(closed.due,at(day,'23:50'));assert.equal(closed.closed,now);
tick(next,'00:25');assert.equal(a.eventsAt_(ctx(1),day,false).closed,closed.closed);
assert.equal(a.workerDay_(ctx(1),now).day,next);
assert.equal(a.workerDay_(ctx(8),now).day,day);
assert.equal(checkoutPrior(1,'00:26').reason,'DAY_CLOSED');
now=at(next,'03:05');rows=project();assert.equal(rows.get(9)[2],day);assert(resolve(rows.get(9)[9],day,now));
assert(checkoutPrior(8,'03:06').ok);assert.equal(a.eventsAt_(ctx(8),day,false).closed,0);
assert(punch(1,next,'IN','09:30').ok);
const row=()=>a.monthlyReport(day.slice(0,7)).rows.find(r=>r.day===day&&r.member==='M001');
assert.equal(row().outStamp,'퇴근 미기록');assert.equal(row().leave,null);assert.equal(row().credit,null);assert.equal(row().elapsed,null);
const originalIn=closed.IN.id,manual={member:'M001',day,kind:'OUT',event:'manual-out/'+originalIn,before:null,at:at(day,'18:12'),reason:'본인 확인'};
f.as('w2@corp.test');assert.throws(()=>a.correctAttendance(manual));f.as('admin@corp.test');
a.correctAttendance(manual);assert.equal(row().leave.t,manual.at);assert.equal(row().closedAt,closed.closed);assert(row().credit>0);
assert.throws(()=>a.correctAttendance(manual),/다른 정정/);
a.correctAttendance({...manual,before:manual.at,at:manual.at+60000,reason:'시각 재확인'});
assert.equal(b.getSheetByName('AUDIT_LOG').data.length,3);
assert.equal(closed.s.getRange(closed.pos,7).getValues()[0][0],'');
console.log('PASS delayed auto-close, actual OUT blank, undetermined hours, idempotent retry, next-day IN, approved overnight checkout, audited admin correction');

const led=a.monthSheet_(b,day,false,1),savedBatch=a.Sheets.Spreadsheets.batchUpdate;
set('AUTO_CLOSE_TIME','21:10');
assert(punch(4,next,'IN','09:00').ok);
now=at(next,'21:12');
a.Sheets.Spreadsheets.batchUpdate=(body,id)=>{
  if(body.requests.some(r=>r.updateCells?.start.sheetId===led.getSheetId()&&r.updateCells.start.columnIndex===12))throw Error('write unavailable');
  return savedBatch(body,id);
};
assert.throws(()=>a.recoverMissingOuts_(),/write unavailable/);assert.equal(a.eventsAt_(ctx(4),next,false).closed,0);
a.Sheets.Spreadsheets.batchUpdate=savedBatch;
tick('2026-12-17','11:00');
for(let n=0;n<4;n++)a.recoverMissingOuts_();
assert.equal(a.eventsAt_(ctx(4),next,false).due,at(next,'21:10'));
assert.equal(a.eventsAt_(ctx(4),next,false).OUT,null);
assert(f.props.get('AB_CLOSE_CURSOR')>next);
const current=project();assert([...current.values()].every(r=>r[2]==='2026-12-17'&&r[7]!=='근무 중'));
const before=a.workerDay_(ctx(4),now);
a.Sheets.Spreadsheets.batchUpdate=(body,id)=>{
  if(id===out.getId()&&body.requests[0].updateCells)throw Error('connector book unavailable');
  return savedBatch(body,id);
};
assert.throws(()=>a.refreshSlackWorkflow(),/unavailable/);
assert.equal(out.getSheets()[0].data[1][11],0);
assert.equal(a.workerDay_(ctx(4),now).day,before.day);
a.Sheets.Spreadsheets.batchUpdate=savedBatch;
a.refreshSlackWorkflow();
console.log('PASS changed deadline, failed write, multi-day catch-up, midnight view replacement, failed Slack publication and recovery');

const g=context(),v=g.api,gm=v.context_(false).member,oldBook=g.book;
v.Date=class extends Date{static now(){return now;}};
oldBook.getSheetByName('SETTINGS').data.find(r=>r[0]==='AUTO_CLOSE_FROM')[1]=day;
now=at(day,'09:30');v.savePunch_({...v.context_(false),member:gm},{day,kind:'IN',id:day+'/IN/'+crypto.randomUUID()},now);
const active=g.listing.getSheetByName('AB_ACTIVE').data.find(r=>r[0]===gm.worker);
active[1]='still-active';now=at(day,'23:55');v.recoverMissingOuts_();
assert.equal(active[1],'still-active');assert.equal(v.eventsAt_(v.context_(false),day,false).OUT,null);
console.log('PASS automatic closure preserves active Listing work session');
