'use strict';
const assert=require('node:assert/strict'),crypto=require('node:crypto'),{context}=require('./verify.cjs');
const f=context({standalone:true}),a=f.api,b=f.book;
const day='2026-12-07',next='2026-12-08',at=(d,t)=>Date.parse(d+'T'+t+':00+09:00');
let now=at(day,'09:25');
a.Date=class extends Date{static now(){return now;}};
const cfg=b.getSheetByName('SETTINGS'),roster=b.getSheetByName('MEMBERS'),schedules=b.getSheetByName('SCHEDULE');
const set=(key,value)=>{cfg.data.find(r=>r[0]===key)[1]=value;};
for(const [k,v] of Object.entries({AUTO_CLOSE_FROM:day,DEFAULT_DAYS:'1,2,3,4,5',DEFAULT_END:'18:00'}))set(k,v);
for(let i=2;i<=8;i++)roster.data.push(['w'+i+'@corp.test','팀원'+i,'재직','WORKER','M00'+i,i]);
schedules.data.push([day,'M005','','','휴가','',''],[day,'M007','','','휴무','',''],[day,'M008','22:00','02:00','승인 야간근무','','']);
const members=a.roster_(b),ctx=i=>({...a.context_(false),member:members[i-1]});
function punch(i,d,k,t){now=at(d,t);return a.savePunch_(ctx(i),{day:d,kind:k,id:d+'/'+k+'/'+crypto.randomUUID()},now);}
function checkoutPrior(i,t){now=at(next,t);return a.savePunch_(ctx(i),{day,kind:'OUT',id:day+'/OUT/'+crypto.randomUUID()},now);}
function tick(d,t){now=at(d,t);a.captureDayPolicy_(b);a.recoverMissingOuts_();}
assert(punch(1,day,'IN','09:26').ok);assert(punch(2,day,'IN','09:30').ok);assert(punch(2,day,'OUT','18:02').ok);
assert(punch(8,day,'IN','22:00').ok);
tick(day,'23:49');assert(!a.eventsAt_(ctx(1),day,false).closed);
const schedule=a.settings_(b);assert.equal(a.closeDue_(members[7],day,schedules.data[3],schedule),at(next,'02:30'));
now=at(day,'23:51');assert.equal(a.workerDay_(ctx(1),now).closed,true);
assert.equal(a.monthlyReport(day.slice(0,7)).rows.find(r=>r.member==='M001'&&r.day===day).elapsed,null);
// Timer missed the boundary (and midnight): store the actual recovery time separately.
tick(next,'00:17');const closed=a.eventsAt_(ctx(1),day,false);
assert.equal(closed.OUT,null);assert.equal(closed.due,at(day,'23:50'));assert.equal(closed.closed,now);
tick(next,'00:25');assert.equal(a.eventsAt_(ctx(1),day,false).closed,closed.closed);
assert.equal(a.workerDay_(ctx(1),now).day,next);
assert.equal(a.workerDay_(ctx(8),now).day,day);
assert.equal(checkoutPrior(1,'00:26').reason,'DAY_CLOSED');
assert(checkoutPrior(8,'02:06').ok);assert.equal(a.eventsAt_(ctx(8),day,false).closed,0);
assert(punch(1,next,'IN','09:30').ok);
const row=()=>a.monthlyReport(day.slice(0,7)).rows.find(r=>r.day===day&&r.member==='M001');
assert.equal(row().outStamp,'퇴근 미기록');assert.equal(row().leave,null);assert.equal(row().elapsed,null);
const originalIn=closed.IN.id,manual={member:'M001',day,kind:'OUT',event:'manual-out/'+originalIn,before:null,at:at(day,'18:12'),reason:'본인 확인'};
f.as('w2@corp.test');assert.throws(()=>a.correctAttendance(manual));f.as('admin@corp.test');
a.correctAttendance(manual);assert.equal(row().leave.t,manual.at);assert.equal(row().closedAt,closed.closed);assert(row().elapsed>0);
assert.equal(a.personalDayView_(row()).punchedOut,null);assert.equal(a.personalDayView_(row()).clockOut,manual.at);
assert.throws(()=>a.correctAttendance(manual),/다른 정정/);
a.correctAttendance({...manual,before:manual.at,at:manual.at+60000,reason:'시각 재확인'});
assert.equal(b.getSheetByName('AUDIT_LOG').data.length,3);
assert.equal(closed.s.getRange(closed.pos,7).getValues()[0][0],'');
console.log('PASS delayed auto-close, actual OUT blank, undetermined hours, idempotent retry, next-day IN, approved overnight checkout, audited admin correction');

const led=b.getSheetByName('EVENTS'),savedBatch=a.Sheets.Spreadsheets.batchUpdate;
set('AUTO_CLOSE_TIME','21:10');
a.policyEdited_({range:{getSheet:()=>cfg},source:b});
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
console.log('PASS recovery after missed deadline and failed write');
