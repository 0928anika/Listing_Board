'use strict';
// Exercise B008's actual START / PAUSE / COMPLETE code using the Listing repository's existing fixture.
const path=require('node:path'),assert=require('node:assert/strict'),crypto=require('node:crypto');
const {harness}=require('./fixtures/listing.cjs');
const h=harness(2,5,path.join(__dirname,'../../apps-script'),{
  'session_commit.gs':path.join(__dirname,'../Listing-Dev/session_commit.gs'),
  'ListingGate.gs':path.join(__dirname,'../AppsScript/ListingGate.gs')
}),a=h.ctx,b=a.SpreadsheetApp.getActiveSpreadsheet();
const p=a.PropertiesService.getScriptProperties(),key='test-capability';
const lock=a.LockService.getScriptLock;
a.LockService.getScriptLock=()=>{const l=lock();l.waitLock=l.tryLock;return l;};
a.SpreadsheetApp.openById=id=>{assert.equal(id,b.getId());return b;};
const get=a.Sheets.Spreadsheets.Values.batchGet;
a.Sheets.Spreadsheets.Values.batchGet=(id,q)=>get(id,{...q,ranges:q.ranges.map(r=>r.replace(/^AB_ACTIVE!/, "'AB_ACTIVE'!"))});
p.setProperty('AB_SHARED_KEY',key);a.initializeAttendanceBridge_();
for(const r of h.sheets['3P_TASKS'].data.slice(1))r[h.sheets['3P_TASKS'].data[0].indexOf('VI Status')]='VALID';
function cmd(action,sessionId=''){return {operationId:crypto.randomUUID(),issuedAt:Date.now(),requestId:'REQ-1',worker:'Min',stage:'3P',action,sessionId};}
const e={id:'test-out',kind:'OUT',member:'M1',received:Date.now(),day:'test'},until=Date.now()+60000;
assert.throws(()=>a.attendanceSessionState('invalid','Min'));
const f=a.setWorkSessionState(cmd('START'));assert.equal(f.ok,true);
assert.equal(a.attendanceSessionState(key,'Min').session,f.sessionId);
assert.equal(a.attendanceReserveOut(key,'Min',e,until).active,true);
const paused=a.setWorkSessionState(cmd('PAUSE',f.sessionId));assert.equal(paused.ok,true);
assert.equal(a.attendanceSessionState(key,'Min').active,false);
const f2=a.setWorkSessionState(cmd('START'));assert.equal(f2.ok,true);
const task=h.sheets['3P_TASKS'];task.data.slice(1).forEach(r=>r[task.data[0].indexOf('3P Completed')]=true);
assert.equal(a.setWorkSessionState(cmd('COMPLETE',f2.sessionId)).ok,true);
assert.equal(a.attendanceSessionState(key,'Min').active,false);
assert.equal(a.attendanceReserveOut(key,'Min',e,until).event.id,e.id);
a.console={error(){},log(){}};
const afterOut=a.setWorkSessionState({...cmd('START'),requestId:'REQ-2'});
assert.equal(afterOut.ok,false);assert.match(afterOut.message,/퇴근/);
assert.equal(a.attendanceSessionState(key,'Min').active,false);
assert.equal(a.attendancePending(key).length,1);a.attendanceAck(key,'Min',e.id);assert.equal(a.attendancePending(key).length,0);
const gateSnapshot=h.sheets.AB_ACTIVE.data.map(r=>r.slice());
assert.throws(()=>a.gateSessionRequests_(b.getId(),[{record:['stale','Soo','','','ACTIVE'],next:['stale','Soo','','','PAUSED']}],null));
assert.deepEqual(h.sheets.AB_ACTIVE.data,gateSnapshot);
console.log('PASS B008 START, active checkout rejection, PAUSE, COMPLETE, checkout-first fence, receipt acknowledgement, stale index rejection');
