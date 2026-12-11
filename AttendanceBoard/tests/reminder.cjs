'use strict';
const assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const {context}=require('./verify.cjs');
const {JSDOM}=require('jsdom');
const listingDir=path.join(__dirname,'../../apps-script'),f=context({standalone:true}),a=f.api;
const board='listing-copy',key='fixture',url='https://script.google.com/macros/s/test/exec';
const members=f.book.getSheetByName('MEMBERS'),admin='admin@corp.test',worker='worker@corp.test',am='am@corp.test';
members.data[0].pop();a.setupAttendanceBoard();assert.equal(members.data[0][7],'Listing Audience');
members.data[0][7]='Custom note';members.data[1][7]='keep';
members.insertColumnsAfter=(col,n)=>members.data.forEach(row=>row.splice(col,0,...Array(n).fill('')));
a.setupAttendanceBoard();assert.equal(members.data[0][7],'Listing Audience');assert.equal(members.data[1][8],'keep');assert.equal(members.data[1][7],'');
members.data.push(['W',2,'작업자',worker,'다른 표시명','WORKER',true,'WORKER'],['A',3,'AM',am,'AM','ADMIN',true,'AM']);
const person=members.data[2],props={CLOCKIN_BOARD:board,CLOCKIN_BRIDGE_KEY:key};
let who=worker,dialogs=0,reads=0,formUrl='',duringSleep=()=>{};
function cache(){
  const map=new Map();
  return {get:k=>map.get(k)||null,put:(k,v)=>map.set(k,v),getAll:ks=>Object.fromEntries(ks.filter(k=>map.has(k)).map(k=>[k,map.get(k)])),clear:()=>map.clear()};
}
const lcache=cache(),acache=cache();
const template=()=>({evaluate(){formUrl=this.formUrl;return {setWidth(){return this;},setHeight(){return this;},setXFrameOptionsMode(){return this;}};}});
const l=vm.createContext({Date,Utilities:{...a.Utilities,sleep(){duringSleep();}},CacheService:{getScriptCache:()=>lcache},
  PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]})},dashboardCurrentEmail_:()=>who,
  SpreadsheetApp:{getActiveSpreadsheet:()=>({getId:()=>board}),getUi:()=>({showModelessDialog:()=>dialogs++})},
  HtmlService:{createTemplateFromFile:template}});
vm.runInContext(fs.readFileSync(path.join(listingDir,'attendance_reminder.gs'),'utf8'),l);
a.ListingDev=l;a.CacheService={getScriptCache:()=>acache};a.Utilities.sleep=()=>duringSleep();
a.HtmlService={createHtmlOutput:s=>s,createTemplateFromFile:template,XFrameOptionsMode:{ALLOWALL:1}};
for(const [k,v] of Object.entries({REMINDER_ENABLED:'YES',REMINDER_LISTING_ID:board,REMINDER_BRIDGE_KEY:key,REMINDER_WEB_URL:url}))f.props.set(k,v);
const cfg=a.reminderConfig_(),event=email=>({triggerUid:'open',source:{getId:()=>board},user:{getEmail:()=>email}});
const originalMonth=a.monthSheet_;a.monthSheet_=function(...args){reads++;return originalMonth(...args);};
const installed=[];
a.ScriptApp.getProjectTriggers=()=>installed;
a.ScriptApp.newTrigger=name=>{
  let id=null;
  const t={getHandlerFunction:()=>name,getTriggerSourceId:()=>id,forSpreadsheet(value){id=value;return this;},
    onOpen(){return this;},onEdit(){return this;},timeBased(){return this;},everyMinutes(){return this;},create(){installed.push(this);}};
  return t;
};
a.installAttendanceReminder();a.installAttendanceReminder();
assert.deepEqual(installed.map(t=>[t.getHandlerFunction(),t.getTriggerSourceId()]),[
  ['attendanceReminderOpened_',board],['attendanceReminderEdited_',f.book.getId()],['attendanceReminderTick_',null]
]);
function reset(){
  lcache.clear();acache.clear();who=worker;f.as(worker);duringSleep=()=>{};
  a.publishReminderMembers_(cfg,f.book);dialogs=0;reads=0;
}
reset();
for(const email of [am,'other@corp.test','',admin]){
  who=email;
  assert.equal(l.startWorkEntryReminder('다른 표시명'),null);
  l.listingReminderOpened_(event(email));a.attendanceReminderOpened_(event(email));
}
l.listingReminderOpened_({triggerUid:'x',source:event(worker).source});a.attendanceReminderOpened_({triggerUid:'x',source:event(worker).source});
assert.equal(dialogs,0);assert.equal(reads,0);
assert.throws(()=>l.publishReminderDirectory('invalid',board,[],url));assert.throws(()=>l.publishReminderDirectory(key,board,[],'https://example.org/'));
console.log('PASS AM, unregistered, unidentified, unenrolled admin and forged worker selection: zero ledger reads and dialogs');

reset();
duringSleep=()=>{duringSleep=()=>{};a.attendanceReminderOpened_(event(worker));};
l.listingReminderOpened_(event(worker));assert.equal(dialogs,1);assert(formUrl.startsWith(url+'?view=listingClockIn&ticket='));
const shownTicket=new URL(formUrl).searchParams.get('ticket');
assert.equal(l.startWorkEntryReminder(),null);
f.as(am);assert.equal(a.reminderForm_(shownTicket),null);assert.match(a.submitListingClockIn(shownTicket),/지났/);
f.as(worker);person[7]='AM';assert.equal(a.reminderForm_(shownTicket),null);person[7]='WORKER';
console.log('PASS real opener, modeless dialog, deduplication and ticket bound to current account and enrollment');

reset();
let delayed;
duringSleep=()=>{duringSleep=()=>{};delayed=l.startWorkEntryReminder();};
a.attendanceReminderOpened_(event(worker));assert(delayed);
assert.equal(l.presentWorkEntryReminder(delayed.ticket),'done');assert.equal(dialogs,1);
const grant=JSON.parse(acache.get('clockin.form.'+delayed.ticket));
acache.put('clockin.form.'+delayed.ticket,JSON.stringify({...grant,day:'2000-01-01'}));
assert.equal(a.reminderForm_(delayed.ticket),null);
console.log('PASS authority-first open timing and expired business-day ticket');
reset();
a.attendanceReminderTick_();
let waits=0;duringSleep=()=>{if(++waits===6)a.attendanceReminderTick_();};
l.listingReminderOpened_(event(worker));
assert.equal(dialogs,1);
console.log('PASS sheet-open timer fallback when the private open trigger is not delivered');

reset();
const revoked=l.startWorkEntryReminder();person[7]='AM';
a.listingReminderPage_({view:'listingProbe',ticket:revoked.ticket});assert.equal(l.presentWorkEntryReminder(revoked.ticket),'done');
assert.equal(reads,0);assert.equal(dialogs,0);person[7]='WORKER';
reset();const inactive=l.startWorkEntryReminder();person[6]=false;
a.attendanceReminderTick_();assert.equal(l.presentWorkEntryReminder(inactive.ticket),'done');assert.equal(dialogs,0);assert.equal(reads,0);person[6]=true;
reset();const denied=l.startWorkEntryReminder();
who=am;f.as(am);a.listingReminderPage_({view:'listingProbe',ticket:denied.ticket});
assert.equal(l.presentWorkEntryReminder(denied.ticket),'done');assert.equal(dialogs,0);assert.equal(reads,0);
console.log('PASS stale directory revocation, inactive member and account switch fail silently');

reset();const slow=l.startWorkEntryReminder();
assert.equal(l.presentWorkEntryReminder(slow.ticket),'waiting');a.attendanceReminderTick_();
assert.equal(l.presentWorkEntryReminder(slow.ticket),'done');assert.equal(dialogs,1);
f.props.set('AB_PAUSED','1');assert.match(a.submitListingClockIn(slow.ticket),/기록할 수 없/);f.props.delete('AB_PAUSED');
assert.match(a.submitListingClockIn(slow.ticket),/기록했습니다/);
const initial=a.workerState().IN;assert(initial);assert.match(a.submitListingClockIn(slow.ticket),/기록했습니다|이미/);
assert.equal(a.workerState().IN.id,initial.id);assert.equal(a.workerState().OUT,null);
reset();const checked=l.startWorkEntryReminder();a.attendanceReminderOpened_(event(worker));assert.equal(l.presentWorkEntryReminder(checked.ticket),'done');
assert.equal(dialogs,0);assert.equal(l.startWorkEntryReminder(),null);
lcache.put('clockin.in.'+l.listingReminderTag_(worker),String(Date.now()-1));
assert(l.startWorkEntryReminder());
console.log('PASS sidebar timer fallback, paused writes, idempotent IN only, silent recorded account and cached suppression');

reset();f.props.set('REMINDER_ENABLED','NO');const noService=l.startWorkEntryReminder();a.attendanceReminderOpened_(event(worker));
assert.equal(l.presentWorkEntryReminder(noService.ticket),'waiting');assert.equal(dialogs,0);
f.props.set('REMINDER_ENABLED','YES');a.ListingDev={readReminderRequest(){throw Error('unavailable');}};
assert.doesNotThrow(()=>a.attendanceReminderOpened_(event(worker)));assert.equal(dialogs,0);lcache.clear();assert.equal(l.startWorkEntryReminder(),null);
console.log('PASS disabled feature, unavailable service and evicted cache leave Listing accessible');

// Exercise the actual sidebar callback in isolation from its existing workload.
const sidebar=fs.readFileSync(path.join(listingDir,'MyWorkSidebar.html'),'utf8');
const entry=sidebar.slice(sidebar.indexOf('function checkClockInOnEntry()'),sidebar.lastIndexOf('</script>'));
for(const candidate of [false,true]){
  let probes=0,checks=0;const timers=[];
  const dom=new JSDOM('<!doctype html>',{url:'https://work.invalid',runScripts:'outside-only',pretendToBeVisual:true});
  const w=dom.window;w.Image=class {set src(value){assert.match(value,/view=listingProbe/);probes++;}};
  w.setTimeout=fn=>{timers.push(fn);};w.google={script:{run:{withFailureHandler(){return this;},withSuccessHandler(fn){return {
    startWorkEntryReminder(){fn(candidate?{url,ticket:'123'}:null);},presentWorkEntryReminder(){checks++;fn('done');}
  };}}}};
  w.eval(entry);w.checkClockInOnEntry();while(timers.length)timers.shift()();
  assert.equal(probes,Number(candidate));assert.equal(checks,Number(candidate));dom.window.close();
}
console.log('PASS sidebar performs no browser probe or retry for nonmembers');
