'use strict';
const assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm'),path=require('node:path'),crypto=require('node:crypto');
const root=path.resolve(__dirname,'..'),app=path.join(root,'AppsScript');
function context({standalone=false,quickInstall=false,beforeSetup}={}){
  const books=new Map(),props=new Map();
  let identity='admin@corp.test',failure='',locked=false;
  function book(id){
    const sheets=new Map();let nextId=0;
    const b={getId:()=>id,getName:()=>id,getUrl:()=>id,deleteSheet:s=>sheets.delete(s.getName()),copy(){const dest=book('copy-'+books.size);for(const s of sheets.values()){const t=dest.insertSheet(s.getName());s.data.forEach((r,i)=>{if(r)t.data[i]=r.slice();});}return dest;},getSheets:()=>[...sheets.values()],setSpreadsheetTimeZone(){},setSpreadsheetLocale(){},setRecalculationInterval(){},getSheetByName:n=>sheets.get(n),insertSheet(name){
      const data=[],num=nextId++;
      let width=26;
      const s={data,getName:()=>name,setName(n){sheets.delete(name);name=n;sheets.set(n,s);},getParent:()=>b,getSheetId:()=>num,getLastRow:()=>data.length,getLastColumn:()=>Math.max(0,...Array.from(data,r=>r?.length||0)),getMaxRows:()=>10000,getMaxColumns:()=>width,insertColumnsAfter(_,count){width+=count;},deleteColumns(start,count){data.forEach(row=>row.splice(start-1,count));width-=count;},hideColumns(){},setFrozenRows(){},
        getRange(r,c=1,height=1,width=1){
          if(typeof r==='string'){const a=r.match(/^([A-Z]+)(\d+)?/);r=Number(a[2])||1;c=colNumber(a[1]);}
          function read(i,j){
            const row=data[r-1+i]||[],col=c-1+j,value=row[col]??'';
            return value;
          }
          const o={getValues:()=>Array.from({length:height},(_,i)=>Array.from({length:width},(_,j)=>read(i,j))),
            getDisplayValues:()=>o.getValues().map(v=>v.map(String)),setValues(rows){rows.forEach((row,i)=>{const x=data[r-1+i]??=[];row.forEach((v,j)=>x[c-1+j]=v);});return o;}};
          o.setValue=v=>o.setValues([[v]]);
          o.createTextFinder=key=>{
            let regexp=false;
            const finder={matchEntireCell:()=>finder,useRegularExpression(v){regexp=v;return finder;},findAll:()=>o.getValues().flatMap((row,i)=>(regexp?new RegExp('^'+key+'$').test(String(row[0])):String(row[0])===key)?[{getRow:()=>r+i}]:[])};
            return finder;
          };
          for(const k of ['setNumberFormat','setBackground','setFontColor','setFontWeight'])o[k]=()=>o;
          return o;
        }};
      sheets.set(name,s);return s;
    },sheets:sheets};books.set(id,b);return b;
  }
  const propsAPI={getProperty:k=>props.get(k)??null,setProperty:(k,v)=>props.set(k,v),deleteProperty:k=>props.delete(k),getProperties:()=>Object.fromEntries(props)};
  const cache=new Map();
  const sandbox={CacheService:{getScriptCache:()=>({get:k=>cache.get(k),put:(k,v)=>cache.set(k,v)})},Date,console:{log(){}},SpreadsheetApp:{create:()=>book('book-'+books.size),getActiveSpreadsheet:()=>null,openById:id=>books.get(id),flush(){}},
    Session:{getActiveUser:()=>({getEmail:()=>identity}),getEffectiveUser:()=>({getEmail:()=>identity})},
    PropertiesService:{getScriptProperties:()=>propsAPI,getUserProperties:()=>propsAPI},LockService:{getUserLock:()=>({tryLock:()=>true,releaseLock(){}}),getScriptLock:()=>({hasLock:()=>locked,waitLock(){assert(!locked);locked=true;},releaseLock(){locked=false;}})},
    ScriptApp:{AuthMode:{FULL:'FULL'},requireAllScopes(mode){assert.equal(mode,'FULL');},getProjectTriggers:()=>['repairAttendance_','policyEdited_'].map(n=>({getHandlerFunction:()=>n}))},
    Utilities:{getUuid:crypto.randomUUID,formatDate:d=>new Date(+d+32400000).toISOString().slice(0,10),DigestAlgorithm:{SHA_256:'sha256'},computeDigest:(a,s)=>crypto.createHash(a).update(s).digest(),base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url')},
    Sheets:{Spreadsheets:{Values:{batchGet(id,{ranges,valueRenderOption}){return {valueRanges:ranges.map(range=>{const [name,cells]=range.split('!'),s=books.get(id).getSheetByName(name);
      const match=cells.match(/([A-Z]+)(\d+):([A-Z]+)(\d*)/),col=colNumber,first=Number(match[2]),height=(Number(match[4])||s.getLastRow())-first+1;
      return {values:height>0?s.getRange(first,col(match[1]),height,col(match[3])-col(match[1])+1)[valueRenderOption==='FORMATTED_VALUE'?'getDisplayValues':'getValues']():[]};})};},
      append({values},id,range){const s=books.get(id).getSheetByName(range.split('!')[0]);s.getRange(s.getLastRow()+1,1,1,values[0].length).setValues(values);}},
      batchUpdate({requests},id){
        if(failure==='before'){failure='';throw Error('before write');}
        for(const {updateCells:u,appendCells:a,setDataValidation:v} of requests){
          if(v){const sheet=books.get(id).getSheets().find(s=>s.getSheetId()===v.range.sheetId);(sheet.validations??={})[v.range.startColumnIndex]=v;continue;}
          if(a){const sh=books.get(id).getSheets().find(s=>s.getSheetId()===a.sheetId);sh.data.push(a.rows[0].values.map(v=>Object.values(v.userEnteredValue)[0]));continue;}
          const sh=books.get(id).getSheets().find(s=>s.getSheetId()===u.start.sheetId);
          u.rows.forEach((r,i)=>{const vals=r.values.map(c=>c.chipRuns?'테스트 사용자':Object.values(c.userEnteredValue||{})[0]??'');
          sh.getRange(u.start.rowIndex+1+i,u.start.columnIndex+1,1,vals.length).setValues([vals]);});}
        if(failure==='after'){failure='';throw Error('lost acknowledgement');}
      }}}};
  vm.createContext(sandbox);
  const sourceDir=quickInstall?path.join(root,'QuickInstall'):app;
  for(const file of fs.readdirSync(sourceDir).filter(x=>x.endsWith('.gs')))vm.runInContext(fs.readFileSync(path.join(sourceDir,file),'utf8'),sandbox,{filename:file});
  if(beforeSetup)beforeSetup(sandbox,books,props);
  else{
    const host=book('bound-sheet');
    host.insertSheet('시트1');
    sandbox.SpreadsheetApp.getActiveSpreadsheet=()=>host;
  }
  sandbox.setupAttendanceBoard();sandbox.setupAttendanceBoard();
  return {api:sandbox,book:books.get(props.get('AB_BOOK')),props,as:v=>identity=v,fail:v=>failure=v};
}
module.exports={context};
function colNumber(s){return [...s].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);}
if(require.main===module){
let passed=0;
function test(title,fn){fn();passed++;console.log('PASS '+title);}
const h=context(),a=h.api,c=a.context_(false),day=a.today_(Date.now(),c.settings),kindId=(kind)=>({owner:c.member.id,kind,day,id:day+'/'+kind+'/'+crypto.randomUUID()});
const memberSheet=h.book.getSheetByName('MEMBERS');
for(let i=2;i<=40;i++)memberSheet.data.push(['member'+i+'@corp.test','팀원'+i,'재직','WORKER','M'+i,i]);
const one=kindId('IN'),two=kindId('OUT');
test('employment dropdown covers new rows and preserves the status of legacy accounts',()=>{
  const f=context(),sheet=f.book.getSheetByName('MEMBERS');
  sheet.data[1][2]=true;
  sheet.data.push(['former@corp.test','퇴사 예시',false,'WORKER','M002',2],['new@corp.test','신규 예시']);
  f.api.setupAttendanceBoard();
  assert.deepEqual(sheet.data.slice(1).map(r=>r[2]),['재직','퇴사','재직']);
  const status=sheet.validations[2],roles=sheet.validations[3];
  assert.deepEqual(JSON.parse(JSON.stringify(status.range)),{sheetId:sheet.getSheetId(),startRowIndex:1,startColumnIndex:2,endColumnIndex:3});
  assert.deepEqual(Array.from(status.rule.condition.values,v=>v.userEnteredValue),['재직','퇴사']);
  assert.equal(status.rule.strict,true);assert.equal(status.rule.showCustomUi,true);
  assert.deepEqual(Array.from(roles.rule.condition.values,v=>v.userEnteredValue),['WORKER','ADMIN','ADMIN_ONLY']);
  f.as('former@corp.test');assert.throws(()=>f.api.workerState(),/접근 권한/);
});
test('downloaded Code.gs initializes from the documented entry point and reuses the same sheet',()=>{
  const f=context({standalone:true,quickInstall:true}),v=f.api;
  const id=f.book.getId(),members=f.book.getSheetByName('MEMBERS');
  v.setupAttendanceBoard();
  assert.equal(f.props.get('AB_BOOK'),id);assert.equal(members.getLastRow(),2);
  v.Session.getActiveUser=()=>({getEmail:()=>'worker@corp.test'});
  assert.throws(()=>v.setupAttendanceBoard(),/로그인 계정과 실행 계정이 다릅니다/);
});
test('installation uses the open spreadsheet and preserves unrelated tabs on repeat setup',()=>{
  let host;
  const f=context({standalone:true,quickInstall:true,beforeSetup(v){
    host=v.SpreadsheetApp.create();
    host.insertSheet('메모').data.push(['기존 내용']);
    v.SpreadsheetApp.getActiveSpreadsheet=()=>host;
    v.SpreadsheetApp.create=()=>{throw Error('Unexpected second spreadsheet');};
  }});
  assert.equal(host.getId(),f.book.getId());
  assert.deepEqual(host.getSheetByName('메모').data,[['기존 내용']]);
  assert.equal(f.book.getSheetByName('MEMBERS').getLastRow(),2);
  const other=f.book.copy();
  f.api.SpreadsheetApp.getActiveSpreadsheet=()=>other;
  assert.throws(()=>f.api.setupAttendanceBoard(),/다른 근태 원장/);
  assert.equal(f.props.get('AB_BOOK'),host.getId());
});
test('permission, missing identity and Listing context stop initialization before creating data',()=>{
  const cases=[
    [v=>{v.SpreadsheetApp.getActiveSpreadsheet=()=>null;},/확장 프로그램/],
    [v=>{v.ScriptApp.requireAllScopes=()=>{throw Error('authorization required');};},/authorization required/],
    [v=>{v.Session.getActiveUser=()=>({getEmail:()=>''});},/회사 계정 이메일/],
    [v=>{v.Session.getEffectiveUser=()=>({getEmail:()=>''});},/회사 계정 이메일/],
    [v=>{v.setWorkSessionState=()=>{};},/Listing Board 프로젝트/],
    [v=>{v.SpreadsheetApp.getActiveSpreadsheet=()=>({getSheetByName:n=>n==='WORK_SESSIONS'});},/Listing Board 프로젝트/]
  ];
  for(const [change,expected] of cases){
    let books,props;
    assert.throws(()=>context({standalone:true,beforeSetup(v,b,p){books=b;props=p;change(v);}}),expected);
    assert.equal(books.size,0);assert.equal(props.size,0);
  }
  let host;
  assert.throws(()=>context({standalone:true,beforeSetup(v,b,p){
    host=v.SpreadsheetApp.create();host.insertSheet('WORK_SESSIONS');p.set('AB_BOOK',host.getId());
  }}),/AB_BOOK이 Listing Board/);
  assert.deepEqual(host.getSheets().map(s=>s.getName()),['WORK_SESSIONS']);
});
test('clean install and safe retirement of a legacy reminder setup',()=>{
  const f=context({standalone:true}),v=f.api,book=f.book,roster=book.getSheetByName('MEMBERS');
  assert.equal(roster.data[0].length,6);assert(!book.getSheetByName('SLACK_STATUS'));
  const kept=['repairAttendance_','policyEdited_'],removed=[];
  v.ScriptApp.getProjectTriggers=()=>[...kept,'slackStatusTick_','slackStatusEdited_'].map(h=>({getHandlerFunction:()=>h}));
  v.ScriptApp.deleteTrigger=t=>removed.push(t.getHandlerFunction());
  v.setupAttendanceBoard();assert.deepEqual(removed,['slackStatusTick_','slackStatusEdited_']);
  assert.equal(v.setupSlackWorkflow,undefined);
});
test('new setup is independent and records just the six time-event fields',()=>{
  const f=context({standalone:true}),v=f.api;
  assert(!v.attendanceSessionState);assert(!v.attendanceReserveOut);
  assert.equal(f.book.getSheetByName('OFFICE_NETWORKS'),undefined);
  assert.equal(v.savePunch(kindId('OUT')).reason,'NO_IN');
  const first=v.savePunch(one);
  assert.deepEqual(Object.keys(first.event).sort(),['id','member','day','kind','received','confirmed'].sort());
  assert.equal(v.workerState().owner,'M001');assert.equal(v.savePunch(one).event.received,first.event.received);
  assert.equal(v.savePunch(kindId('IN')).own,false);
  f.fail('before');assert.throws(()=>v.savePunch(two));v.repairAttendance_();
  assert.equal(v.punchStatus(day,'OUT',two.id).own,true);
  assert.equal(v.savePunch(kindId('OUT')).own,false);
  assert.equal(f.book.getSheetByName('EVENTS').data[0].length,15);
});
test('manager-only access, multiple working admins, and historical attendance after role changes',()=>{
  const f=context({quickInstall:true}),v=f.api,b=f.book,sheet=b.getSheetByName('MEMBERS');
  const d='2026-12-14',y='2026-12-13',month=d.slice(0,7),now=Date.parse(d+'T12:00:00+09:00');
  v.Date=class extends Date{static now(){return now;}};
  v.ScriptApp.getService=()=>({getUrl:()=>'https://app.invalid/exec'});
  for(const [n,role] of [[2,'ADMIN'],[3,'ADMIN'],[4,'ADMIN'],[5,'ADMIN_ONLY'],[6,'WORKER']]){
    sheet.data.push(['u'+n+'@corp.test','팀원'+n,'재직',role]);
  }
  v.policyEdited_({source:b,range:{getSheet:()=>sheet}});
  const event=()=>d+'/IN/'+crypto.randomUUID(),state=()=>v.workerState();
  let original;
  for(const [i,row] of sheet.data.slice(1,5).entries()){
    f.as(row[0]);assert.equal(state().owner,row[4]);assert(v.monthlyReport(month));
    const result=v.savePunch({day:d,kind:'IN',owner:row[4],id:event()});
    assert(result.ok);if(i===0)original=result.event;
  }
  const lead=sheet.data[5],leadId=lead[4],regular=sheet.data[6];
  f.as(lead[0]);assert.equal(state().adminUrl,'https://app.invalid/exec?view=admin');
  assert(!v.monthlyReport(month).rows.some(r=>r.member===leadId));
  assert(!v.monthlyReport(month).members.some(r=>r.id===leadId));
  assert.throws(()=>v.savePunch({day:d,kind:'IN',owner:leadId,id:event()}),/전용/);
  assert.throws(()=>v.punchStatus(d,'IN',event(),leadId),/전용/);
  assert.throws(()=>v.myScheduleNotices(),/전용/);assert.throws(()=>v.myScheduleMonth(month),/전용/);
  assert.throws(()=>v.saveMySchedule({day:d,type:'연차',before:null}),/전용/);
  const fix={day:d,member:original.member,kind:'IN',event:original.id,before:now,at:now-60000,reason:'시각 확인'};
  assert(v.correctAttendance(fix));
  assert.equal(b.getSheetByName('AUDIT_LOG').data.at(-1)[8],lead[0]);
  assert.equal(v.eventsAt_(v.context_(true),d).IN,null);
  f.as(regular[0]);assert.throws(()=>v.monthlyReport(month),/권한/);assert.throws(()=>v.correctAttendance(fix),/권한/);
  f.as(lead[0]);lead[2]='퇴사';assert.throws(()=>v.monthlyReport(month),/권한/);assert.throws(state,/권한/);lead[2]='재직';
  const old=b.getSheetByName('POLICY'),then=Date.parse(y+'T12:00:00+09:00');
  old.data.push([y,then,JSON.stringify(v.settings_(b)),1,JSON.stringify([leadId,lead[5],lead[1],true,[y,leadId,'09:00','18:00','주말·공휴일 지원 근무','',''],2])]);
  b.getSheetByName('EVENTS').data.push(['historic',leadId,y,'IN',then,then]);
  const report=v.monthlyReport(month);
  assert(report.rows.some(r=>r.member===leadId&&r.day===y&&r.arrive.original===then));
  assert(!report.rows.some(r=>r.member===leadId&&r.day>=d));
});
test('legacy roster keeps history slots and duplicate display names are account-scoped',()=>{
  const f=context({beforeSetup(v,books,props){
    const b=v.SpreadsheetApp.create(),sheet=b.insertSheet('MEMBERS');
    props.set('AB_BOOK',b.getId());
    sheet.data.push(['Member ID','Slot','Name','Workspace Email','Listing Worker','Role','Active','Listing Audience','Slack User ID','Slack Reminders'],
      ['M001',1,'테스트 관리자','admin@corp.test','1','ADMIN',true,'WORKER','',true],
      ['M024',24,'테스트 사용자','other@corp.test','2','WORKER',true,'WORKER','',false],
      ['M025',25,'퇴사자','former@corp.test','3','WORKER',false,'WORKER','',''],
      ['M026',26,'AM','am@corp.test','4','WORKER',true,'AM','','']);
  }});
  const v=f.api;
  assert.equal(v.workerState().owner,'M001');assert.equal(v.workerState().name,'테스트 사용자');
  f.as('other@corp.test');assert.equal(v.workerState().owner,'M024');assert.equal(v.context_(false).member.slot,24);
  for(const email of ['am@corp.test','former@corp.test']){f.as(email);assert.throws(()=>v.workerState(),/접근 권한/);}
});
test('account name, stale browser and isolation',()=>{
  assert(a.savePunch(one).ok);
  h.as('member2@corp.test');
  assert.equal(a.workerState().name,'팀원2');assert.equal(a.savePunch(two).reason,'ACCOUNT_CHANGED');
  assert(!a.punchStatus(day,'IN',one.id,'M001').ok);
  assert.throws(()=>a.correctAttendance({day,kind:'IN',member:'M001'}));
  h.as('admin@corp.test');assert(a.savePunch(two).ok);
});
test('lost write and acknowledgement, account and role isolation',()=>{
  const f=context(),v=f.api,p=kindId('IN'),out=kindId('OUT');
  f.fail('before');assert.throws(()=>v.savePunch(p));v.repairAttendance_();assert(v.punchStatus(day,'IN',p.id).own);
  f.fail('after');assert.throws(()=>v.savePunch(out));v.repairAttendance_();
  assert.equal(v.savePunch(out).event.received,v.punchStatus(day,'OUT',out.id).event.received);
  for(const user of ['','unknown@corp.test','admin@another.test']){f.as(user);assert.throws(()=>v.workerState());}
  h.as('member2@corp.test');assert.throws(()=>a.monthlyReport(day.slice(0,7)));assert(!a.punchStatus(day,'IN',one.id).ok);h.as('admin@corp.test');
});
test('two legacy months migrate once, keeping timestamps, close metadata, policies and corrections',()=>{
  const f=context(),v=f.api,book=f.book,ym=day.slice(0,7).replace('-','');
  const later=day.slice(0,4)==='2027'?'2028-01-03':'2027-01-03';
  const old=book.insertSheet('EVENTS_'+ym),current=book.getSheetByName('EVENTS');
  const headers=current.data[0],retired=Array(6).fill('legacy');
  old.data[0]=headers.slice(0,6).concat(retired,headers.slice(6,12),retired,headers.slice(12));
  const t=Date.parse(day+'T09:00:00+09:00'),u=t+3600000;
  old.data[42]=[one.id,'M001',day,'IN',t,t+7,...retired,two.id,'M001',day,'OUT',u,u+7,...retired];
  const staged=[one.id,'M001',day,'IN',t,t+7,two.id,'M001',Date.parse(day+'T00:00:00Z')/86400000+25569,'OUT',u,u+7];
  current.data.push(staged);
  const other=book.insertSheet('EVENTS_'+later.slice(0,7).replace('-',''));other.data[0]=headers.slice();
  const t2=Date.parse(later+'T09:00:00+09:00');
  other.data[5]=['second','M001',later,'IN',t2,t2+1,'','','','','','',t2+500,t2+700,''];
  const hist=book.insertSheet('POLICY_'+later.slice(0,7).replace('-',''));
  hist.data[0]=book.getSheetByName('POLICY').data[0].slice();
  hist.data[3]=[later,t2,JSON.stringify(v.context_(false).settings),1,JSON.stringify(['M001',1,'옛 이름',true,null])];
  const sched=book.getSheetByName('SCHEDULE');sched.data[0].splice(4,0,'Break minutes','Approved overtime minutes');sched.data[0].splice(7,0,'Planned location');
  sched.data.push([day,'M001','09:00','18:00','60','0','휴무','retired value','0.5','staff note']);
  book.getSheetByName('AUDIT_LOG').data.push(['fix',one.id,'M001',day,'IN',t,t+11,t+100,'admin','기존 정정']);
  v.setupAttendanceBoard();v.setupAttendanceBoard();
  assert(!book.getSheets().some(s=>/^(EVENTS|POLICY)_/.test(s.getName())));assert.equal(current.data.length,3);
  assert.equal(v.eventsAt_(v.context_(false),later).closed,t2+700);
  const row=v.monthlyReport(day.slice(0,7)).rows.find(x=>x.day===day);
  assert.equal(row.arrive.t,t+11);assert.equal(row.arrive.original,t);assert.equal(row.leave.id,two.id);
  assert.equal(row.leaveDays,.5);assert(row.notes.includes('staff note'));assert(!JSON.stringify(row).includes('retired value'));
  assert.equal(v.storedDayPolicies_(book,later.slice(0,7),later).get(later).members.get('M001').name,'옛 이름');
  assert(f.props.get('AB_FIXED_BACKUP/'+book.getId()));
});
test('new month appends to the same tabs and old-day recovery need not be sorted',()=>{
  const f=context(),v=f.api,b=f.book,ctx=v.context_(false),events=b.getSheetByName('EVENTS'),policy=b.getSheetByName('POLICY');
  const names=b.getSheets().map(s=>s.getName()).sort();
  const start=policy.getLastRow();
  for(const day of ['2030-12-31','2031-01-02','2030-12-30']){
    const at=Date.parse(day+'T09:28:00+09:00');
    v.Date=class extends Date{static now(){return at;}};
    const input={day,kind:'IN',id:day+'/IN/'+crypto.randomUUID()};
    assert(v.savePunch_(ctx,input,at).ok);assert(v.savePunch_(ctx,input,at).ok);
    v.captureDayPolicy_(b);v.captureDayPolicy_(b);
    assert(v.savePunch_(ctx,{day,kind:'OUT',id:day+'/OUT/'+crypto.randomUUID()},at+3600000).ok);
  }
  assert.equal(events.getLastRow(),4);assert.equal(policy.getLastRow(),start+3);
  assert.deepEqual(b.getSheets().map(s=>s.getName()).sort(),names);
  assert.equal(v.monthlyReport('2030-12').rows.filter(r=>r.arrive&&r.leave).length,2);
  assert.equal(v.myScheduleMonth('2031-01').rows.filter(r=>r.clockIn&&r.clockOut).length,1);
});
test('compact schedules preserve existing notes, dated policies and unversioned schedule edits',()=>{
  const f=context(),v=f.api,b=f.book,d='2026-11-03',id='M001';
  const sheet=b.getSheetByName('SCHEDULE'),settings=b.getSheetByName('SETTINGS'),policy=b.getSheetByName('POLICY');
  sheet.data[0].splice(4,0,'Break minutes','Approved overtime minutes');
  sheet.data.push([d,id,'22:00','02:00','30','60','승인 야간근무',0,'관리 메모']);
  const cfg=settings.data.find(r=>r[0]==='DEFAULT_END');cfg[2]='팀에서 작성한 메모';
  const rules={...v.settings_(b),AUTO_CLOSE_FROM:d},old=sheet.data[1].slice(0,7);
  policy.data.push([d,1,JSON.stringify(rules),1,JSON.stringify([id,1,'관리자',true,old])]);
  const audit=b.getSheetByName('AUDIT_LOG');
  v.setupAttendanceBoard();v.setupAttendanceBoard();
  assert.equal(sheet.data[0].length,7);assert.deepEqual(sheet.data[1],[d,id,'22:00','02:00','승인 야간근무',0,'관리 메모']);
  assert.equal(cfg[2],'팀에서 작성한 메모');assert.match(settings.data.find(r=>r[0]==='DEFAULT_START')[2],/예정 출근/);
  const read=()=>v.readDayPolicies_(b,d.slice(0,7),d).get(d).members.get(id);
  const previous=read();
  assert.equal(previous.schedule[4],'승인 야간근무');
  assert.equal(v.closeDue_(previous,d,previous.schedule,rules),Date.parse('2026-11-04T03:30:00+09:00'));
  const payload={member:{id},rules,schedule:[d,id,'14:30','18:00','','','반차','0.5']};
  audit.data.push(['edit','schedule',id,d,'SCHEDULE','null',JSON.stringify(payload),2,'','']);
  assert.equal(read().schedule[4],'반차');assert.equal(read().schedule[5],'0.5');
});
test('elapsed time, missing stamps and audited corrections',()=>{
  const base=Date.parse(day+'T09:00:00+09:00'),hr=3600000,settings={...c.settings,MISSING_GRACE_MIN:'5'};
  const s=[day,c.member.id,'09:00','18:00','','',''];
  const row=a.reportDay_(c.member,day,{t:base-hr},{t:base+10*hr},s,settings,Date.now());
  assert.equal(row.inStamp,'정상출근');assert.equal(row.outStamp,'정상퇴근');assert(!Object.hasOwn(row,'extra'));assert(!Object.hasOwn(row,'credit'));assert.equal(row.elapsed,660);assert.equal(a.reportDay_(c.member,day,null,null,s,settings,base+12*hr).missing,1);
  const before=a.workerState().IN.received;
  a.correctAttendance({day,member:c.member.id,kind:'IN',event:one.id,at:before-1,before,reason:'시각 정정 테스트'});
  assert.equal(a.workerState().IN.received,before);
  const fixed=a.monthlyReport(day.slice(0,7)).rows.find(x=>x.member===c.member.id&&x.day===day);
  assert.equal(fixed.arrive.original,before);assert.equal(fixed.arrive.t,before-1);
});
console.log(passed+' suites passed');
}
