'use strict';
const assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm'),path=require('node:path'),crypto=require('node:crypto');
const root=path.resolve(__dirname,'..'),app=path.join(root,'AppsScript');
function context({standalone=false,quickInstall=false,beforeSetup}={}){
  const books=new Map(),props=new Map();
  let identity='admin@corp.test',failure='',locked=false;
  function book(id){
    const sheets=new Map();
    const b={getId:()=>id,getUrl:()=>id,getSheets:()=>[...sheets.values()],setSpreadsheetTimeZone(){},setSpreadsheetLocale(){},setRecalculationInterval(){},getSheetByName:n=>sheets.get(n),insertSheet(name){
      const data=[],num=sheets.size;
      let width=26;
      const s={data,getName:()=>name,setName(n){sheets.delete(name);name=n;sheets.set(n,s);},getParent:()=>b,getSheetId:()=>num,getLastRow:()=>data.length,getMaxRows:()=>10000,getMaxColumns:()=>width,insertColumnsAfter(_,count){width+=count;},hideColumns(){},setFrozenRows(){},
        getRange(r,c=1,height=1,width=1){
          if(typeof r==='string'){const a=r.match(/^([A-Z]+)(\d+)?/);r=Number(a[2])||1;c=colNumber(a[1]);}
          function read(i,j){
            const row=data[r-1+i]||[],col=c-1+j,value=row[col]??'';
            return value;
          }
          const o={getValues:()=>Array.from({length:height},(_,i)=>Array.from({length:width},(_,j)=>read(i,j))),
            getDisplayValues:()=>o.getValues().map(v=>v.map(String)),setValues(rows){rows.forEach((row,i)=>{const x=data[r-1+i]??=[];row.forEach((v,j)=>x[c-1+j]=v);});return o;}};
          o.setValue=v=>o.setValues([[v]]);
          o.createTextFinder=key=>({matchEntireCell:()=>({findAll:()=>o.getValues().flatMap((row,i)=>String(row[0])===key?[{getRow:()=>r+i}]:[])})});
          for(const k of ['setNumberFormat','setBackground','setFontColor','setFontWeight'])o[k]=()=>o;
          return o;
        }};
      sheets.set(name,s);return s;
    },sheets:sheets};books.set(id,b);return b;
  }
  const propsAPI={getProperty:k=>props.get(k)??null,setProperty:(k,v)=>props.set(k,v),deleteProperty:k=>props.delete(k),getProperties:()=>Object.fromEntries(props)};
  const sandbox={Date,console:{log(){}},SpreadsheetApp:{create:()=>book('book-'+books.size),getActiveSpreadsheet:()=>null,openById:id=>books.get(id),flush(){}},
    Session:{getActiveUser:()=>({getEmail:()=>identity}),getEffectiveUser:()=>({getEmail:()=>identity})},
    PropertiesService:{getScriptProperties:()=>propsAPI},LockService:{getUserLock:()=>({tryLock:()=>true,releaseLock(){}}),getScriptLock:()=>({hasLock:()=>locked,waitLock(){assert(!locked);locked=true;},releaseLock(){locked=false;}})},
    ScriptApp:{AuthMode:{FULL:'FULL'},requireAllScopes(mode){assert.equal(mode,'FULL');},getProjectTriggers:()=>[{getHandlerFunction:()=> 'repairAttendance_'}]},
    Utilities:{getUuid:crypto.randomUUID,formatDate:d=>new Date(+d+32400000).toISOString().slice(0,10),DigestAlgorithm:{SHA_256:'sha256'},computeDigest:(a,s)=>crypto.createHash(a).update(s).digest(),base64EncodeWebSafe:b=>Buffer.from(b).toString('base64url')},
    Sheets:{Spreadsheets:{Values:{batchGet(id,{ranges,valueRenderOption}){return {valueRanges:ranges.map(range=>{const [name,cells]=range.split('!'),s=books.get(id).getSheetByName(name);
      const match=cells.match(/([A-Z]+)(\d+):([A-Z]+)(\d*)/),col=colNumber,first=Number(match[2]),height=(Number(match[4])||s.getLastRow())-first+1;
      return {values:height>0?s.getRange(first,col(match[1]),height,col(match[3])-col(match[1])+1)[valueRenderOption==='FORMATTED_VALUE'?'getDisplayValues':'getValues']():[]};})};},
      append({values},id,range){const s=books.get(id).getSheetByName(range.split('!')[0]);s.getRange(s.getLastRow()+1,1,1,values[0].length).setValues(values);}},
      batchUpdate({requests},id){
        if(failure==='before'){failure='';throw Error('before write');}
        for(const {updateCells:u,appendCells:a} of requests){
          if(a){const sh=books.get(id).getSheets().find(s=>s.getSheetId()===a.sheetId);sh.data.push(a.rows[0].values.map(v=>Object.values(v.userEnteredValue)[0]));continue;}
          const sh=[...books.get(id).sheets.values()][u.start.sheetId];
          const vals=u.rows[0].values.map(c=>Object.values(c.userEnteredValue||{})[0]??'');
          sh.getRange(u.start.rowIndex+1,u.start.columnIndex+1,1,vals.length).setValues([vals]);}
        if(failure==='after'){failure='';throw Error('lost acknowledgement');}
      }}}};
  vm.createContext(sandbox);
  const sourceDir=quickInstall?path.join(root,'QuickInstall'):app;
  for(const file of fs.readdirSync(sourceDir).filter(x=>x.endsWith('.gs')))vm.runInContext(fs.readFileSync(path.join(sourceDir,file),'utf8'),sandbox,{filename:file});
  if(beforeSetup)beforeSetup(sandbox,books,props);
  sandbox.setupAttendanceBoard();if(!standalone)sandbox.enableSessionSandbox_();sandbox.setupAttendanceBoard();
  return {api:sandbox,book:books.get(props.get('AB_BOOK')),listing:books.get(props.get('AB_SANDBOX_LISTING')),props,as:v=>identity=v,fail:v=>failure=v};
}
module.exports={context};
function colNumber(s){return [...s].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);}
if(require.main===module){
let passed=0;
function test(title,fn){fn();passed++;console.log('PASS '+title);}
const h=context(),a=h.api,c=a.context_(false),day=a.today_(Date.now(),c.settings),kindId=(kind)=>({kind,day,id:day+'/'+kind+'/'+crypto.randomUUID()});
const memberSheet=h.book.getSheetByName('MEMBERS'),conf=h.listing.getSheetByName('CONFIG');
for(let i=2;i<=40;i++){memberSheet.data.push(['M'+i,i,'팀원'+i,'member'+i+'@corp.test','Worker'+i,'WORKER',true]);conf.data.push(['','','Worker'+i]);}
a.rebuildGate_(h.listing);
const one=kindId('IN'),two=kindId('OUT');
test('downloaded Code.gs initializes from the documented entry point and reuses the same sheet',()=>{
  const f=context({standalone:true,quickInstall:true}),v=f.api;
  const id=f.book.getId(),members=f.book.getSheetByName('MEMBERS');
  v.setupAttendanceBoard();
  assert.equal(f.props.get('AB_BOOK'),id);assert.equal(members.getLastRow(),2);
  v.Session.getActiveUser=()=>({getEmail:()=>'worker@corp.test'});
  assert.throws(()=>v.setupAttendanceBoard(),/로그인 계정과 실행 계정이 다릅니다/);
});
test('new spreadsheet-bound editor initializes a separate ledger without changing its container',()=>{
  let host;
  const f=context({standalone:true,quickInstall:true,beforeSetup(v){
    host=v.SpreadsheetApp.create();
    host.insertSheet('Sheet1');
    v.SpreadsheetApp.getActiveSpreadsheet=()=>host;
  }});
  assert.notEqual(host.getId(),f.book.getId());
  assert.deepEqual(host.getSheets().map(s=>s.getName()),['Sheet1']);
  assert.equal(f.book.getSheetByName('MEMBERS').getLastRow(),2);
});
test('permission, missing identity and Listing context stop initialization before creating data',()=>{
  const cases=[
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
test('new setup is independent and records just the six time-event fields',()=>{
  const f=context({standalone:true}),v=f.api;
  assert.equal(f.props.get('AB_MODE'),'STANDALONE');assert(!f.listing);
  assert.equal(f.book.getSheetByName('OFFICE_NETWORKS'),undefined);
  assert.equal(v.savePunch(kindId('OUT')).reason,'NO_IN');
  const first=v.savePunch(one);
  assert.deepEqual(Object.keys(first.event).sort(),['id','member','day','kind','received','confirmed'].sort());
  assert.equal(v.workerState().listing,'UNLINKED');assert.equal(v.savePunch(one).event.received,first.event.received);
  assert.equal(v.savePunch(kindId('IN')).own,false);
  f.fail('before');assert.throws(()=>v.savePunch(two));v.repairAttendance_();
  assert.equal(v.punchStatus(day,'OUT',two.id).own,true);
  assert.equal(v.savePunch(kindId('OUT')).own,false);
  assert.equal(f.book.getSheetByName('EVENTS_'+day.slice(0,7).replace('-','')).data[0].length,15);
  assert.throws(()=>v.enableSessionSandbox_(),/모드 변경/);
});
test('start blocks checkout and pausing allows checkout immediately',()=>{
  assert(a.savePunch(one).ok);
  const index=h.listing.getSheetByName('AB_ACTIVE'),row=index.data.find(row=>row[0]===c.member.worker);row[1]='active-1';
  assert.equal(a.workerState().listing,'ACTIVE');assert.equal(a.savePunch(two).reason,'ACTIVE');assert(!a.punchStatus(day,'OUT',two.id).ok);
  row[1]='';assert(a.savePunch(two).own);a.repairAttendance_();
  assert.throws(()=>a.gateSessionRequests_(h.listing.getId(),[],['new',c.member.worker,'req','stage','ACTIVE']),/퇴근/);
});
test('lost write and acknowledgement, account and role isolation',()=>{
  const f=context(),v=f.api,p=kindId('IN'),out=kindId('OUT');
  f.fail('before');assert.throws(()=>v.savePunch(p));v.repairAttendance_();assert(v.punchStatus(day,'IN',p.id).own);
  f.fail('after');assert.throws(()=>v.savePunch(out));v.repairAttendance_();
  assert.equal(v.savePunch(out).event.received,v.punchStatus(day,'OUT',out.id).event.received);
  for(const user of ['','unknown@corp.test','admin@another.test']){f.as(user);assert.throws(()=>v.workerState());}
  h.as('member2@corp.test');assert.throws(()=>a.monthlyReport(day.slice(0,7)));assert(!a.punchStatus(day,'IN',one.id).ok);h.as('admin@corp.test');
});
test('legacy month and schedule use original IN/OUT positions and ignore retired data',()=>{
  const f=context({standalone:true}),v=f.api,sh=f.book.getSheetByName('EVENTS_'+day.slice(0,7).replace('-','')),schedule=f.book.getSheetByName('SCHEDULE');
  sh.data[0].length=12;sh.data[0].splice(6,0,...Array(6).fill('legacy fields'));sh.data[0].push(...Array(6).fill('legacy fields'));
  schedule.data[0].splice(7,0,'Planned location');
  schedule.data.push([day,'M001','09:00','18:00','60','0','휴무','retired value','0.5','staff note']);
  v.setupAttendanceBoard_();
  assert(v.savePunch(one).ok);const raw=sh.data[v.rowNum_(v.context_(false).member,day)-1];
  raw[6]='old value';assert(v.savePunch(two).ok);assert.equal(raw[12],two.id);assert.equal(raw[6],'old value');
  const row=v.monthlyReport(day.slice(0,7)).rows.find(x=>x.day===day);
  assert.equal(row.leave.id,two.id);assert.equal(row.leaveDays,.5);assert(row.notes.includes('staff note'));
  assert(!JSON.stringify(row).includes('retired value'));assert(!JSON.stringify(v.workerState()).includes('old value'));
});
test('elapsed time, schedule credit, missing stamps and audited corrections',()=>{
  const base=Date.parse(day+'T09:00:00+09:00'),hr=3600000,settings={...c.settings,MISSING_GRACE_MIN:'5'};
  const s=[day,c.member.id,'09:00','18:00','60','30','','',''];
  const row=a.reportDay_(c.member,day,{t:base-hr},{t:base+10*hr},s,settings,Date.now());
  assert.equal(row.credit,510);assert.equal(row.elapsed,660);assert.equal(a.reportDay_(c.member,day,null,null,s,settings,base+12*hr).missing,2);
  const before=a.workerState().IN.received;
  a.correctAttendance({day,member:c.member.id,kind:'IN',event:one.id,at:before-1,before,reason:'시각 정정 테스트'});
  assert.equal(a.workerState().IN.received,before);
  const fixed=a.monthlyReport(day.slice(0,7)).rows.find(x=>x.member===c.member.id&&x.day===day);
  assert.equal(fixed.arrive.original,before);assert.equal(fixed.arrive.t,before-1);
});
test('measurement writes to a separate synthetic workbook and leaves real time records empty',()=>{
  const f=context(),v=f.api,run=v.prepareMeasurement(4);
  for(const kind of ['IN','OUT']){
    for(let slot=1;slot<=4;slot++){
      const result=v.measurePunch(run.id,slot,{day:run.day,kind,id:run.day+'/'+kind+'/'+crypto.randomUUID()});
      assert(result.ok&&result.own);assert(result.serverMs>=0);
    }
  }
  assert.equal(v.workerState().IN,null);
  assert(v.finishMeasurement(run.id));assert.throws(()=>v.measurePunch(run.id,1,one));
});
console.log(passed+' suites passed');
}
