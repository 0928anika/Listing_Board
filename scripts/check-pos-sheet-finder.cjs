const fs=require('fs'),vm=require('vm'),assert=require('node:assert/strict');
const code=fs.readFileSync('utilities/pos-sheet-finder/PosSheetFinder.gs','utf8');
const ROOT='ROOT_FOLDER_0001',SUB='SUB_FOLDER_0002',LOCKED='LOCKED_FOLDER_03',A='SPREADSHEET_0001',B='SPREADSHEET_0002',C='SPREADSHEET_0003',BAD='SPREADSHEET_BAD1';
const FOLDER='application/vnd.google-apps.folder',SHEET='application/vnd.google-apps.spreadsheet',SHORT='application/vnd.google-apps.shortcut';
let passed=0;const check=fn=>{fn();passed++;};
function harness(options={}){
  let time=0,nextId=100,locked=false;const properties=new Map(),books=new Map(),calls=[],sleeps=[],deleted=[],triggers=[{getUniqueId:()=> 'unrelated',getHandlerFunction:()=> 'unrelatedHandler'}];
  const state={denied:true,denyTriggers:false,latency:0,expireToken:false,transient:0,...options};
  class Clock extends Date{constructor(...args){super(...(args.length?args:[time]));}static now(){return time;}}
  class Range{
    constructor(sheet,y,x,n=1,m=1){Object.assign(this,{sheet,y,x,n,m});assert.ok(y+n-1<=sheet.maxRows,'out of grid');}
    setValues(values){assert.equal(values.length,this.n);for(let i=0;i<this.n;i++){assert.equal(values[i].length,this.m);const row=this.sheet.data[this.y+i-1]||(this.sheet.data[this.y+i-1]=[]);for(let j=0;j<this.m;j++)row[this.x+j-1]=values[i][j];}return this;}
    getValues(){return Array.from({length:this.n},(_,i)=>Array.from({length:this.m},(_,j)=>(this.sheet.data[this.y+i-1]||[])[this.x+j-1]??''));}
  }
  class Tab{
    constructor(book,name){this.book=book;this.name=name;this.id=nextId++;this.data=[];this.maxRows=1000;}
    getName(){return this.name;}setName(name){this.name=name;return this;}getSheetId(){return this.id;}getLastRow(){let i=this.data.length;while(i&&!(this.data[i-1]||[]).some(v=>v!==''&&v!==undefined))i--;return i;}
    getRange(...args){return new Range(this,...args);}getMaxRows(){return this.maxRows;}insertRowsAfter(last,count){assert.equal(last,this.maxRows);this.maxRows+=count;}setFrozenRows(){}setColumnWidths(){}setColumnWidth(){}hideColumns(){}hideSheet(){}
  }
  class Book{
    constructor(){this.id='OUTPUT_BOOK_'+nextId++;this.tabs=[new Tab(this,'Sheet1')];books.set(this.id,this);}getSheets(){return this.tabs;}insertSheet(name){const s=new Tab(this,name);this.tabs.push(s);return s;}getId(){return this.id;}getUrl(){return 'https://docs.google.com/spreadsheets/d/'+this.id+'/edit';}tab(name){return this.tabs.find(s=>s.name===name);}
  }
  const props={getProperty:k=>properties.get(k)||null,setProperty(k,v){properties.set(k,v);return this;},deleteProperty(k){properties.delete(k);return this;}};
  function api(url,opts){
    calls.push({url,opts});assert.equal(opts.method,'get');assert.equal(opts.headers.Authorization,'Bearer test-oauth-token');time+=state.latency;
    const u=new URL(url);let status=200,body;
    if(u.hostname==='www.googleapis.com'&&u.pathname.startsWith('/drive/v3/files/')){
      const id=u.pathname.split('/').pop();if(id===ROOT||id===SUB)body={id,name:id,mimeType:FOLDER,driveId:'TEAM_DRIVE_1'};else if(id===LOCKED){if(state.denied){status=403;body={error:{message:'permission denied'}};}else body={id,name:'Unlocked',mimeType:FOLDER,driveId:'TEAM_DRIVE_1'};}else if(id.startsWith('DEEP_FOLDER_'))body={id,name:id,mimeType:FOLDER,driveId:'TEAM_DRIVE_1'};else{status=404;body={error:{message:'missing root'}};}
    }else if(u.hostname==='www.googleapis.com'&&u.pathname==='/drive/v3/files'){
      assert.equal(u.searchParams.get('supportsAllDrives'),'true');assert.equal(u.searchParams.get('includeItemsFromAllDrives'),'true');const parent=(u.searchParams.get('q').match(/^'([^']+)'/)||[])[1],token=u.searchParams.get('pageToken');
      if(parent===ROOT){assert.equal(u.searchParams.get('corpora'),'drive');assert.equal(u.searchParams.get('driveId'),'TEAM_DRIVE_1');if(token&&state.expireToken){state.expireToken=false;status=400;body={error:{message:'invalid page token'}};}else if(!token){body={nextPageToken:'NEXT',files:[{id:SUB,name:'Sub',mimeType:FOLDER,driveId:'TEAM_DRIVE_1'},{id:A,name:'File A',mimeType:SHEET},{id:'shortcutA',name:'Duplicate A',mimeType:SHORT,shortcutDetails:{targetId:A,targetMimeType:SHEET}},{id:'cycle',name:'Back to root',mimeType:SHORT,shortcutDetails:{targetId:ROOT,targetMimeType:FOLDER}}]};}else body={files:[{id:B,name:'File B',mimeType:SHEET},{id:BAD,name:'Forbidden',mimeType:SHEET},...Array.from(books.keys(),id=>({id,name:'Output',mimeType:SHEET}))]};}
      else if(parent===SUB)body={files:[{id:C,name:'=UNSAFE',mimeType:SHEET},{id:LOCKED,name:'Locked subfolder',mimeType:FOLDER,driveId:'TEAM_DRIVE_1'},{id:'xlsx-file',name:'Not Google Sheets',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}]};
      else if(parent===LOCKED&&state.denied){status=403;body={error:{message:'folder permission denied'}};}else body={files:[]};
    }else if(u.hostname==='sheets.googleapis.com'){
      const id=u.pathname.split('/').pop();assert.equal(u.searchParams.get('includeGridData'),'false');assert.ok(u.searchParams.get('fields').includes('sheetId'));
      if(id===A&&state.transient){state.transient--;status=429;body={error:{message:'rate limited'}};}
      else if(id===BAD&&state.denied){status=403;body={error:{message:'file permission denied'}};}
      else {const names=id===A?['POS','pre_pos_2026','DEPOSIT','catalog']:id===B?['sales','position']:id===C?['=POS(1)','pOs summary']:['POS restored'];body={spreadsheetId:id,properties:{title:id===C?'=UNSAFE':'Actual '+id},sheets:(state.noMatches?['catalog']:state.manyTabs&&id===A?Array.from({length:1005},(_,i)=>'POS '+i):names).map((title,sheetId)=>({properties:{title,sheetId}}))};}
    }else throw Error('Unexpected URL '+url);
    if(state.deepChain&&u.pathname==='/drive/v3/files'){
      const parent=(u.searchParams.get('q').match(/^'([^']+)'/)||[])[1];if(parent===SUB)body.files.push({id:'DEEP_FOLDER_0',name:'Deep 0',mimeType:FOLDER});
      if(parent&&parent.startsWith('DEEP_FOLDER_')){const n=Number(parent.slice('DEEP_FOLDER_'.length));assert.equal(u.searchParams.get('corpora'),'drive');body={files:n<9?[{id:'DEEP_FOLDER_'+(n+1),name:'Deep '+(n+1),mimeType:FOLDER}]:[{id:'DEEPEST_SHEET_01',name:'Deep spreadsheet',mimeType:SHEET}]};}
    }
    if(state.emptyFirstPage&&u.pathname==='/drive/v3/files'&&!u.searchParams.get('pageToken')&&u.searchParams.get('q').includes(ROOT))body={files:[],nextPageToken:'NEXT'};
    const malformed=state.malformedFolder&&u.pathname==='/drive/v3/files'&&u.searchParams.get('q').includes(SUB);
    return {getResponseCode:()=>status,getContentText:()=>malformed?'<html>bad response</html>':JSON.stringify(body)};
  }
  const ctx=vm.createContext({Date:Clock,console:{log(){},error(){}},PropertiesService:{getUserProperties:()=>props},LockService:{getUserLock:()=>({tryLock(){if(locked)return false;locked=true;return true;},releaseLock(){locked=false;}})},Utilities:{formatDate:()=> '2026-12-11 12:00:00',getUuid:()=> 'job-'+nextId++,sleep:ms=>{sleeps.push(ms);time+=ms;}},UrlFetchApp:{fetch:api},SpreadsheetApp:{create:()=>new Book(),openById:id=>{assert.ok(books.has(id),'Source spreadsheet must never be opened for writing');return books.get(id);}},ScriptApp:{getOAuthToken:()=> 'test-oauth-token',getProjectTriggers:()=>triggers.slice(),deleteTrigger(t){deleted.push(t.getUniqueId());triggers.splice(triggers.indexOf(t),1);},newTrigger(handler){return {timeBased(){return this;},everyMinutes(){return this;},create(){if(state.denyTriggers)throw Error('trigger quota');const id='trigger-'+nextId++,t={getUniqueId:()=>id,getHandlerFunction:()=>handler};triggers.push(t);return t;}};}}});
  vm.runInContext(code,ctx);function config(values){for(const [key,value] of Object.entries(values))vm.runInContext('POS_SCAN_OPTIONS['+JSON.stringify(key)+']='+JSON.stringify(value),ctx);}
  const job=()=>JSON.parse(properties.get('POS_SHEET_FINDER_V1')),book=()=>books.get(job().outputId);
  return {ctx,state,properties,books,calls,sleeps,triggers,deleted,job,book,config,advance:ms=>time+=ms};
}
check(()=>{const h=harness();assert.equal(h.ctx.posScanParseFolder_(ROOT).id,ROOT);assert.equal(h.ctx.posScanParseFolder_('https://drive.google.com/drive/u/0/folders/'+ROOT+'?resourcekey=abc_123').resourceKey,'abc_123');assert.equal(h.ctx.posScanParseFolder_('https://drive.google.com/open?id='+ROOT).id,ROOT);});
check(()=>{const h=harness();for(const value of ['https://evil.test/folders/'+ROOT,'https://drive.google.com/file/d/'+ROOT,'tiny','../foo'])assert.throws(()=>h.ctx.posScanParseFolder_(value));});
const h=harness();h.ctx.startPosSheetScan(ROOT);
check(()=>assert.equal(h.job().status,'COMPLETE'));
check(()=>{const rows=h.book().tab('POS 조회 결과').data.slice(1);assert.equal(rows.length,6);assert.equal(new Set(rows.map(r=>r[2])).size,6);assert.ok(rows.some(r=>r[2].endsWith('#gid=0')));});
check(()=>{const rows=h.book().tab('POS 조회 결과').data.slice(1);assert.ok(rows.some(r=>r[1]==='pre_pos_2026'));assert.ok(rows.some(r=>r[1]==='DEPOSIT'));assert.ok(rows.some(r=>r[1]==='position'));assert.ok(rows.some(r=>r[1]==="'=POS(1)"));assert.ok(rows.some(r=>r[0]==="'=UNSAFE"));});
check(()=>{const rows=h.book().tab('조회 현황').data;assert.equal(rows[2][1],4);assert.equal(rows[3][1],4);assert.equal(rows[4][1],3);assert.equal(rows[5][1],6);assert.equal(rows[7][1],1);assert.equal(rows[8][1],1);assert.ok(rows[0][1].includes('일부 실패'));});
check(()=>{const rows=h.book().tab('조회 실패').data.slice(1);assert.equal(rows.length,2);assert.ok(rows.some(r=>r[2]===BAD));assert.ok(rows.some(r=>r[2]===LOCKED));});
check(()=>{const rows=h.book().tab('탐색 상태').data.slice(1);assert.equal(rows.filter(r=>r[1]===A).length,1);assert.equal(rows.filter(r=>r[1]===ROOT).length,1);assert.ok(!rows.some(r=>r[1]===h.job().outputId));assert.ok(h.calls.every(c=>c.opts.method==='get'));});
check(()=>{assert.equal(h.triggers.length,1);assert.equal(h.triggers[0].getUniqueId(),'unrelated');assert.ok(h.deleted.every(id=>id!=='unrelated'));assert.ok(!h.properties.get('POS_SHEET_FINDER_V1').includes('test-oauth-token'));});
check(()=>{h.state.denied=false;h.ctx.retryFailedPosSheetScan();assert.equal(h.book().tab('POS 조회 결과').data.length-1,7);const summary=h.book().tab('조회 현황').data;assert.equal(summary[4][1],4);assert.equal(summary[7][1],0);assert.equal(summary[8][1],0);});
check(()=>{const q=h.book().tab('탐색 상태'),index=q.data.findIndex(r=>r[1]===A),j=h.job();q.data[index][4]='TODO';j.cursor=index+1;j.status='RUNNING';h.properties.set('POS_SHEET_FINDER_V1',JSON.stringify(j));h.ctx.resumePosSheetScan();assert.equal(h.book().tab('POS 조회 결과').data.length-1,7);});
check(()=>{const q=h.book().tab('탐색 상태'),j=h.job();q.data[1][3]='';q.data[1][4]='TODO';j.cursor=2;j.status='RUNNING';h.properties.set('POS_SHEET_FINDER_V1',JSON.stringify(j));h.ctx.resumePosSheetScan();assert.equal(q.data.filter(r=>r[0]==='SHEET').length,4);assert.equal(h.book().tab('POS 조회 결과').data.length-1,7);});
check(()=>{const slow=harness({latency:1500});slow.config({maxRunMs:12000});slow.ctx.startPosSheetScan(ROOT);assert.equal(slow.job().status,'RUNNING');assert.equal(slow.triggers.length,2);let guard=0;while(slow.job().status==='RUNNING'&&guard++<30)slow.ctx.resumePosSheetScan({triggerUid:slow.job().triggerId});assert.equal(slow.job().status,'COMPLETE');assert.equal(slow.book().tab('POS 조회 결과').data.length-1,6);assert.equal(slow.triggers.length,1);});
check(()=>{const x=harness({expireToken:true});x.ctx.startPosSheetScan(ROOT);assert.equal(x.job().status,'COMPLETE');assert.equal(x.book().tab('POS 조회 결과').data.length-1,6);assert.equal(x.book().tab('탐색 상태').data.filter(r=>r[0]==='SHEET').length,4);});
check(()=>{const x=harness({transient:2});x.ctx.startPosSheetScan(ROOT);assert.deepEqual(x.sleeps,[500,1000]);assert.equal(x.book().tab('POS 조회 결과').data.length-1,6);});
check(()=>{const x=harness({denyTriggers:true});x.ctx.startPosSheetScan(ROOT);assert.equal(x.job().autoResume,false);assert.equal(x.job().status,'COMPLETE');});
check(()=>{const x=harness({latency:1500});x.config({maxRunMs:12000});x.ctx.startPosSheetScan(ROOT);assert.throws(()=>x.ctx.startPosSheetScan(ROOT),/진행 중/);x.ctx.cancelPosSheetScan();assert.equal(x.job().status,'CANCELLED');assert.equal(x.triggers.length,1);const before=x.calls.length;x.ctx.resumePosSheetScan();assert.equal(x.calls.length,before);});
check(()=>{const x=harness();assert.throws(()=>x.ctx.startPosSheetScan('MISSING_ROOT_01'),/404/);assert.equal(x.books.size,0);});
check(()=>{const x=harness();x.ctx.startPosSheetScan(ROOT);const oldBook=x.book(),before=JSON.stringify(oldBook.tabs.map(t=>t.data));x.ctx.startPosSheetScan(ROOT);assert.equal(x.books.size,2);assert.equal(JSON.stringify(oldBook.tabs.map(t=>t.data)),before);});
check(()=>{const x=harness();x.ctx.startPosSheetScan(ROOT);const s=x.book().tab('POS 조회 결과');s.maxRows=s.getLastRow();x.ctx.posScanWriteRows_(s,s.getLastRow()+1,[['file','POS','https://test']],3);assert.ok(s.maxRows>s.getLastRow());});
check(()=>{const manifest=JSON.parse(fs.readFileSync('utilities/pos-sheet-finder/appsscript.json','utf8'));assert.ok(manifest.oauthScopes.includes('https://www.googleapis.com/auth/drive.readonly'));assert.ok(!code.includes('DriveApp'));assert.ok(!code.includes('onOpen('));assert.ok(!code.includes('getDocumentProperties'));});

check(()=>{const x=harness({noMatches:true});x.ctx.startPosSheetScan(ROOT);assert.equal(x.book().tab('POS 조회 결과').getLastRow(),1);assert.equal(x.book().tab('조회 현황').data[4][1],0);assert.equal(x.book().tab('조회 현황').data[5][1],0);});
check(()=>{const x=harness({manyTabs:true});x.ctx.startPosSheetScan(ROOT);const sheet=x.book().tab('POS 조회 결과');assert.equal(sheet.getLastRow()-1,1008);assert.ok(sheet.getMaxRows()>=1009);assert.equal(x.book().tab('조회 현황').data[5][1],1008);});
check(()=>{const x=harness({transient:100});x.ctx.startPosSheetScan(ROOT);assert.equal(x.book().tab('조회 현황').data[7][1],2);assert.equal(x.book().tab('POS 조회 결과').getLastRow()-1,3);assert.equal(x.calls.filter(c=>c.url.includes('/'+A+'?')).length,4);});
check(()=>{const x=harness();x.ctx.startPosSheetScan('https://drive.google.com/drive/folders/'+ROOT+'?resourcekey=resource_key');assert.equal(x.calls[0].opts.headers['X-Goog-Drive-Resource-Keys'],ROOT+'/resource_key');});

check(()=>{const x=harness({deepChain:true});x.ctx.startPosSheetScan(ROOT);assert.equal(x.job().status,'COMPLETE');assert.equal(x.book().tab('POS 조회 결과').getLastRow()-1,7);const folders=x.book().tab('폴더별 탐색').data.slice(1);assert.equal(folders.filter(r=>r[0].startsWith('Deep')).length,10);assert.ok(folders.every(r=>r.length===7));assert.ok(x.calls.filter(c=>new URL(c.url).pathname==='/drive/v3/files').every(c=>!new URL(c.url).searchParams.get('q').includes('mimeType')));});
check(()=>{const x=harness();x.ctx.startPosSheetScan(ROOT);const audit=x.book().tab('탐색 내역').data;assert.ok(audit.some(r=>r[4]==='제외: Excel 파일'));assert.equal(x.book().tab('조회 현황').data[19][1],1);assert.equal(x.book().tab('조회 현황').data[16][1],3);assert.equal(x.book().tab('조회 현황').data[15][1],'https://drive.google.com/drive/folders/'+ROOT);});
check(()=>{const x=harness();x.ctx.startPosSheetScan(ROOT);const before=x.book().tab('POS 조회 결과').getLastRow(),audit=x.book().tab('탐색 내역').getLastRow();x.ctx.recheckPosSheetFolders();assert.equal(x.book().tab('POS 조회 결과').getLastRow(),before);assert.equal(x.book().tab('탐색 내역').getLastRow(),audit);assert.equal(x.job().status,'COMPLETE');});
check(()=>{const x=harness({emptyFirstPage:true});x.ctx.startPosSheetScan(ROOT);assert.equal(x.book().tab('조회 현황').data[2][1],2);assert.ok(x.calls.some(c=>new URL(c.url).searchParams.get('pageToken')==='NEXT'));});
check(()=>{const x=harness({malformedFolder:true});x.ctx.startPosSheetScan(ROOT);assert.equal(x.book().tab('조회 현황').data[8][1],1);assert.ok(x.book().tab('조회 실패').data.some(r=>String(r[4]).includes('JSON')));assert.ok(x.book().tab('조회 현황').data[0][1].includes('실패'));});
check(()=>{const x=harness();x.ctx.startPosSheetScan(ROOT);const j=x.job();j.status='RUNNING';j.cursor=999;x.book().tab('탐색 상태').data.find(r=>r[1]===A)[4]='TODO';x.properties.set('POS_SHEET_FINDER_V1',JSON.stringify(j));x.ctx.resumePosSheetScan();assert.equal(x.job().status,'RUNNING');x.ctx.resumePosSheetScan();assert.equal(x.job().status,'COMPLETE');});

check(()=>{const x=harness();x.ctx.startPosSheetScan(ROOT);const job=x.job(),oldIds=[job.auditId,job.foldersId];x.book().tabs=x.book().tabs.filter(t=>!oldIds.includes(t.id));delete job.auditId;delete job.foldersId;x.properties.set('POS_SHEET_FINDER_V1',JSON.stringify(job));x.ctx.recheckPosSheetFolders();assert.ok(x.book().tab('탐색 내역'));assert.ok(x.book().tab('폴더별 탐색'));assert.equal(x.book().tab('POS 조회 결과').getLastRow()-1,6);});
console.log(JSON.stringify({passed,failed:0,scope:'Synthetic POS utility integration: nested/paged/shared folders, shortcuts/cycles, POS matching, counters, per-file failures, retries, persisted resume/dedup, cancellation, trigger ownership, output-only writes and grid growth; no live Drive access'}));
