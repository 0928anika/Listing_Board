'use strict';
const {JSDOM}=require('jsdom'),{context}=require('./verify.cjs'),fs=require('node:fs'),path=require('node:path'),assert=require('node:assert/strict');
const root=path.join(__dirname,'../AppsScript'),file=n=>fs.readFileSync(path.join(root,n+'.html'),'utf8');
(async()=>{
 const f=context(),a=f.api,c=a.context_(false),day=a.today_(Date.now(),c.settings),month=day.slice(0,7);
 for(let i=2;i<=40;i++)f.book.getSheetByName('MEMBERS').data.push(['M'+i,i,'작업자 '+i,'w'+i+'@corp.test','w'+i,'WORKER',true]);
 const roster=a.roster_(f.book),s=f.book.getSheetByName('SCHEDULE');
 for(const m of roster){
  const p={day,kind:'IN',id:day+'/IN/'+require('crypto').randomUUID()};
  a.savePunch_({...c,member:m},p,Date.now());
  s.data.push([day,m.id,'09:00','18:00','60','0','','','검토 메모']);
 }
 const data=a.monthlyReport(month),html=file('Admin').replace(/<\?!= part_\('Common'\) \?>/,file('Common'));
 const d=new JSDOM(html,{runScripts:'dangerously',url:'https://app.invalid/',beforeParse(w){
   w.HTMLElement.prototype.scrollIntoView=()=>{};
   w.google={script:{run:{withSuccessHandler:ok=>({withFailureHandler:()=>({monthlyReport:()=>queueMicrotask(()=>ok(data))})})}}};
 }});
 await new Promise(r=>setImmediate(r));const doc=d.window.document;
 assert.equal(doc.querySelectorAll('tbody tr').length,40);
 doc.querySelector('[data-view="Calendar"]').click();assert.equal(doc.querySelectorAll('button[data-date]').length,data.days);
 doc.querySelector('[data-date="'+day+'"]').click();assert(doc.querySelector('#body > p').textContent.includes('작업자 40'));
 doc.querySelector('[data-view="Monthly Matrix"]').click();assert.equal(doc.querySelectorAll('tbody tr').length,40);
 assert.equal(doc.querySelectorAll('td button[data-detail]').length,data.days*40);
 doc.querySelector('[data-detail="M2"][data-day="'+day+'"]').click();assert(doc.querySelector('#detail').textContent.includes('검토 메모'));
 doc.querySelector('[data-daily="'+day+'"]').click();assert.equal(doc.querySelector('#heading').textContent,'Daily Register');
 d.window.close();console.log('PASS Daily, Calendar day/roster, Monthly Matrix, person/date details for 40 members');
})().catch(e=>{console.error(e);process.exitCode=1;});
