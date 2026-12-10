'use strict';
const assert=require('node:assert/strict'),crypto=require('node:crypto'),{context}=require('./verify.cjs');
(async()=>{
  const f=context(),a=f.api,roster=f.book.getSheetByName('MEMBERS'),map=f.listing.getSheetByName('CONFIG');
  for(let i=1;i<=40;i++){
    roster.data.push(['W'+i,i+1,'직원 '+i,'w'+i+'@corp.test','가상 '+i,'WORKER',true]);map.data.push(['','','가상 '+i]);
  }
  a.rebuildGate_(f.listing);
  const day=a.workerState().day;
  // Queue simultaneous client arrivals; each synchronous server critical section shares one mock store.
  function send(i,p){return new Promise((ok,no)=>setImmediate(()=>{try{f.as('w'+i+'@corp.test');ok(a.savePunch(p));}catch(e){no(e);}}));}
  function operation(kind){return {day,kind,id:day+'/'+kind+'/'+crypto.randomUUID()};}
  for(const kind of ['IN','OUT']){
    const groups=Array.from({length:40},(_,i)=>[send(i+1,operation(kind)),send(i+1,operation(kind))]);
    for(const pair of await Promise.all(groups.map(p=>Promise.all(p)))){
      assert(pair.every(r=>r.ok));assert.equal(pair.filter(r=>r.own).length,1);assert.equal(pair[0].event.id,pair[1].event.id);
    }
  }
  f.as('admin@corp.test');const rows=a.monthlyReport(day.slice(0,7)).rows.filter(r=>r.day===day&&r.arrive);
  assert.equal(rows.length,40);assert.equal(new Set(rows.flatMap(r=>[r.arrive.id,r.leave.id])).size,80);
  console.log('PASS 160 interleaved client submissions to one mock workbook, 40 people, 80 unique events, 0 duplicates');
})().catch(e=>{console.error(e);process.exitCode=1;});
