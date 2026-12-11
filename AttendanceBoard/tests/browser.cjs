'use strict';
const path=require('node:path'),fs=require('node:fs'),assert=require('node:assert/strict');
const {JSDOM}=require('jsdom'),{performance}=require('node:perf_hooks');
const app=path.join(__dirname,'../AppsScript'),read=n=>fs.readFileSync(path.join(app,n+'.html'),'utf8');
const template=n=>read(n).replace(/<\?!= part_\('(\w+)'\) \?>/g,(_,f)=>read(f));
const sleep=ms=>new Promise(r=>setTimeout(r,ms));
async function wait(fn,limit=3000){const t=performance.now();while(!fn()){if(performance.now()-t>limit)throw Error('UI wait timeout');await sleep(2);}}
function runner({kind='IN',lost=false,active=false,saveMs=10}={}){
  const calls=[],outbound=[];
  let committed=null;
  const now=Date.now(),day=new Date(now+32400000).toISOString().slice(0,10);
  const seed=kind==='OUT'?{id:'seed',received:now-3600000}:null;
  const model=()=>({name:'테스트',now:Date.now(),day,slackEnabled:true,until:now+200000,IN:kind==='IN'?committed:seed,
    OUT:kind==='OUT'?committed:null,listing:active?'IDLE':'UNLINKED'});
  const dom=new JSDOM(template('Worker'),{url:'https://app.invalid/',runScripts:'dangerously',beforeParse(w){
    const external=()=>{outbound.push(true);throw Error('Unexpected external request');};
    w.fetch=external;w.XMLHttpRequest.prototype.open=external;w.navigator.sendBeacon=external;
    Object.defineProperty(w.navigator,'geolocation',{value:{getCurrentPosition:external,watchPosition:external}});
    w.google={script:{run:{withSuccessHandler:ok=>({withFailureHandler:fail=>new Proxy({},{get:(_,name)=>(...args)=>{
      calls.push(name);
      if(name==='workerState')return queueMicrotask(()=>ok(model()));
      if(name==='refreshMySlackStatus'){
        assert.equal(w.document.getElementById('state').textContent,kind==='OUT'?'퇴근 완료':'근무 중');
        return; // An indefinitely stalled projection must not delay success or prevent a new click.
      }
      if(name==='punchStatus')return queueMicrotask(()=>ok({ok:!!committed,own:true,event:committed}));
      if(name!=='savePunch')return fail(Error('Unexpected RPC '+name));
      assert.deepEqual(Object.keys(args[0]).sort(),['day','id','kind']);
      const allowSave=()=>{
        if(active)return ok({ok:false,reason:'ACTIVE'});
        committed={...args[0],received:Date.now(),confirmed:Date.now()};
        if(lost)fail(Error('lost acknowledgement'));else ok({ok:true,own:true,event:committed});
      };
      setTimeout(allowSave,saveMs);
    }})})}}};
  }});
  return {dom,field:id=>dom.window.document.getElementById(id),calls,outbound,committed:()=>committed};
}
async function scenario(options={}){
  const r=runner(options);
  try{
    await wait(()=>!r.field('punch').disabled);
    r.field('punch').click();r.field('punch').click();
    if(options.close){
      r.dom.window.dispatchEvent(new r.dom.window.Event('pagehide'));
      await wait(()=>r.committed());assert(r.committed().received);
    }else if(options.active){
      await wait(()=>r.field('msg').textContent.includes('작업 세션'));
      assert(r.field('punch').disabled);assert.equal(r.committed(),null);
    }else{
      await wait(()=>r.field(options.kind==='OUT'?'out':'in').textContent!=='—');
      assert.equal(r.field('state').textContent,options.kind==='OUT'?'퇴근 완료':'근무 중');
      assert(!r.dom.window.sessionStorage.getItem('ab-pending'));
    }
    assert.equal(r.calls.filter(n=>n==='savePunch').length,1);
    assert.equal(r.calls.includes('punchStatus'),!!options.lost);
    assert.equal(r.calls.includes('refreshMySlackStatus'),!options.close&&!options.active);
    assert.equal(r.outbound.length,0);
  }finally{r.dom.window.close();}
}
(async()=>{
  for(const options of [{},{kind:'OUT'},{lost:true},{kind:'OUT',active:true},{close:true}])await scenario(options);
  await Promise.all(Array.from({length:40},(_,i)=>scenario({kind:i%2?'OUT':'IN'})));
  for(const name of fs.readdirSync(app).filter(n=>/\.(gs|html)$/.test(n))){
    const code=fs.readFileSync(path.join(app,name),'utf8');
    assert(!/ip\.zscaler\.com|UrlFetchApp|\bfetch\s*\(|recordNetwork|navigator\.geolocation|OFFICE_NETWORKS/i.test(code),name);
  }
  console.log('PASS one save per click, no location requests, retries, blocked checkout, closed page and 40 concurrent client windows');
})().catch(e=>{console.error(e);process.exitCode=1;});
