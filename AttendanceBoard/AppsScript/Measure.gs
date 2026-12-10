function sandboxAdmin_(){
  const ctx=context_(true);
  if(ctx.mode!=='SANDBOX')throw Error('모의 Listing 개발 환경에서만 실행합니다.');
  return ctx;
}
function sandboxSession(action) {
  const ctx=sandboxAdmin_(),worker=ctx.member.worker;
  if(!['START','PAUSE'].includes(action))throw Error('잘못된 동작입니다.');
  return gateLock_(function(){
    const cfg=gateConfig_(gateProps_().getProperty('AB_SHARED_KEY')),book=SpreadsheetApp.openById(cfg.book),sheet=book.getSheetByName('WORK_SESSIONS');
    const state=gateState_(cfg,worker);
    if((action==='START')===state.active)return state.active?'ACTIVE':'IDLE';
    let writes,index,now=Date.now();
    if(action==='START'){
      const id=Utilities.getUuid(),row=[id,worker,'LAB','TEST','ACTIVE',new Date(now).toISOString()];
      index=gateSessionRequests_(cfg.book,[],row);
      writes={appendCells:{sheetId:sheet.getSheetId(),rows:[{values:row.map(v=>({userEnteredValue:{stringValue:v}}))}],fields:'userEnteredValue'}};
    }else{
      const cell=sheet.getRange('A:A').createTextFinder(state.session).matchEntireCell(true).findNext();
      if(!cell)throw Error('활성 세션 원본을 확인하세요.');
      const r=sheet.getRange(cell.getRow(),1,1,7).getValues()[0],next=r.slice();next[4]='PAUSED';next[6]=new Date(now).toISOString();
      index=gateSessionRequests_(cfg.book,[{record:r,next:next}],null);
      writes={updateCells:{start:{sheetId:sheet.getSheetId(),rowIndex:cell.getRow()-1,columnIndex:4},rows:[{values:next.slice(4,7).map(v=>({userEnteredValue:{stringValue:String(v)}}))}],fields:'userEnteredValue'}};
    }
    Sheets.Spreadsheets.batchUpdate({requests:[writes,...index]},cfg.book);
    return action==='START'?'ACTIVE':'IDLE';
  });
}
function benchMember_(slot){return {id:'BENCH-'+slot,slot:slot,worker:'AB 모의 측정 '+slot,name:'합성 '+slot};}
function prepareMeasurement(count){
  const ctx=sandboxAdmin_();
  if(!Number.isInteger(count)||count<2||count>80||count%2)throw Error('2~80 사이의 짝수 슬롯이 필요합니다.');
  return withWrite_(function(){
    const props=gateProps_(),mock=SpreadsheetApp.openById(props.getProperty('AB_SANDBOX_LISTING')),conf=mock.getSheetByName('CONFIG');
    const old=JSON.parse(props.getProperty('AB_BENCH')||'null');
    if(old && !old.finished && Date.now()-old.start<600000)throw Error('진행 중인 회차가 있습니다. 10분 후 재시작할 수 있습니다.');
    const real=ctx.roster;
    if(real.some(m=>m.worker.startsWith('AB 모의 측정 ')||m.id.startsWith('BENCH-')))throw Error('측정용 예약 이름이 MEMBERS에 있습니다.');
    const existing=conf.getRange(2,3,Math.max(1,conf.getLastRow()-1),1).getDisplayValues().flat();
    const add=[];
    for(let i=1;i<=count;i++){
      const m=benchMember_(i),previous=gateReceipt_(m.worker);
      if(previous){
        if(!old||!previous.event.member.startsWith('BENCH-')||previous.event.book!==old.book)throw Error('이전 측정 원본을 확인하세요.');
        const hist=eventsAt_({book:SpreadsheetApp.openById(old.book),member:m},previous.event.day,false);
        if(hist.OUT?.id!==previous.event.id)throw Error('측정 기록 복구 후 다시 실행하세요.');
        props.deleteProperty(gateReceiptKey_(m.worker));
      }
      if(!existing.includes(m.worker))add.push([m.worker]);
    }
    if(add.length)conf.getRange(conf.getLastRow()+1,3,add.length,1).setValues(add);
    // Receipts from a larger preceding run must not follow this smaller run.
    if(old)for(let i=count+1;i<=old.count;i++){
      const m=benchMember_(i),r=gateReceipt_(m.worker);
      if(r&&r.event.book===old.book&&eventsAt_({book:SpreadsheetApp.openById(old.book),member:m},r.event.day,false).OUT?.id===r.event.id)props.deleteProperty(gateReceiptKey_(m.worker));
    }
    rebuildGate_(mock);
    const book=SpreadsheetApp.create('Attendance · 합성 성능측정 '+new Date().toISOString());
    book.setSpreadsheetLocale('ko_KR');book.setSpreadsheetTimeZone(AB_ZONE);
    const day=today_(Date.now(),ctx.settings);
    monthSheet_(book,day,true,count);
    const run={id:Utilities.getUuid(),book:book.getId(),count:count,day:day,start:Date.now(),finished:false};
    props.setProperty('AB_BENCH',JSON.stringify(run));return {id:run.id,day:day,count:count};
  });
}
function benchContext_(runId,slot) {
  const ctx=sandboxAdmin_(),run=JSON.parse(gateProps_().getProperty('AB_BENCH')||'null');
  if(!run||run.id!==runId||run.finished||!Number.isInteger(slot)||slot<1||slot>run.count)throw Error('측정 회차를 확인하세요.');
  return Object.assign({},ctx,{book:SpreadsheetApp.openById(run.book),member:benchMember_(slot)});
}
function measurePunch(run,slot,p) {
  const t=Date.now(),ctx=benchContext_(run,slot),res=savePunch_(ctx,p,t);
  res.serverMs=Date.now()-t;return res;
}
function finishMeasurement(runId) {
  sandboxAdmin_();return withWrite_(function(){const p=gateProps_(),r=JSON.parse(p.getProperty('AB_BENCH'));
    if(r.id!==runId)throw Error('회차가 변경되었습니다.');r.finished=true;p.setProperty('AB_BENCH',JSON.stringify(r));return true;});
}
