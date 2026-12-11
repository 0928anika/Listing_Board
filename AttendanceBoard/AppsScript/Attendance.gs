function gate_(ctx,op,...args) {
  const p=PropertiesService.getScriptProperties();
  if(ctx.mode==='SANDBOX') {
    const api={state:attendanceSessionState,reserve:attendanceReserveOut,ack:attendanceAck,pending:attendancePending};
    return api[op](p.getProperty('AB_SHARED_KEY'),...args);
  }
  if(ctx.mode!=='LISTING' || typeof ListingDev==='undefined') throw Error('Listing 개발 라이브러리 연결이 필요합니다.');
  const key=p.getProperty('LISTING_SHARED_KEY');
  if(op==='state') return ListingDev.attendanceSessionState(key,...args);
  if(op==='reserve') return ListingDev.attendanceReserveOut(key,...args);
  if(op==='ack') return ListingDev.attendanceAck(key,...args);
  return ListingDev.attendancePending(key);
}
function rowNum_(m,day){return 2+(m.slot-1)*31+Number(day.slice(-2))-1;}
function parseEvent_(row,m,day,kind) {
  if(!row[0]) {if(row.some(v=>v!==''))throw Error('불완전한 근태 행입니다.');return null;}
  if(row[1]!==m.id||row[2]!==day||row[3]!==kind||!Number(row[4])||!Number(row[5])) throw Error('근태 원본 키가 일치하지 않습니다.');
  return {id:String(row[0]),member:row[1],day:row[2],kind:row[3],received:Number(row[4]),confirmed:Number(row[5])};
}
function eventsAt_(ctx,day,create) {
  const m=ctx.member,s=monthSheet_(ctx.book,day,create,m.slot),pos=rowNum_(m,day);
  const stride=s?eventStride_(s):AB_EVENT_FIELDS.length;
  const row=s&&pos<=s.getMaxRows()?timeRows_(s,pos,1,stride)[0]:Array(12).fill('');
  const state={s:s,pos:pos,stride:stride,IN:parseEvent_(row.slice(0,6),m,day,'IN'),OUT:parseEvent_(row.slice(6,12),m,day,'OUT'),due:Number(row[12])||0,closed:Number(row[13])||0,manual:Number(row[14])||0};
  if(state.IN&&state.manual&&!state.OUT)state.OUT={id:missingOutId_(state.IN.id),member:m.id,day:day,kind:'OUT',received:state.manual,confirmed:null,manual:true};
  return state;
}
function eventStride_(sheet) {
  const headers=sheet.getRange(1,1,1,12).getDisplayValues()[0];
  const matches=(fields,kind)=>AB_EVENT_FIELDS.every((name,i)=>fields[i]===kind+' '+name);
  if(matches(headers,'IN')){
    if(matches(headers.slice(6),'OUT'))return 6;
    if(sheet.getMaxColumns()>=18&&matches(sheet.getRange(1,13,1,6).getDisplayValues()[0],'OUT'))return 12;
  }
  throw Error('근태 원본 열 순서를 확인하세요.');
}
function timeRows_(sheet,start,count,stride) {
  if(stride===6)return sheet.getRange(start,1,count,Math.min(15,sheet.getMaxColumns())).getValues();
  const ins=sheet.getRange(start,1,count,6).getValues(),outs=sheet.getRange(start,13,count,6).getValues();
  const width=Math.min(3,sheet.getMaxColumns()-24);
  const meta=width>0?sheet.getRange(start,25,count,width).getValues():[];
  return ins.map((row,i)=>row.concat(outs[i],meta[i]||[]));
}
function writeEvent_(state,event) {
  const values=[event.id,event.member,event.day,event.kind,event.received,event.confirmed];
  const col=event.kind==='IN'?1:state.stride+1;
  const cells=values.map(v=>({userEnteredValue:typeof v==='number'?{numberValue:v}:{stringValue:v}}));
  Sheets.Spreadsheets.batchUpdate({requests:[{updateCells:{start:{sheetId:state.s.getSheetId(),rowIndex:state.pos-1,columnIndex:col-1},rows:[{values:cells}],fields:'userEnteredValue'}}]},state.s.getParent().getId());
  return parseEvent_(values,{id:event.member},event.day,event.kind);
}
function listingView_(ctx) {
  if(ctx.mode==='STANDALONE')return 'UNLINKED';
  try {const s=gate_(ctx,'state',ctx.member.worker);return s.active?'ACTIVE':'IDLE';}
  catch(e){return 'UNKNOWN';}
}
function workerState(){
  const ctx=context_(false),now=Date.now(),view=workerDay_(ctx,now),day=view.day,s=view.state;
  const target=ctx.settings.LISTING_URL||'';
  const listingUrl=/^https:\/\/(docs\.google\.com\/spreadsheets\/d\/|script\.google\.com\/macros\/s\/)/.test(target)?target:'';
  const closeBase=baseClose_(day,ctx.settings);
  return {name:ctx.member.name,day:day,now:now,paused:ctx.paused,slackEnabled:ctx.slackEnabled,until:view.until,closeBase:Number.isFinite(closeBase)?closeBase:null,closed:view.closed,IN:s.IN,OUT:s.OUT,listing:ctx.mode==='STANDALONE'?'UNLINKED':s.IN&&!s.OUT&&!view.closed?listingView_(ctx):'IDLE',listingUrl:listingUrl};
}
function punchId_(id,day,kind) {
  return typeof id==='string' && id.startsWith(day+'/'+kind+'/') && /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(id.slice((day+'/'+kind+'/').length));
}
function savePunch(p) { const received=Date.now();return savePunch_(context_(false),p,received); }
function savePunch_(ctx,p,received) {
  if(!p||!validDay_(p.day)||!['IN','OUT'].includes(p.kind)||!punchId_(p.id,p.day,p.kind)) throw Error('잘못된 근태 요청입니다.');
  return withWrite_(function(){
    if(gateProps_().getProperty('AB_PAUSED')==='1')return {ok:false,reason:'PAUSED'};
    const currentDay=today_(received,ctx.settings);
    if(p.day!==currentDay && !(p.kind==='OUT'&&p.day===shiftDay_(currentDay,-1)))return {ok:false,reason:'DAY_CHANGED'};
    const state=eventsAt_(ctx,p.day,true),existing=state[p.kind];
    if(existing) return {ok:true,event:existing,own:existing.id===p.id};
    if(p.kind==='OUT' && !state.IN) return {ok:false,reason:'NO_IN'};
    let until=dayEnd_(p.day,ctx.settings);
    if(p.kind==='OUT'){
      if(state.closed&&received>=state.due)return {ok:false,reason:'DAY_CLOSED'};
      if(received>=baseClose_(p.day,ctx.settings)||p.day!==currentDay){
        if(p.day!==currentDay&&eventsAt_(ctx,currentDay,false).IN)return {ok:false,reason:'DAY_CHANGED'};
        const due=memberCloseDue_(ctx,p.day);
        if(received>=due||p.day!==currentDay&&!Number.isFinite(due))return {ok:false,reason:'DAY_CLOSED'};
        if(Number.isFinite(due))until=Math.max(until,due);
      }
    }
    if(state.OUT || (state.IN && received<state.IN.received)) return {ok:false,reason:'CONFLICT'};
    let event={id:p.id,member:ctx.member.id,book:ctx.book.getId(),day:p.day,kind:p.kind,received:received,confirmed:Date.now()};
    const local=p.kind==='IN'||ctx.mode==='STANDALONE';
    const pendingKey='AB_'+p.kind+'_PENDING_'+ctx.book.getId()+'_'+p.day+'_'+ctx.member.id;
    if(local){
      const props=PropertiesService.getScriptProperties(),previous=props.getProperty(pendingKey);
      if(previous) event=JSON.parse(previous);
      else props.setProperty(pendingKey,JSON.stringify(event));
    }else{
      const res=gate_(ctx,'reserve',ctx.member.worker,event,until);
      if(res.active)return {ok:false,reason:'ACTIVE'};
      event=res.event;
    }
    const persisted=writeEvent_(state,event);
    if(local) {try{PropertiesService.getScriptProperties().deleteProperty(pendingKey);}catch(e){/* Reconciled by the timer. */}}
    return {ok:true,event:persisted,own:persisted.id===p.id};
  });
}
function punchStatus(day,kind,id) {
  if(!validDay_(day)||!['IN','OUT'].includes(kind)||!punchId_(id,day,kind)) throw Error('조회 키가 잘못되었습니다.');
  const ctx=context_(false),event=eventsAt_(ctx,day,false)[kind];
  return {ok:!!event,event:event,own:!!event&&event.id===id};
}
function repairAttendance_(){
  try{repairPendingPunches_();}finally{recoverMissingOuts_();}
}
function repairPendingPunches_(){
  const p=PropertiesService.getScriptProperties(),book=SpreadsheetApp.openById(p.getProperty('AB_BOOK'));
  const ctx={book:book,mode:p.getProperty('AB_MODE'),roster:roster_(book)};
  const trial=ctx.mode==='SANDBOX'?JSON.parse(p.getProperty('AB_BENCH')||'null'):null;
  function target(e){
    if(trial&&e.book===trial.book){
      const slot=Number(e.member.replace('BENCH-',''));
      if(!Number.isInteger(slot)||slot<1||slot>trial.count)throw Error('측정 슬롯 확인 필요');
      return {book:SpreadsheetApp.openById(trial.book),member:benchMember_(slot)};
    }
    if(e.book!==book.getId())throw Error('복구 파일 확인 필요');
    return {book:book,member:ctx.roster.find(m=>m.id===e.member)};
  }
  for(const key of Object.keys(p.getProperties()).filter(k=>k.startsWith('AB_IN_PENDING_')||k.startsWith('AB_OUT_PENDING_'))){
    withWrite_(function(){
      const raw=p.getProperty(key);if(!raw)return;
      const e=JSON.parse(raw),dest=target(e),member=dest.member;
      if(!member||!['IN','OUT'].includes(e.kind))throw Error('시간 기록 복구 대상을 확인하세요.');
      const s=eventsAt_(dest,e.day,true);
      if((s[e.kind]&&s[e.kind].id!==e.id)||(e.kind==='OUT'&&!s.IN))throw Error('근태 복구 원본 대조가 필요합니다.');
      if(e.kind==='IN'&&e.book===book.getId())p.setProperty('AB_CLOSE_RECHECK/'+e.day,'1');
      if(!s[e.kind])writeEvent_(s,e);
      p.deleteProperty(key);
    });
  }
  if(ctx.mode==='STANDALONE')return;
  for(const item of gate_(ctx,'pending')){
    withWrite_(function(){
      const e=item.receipt.event,dest=target(e),m=dest.member;
      if(!m||m.worker!==item.worker)throw Error('복구 대상 회원 매핑을 확인하세요.');
      const s=eventsAt_(dest,e.day,true);
      if(!s.IN || (s.OUT && s.OUT.id!==e.id))throw Error('퇴근 복구 시 원본 대조가 필요합니다.');
      if(!s.OUT) writeEvent_(s,e);
      gate_(ctx,'ack',m.worker,e.id);
    });
  }
}
