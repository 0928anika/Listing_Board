function parseEvent_(row,m,day,kind) {
  if(!row[0]) {if(row.some(v=>v!==''))throw Error('불완전한 근태 행입니다.');return null;}
  if(row[1]!==m.id||row[2]!==day||row[3]!==kind||!Number(row[4])||!Number(row[5])) throw Error('근태 원본 키가 일치하지 않습니다.');
  return {id:String(row[0]),member:row[1],day:row[2],kind:row[3],received:Number(row[4]),confirmed:Number(row[5])};
}
function eventsAt_(ctx,day) {
  const m=ctx.member,s=ctx.book.getSheetByName('EVENTS');
  if(!s)throw Error('EVENTS 원장을 확인하세요.');
  const cache=CacheService.getScriptCache(),key='event/'+s.getSheetId()+'/'+day+'/'+m.id;
  let pos=Number(cache.get(key))||0,row;
  if(pos>=2&&pos<=s.getLastRow()){
    row=s.getRange(pos,1,1,15).getValues()[0];
    if(row[1]!==m.id||row[2]!==day)row=null;
  }
  if(!row){
    const found=eventRecords_(s,day).get(day+'/'+m.id);
    pos=found?.pos||0;row=found?.row||Array(15).fill('');
    if(pos)cache.put(key,String(pos),21600);
  }
  const state={s,pos,IN:parseEvent_(row.slice(0,6),m,day,'IN'),OUT:parseEvent_(row.slice(6,12),m,day,'OUT'),due:Number(row[12])||0,closed:Number(row[13])||0,manual:Number(row[14])||0};
  if(state.IN&&state.manual&&!state.OUT)state.OUT={id:missingOutId_(state.IN.id),member:m.id,day:day,kind:'OUT',received:state.manual,confirmed:null,manual:true};
  return state;
}
function writeEvent_(state,event) {
  const values=[event.id,event.member,event.day,event.kind,event.received,event.confirmed];
  if(!state.pos&&event.kind!=='IN')throw Error('출근 원본을 찾을 수 없습니다.');
  const cells=values.map(typedCell_),sheetId=state.s.getSheetId(),rows=[{values:cells}];
  const request=state.pos?{updateCells:{start:{sheetId,rowIndex:state.pos-1,columnIndex:event.kind==='IN'?0:6},rows,fields:'userEnteredValue'}}:
    {appendCells:{sheetId,rows,fields:'userEnteredValue'}};
  Sheets.Spreadsheets.batchUpdate({requests:[request]},state.s.getParent().getId());
  return parseEvent_(values,{id:event.member},event.day,event.kind);
}
function workerState(){
  const ctx=context_(false,true);
  if(ctx.member.role==='ADMIN_ONLY')return {name:ctx.member.name,adminUrl:ScriptApp.getService().getUrl()+'?view=admin',canSchedule:false};
  const now=Date.now(),view=workerDay_(ctx,now),day=view.day,s=view.state;
  const closeBase=baseClose_(day,ctx.settings);
  return {name:ctx.member.name,owner:ctx.member.id,canSchedule:true,day:day,now:now,paused:ctx.paused,until:view.until,closeBase:Number.isFinite(closeBase)?closeBase:null,closed:view.closed,IN:s.IN,OUT:s.OUT};
}
function punchId_(id,day,kind) {
  return typeof id==='string' && id.startsWith(day+'/'+kind+'/') && /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(id.slice((day+'/'+kind+'/').length));
}
function savePunch(p) { const received=Date.now();const ctx=context_(false);
  if(!p||p.owner!==ctx.member.id)return {ok:false,reason:'ACCOUNT_CHANGED'};
  return savePunch_(ctx,p,received); }
function savePunch_(ctx,p,received) {
  if(!p||!validDay_(p.day)||!['IN','OUT'].includes(p.kind)||!punchId_(p.id,p.day,p.kind)) throw Error('잘못된 근태 요청입니다.');
  return withWrite_(function(){
    if(PropertiesService.getScriptProperties().getProperty('AB_PAUSED')==='1')return {ok:false,reason:'PAUSED'};
    const currentDay=today_(received,ctx.settings);
    if(p.day!==currentDay && !(p.kind==='OUT'&&p.day===shiftDay_(currentDay,-1)))return {ok:false,reason:'DAY_CHANGED'};
    const state=eventsAt_(ctx,p.day),existing=state[p.kind];
    if(existing) return {ok:true,event:existing,own:existing.id===p.id};
    if(p.kind==='OUT' && !state.IN) return {ok:false,reason:'NO_IN'};
    if(p.kind==='OUT'){
      if(state.closed&&received>=state.due)return {ok:false,reason:'DAY_CLOSED'};
      if(received>=baseClose_(p.day,ctx.settings)||p.day!==currentDay){
        if(p.day!==currentDay&&eventsAt_(ctx,currentDay).IN)return {ok:false,reason:'DAY_CHANGED'};
        const due=memberCloseDue_(ctx,p.day);
        if(received>=due||p.day!==currentDay&&!Number.isFinite(due))return {ok:false,reason:'DAY_CLOSED'};
      }
    }
    if(state.OUT || (state.IN && received<state.IN.received)) return {ok:false,reason:'CONFLICT'};
    let event={id:p.id,member:ctx.member.id,book:ctx.book.getId(),day:p.day,kind:p.kind,received:received,confirmed:Date.now()};
    const props=PropertiesService.getScriptProperties(),pendingKey='AB_'+p.kind+'_PENDING_'+ctx.book.getId()+'_'+p.day+'_'+ctx.member.id;
    const previous=props.getProperty(pendingKey);
    if(previous)event=JSON.parse(previous);
    else props.setProperty(pendingKey,JSON.stringify(event));
    const persisted=writeEvent_(state,event);
    try{props.deleteProperty(pendingKey);}catch(e){/* Timer verifies and clears the receipt. */}
    return {ok:true,event:persisted,own:persisted.id===p.id};
  });
}
function punchStatus(day,kind,id,owner) {
  if(!validDay_(day)||!['IN','OUT'].includes(kind)||!punchId_(id,day,kind)) throw Error('조회 키가 잘못되었습니다.');
  const ctx=context_(false);
  if(owner!==undefined&&owner!==ctx.member.id)return {ok:false,reason:'ACCOUNT_CHANGED'};
  const event=eventsAt_(ctx,day)[kind];
  return {ok:!!event,event:event,own:!!event&&event.id===id};
}
function repairAttendance_(){
  const p=PropertiesService.getScriptProperties();
  if(!p.getProperty('AB_BOOK')||p.getProperty('AB_FIXED_LEDGER')!==p.getProperty('AB_BOOK'))return;
  try{repairPendingPunches_();}
  finally{
    try{recoverMissingOuts_();}
    finally{captureDayPolicy_(SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('AB_BOOK')));}
  }
}
function repairPendingPunches_(){
  const p=PropertiesService.getScriptProperties(),book=SpreadsheetApp.openById(p.getProperty('AB_BOOK'));
  const members=roster_(book);
  for(const key of Object.keys(p.getProperties()).filter(k=>k.startsWith('AB_IN_PENDING_')||k.startsWith('AB_OUT_PENDING_'))){
    withWrite_(function(){
      const raw=p.getProperty(key);if(!raw)return;
      const e=JSON.parse(raw);
      if(e.book!==book.getId())return; // Only this ledger's pending receipts belong to this app.
      const member=members.find(m=>m.id===e.member),dest={book,member};
      if(!member||!['IN','OUT'].includes(e.kind))throw Error('시간 기록 복구 대상을 확인하세요.');
      const s=eventsAt_(dest,e.day);
      if((s[e.kind]&&s[e.kind].id!==e.id)||(e.kind==='OUT'&&!s.IN))throw Error('근태 복구 원본 대조가 필요합니다.');
      if(e.kind==='IN'&&e.book===book.getId())p.setProperty('AB_CLOSE_RECHECK/'+e.day,'1');
      if(!s[e.kind])writeEvent_(s,e);
      p.deleteProperty(key);
    });
  }
}
