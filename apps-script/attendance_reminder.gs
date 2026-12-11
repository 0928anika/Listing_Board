// Listing owns only an eligible-account index, short-lived requests and yes/no answers.
function listingReminderTag_(email) {
  email=String(email||'').trim().toLowerCase();
  return email?Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,email)).slice(0,32):'';
}
function reminderBoardUrl_(url) {
  return /^https:\/\/script\.google\.com\/(?:macros|a\/macros\/[a-z0-9.-]+)\/s\/[\w-]+\/exec$/i.test(url);
}
function installListingReminder() {
  const ss=SpreadsheetApp.getActiveSpreadsheet(),email=dashboardCurrentEmail_();
  if(!ss||!email||email!==dashboardPrimaryAdminEmail_()||email!==String(Session.getEffectiveUser().getEmail()).trim().toLowerCase())
    throw Error('Listing 주 관리자 계정으로 시트 편집기에서 실행하세요.');
  const p=PropertiesService.getScriptProperties();
  if(!p.getProperty('CLOCKIN_BRIDGE_KEY'))p.setProperty('CLOCKIN_BRIDGE_KEY',Utilities.getUuid()+Utilities.getUuid());
  p.setProperty('CLOCKIN_BOARD',ss.getId());
  if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='listingReminderOpened_'&&t.getTriggerSourceId()===ss.getId()))
    ScriptApp.newTrigger('listingReminderOpened_').forSpreadsheet(ss).onOpen().create();
}
function reminderBridge_(key,board) {
  const p=PropertiesService.getScriptProperties();
  if(!key||key!==p.getProperty('CLOCKIN_BRIDGE_KEY')||!board||board!==p.getProperty('CLOCKIN_BOARD'))throw Error('안내 연결 설정을 확인하세요.');
  return CacheService.getScriptCache();
}
// Public library methods are called only from a pinned, private Attendance installation.
function publishReminderDirectory(key,board,tags,url) {
  const cache=reminderBridge_(key,board);
  if(!Array.isArray(tags)||tags.length>1000||tags.some(t=>!/^[\w-]{32}$/.test(t))||!reminderBoardUrl_(url))throw Error('안내 명단 형식을 확인하세요.');
  cache.put('clockin.directory',JSON.stringify({board:board,tags:tags,url:url}),1800);
}
function reminderDirectory_(board,tag) {
  if(!tag)return null;
  const directory=JSON.parse(CacheService.getScriptCache().get('clockin.directory')||'null');
  return directory&&directory.board===board&&directory.tags.includes(tag)?directory:null;
}
function readReminderRequest(key,board,tag) {
  const cache=reminderBridge_(key,board);
  if(!reminderDirectory_(board,tag)||Number(cache.get('clockin.in.'+tag))>Date.now()||cache.get('clockin.shown.'+tag))return null;
  const ticket=cache.get('clockin.request.'+tag);
  return {ticket:ticket&&!cache.get('clockin.answer.'+ticket)?ticket:''};
}
function outstandingReminderRequests(key,board) {
  const cache=reminderBridge_(key,board);
  cache.put('clockin.timer',String(Date.now()),100);
  const directory=JSON.parse(cache.get('clockin.directory')||'null');
  if(!directory||directory.board!==board||!directory.tags.length)return [];
  const requests=cache.getAll(directory.tags.map(tag=>'clockin.request.'+tag));
  const pending=directory.tags.map(tag=>({tag:tag,ticket:requests['clockin.request.'+tag]})).filter(r=>r.ticket);
  if(!pending.length)return [];
  const answered=cache.getAll(pending.map(r=>'clockin.answer.'+r.ticket));
  return pending.filter(r=>!answered['clockin.answer.'+r.ticket]);
}
function answerReminderRequest(key,board,tag,ticket,state,until) {
  const cache=reminderBridge_(key,board);
  if(!ticket||cache.get('clockin.request.'+tag)!==ticket)return;
  const ttl=Math.min(300,Math.floor((until-Date.now())/1000));
  if(state==='IN'&&ttl>0)cache.put('clockin.in.'+tag,String(Date.now()+ttl*1000),ttl);
  cache.put('clockin.answer.'+ticket,JSON.stringify({tag:tag,missing:state==='MISSING',until:Math.min(Number(until)||0,Date.now()+12000)}),120);
}
function beginClockInReminder_(email,board) {
  const tag=listingReminderTag_(email),directory=reminderDirectory_(board,tag);
  if(!directory)return null;
  const cache=CacheService.getScriptCache();
  if(cache.get('clockin.shown.'+tag)||Number(cache.get('clockin.in.'+tag))>Date.now())return null;
  const prior=cache.get('clockin.request.'+tag);
  if(prior&&!cache.get('clockin.answer.'+prior)){
    return {ticket:prior,url:directory.url};
  }
  const ticket=Utilities.getUuid();
  cache.put('clockin.request.'+tag,ticket,100);
  return {ticket:ticket,url:directory.url};
}
function startWorkEntryReminder() {
  try{return beginClockInReminder_(dashboardCurrentEmail_(),SpreadsheetApp.getActiveSpreadsheet().getId());}
  catch(e){return null;}
}
function presentClockInReminder_(email,board,ticket) {
  if(!/^[0-9a-f-]{36}$/i.test(ticket))return 'done';
  const tag=listingReminderTag_(email),directory=reminderDirectory_(board,tag);
  if(!directory)return 'done';
  const cache=CacheService.getScriptCache();
  if(cache.get('clockin.request.'+tag)!==ticket)return 'done';
  const answer=JSON.parse(cache.get('clockin.answer.'+ticket)||'null');
  if(!answer)return 'waiting';
  if(!answer.missing||answer.tag!==tag||!(Number(answer.until)>Date.now())||cache.get('clockin.shown.'+tag))return 'done';
  const template=HtmlService.createTemplateFromFile('ListingClockInDialog');
  template.formUrl=directory.url+'?view=listingClockIn&ticket='+encodeURIComponent(ticket);
  SpreadsheetApp.getUi().showModelessDialog(template.evaluate().setWidth(335).setHeight(240),'출근 기록');
  cache.put('clockin.shown.'+tag,'1',20);
  return 'done';
}
function presentWorkEntryReminder(ticket) {
  try{return presentClockInReminder_(dashboardCurrentEmail_(),SpreadsheetApp.getActiveSpreadsheet().getId(),ticket);}
  catch(e){return 'done';}
}
// An independent installable trigger runs after/beside the normal menu initializer.
// Never substitute the trigger installer's effective identity for the person opening the file.
function listingReminderOpened_(e) {
  try{
    if(!e||!e.triggerUid||!e.user)return;
    const email=e.user.getEmail(),board=e.source.getId(),request=beginClockInReminder_(email,board);
    if(!request)return;
    for(const delay of [0,350,700,1200,1800,2400]){
      if(delay)Utilities.sleep(delay);
      if(presentClockInReminder_(email,board,request.ticket)!=='waiting')return;
    }
    // If the private standalone open trigger isn't delivered for this employee,
    // the timer can answer the same ticket without sharing its script or ledger.
    const lastTick=Number(CacheService.getScriptCache().get('clockin.timer'));
    if(!lastTick||Date.now()-lastTick>95000)return;
    for(let attempt=0;attempt<9;attempt++){
      Utilities.sleep(8000);
      if(presentClockInReminder_(email,board,request.ticket)!=='waiting')return;
    }
  }catch(err){/* Opening the Listing Board always proceeds. */}
}
