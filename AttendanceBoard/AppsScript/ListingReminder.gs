// Everything that reads the private roster or ledger runs in the Attendance project.
function reminderConfig_() {
  const p=PropertiesService.getScriptProperties();
  if(p.getProperty('REMINDER_ENABLED')!=='YES')return null;
  return {board:p.getProperty('REMINDER_LISTING_ID'),key:p.getProperty('REMINDER_BRIDGE_KEY'),
    book:p.getProperty('AB_BOOK'),url:p.getProperty('REMINDER_WEB_URL')};
}
function reminderTag_(email) {
  email=String(email||'').trim().toLowerCase();
  return email?Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,email)).slice(0,32):'';
}
function reminderMembers_(book) {
  if(!reminderAudienceConfigured_(book))return [];
  const domain=PropertiesService.getScriptProperties().getProperty('AB_DOMAIN');
  return roster_(book).filter(m=>m.active&&m.reminderTarget&&domain&&m.email.split('@')[1]===domain);
}
function reminderAudienceConfigured_(book) {
  const sheet=book.getSheetByName('MEMBERS');
  return sheet&&sheet.getMaxColumns()>=8&&sheet.getRange(1,8).getDisplayValues()[0][0]==='Listing Audience';
}
function publishReminderMembers_(cfg,book) {
  const tags=reminderMembers_(book).map(m=>reminderTag_(m.email));
  ListingDev.publishReminderDirectory(cfg.key,cfg.board,tags,cfg.url);
  CacheService.getScriptCache().put('clockin.published','1',600);
}
function installAttendanceReminder() {
  const ctx=context_(true),p=PropertiesService.getScriptProperties();
  if(ctx.member.email!==String(Session.getEffectiveUser().getEmail()).trim().toLowerCase())throw Error('관리자 편집기에서 실행하세요.');
  const cfg={board:p.getProperty('REMINDER_LISTING_ID'),key:p.getProperty('REMINDER_BRIDGE_KEY'),url:p.getProperty('REMINDER_WEB_URL')};
  if(!reminderAudienceConfigured_(ctx.book))throw Error('setupAttendanceBoard를 실행하고 MEMBERS의 Listing Audience 열을 확인하세요.');
  if(!cfg.board||cfg.board===ctx.book.getId()||!cfg.key||!cfg.url||typeof ListingDev==='undefined')throw Error('ListingDev와 REMINDER_LISTING_ID, REMINDER_BRIDGE_KEY, REMINDER_WEB_URL 설정을 확인하세요.');
  publishReminderMembers_(cfg,ctx.book);
  const triggers=ScriptApp.getProjectTriggers();
  function install(name,id,build){
    if(!triggers.some(t=>t.getHandlerFunction()===name&&(!id||t.getTriggerSourceId()===id)))build(ScriptApp.newTrigger(name)).create();
  }
  install('attendanceReminderOpened_',cfg.board,t=>t.forSpreadsheet(cfg.board).onOpen());
  install('attendanceReminderEdited_',ctx.book.getId(),t=>t.forSpreadsheet(ctx.book.getId()).onEdit());
  install('attendanceReminderTick_','',t=>t.timeBased().everyMinutes(1));
  p.setProperty('REMINDER_ENABLED','YES');
  attendanceReminderTick_();
}
function attendanceReminderEdited_(e) {
  const cfg=reminderConfig_();
  if(cfg&&e?.source?.getId()===cfg.book&&e.range.getSheet().getName()==='MEMBERS')
    publishReminderMembers_(cfg,SpreadsheetApp.openById(cfg.book));
}
function liveReminder_(book,member,settings,now) {
  const day=today_(now,settings),until=dayEnd_(day,settings),p=PropertiesService.getScriptProperties();
  if(!member||p.getProperty('AB_PAUSED')==='1'||p.getProperty('AB_IN_PENDING_'+book.getId()+'_'+day+'_'+member.id))return null;
  const sheet=monthSheet_(book,day,false,member.slot),pos=rowNum_(member,day);
  if(sheet){
    const header=sheet.getRange(1,1,1,6).getDisplayValues()[0];
    if(!AB_EVENT_FIELDS.every((f,i)=>header[i]==='IN '+f))return null;
    if(pos<=sheet.getMaxRows()&&parseEvent_(sheet.getRange(pos,1,1,6).getValues()[0],member,day,'IN'))return {state:'IN',day:day,until:until};
  }
  return {state:'MISSING',day:day,until:until};
}
function answerClockIn_(cfg,book,members,settings,tag,ticket) {
  const member=members.find(m=>reminderTag_(m.email)===tag);
  const check=member&&liveReminder_(book,member,settings,Date.now());
  if(check?.state==='MISSING'){
    CacheService.getScriptCache().put('clockin.form.'+ticket,JSON.stringify({tag:tag,member:member.id,day:check.day,board:cfg.board}),180);
  }
  ListingDev.answerReminderRequest(cfg.key,cfg.board,tag,ticket,check?.state||'SKIP',check?.until||0);
}
function checkOpeningAccount_(cfg,email,expectedTicket,waitForListing) {
  const tag=reminderTag_(email);
  if(!tag)return;
  let request;
  // The two open triggers may arrive in either order. The menu is already independent.
  for(const delay of (waitForListing?[0,350,750,1500,2400]:[0])){
    if(delay)Utilities.sleep(delay);
    request=ListingDev.readReminderRequest(cfg.key,cfg.board,tag);
    if(!request)return;
    if(request.ticket)break;
  }
  if(!request.ticket||(expectedTicket&&request.ticket!==expectedTicket))return;
  const book=SpreadsheetApp.openById(cfg.book);
  answerClockIn_(cfg,book,reminderMembers_(book),settings_(book),tag,request.ticket);
}
function attendanceReminderOpened_(e) {
  try{
    const cfg=reminderConfig_();
    if(!cfg||!e?.triggerUid||!e.user||e.source.getId()!==cfg.board)return;
    checkOpeningAccount_(cfg,e.user.getEmail(),'',true);
  }catch(err){/* No positive answer means no prompt. */}
}
function attendanceReminderTick_() {
  const cfg=reminderConfig_();
  if(!cfg)return;
  // No ledger access on an idle tick. The timer also serves sidebar checks when
  // the domain web app cannot receive the browser's background request.
  if(!CacheService.getScriptCache().get('clockin.published'))publishReminderMembers_(cfg,SpreadsheetApp.openById(cfg.book));
  const pending=ListingDev.outstandingReminderRequests(cfg.key,cfg.board);
  if(!pending.length)return;
  const book=SpreadsheetApp.openById(cfg.book),members=reminderMembers_(book),settings=settings_(book);
  pending.forEach(r=>{
    try{answerClockIn_(cfg,book,members,settings,r.tag,r.ticket);}catch(err){/* A damaged row cannot affect other workers. */}
  });
}
function reminderForm_(ticket) {
  if(!/^[0-9a-f-]{36}$/i.test(ticket||''))return null;
  const form=JSON.parse(CacheService.getScriptCache().get('clockin.form.'+ticket)||'null');
  const cfg=reminderConfig_();
  if(!form||!cfg||form.board!==cfg.board||reminderTag_(Session.getActiveUser().getEmail())!==form.tag)return null;
  const ctx=context_(false);
  if(!ctx.member.reminderTarget||!reminderAudienceConfigured_(ctx.book)||ctx.member.id!==form.member||today_(Date.now(),ctx.settings)!==form.day)return null;
  return {ctx:ctx,day:form.day};
}
function submitListingClockIn(ticket) {
  const received=Date.now(),form=reminderForm_(ticket);
  if(!form)return '확인 시간이 지났습니다. 내 작업함을 다시 열어 주세요.';
  const result=savePunch_(form.ctx,{day:form.day,kind:'IN',id:form.day+'/IN/'+ticket},received);
  if(!result.ok)return '지금은 출근을 기록할 수 없습니다. Attendance Board에서 확인해 주세요.';
  return result.own?'출근을 기록했습니다.':'이미 출근이 기록되어 있습니다.';
}
function listingReminderPage_(params) {
  try{
    const cfg=reminderConfig_(),ticket=String(params.ticket||'');
    if(cfg&&/^[0-9a-f-]{36}$/i.test(ticket)){
      if(params.view==='listingProbe'){
        checkOpeningAccount_(cfg,Session.getActiveUser().getEmail(),ticket,false);
      }else{
        const form=reminderForm_(ticket);
        if(form){
          const page='ListingClockIn',template=HtmlService.createTemplateFromFile(page);
          template.ticket=ticket;template.name=form.ctx.member.name;template.day=form.day;
          template.missing=liveReminder_(form.ctx.book,form.ctx.member,form.ctx.settings,Date.now())?.state==='MISSING';
          return template.evaluate().setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
        }
      }
    }
  }catch(err){/* Fail silently for a background probe. */}
  return HtmlService.createHtmlOutput(params.view==='listingProbe'?'':'현재 표시할 출근 요청이 없습니다.');
}
