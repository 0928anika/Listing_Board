function shiftDay_(day,days){
  return new Date(Date.parse(day+'T00:00:00Z')+days*86400000).toISOString().slice(0,10);
}
function missingOutId_(inId){return 'manual-out/'+inId;}
function baseClose_(day,settings){
  if(settings.AUTO_CLOSE_FROM&&(!validDay_(settings.AUTO_CLOSE_FROM)||day<settings.AUTO_CLOSE_FROM))return Infinity;
  const min=minutes_(settings.AUTO_CLOSE_TIME||'23:50');
  if(min===null)return Infinity;
  return Date.parse(day+'T00:00:00+09:00')+min*60000+(min<Number(settings.DAY_CUTOFF_HOUR)*60?86400000:0);
}
function closeSchedules_(book,day){
  const legacy=legacySchedule_(book.getSheetByName('SCHEDULE')),byMember=new Map();
  for(const raw of dateRecords_(book,'SCHEDULE',1,day,legacy?'H':'G')){
    const r=scheduleValues_(raw,legacy);
    byMember.set(r[1],byMember.has(r[1])?false:r);
  }
  return byMember;
}
function closeDue_(m,day,s,settings){
  const base=baseClose_(day,settings);
  if(s===false)return Infinity;
  const night=['야간근무','승인 야간근무'].includes(String(s?.[4]||'').trim());
  if(night&&(minutes_(s[2])===null||minutes_(s[3])===null))return Infinity;
  const extra=integerInRange_(m.archivedExtension||0,0,1440);
  const grace=integerInRange_(settings.NIGHT_CLOSE_GRACE_MIN??'30',0,1440);
  if(extra===null||grace===null)return Infinity;
  if(!s&&!settings.DEFAULT_DAYS)return base;
  const d=reportDay_(m,day,null,null,s,settings,0);
  if((night||extra)&&(!d.scheduleEnd||d.scheduleEnd<=d.scheduleStart))return Infinity;
  const end=d.scheduleEnd?d.scheduleEnd+extra*60000:0;
  return end>base||night?Math.max(base,end+grace*60000):base;
}
function memberCloseDue_(ctx,day){
  if(day<today_(Date.now(),ctx.settings)){
    const prior=readDayPolicies_(ctx.book,day.slice(0,7),day).get(day);
    const m=prior?.members.get(ctx.member.id);
    if(m)return closeDue_(m,day,m.schedule,m.settings||prior.settings);
  }
  return closeDue_(ctx.member,day,closeSchedules_(ctx.book,day).get(ctx.member.id),ctx.settings);
}
function workerDay_(ctx,now){
  const day=today_(now,ctx.settings),state=eventsAt_(ctx,day),boundary=dayEnd_(day,ctx.settings);
  if(!state.IN&&!state.OUT){
    const prev=shiftDay_(day,-1),prior=eventsAt_(ctx,prev);
    if(prior.IN&&!prior.OUT&&!prior.closed){
      const due=memberCloseDue_(ctx,prev);
      if(Number.isFinite(due)&&now<due)return {day:prev,state:prior,until:due,closed:false};
    }
  }
  const base=baseClose_(day,ctx.settings);
  let until=boundary,closed=!!state.closed&&!state.OUT;
  if(state.IN&&!state.OUT&&!closed){
    if(now>=base){
      const due=memberCloseDue_(ctx,day);
      closed=now>=due;
      if(!closed&&Number.isFinite(due))until=Math.min(boundary,due);
    }else until=Math.min(base,boundary);
  }
  return {day:day,state:state,until:until,closed:closed};
}
// Read this workday only; re-read candidates after acquiring the normal punch lock.
function closeWorkDay_(book,members,settings,day,now){
  const past=day<today_(now,settings)?readDayPolicies_(book,day.slice(0,7),day).get(day):null;
  if(past){
    const historical=new Map(members.map(m=>[m.id,m]));
    for(const m of past.members.values())historical.set(m.id,m);
    members=[...historical.values()];
  }
  if(now<baseClose_(day,(!past?.partial&&past?.settings)||settings))return false;
  const sheet=book.getSheetByName('EVENTS'),entries=eventRecords_(sheet,day);
  const candidates=members.filter(m=>{
    const row=entries.get(day+'/'+m.id)?.row;
    return row&&row[0]&&!row[6]&&!row[13];
  });
  if(!candidates.length)return true;
  const schedules=candidates.some(m=>!past?.members.has(m.id))?closeSchedules_(book,day):null;
  let complete=true;
  const ready=[];
  for(const m of candidates){
    const frozen=past?.members.get(m.id);
    const due=frozen?closeDue_(frozen,day,frozen.schedule,frozen.settings||past.settings):closeDue_(m,day,schedules.get(m.id),settings);
    if(!Number.isFinite(due))continue; // ambiguous or open-ended approval requires an administrator
    if(now<due){complete=false;continue;}
    ready.push({m:m,due:due});
  }
  // Bound lock occupancy. Up to eight workers share a final read and an atomic metadata write.
  for(let i=0;i<ready.length;i+=8){
    const batch=ready.slice(i,i+8);
    withWrite_(function(){
      const ranges=batch.flatMap(({m})=>{
        const n=entries.get(day+'/'+m.id).pos,prefix=sheet.getName()+'!';
        return [prefix+'A'+n+':F'+n,prefix+'G'+n+':G'+n,prefix+'N'+n+':N'+n];
      });
      const current=readRanges_(book,ranges,'UNFORMATTED_VALUE'),changes=[];
      const processed=Date.now();
      batch.forEach(({m,due},j)=>{
        const [arrive,out,marked]=current.slice(j*3,j*3+3);
        if(out[0]?.[0]||marked[0]?.[0])return;
        try{
          if(parseEvent_(arrive[0]||[],m,day,'IN'))changes.push(rowUpdate_(sheet,entries.get(day+'/'+m.id).pos,13,[due,processed]));
        }catch(err){console.warn('마감 대조 필요 '+sheet.getName()+' 행 '+entries.get(day+'/'+m.id).pos);}
      });
      if(changes.length)Sheets.Spreadsheets.batchUpdate({requests:changes},book.getId());
    });
  }
  return complete;
}
function recoverMissingOuts_(){
  const p=PropertiesService.getScriptProperties(),id=p.getProperty('AB_BOOK');
  if(!id)return;
  // Concurrent invocations may recheck a day, but cannot duplicate a closure.
  const book=SpreadsheetApp.openById(id),settings=settings_(book),now=Date.now();
  if(!validDay_(settings.AUTO_CLOSE_FROM))return;
  const today=today_(now,settings),yesterday=shiftDay_(today,-1);
  const saved=p.getProperty('AB_CLOSE_CURSOR');
  let cursor=saved&&saved>settings.AUTO_CLOSE_FROM?saved:settings.AUTO_CLOSE_FROM;
  const roster=roster_(book),done=new Map();
  const run=d=>{if(!done.has(d))done.set(d,closeWorkDay_(book,roster,settings,d,now));return done.get(d);};
  // Check recent dates even when catching up following a long outage.
  run(today);
  if(p.getProperty('AB_CLOSE_ROLLOVER')!==today&&(yesterday<settings.AUTO_CLOSE_FROM||run(yesterday)))p.setProperty('AB_CLOSE_ROLLOVER',today);
  for(const key of Object.keys(p.getProperties()).filter(k=>k.startsWith('AB_CLOSE_RECHECK/')).sort().slice(0,4)){
    const day=key.split('/')[1];
    if(validDay_(day)&&(day<settings.AUTO_CLOSE_FROM||run(day)))p.deleteProperty(key);
  }
  for(let count=0;count<4&&cursor<=today;count++){
    if(!run(cursor))break;
    cursor=shiftDay_(cursor,1);
  }
  if(saved!==cursor)p.setProperty('AB_CLOSE_CURSOR',cursor);
}
