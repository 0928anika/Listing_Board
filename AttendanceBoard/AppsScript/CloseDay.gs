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
  for(const raw of dateRecords_(book,'SCHEDULE',1,day,legacy?'J':'I')){
    const r=legacy?raw.slice(0,7).concat(raw.slice(8)):raw;
    byMember.set(r[1],byMember.has(r[1])?false:r);
  }
  return byMember;
}
function closeDue_(m,day,s,settings){
  const base=baseClose_(day,settings);
  if(s===false)return Infinity;
  const night=['야간근무','승인 야간근무'].includes(String(s?.[6]||'').trim());
  if(night&&(minutes_(s[2])===null||minutes_(s[3])===null))return Infinity;
  const extra=s?.[5]?integerInRange_(s[5],0,1440):0;
  const grace=integerInRange_(settings.NIGHT_CLOSE_GRACE_MIN??'30',0,1440);
  if(extra===null||grace===null)return Infinity;
  if(!s&&!settings.DEFAULT_DAYS)return base;
  const d=reportDay_(m,day,null,null,s,settings,0);
  if((night||extra)&&(!d.scheduleEnd||d.scheduleEnd<=d.scheduleStart))return Infinity;
  const end=d.scheduleEnd?d.scheduleEnd+extra*60000:0;
  return end>base||night?Math.max(base,end+grace*60000):base;
}
function memberCloseDue_(ctx,day){
  return closeDue_(ctx.member,day,closeSchedules_(ctx.book,day).get(ctx.member.id),ctx.settings);
}
function workerDay_(ctx,now){
  const day=today_(now,ctx.settings),state=eventsAt_(ctx,day,false),boundary=dayEnd_(day,ctx.settings);
  if(!state.IN&&!state.OUT){
    const prev=shiftDay_(day,-1),prior=eventsAt_(ctx,prev,false);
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
function ensureCloseColumns_(s,stride){
  const col=stride*2+1;
  if(s.getMaxColumns()<col+2)s.insertColumnsAfter(s.getMaxColumns(),col+2-s.getMaxColumns());
  const header=s.getRange(1,col,1,3).getDisplayValues()[0];
  if(header.every((v,i)=>v===AB_CLOSE_FIELDS[i]))return;
  if(header.some((v,i)=>v&&v!==AB_CLOSE_FIELDS[i]))throw Error('마감 메타데이터 열을 확인하세요.');
  s.getRange(1,col,1,3).setValues([AB_CLOSE_FIELDS]);
}
// Read this workday only; re-read candidates after acquiring the normal punch lock.
function closeWorkDay_(book,members,settings,day,now){
  if(now<baseClose_(day,settings))return false;
  const sheet=monthSheet_(book,day,false,1);
  if(!sheet||sheet.getLastRow()<2)return true;
  const stride=eventStride_(sheet),limit=sheet.getLastRow();
  const targets=members.filter(m=>rowNum_(m,day)<=limit);
  const ranges=targets.map(m=>{const n=rowNum_(m,day);return sheet.getName()+'!A'+n+':A'+n;});
  const ins=readRanges_(book,ranges,'UNFORMATTED_VALUE');
  const outCol=stride===6?'G':'M';
  const withIn=targets.filter((m,i)=>ins[i][0]?.[0]);
  const outs=readRanges_(book,withIn.map(m=>{const n=rowNum_(m,day);return sheet.getName()+'!'+outCol+n+':'+outCol+n;}),'UNFORMATTED_VALUE');
  const open=withIn.filter((m,i)=>!outs[i][0]?.[0]);
  if(!open.length)return true;
  ensureCloseColumns_(sheet,stride);
  const closeCol=stride===6?'N':'Z';
  const marked=readRanges_(book,open.map(m=>{const n=rowNum_(m,day);return sheet.getName()+'!'+closeCol+n+':'+closeCol+n;}),'UNFORMATTED_VALUE');
  const candidates=open.filter((m,i)=>!marked[i][0]?.[0]);
  if(!candidates.length)return true;
  const schedules=closeSchedules_(book,day);
  let complete=true;
  const ready=[];
  for(const m of candidates){
    const due=closeDue_(m,day,schedules.get(m.id),settings);
    if(!Number.isFinite(due))continue; // ambiguous or open-ended approval requires an administrator
    if(now<due){complete=false;continue;}
    ready.push({m:m,due:due});
  }
  // Bound lock occupancy. Up to eight workers share a final read and an atomic metadata write.
  for(let i=0;i<ready.length;i+=8){
    const batch=ready.slice(i,i+8);
    withWrite_(function(){
      const ranges=batch.flatMap(({m})=>{
        const n=rowNum_(m,day),prefix=sheet.getName()+'!';
        return [prefix+'A'+n+':F'+n,prefix+outCol+n+':'+outCol+n,prefix+closeCol+n+':'+closeCol+n];
      });
      const current=readRanges_(book,ranges,'UNFORMATTED_VALUE'),changes=[];
      const processed=Date.now();
      batch.forEach(({m,due},j)=>{
        const [arrive,out,marked]=current.slice(j*3,j*3+3);
        if(out[0]?.[0]||marked[0]?.[0])return;
        try{
          if(parseEvent_(arrive[0]||[],m,day,'IN'))changes.push(rowUpdate_(sheet,rowNum_(m,day),stride*2+1,[due,processed]));
        }catch(err){console.warn('마감 대조 필요 '+sheet.getName()+' 행 '+rowNum_(m,day));}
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
