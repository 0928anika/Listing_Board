// Daily calculation inputs. Punch reads/writes never touch this table.
const POLICY_KEYS_=['DEFAULT_DAYS','DEFAULT_START','DEFAULT_END','DAY_CUTOFF_HOUR',
  'LATE_GRACE_MIN','EARLY_OUT_MIN','MISSING_GRACE_MIN',
  'AUTO_CLOSE_FROM','AUTO_CLOSE_TIME','NIGHT_CLOSE_GRACE_MIN'];
function dayRules_(settings,day){
  const keys=POLICY_KEYS_.concat(['HOLIDAY_CALENDAR','HOLIDAYS_'+day.slice(0,4)]);
  return Object.fromEntries(keys.filter(k=>settings[k]!==undefined).map(k=>[k,settings[k]]));
}
function policyEdited_(e){
  if(e.range.getSheet().getName()==='MEMBERS')withWrite_(()=>prepareMembers_(e.source));
  if(['MEMBERS','SCHEDULE','SETTINGS'].includes(e.range.getSheet().getName()))captureDayPolicy_(e.source);
}
function captureDayPolicy_(book){
  // This owner-only lock is independent of the script lock used for attendance.
  const lock=LockService.getUserLock();
  if(!lock.tryLock(5000))return;
  try{
    const settings=settings_(book),now=Date.now(),day=today_(now,settings);
    const rules=JSON.stringify(dayRules_(settings,day));
    const schedules=closeSchedules_(book,day),members=roster_(book);
    const cells=members.map(m=>JSON.stringify([m.id,m.slot,m.name,tracksAttendance_(m),schedules.get(m.id)??null,2]));
    const sheet=book.getSheetByName('POLICY');
    if(!sheet||PropertiesService.getScriptProperties().getProperty('AB_FIXED_LEDGER')!==book.getId())return;
    const width=4+cells.length;
    if(sheet.getMaxColumns()<width)sheet.insertColumnsAfter(sheet.getMaxColumns(),width-sheet.getMaxColumns());
    const matches=ledgerBlocks_(sheet,1,day);
    if(matches.length>1||(matches.length&&matches[0][1]!==matches[0][0]))throw Error('POLICY 날짜가 중복되어 있습니다.');
    const row=matches.length?matches[0][0]:sheet.getLastRow()+1;
    ensureLedgerRows_(sheet,row);
    const range=sheet.getRange(row,1,1,width),old=range.getValues()[0];
    if(old[0]===day&&old[2]===rules&&old[3]===cells.length&&cells.every((v,i)=>v===old[i+4]))return;
    // A single row write commits the rules and roster together. Obsolete tail cells are ignored by count.
    sheet.getRange(row,1).setNumberFormat('@');
    range.setValues([[day,now,rules,cells.length,...cells]]);
    SpreadsheetApp.flush();
  }finally{lock.releaseLock();}
}
// Old snapshots can end after any populated cell. Decode by version, never by array length.
function archivedPlan_(schedule,version){
  if(version===2||!Array.isArray(schedule))return {schedule,archivedExtension:0};
  return {schedule:[schedule[0],schedule[1],schedule[2]||'',schedule[3]||'',schedule[6]||'',schedule[7]||'',schedule[8]||''],archivedExtension:schedule[5]||0};
}
function readDayPolicies_(book,month,onlyDay,auditRows,member){
  const days=storedDayPolicies_(book,month,onlyDay,member);
  const changes=auditRows||(onlyDay?dateRecords_(book,'AUDIT_LOG',4,onlyDay,'J'):monthRecords_(book,'AUDIT_LOG',4,month,'J','UNFORMATTED_VALUE'));
  for(const r of changes){
    if(r[4]!=='SCHEDULE')continue;
    const day=r[3],id=r[2],edit=JSON.parse(r[6]);
    const archive=days.get(day)||{settings:edit.rules,members:new Map(),captured:0,partial:true};
    const m=archive.members.get(id);
    if(m&&Number(String(r[7]).replace(/,/g,''))<archive.captured)continue;
    archive.members.set(id,Object.assign({},m||edit.member,archivedPlan_(edit.schedule,edit.scheduleVersion),{settings:m?.settings||(!archive.partial&&m?archive.settings:edit.rules)}));
    days.set(day,archive);
  }
  return days;
}
function ownPolicyRows_(book,s,start,count,member){
  const end=start+count-1,prefix=s.getName()+'!',width=s.getLastColumn();
  const ranges=[prefix+'A'+start+':D'+end],col=member.slot+4;
  if(col<=width)ranges.push(prefix+columnLetter_(col)+start+':'+columnLetter_(col)+end);
  const [headers,guesses=[]]=readRanges_(book,ranges,'UNFORMATTED_VALUE');
  const fallback=[],rows=headers.map((row,i)=>{
    if(!row[0])return [];
    const cell=guesses[i]?.[0];
    if(member.slot<=row[3]&&cell&&JSON.parse(cell)[0]===member.id)return row.slice(0,3).concat(1,cell);
    // Older snapshots follow roster order, which can differ from slot order.
    if(row[3])fallback.push(i);
    return row.slice(0,3).concat(0);
  });
  const blocks=readRanges_(book,fallback.map(i=>prefix+'E'+(start+i)+':'+columnLetter_(width)+(start+i)),'UNFORMATTED_VALUE');
  fallback.forEach((i,j)=>{
    const cell=(blocks[j][0]||[]).slice(0,headers[i][3]).find(v=>v&&JSON.parse(v)[0]===member.id);
    if(cell){rows[i][3]=1;rows[i][4]=cell;}
  });
  return rows;
}
function storedDayPolicies_(book,month,onlyDay,member){
  const s=book.getSheetByName('POLICY'),days=new Map();
  const rows=ledgerBlocks_(s,1,onlyDay||month).flatMap(([start,end])=>member?ownPolicyRows_(book,s,start,end-start+1,member):s.getRange(start,1,end-start+1,s.getLastColumn()).getValues());
  for(const row of rows){
    if(!row[0])continue;
    const day=String(row[0]);
    if(!validDay_(day)||day.slice(0,7)!==month||!Number.isInteger(row[3])||row[3]<0||row.length<4+row[3])
      throw Error('근무일 정책 저장 상태를 확인하세요.');
    const members=new Map(row.slice(4,4+row[3]).map(cell=>{
      const [id,slot,name,active,schedule,version]=JSON.parse(cell);
      return [id,{id,slot,name,active,...archivedPlan_(schedule,version)}];
    }));
    if(days.has(day))throw Error('POLICY 날짜가 중복되어 있습니다.');
    days.set(day,{settings:JSON.parse(row[2]),captured:Number(row[1]),members});
  }
  return days;
}
