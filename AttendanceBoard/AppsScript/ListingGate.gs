// Also installed in the Listing development copy. Library calls execute here, under its ScriptLock.
function gateProps_() { return PropertiesService.getScriptProperties(); }
let gateLockDepth_ = 0;
function gateLock_(fn) {
  if(gateLockDepth_) return fn();
  const lock = LockService.getScriptLock(), nested = lock.hasLock();
  if (!nested) lock.waitLock(15000);
  gateLockDepth_++;
  try { return fn(); } finally { gateLockDepth_--; if (!nested) lock.releaseLock(); }
}
function gateConfig_(token) {
  const props = gateProps_(), key = props.getProperty('AB_SHARED_KEY');
  if (!key || typeof token !== 'string' || key !== token) throw Error('Listing 연동 권한을 확인하세요.');
  const raw = props.getProperty('AB_INDEX');
  if (!raw) throw Error('Listing 인덱스 초기화가 필요합니다.');
  return JSON.parse(raw);
}
function gateState_(cfg, worker) {
  const pos = cfg.slots['@' + worker];
  if (!pos) throw Error('Listing 작업자 매핑을 확인하세요.');
  const row = SpreadsheetApp.openById(cfg.book).getSheetByName('AB_ACTIVE').getRange(pos,1,1,2).getDisplayValues()[0];
  if (row[0] !== worker) throw Error('Listing 인덱스를 점검하세요.');
  return {active:!!row[1], session:row[1]};
}
function attendanceSessionState(token, worker) {
  return gateState_(gateConfig_(token), worker);
}
function gateReceiptKey_(worker) { return 'AB_LAST_OUT_' + worker; }
function gateReceipt_(worker) {
  const raw = gateProps_().getProperty(gateReceiptKey_(worker));
  return raw ? JSON.parse(raw) : null;
}
function attendanceReserveOut(token, worker, event, until) {
  return gateLock_(function() {
    const cfg = gateConfig_(token);
    const previous = gateReceipt_(worker);
    if (previous && (previous.event.day === event.day || previous.pending)) {
      if (previous.event.member !== event.member || previous.event.book !== event.book || previous.event.day !== event.day) throw Error('이전 퇴근 원본을 먼저 복구하세요.');
      return {event:previous.event};
    }
    if (gateState_(cfg,worker).active) return {active:true};
    event.confirmed = Date.now();
    if (event.confirmed >= until) throw Error('근무일이 변경되었습니다. 화면을 다시 열어 주세요.');
    gateProps_().setProperty(gateReceiptKey_(worker),JSON.stringify({event:event,until:until,pending:true}));
    return {event:event};
  });
}
function attendancePending(token) {
  gateConfig_(token);
  const props = gateProps_().getProperties();
  return Object.keys(props).filter(k=>k.indexOf('AB_LAST_OUT_')===0).map(k=>({
    worker:k.slice('AB_LAST_OUT_'.length), receipt:JSON.parse(props[k])
  })).filter(x=>x.receipt.pending);
}
function attendanceAck(token,worker,id) {
  gateConfig_(token);
  return gateLock_(function() {
    const r = gateReceipt_(worker);
    if (r && r.event.id===id && r.pending) {
      r.pending=false;
      gateProps_().setProperty(gateReceiptKey_(worker),JSON.stringify(r));
    }
  });
}
// Run from the editor of the B008 copy after CONFIG and WORK_SESSIONS have been created.
function initializeAttendanceBridge_() {
  const book=SpreadsheetApp.getActiveSpreadsheet();
  if (!book) throw Error('Listing 개발 시트에 연결된 편집기에서 실행하세요.');
  return gateLock_(()=>{
    if(!book.getSheetByName('WORK_SESSIONS')&&typeof ensureWorkSessionsSheet_==='function')ensureWorkSessionsSheet_();
    return rebuildGate_(book);
  });
}
function rebuildGate_(book) {
  const props=gateProps_(), config=book.getSheetByName('CONFIG'), sessions=book.getSheetByName('WORK_SESSIONS');
  props.deleteProperty('AB_INDEX');
  props.setProperty('AB_GATE_ENABLED','1');
  if (!config || !sessions || sessions.getRange(1,1,1,5).getDisplayValues()[0].join('|')!=='Session ID|Worker|Request ID|Stage|Status') throw Error('Listing 스키마를 확인하세요.');
  const source=config.getLastRow()>1?config.getRange(2,3,config.getLastRow()-1,1).getDisplayValues().flat():[];
  const names=[...new Set(source.map(s=>s.trim()).filter(Boolean))].sort();
  if (!names.length) throw Error('CONFIG C열에 작업자를 먼저 등록하세요.');
  const active=new Map();
  const rows=sessions.getLastRow()>1?sessions.getRange(2,1,sessions.getLastRow()-1,7).getValues():[];
  for (const r of rows) {
    if (!r.some(v=>v!=='')) continue;
    if (!r[0] || !r[1] || !['ACTIVE','PAUSED'].includes(r[4]) || (r[4]==='ACTIVE' && (!r[5]||r[6])) || (r[4]==='PAUSED'&&!r[6])) throw Error('불완전한 세션 원본을 점검하세요.');
    if (r[4]==='ACTIVE') {
      if (active.has(r[1]) || !names.includes(r[1])) throw Error('중복 또는 매핑되지 않은 활성 세션입니다.');
      active.set(r[1],r[0]);
    }
  }
  const sh=book.getSheetByName('AB_ACTIVE')||book.insertSheet('AB_ACTIVE'),slots={};
  // Disable use of the previous index if rebuilding is interrupted.
  const data=[['Listing Worker','Active Session ID']];
  names.forEach((name,i)=>{slots['@'+name]=i+2; data.push([name,active.get(name)||'']);});
  sh.getRange(1,1,data.length,2).setValues(data);
  SpreadsheetApp.flush();
  if (!props.getProperty('AB_SHARED_KEY')) props.setProperty('AB_SHARED_KEY',Utilities.getUuid()+Utilities.getUuid());
  props.setProperty('AB_INDEX',JSON.stringify({book:book.getId(),sheet:sh.getSheetId(),slots:slots}));
}
// Called inside the existing session commit lock. Append the index edits to the SAME Sheets batch.
function gateSessionRequests_(bookId,changes,newRow) {
  const props=gateProps_(), raw=props.getProperty('AB_INDEX');
  if (!raw) {
    if (props.getProperty('AB_GATE_ENABLED')) throw Error('Listing 근태 인덱스 복구가 필요합니다.');
    return [];
  }
  const cfg=JSON.parse(raw);
  if (cfg.book!==bookId) throw Error('Listing 개발 파일 연결을 확인하세요.');
  const updates=new Map(),closing=new Map();
  for (const c of changes) if(c.record[4]==='ACTIVE' && c.next[4]==='PAUSED') {
    if(closing.has(c.record[1])) throw Error('활성 세션 중복을 먼저 점검하세요.');
    closing.set(c.record[1],String(c.record[0]));updates.set(c.record[1],'');
  }
  if(newRow && newRow[4]==='ACTIVE') {
    const worker=newRow[1], receipt=gateReceipt_(worker);
    if(receipt && Date.now()<receipt.until) throw Error('해당 근무일 퇴근이 이미 확정되었습니다.');
    updates.set(worker,newRow[0]);
  }
  if(!updates.size)return [];
  const workers=Array.from(updates.keys()),ranges=workers.map(worker=>{
    const n=cfg.slots['@'+worker];if(!n)throw Error('새 Listing 작업자는 인덱스를 갱신한 후 시작하세요.');
    return 'AB_ACTIVE!A'+n+':B'+n;
  });
  const current=Sheets.Spreadsheets.Values.batchGet(bookId,{ranges:ranges}).valueRanges;
  workers.forEach((worker,i)=>{
    const row=current[i]?.values?.[0]||[];
    if(row[0]!==worker || (row[1]||'')!==(closing.get(worker)||''))throw Error('세션 원본과 인덱스가 다릅니다. 재구축이 필요합니다.');
  });
  return Array.from(updates,([worker,id])=>{
    const pos=cfg.slots['@'+worker];
    if(!pos) throw Error('새 Listing 작업자는 인덱스를 갱신한 후 시작하세요.');
    return {updateCells:{start:{sheetId:cfg.sheet,rowIndex:pos-1,columnIndex:1},
      rows:[{values:[id?{userEnteredValue:{stringValue:id}}:{}]}],fields:'userEnteredValue'}};
  });
}
