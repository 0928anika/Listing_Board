function eventHeaders_(){return ['IN','OUT'].flatMap(kind=>AB_EVENT_FIELDS.map(name=>kind+' '+name)).concat(AB_CLOSE_FIELDS);}
const POLICY_HEADERS_=['Work day','Captured ms','Rules v1','Member count'];

function ensureLedgerRows_(sheet,last){
  const max=sheet.getMaxRows();
  if(last>max)sheet.insertRowsAfter(max,Math.max(last-max,100));
}

// Search one date column, then read only the contiguous blocks belonging to this day or month.
// Recovered punches can be appended out of order.
function ledgerBlocks_(sheet,col,period){
  const last=sheet.getLastRow();
  if(last<2)return [];
  const monthly=period.length===7;
  const finder=sheet.getRange(2,col,last-1,1).createTextFinder(monthly?period+'-[0-9]{2}':period).matchEntireCell(true);
  if(monthly)finder.useRegularExpression(true);
  const blocks=[];
  for(const pos of finder.findAll().map(cell=>cell.getRow()).sort((a,b)=>a-b)){
    const tail=blocks[blocks.length-1];
    if(tail&&tail[1]===pos-1)tail[1]=pos;else blocks.push([pos,pos]);
  }
  return blocks;
}

function eventRecords_(sheet,period,memberId){
  const records=new Map(),blocks=ledgerBlocks_(sheet,3,period);
  const batches=blocks.length>1?readRanges_(sheet.getParent(),blocks.map(([a,b])=>'EVENTS!A'+a+':O'+b),'UNFORMATTED_VALUE'):null;
  blocks.forEach(([first,last],i)=>{
    const rows=batches?batches[i]:sheet.getRange(first,1,last-first+1,15).getValues();
    rows.forEach((cells,j)=>{
      if(memberId!==undefined&&cells[1]!==memberId)return;
      const key=cells[2]+'/'+cells[1];
      if(records.has(key))throw Error('EVENTS에 같은 날짜와 작업자의 기록이 중복되어 있습니다.');
      const row=Array.from({length:15},(_,k)=>cells[k]??'');
      records.set(key,{pos:first+j,row});
    });
  });
  return records;
}

function installFixedLedgers_(book){
  const p=PropertiesService.getScriptProperties(),id=book.getId();
  const legacy=book.getSheets().filter(s=>/^(EVENTS|POLICY)_20[0-9]{2}(0[1-9]|1[0-2])$/.test(s.getName()))
    .sort((a,b)=>a.getName().localeCompare(b.getName()));
  const policyLock=LockService.getUserLock();
  if(!policyLock.tryLock(10000))throw Error('일정 보관 중입니다. 잠시 후 초기화를 다시 실행하세요.');
  try{
    if(legacy.length){
      p.deleteProperty('AB_FIXED_LEDGER');
      const backupKey='AB_FIXED_BACKUP/'+id;
      if(!p.getProperty(backupKey)){
        SpreadsheetApp.flush();
        const copy=book.copy(book.getName()+' · 고정 탭 전환 전 백업');
        for(const source of book.getSheets()){
          const saved=copy.getSheetByName(source.getName());
          if(!saved||saved.getLastRow()!==source.getLastRow()||saved.getLastColumn()!==source.getLastColumn())throw Error('백업 대조에 실패했습니다.');
        }
        p.setProperty(backupKey,copy.getId());
      }
      console.log('이전 백업 https://docs.google.com/spreadsheets/d/'+p.getProperty(backupKey)+'/edit');
    }
    for(const [name,headers] of [['EVENTS',eventHeaders_()],['POLICY',POLICY_HEADERS_]]){
      const existing=book.getSheetByName(name);
      if(!existing&&p.getProperty('AB_FIXED_LEDGER')===id)throw Error(name+' 원장이 없습니다. 백업을 확인하세요.');
      const sheet=table_(book,name,headers);
      if(!existing){
        const max=sheet.getMaxColumns();
        if(max>headers.length)sheet.deleteColumns(headers.length+1,max-headers.length);
        sheet.getRange(name==='EVENTS'?'C:C':'A:A').setNumberFormat('@');
      }
    }
    for(const source of legacy){
      const count=migrateLedgerMonth_(book,source);
      const name=source.getName();
      book.deleteSheet(source);
      console.log(name+' 대조 완료 '+count+'행');
    }
    p.setProperty('AB_FIXED_LEDGER',id);
    if(legacy.length){
      const grids=book.getSheets().map(s=>[s.getName(),s.getMaxRows(),s.getMaxColumns()]);
      console.log('전환 후 할당 격자 '+JSON.stringify(grids));
    }
  }finally{policyLock.releaseLock();}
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
function migrateLedgerMonth_(book,source){
  const [kind,ym]=source.getName().split('_'),month=ym.slice(0,4)+'-'+ym.slice(4);
  const events=kind==='EVENTS',dest=book.getSheetByName(kind),count=source.getLastRow()-1;
  const stride=events?eventStride_(source):0;
  if(!events&&source.getRange(1,1,1,4).getValues()[0].join('|')!==POLICY_HEADERS_.join('|'))throw Error('기존 POLICY 열을 확인하세요.');
  if(count<=0)return 0;
  const input=events?timeRows_(source,2,count,stride):source.getRange(2,1,count,source.getLastColumn()).getValues();
  const normalize=values=>{
    if(!values.some(v=>v!==''))return null;
    const day=values[events?2:0];
    if(!validDay_(day)||day.slice(0,7)!==month)throw Error(source.getName()+' 날짜를 대조할 수 없습니다.');
    if(events){
      const m={id:values[1]},row=Array.from({length:15},(_,i)=>values[i]??'');
      if(!parseEvent_(row.slice(0,6),m,day,'IN'))throw Error('출근 원본이 없습니다.');
      parseEvent_(row.slice(6,12),m,day,'OUT');
      return [day+'/'+m.id,row];
    }
    const n=values[3];
    if(!Number.isInteger(n)||n<0||values.length<4+n)throw Error('일정 보관 열을 확인하세요.');
    JSON.parse(values[2]);values.slice(4,4+n).forEach(v=>JSON.parse(v));
    return [day,values.slice(0,4+n)];
  };
  const expected=new Map();
  for(const row of input){
    const pair=normalize(row);if(!pair)continue;
    if(expected.has(pair[0]))throw Error('이전 원장에 중복 키가 있습니다.');
    expected.set(...pair);
  }
  const dateColumn=events?'C':'A',prefix=kind+'!',dateRange=prefix+dateColumn+'2:'+dateColumn;
  const width=Math.max(events?15:4,...Array.from(expected.values(),row=>row.length));
  const allocated=dest.getMaxColumns();if(allocated<width)dest.insertColumnsAfter(allocated,width-allocated);
  // Use the same Sheets API for typed writes and read-back. SpreadsheetApp can
  // retain a cached grid within an execution that uses both spreadsheet services.
  SpreadsheetApp.flush();
  const readDest=(repairTypes)=>{
    const index=new Map(),fixes=[],spans=[];
    const [dates]=readRanges_(book,[dateRange],'UNFORMATTED_VALUE');
    dates.forEach(([day],i)=>{
      if(!String(day).startsWith(month+'-'))return;
      const pos=i+2,last=spans[spans.length-1];
      if(last&&last[1]===pos-1)last[1]=pos;else spans.push([pos,pos]);
    });
    const endCol=columnLetter_(dest.getMaxColumns());
    const blocks=readRanges_(book,spans.map(([a,b])=>prefix+'A'+a+':'+endCol+b),'UNFORMATTED_VALUE');
    blocks.forEach((rows,block)=>rows.forEach((values,i)=>{
      // A staged copy from an interrupted older importer may contain a Sheets date serial.
      // Repair it only when all fields, including the date, match the retained original.
      if(events&&repairTypes&&typeof values[8]==='number'&&values[8]===Date.parse(values[2]+'T00:00:00Z')/86400000+25569){
        values[8]=values[2];
        const [key,row]=normalize(values);
        if(JSON.stringify(row)!==JSON.stringify(expected.get(key)))throw Error('퇴근일 변환 값을 원본에서 확인할 수 없습니다.');
        fixes.push(rowUpdate_(dest,spans[block][0]+i,9,[values[8]]));
      }
      const [key,row]=normalize(values);
      if(index.has(key))throw Error('고정 원장에 중복 키가 있습니다.');
      index.set(key,JSON.stringify(row));
    }));
    if(fixes.length)Sheets.Spreadsheets.batchUpdate({requests:fixes},book.getId());
    return {index,next:dates.length+2};
  };
  const already=readDest(true),append=[];
  for(const [key,row] of [...expected].sort(([a],[b])=>a.localeCompare(b))){
    if(!already.index.has(key))append.push(row);
    else if(already.index.get(key)!==JSON.stringify(row))throw Error('기존 고정 원장과 이전 원장의 값이 다릅니다.');
  }
  if(append.length){
    ensureLedgerRows_(dest,already.next+append.length-1);
    SpreadsheetApp.flush();
    for(let i=0;i<append.length;i+=250){
      const rows=append.slice(i,i+250).map(r=>({values:r.map(typedCell_)}));
      Sheets.Spreadsheets.batchUpdate({requests:[{updateCells:{start:{sheetId:dest.getSheetId(),rowIndex:already.next-1+i,columnIndex:0},rows,fields:'userEnteredValue'}}]},book.getId());
    }
  }
  const verified=readDest(false).index;
  for(const [key,row] of expected)if(verified.get(key)!==JSON.stringify(row))throw Error('이전 결과가 원본과 일치하지 않습니다.');
  return expected.size;
}
