function columnLetter_(n){return n<=26?String.fromCharCode(64+n):columnLetter_(Math.floor((n-1)/26))+String.fromCharCode(65+(n-1)%26);}
function integerInRange_(value,min,max){
  const n=Number(value);
  return /^\d+$/.test(String(value))&&Number.isSafeInteger(n)&&n>=min&&n<=max?n:null;
}

// Inspect just the date index, then batch-read contiguous matching rows.
function monthRecords_(book,name,dateCol,month,lastCol,render,member,indexRows){
  const paired=member!==undefined,first=paired&&name==='AUDIT_LOG'?3:dateCol;
  const columns=paired?(name==='AUDIT_LOG'?'C2:D':'A2:B'):(dateCol===4?'D2:D':'A2:A');
  const dates=indexRows||readRanges_(book,[name+'!'+columns],'FORMATTED_VALUE')[0],blocks=[];
  dates.forEach((cells,i)=>{
    const value=cells[dateCol-first];
    if(paired&&cells[name==='AUDIT_LOG'?0:1]!==member)return;
    if(!String(value).startsWith(month+'-'))return;
    const row=i+2,last=blocks[blocks.length-1];
    if(last&&last[1]===row-1)last[1]=row;else blocks.push([row,row]);
  });
  return readRanges_(book,blocks.map(([a,b])=>name+'!A'+a+':'+lastCol+b),render).flat();
}

// Search only the date column and fetch the matching sections. Historical punches are never scanned.
function dateRecords_(book,name,dateCol,day,width){
  const s=book.getSheetByName(name),last=s.getLastRow();
  if(last<2)return [];
  const hits=s.getRange(2,dateCol,last-1,1).createTextFinder(day).matchEntireCell(true).findAll();
  const blocks=[];
  for(const n of hits.map(c=>c.getRow()).sort((a,b)=>a-b)){
    const prev=blocks[blocks.length-1];
    if(prev&&prev[1]===n-1)prev[1]=n;else blocks.push([n,n]);
  }
  return readRanges_(book,blocks.map(([a,b])=>name+'!A'+a+':'+width+b),'FORMATTED_VALUE').flat();
}
function readRanges_(book,ranges,render){
  let rows=[];
  for(let i=0;i<ranges.length;i+=60){
    const res=Sheets.Spreadsheets.Values.batchGet(book.getId(),{ranges:ranges.slice(i,i+60),valueRenderOption:render});
    rows=rows.concat(res.valueRanges.map(r=>r.values||[]));
  }
  return rows;
}

function typedCell_(v){
  if(v===undefined||v==='')return {};
  const key=typeof v==='boolean'?'boolValue':typeof v==='number'?'numberValue':'stringValue';
  return {userEnteredValue:{[key]:v}};
}
function rowUpdate_(sheet,row,col,values){
  return {updateCells:{start:{sheetId:sheet.getSheetId(),rowIndex:row-1,columnIndex:col-1},
    rows:[{values:values.map(typedCell_)}],fields:'userEnteredValue'}};
}
