function integerInRange_(value,min,max){
  const n=Number(value);
  return /^\d+$/.test(String(value))&&Number.isSafeInteger(n)&&n>=min&&n<=max?n:null;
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

function typedCell_(v,index){
  if(v===undefined||v==='')return {};
  if(index>=8&&index<=10&&typeof v==='string'&&v.startsWith('='))return {userEnteredValue:{formulaValue:v}};
  const key=typeof v==='boolean'?'boolValue':typeof v==='number'?'numberValue':'stringValue';
  return {userEnteredValue:{[key]:v}};
}
function rowUpdate_(sheet,row,col,values){
  return {updateCells:{start:{sheetId:sheet.getSheetId(),rowIndex:row-1,columnIndex:col-1},
    rows:[{values:values.map((v,i)=>typedCell_(v,col+i-1))}],fields:'userEnteredValue'}};
}
