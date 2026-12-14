// Existing ledgers keep their original member IDs and monthly row addresses.
function migrateMembers_(book){
  const sheet=book.getSheetByName('MEMBERS');
  if(!sheet||!sheet.getLastRow())return;
  const width=Math.max(7,Math.min(sheet.getLastColumn(),10));
  const [header,...rows]=sheet.getRange(1,1,sheet.getLastRow(),width).getValues();
  if(header[0]===AB_SCHEMAS.MEMBERS[0])return;
  const old=['Member ID','Slot','Name','Workspace Email','Listing Worker','Role','Active'];
  if(!old.every((h,i)=>header[i]===h))throw Error('MEMBERS 기존 열 구성을 확인하세요.');
  const changes=[AB_SCHEMAS.MEMBERS,...rows.map(r=>r.some(v=>v!=='')?
    [r[3],r[2]==='테스트 관리자'?'':r[2],enabled_(r[6])&&String(r[7]).toUpperCase()!=='AM'?'재직':'퇴사',r[5],r[0],r[1]]:[])];
  // The bound spreadsheet service keeps its own read cache. Migrate through the same
  // service that validates and reads these headers during the rest of setup.
  const retired=['Listing Audience','Slack User ID','Slack Reminders'];
  let used=7;
  while(used<header.length&&header[used]===retired[used-7])used++;
  sheet.getRange(1,1,changes.length,used).setValues(changes.map(r=>r.concat(Array(used-r.length).fill(''))));
  SpreadsheetApp.flush();
}
function validMemberEmail_(value){return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(value);}
function tracksAttendance_(member){return member.active&&member.role!=='ADMIN_ONLY';}
function roster_(book,source){
  const rows=source||records_(book,'MEMBERS');
  const members=[],ids=new Set(),slots=new Set();
  for(const [account,label,status,role,id,cellSlot] of rows){
    const email=String(account||'').trim().toLowerCase(),slot=Number(cellSlot);
    // A row being entered by an administrator cannot authorize a user.
    if(!id||!validMemberEmail_(email))continue;
    if(!Number.isInteger(slot)||slot<1||slot>1000||slots.has(slot)||ids.has(id))throw Error('MEMBERS 내부 ID와 슬롯을 확인하세요.');
    ids.add(id);slots.add(slot);
    const name=String(label||'').trim();
    members.push({id:String(id),slot,email,name:name&&name!=='@'?name:email,role:String(role||'WORKER').trim().toUpperCase(),
      active:['재직','TRUE'].includes(String(status).trim().toUpperCase())});
  }
  return members;
}
// Run under the Attendance write lock, only on installation or roster edits.
function prepareMembers_(book,installDropdowns=false){
  const sheet=book.getSheetByName('MEMBERS'),rows=records_(book,'MEMBERS');
  const props=PropertiesService.getScriptProperties();
  let highest=Math.max(Number(props.getProperty('AB_MEMBER_SLOT_MAX')||0),...rows.map(r=>Number(r[5])||0));
  const requests=[];
  let chips;
  for(const [i,row] of rows.entries()){
    let email=String(row[0]||'').trim().toLowerCase();
    if(!email)continue;
    let picked=false;
    if(!validMemberEmail_(email)){
      if(!chips){
        const data=Sheets.Spreadsheets.get(book.getId(),{ranges:['MEMBERS!A2:A'+(rows.length+1)],fields:'sheets(data(rowData(values(userEnteredValue,chipRuns))))'});
        chips=data.sheets[0].data[0].rowData||[];
      }
      const cell=chips[i]?.values?.[0],runs=cell?.chipRuns||[];
      email=String(runs[0]?.chip?.personProperties?.email||'').trim().toLowerCase();
      if(cell?.userEnteredValue?.stringValue!=='@'||runs.length!==1||!validMemberEmail_(email))continue;
      picked=true;
      requests.push(rowUpdate_(sheet,i+2,1,[email]));
    }
    if(picked||!row[1]){
      requests.push({updateCells:{start:{sheetId:sheet.getSheetId(),rowIndex:i+1,columnIndex:1},
        rows:[{values:[{userEnteredValue:{stringValue:'@'},chipRuns:[{startIndex:0,chip:{personProperties:{email,displayFormat:'DEFAULT'}}}]}]}],
        fields:'userEnteredValue,chipRuns'}});
    }
    if(!row[4]&&!row[5]){
      if(highest>=1000)throw Error('사용 가능한 작업자 슬롯이 없습니다.');
      requests.push(rowUpdate_(sheet,i+2,5,[Utilities.getUuid(),++highest]));
    }
    const status=String(row[2]??'').trim().toUpperCase();
    if(status===''||status==='TRUE')requests.push(rowUpdate_(sheet,i+2,3,['재직']));
    if(status==='FALSE')requests.push(rowUpdate_(sheet,i+2,3,['퇴사']));
  }
  if(installDropdowns){
    for(const [col,options] of [[2,['재직','퇴사']],[3,['WORKER','ADMIN','ADMIN_ONLY']]]){
      requests.push({setDataValidation:{
        range:{sheetId:sheet.getSheetId(),startRowIndex:1,startColumnIndex:col,endColumnIndex:col+1},
        rule:{condition:{type:'ONE_OF_LIST',values:options.map(userEnteredValue=>({userEnteredValue}))},strict:true,showCustomUi:true}
      }});
    }
  }
  // Reserve numbers before writing so a failed or interrupted edit never reuses an old slot.
  props.setProperty('AB_MEMBER_SLOT_MAX',String(highest));
  if(requests.length)Sheets.Spreadsheets.batchUpdate({requests},book.getId());
}
