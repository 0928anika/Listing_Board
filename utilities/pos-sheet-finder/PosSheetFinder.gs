/** Independent utility. Source files are accessed exclusively with HTTP GET. */
const POS_SCAN_OPTIONS={folderInput:'',autoResume:true,maxRunMs:210000,pageSize:100,maxExcelMB:20,maxWorkbookXmlMB:2};
const POS_SCAN_KEY='POS_SHEET_FINDER_V1',POS_SCAN_CANCEL='POS_SHEET_FINDER_CANCEL_V1';
const POS_SCAN_FOLDER='application/vnd.google-apps.folder',POS_SCAN_SHEET='application/vnd.google-apps.spreadsheet',POS_SCAN_SHORTCUT='application/vnd.google-apps.shortcut';

function openPosSheetFinderMenu(){
  SpreadsheetApp.getUi().createMenu('POS 탭 조회').addItem('폴더 조회 시작','startPosSheetScan').addItem('이어서 조회','resumePosSheetScan').addItem('실패 항목 재시도','retryFailedPosSheetScan').addItem('하위 폴더 다시 확인','recheckPosSheetFolders').addItem('현재 작업 취소','cancelPosSheetScan').addToUi();
}
function startPosSheetScan(folderUrlOrId){
  let input=typeof folderUrlOrId==='string'?folderUrlOrId:POS_SCAN_OPTIONS.folderInput;
  if(!input){const ui=SpreadsheetApp.getUi(),reply=ui.prompt('POS 탭 일괄 조회','Google Drive 폴더 URL 또는 ID를 입력하세요.',ui.ButtonSet.OK_CANCEL);if(reply.getSelectedButton()!==ui.Button.OK)return;input=reply.getResponseText();}
  const root=posScanParseFolder_(input),lock=LockService.getUserLock();if(!lock.tryLock(1000))throw Error('기존 조회가 실행 중입니다. 잠시 후 다시 시작하세요.');
  let job;
  try{
    const previous=posScanLoad_();if(previous&&['RUNNING','PAUSED'].includes(previous.status))throw Error('진행 중인 작업이 있습니다. 이어서 조회하거나 현재 작업을 취소하세요: '+previous.url);
    let meta=posScanGet_('https://www.googleapis.com/drive/v3/files/'+root.id+'?supportsAllDrives=true&fields=id,name,mimeType,driveId,resourceKey,shortcutDetails',root.resourceKey,root.id,Date.now()+60000);
    if(meta.mimeType===POS_SCAN_SHORTCUT&&meta.shortcutDetails&&meta.shortcutDetails.targetMimeType===POS_SCAN_FOLDER){root.id=meta.shortcutDetails.targetId;root.resourceKey=meta.shortcutDetails.targetResourceKey||'';meta=posScanGet_('https://www.googleapis.com/drive/v3/files/'+root.id+'?supportsAllDrives=true&fields=id,name,mimeType,driveId,resourceKey',root.resourceKey,root.id,Date.now()+60000);}
    if(meta.mimeType!==POS_SCAN_FOLDER)throw Error('폴더 URL 또는 폴더 ID가 필요합니다.');
    const output=SpreadsheetApp.create('POS 탭 조회 결과 '+Utilities.formatDate(new Date(),'Asia/Seoul','yyyy-MM-dd HH:mm:ss'));
    const summary=output.getSheets()[0].setName('조회 현황'),results=output.insertSheet('POS 조회 결과'),errors=output.insertSheet('조회 실패'),queue=output.insertSheet('탐색 상태');
    results.getRange(1,1,1,3).setValues([['파일명','시트명','바로가기 URL (Excel은 원본 파일)']]);errors.getRange(1,1,1,7).setValues([['유형','파일/폴더명','ID','URL','오류','확인 시각','재시도 식별키']]);
    queue.getRange(1,1,1,8).setValues([['유형','ID','이름','다음 페이지','상태','리소스 키','공유 드라이브','실패 횟수']]);
    queue.getRange(2,1,1,8).setValues([['FOLDER',root.id,posScanLiteral_(meta.name),'','TODO',root.resourceKey||meta.resourceKey||'',meta.driveId||'user',0]]);
    [summary,results,errors,queue].forEach(s=>s.setFrozenRows(1));results.setColumnWidths(1,2,250);results.setColumnWidth(3,480);errors.setColumnWidth(5,500);errors.hideColumns(7);queue.hideSheet();
    job={version:1,id:Utilities.getUuid(),outputId:output.getId(),url:output.getUrl(),summaryId:summary.getSheetId(),resultsId:results.getSheetId(),errorsId:errors.getSheetId(),queueId:queue.getSheetId(),rootId:root.id,rootName:String(meta.name||root.id).slice(0,500),cursor:2,status:'RUNNING',autoResume:POS_SCAN_OPTIONS.autoResume,started:new Date().toISOString(),triggerId:'',message:''};
    PropertiesService.getUserProperties().deleteProperty(POS_SCAN_CANCEL);posScanSave_(job);posScanEnsureTrigger_(job);posScanSave_(job);
    summary.getRange(1,1,4,2).setValues([['POS 시트 일괄 조회','진행 중'],['대상 폴더',posScanLiteral_(meta.name)],['결과 파일',job.url],['실행 안내','작업 중단 시 resumePosSheetScan으로 이어서 실행']]);
    console.log('POS 조회 결과: '+job.url);
  }finally{lock.releaseLock();}
  return resumePosSheetScan();
}
function resumePosSheetScan(event){
  const lock=LockService.getUserLock();if(!lock.tryLock(1000))return {status:'BUSY'};
  let job,ctx;
  try{
    job=posScanLoad_();if(!job)throw Error('먼저 startPosSheetScan을 실행하세요.');
    if(['COMPLETE','CANCELLED'].includes(job.status)||event&&event.triggerUid&&job.status==='PAUSED'){posScanDeleteTrigger_(job);return {status:job.status,url:job.url};}
    const deadline=Date.now()+POS_SCAN_OPTIONS.maxRunMs;ctx=posScanContext_(job);job.status='RUNNING';job.message='';posScanEnsureTrigger_(job);posScanSave_(job);
    while(job.cursor<=ctx.tasks.length+1){
      if(PropertiesService.getUserProperties().getProperty(POS_SCAN_CANCEL)===job.id){job.status='CANCELLED';break;}
      if(Date.now()+10000>=deadline)break;
      const task=ctx.tasks[job.cursor-2];if(['DONE','FAILED'].includes(task[4])){job.cursor++;continue;}
      try{if(task[0]==='FOLDER')posScanFolder_(ctx,task,deadline);else if(task[0]==='EXCEL')posScanExcel_(ctx,task,deadline);else posScanFile_(ctx,task,deadline);}
      catch(error){
        if(error.posYield)break;
        if(task[0]==='FOLDER'&&task[3]&&error.httpStatus===400&&Number(task[7])<2){task[3]='';task[7]=Number(task[7])+1;job.message='페이지 토큰 재시작: '+task[2];posScanWriteTask_(ctx,task);continue;}
        posScanFailure_(ctx,task,error);task[4]='FAILED';task[7]=Number(task[7])+1;posScanWriteTask_(ctx,task);
      }
      if(['DONE','FAILED'].includes(task[4]))job.cursor++;
      posScanSave_(job);
      if(Date.now()-ctx.lastSummary>5000){posScanSummary_(ctx);ctx.lastSummary=Date.now();}
    }
    if(job.status!=='CANCELLED'&&job.cursor>ctx.tasks.length+1){const pending=ctx.tasks.findIndex(t=>!['DONE','FAILED'].includes(t[4]));if(pending>=0)job.cursor=pending+2;else job.status='COMPLETE';}
    if(job.status!=='RUNNING')posScanDeleteTrigger_(job);
    posScanSave_(job);posScanSummary_(ctx);console.log(JSON.stringify({status:job.status,url:job.url}));return {status:job.status,url:job.url};
  }catch(error){
    if(job){job.status='PAUSED';job.message=String(error.message||error).slice(0,1000);try{posScanDeleteTrigger_(job);posScanSave_(job);if(ctx)posScanSummary_(ctx);}catch(ignored){console.error(String(ignored));}}
    throw error;
  }finally{lock.releaseLock();}
}
function retryFailedPosSheetScan(){
  const lock=LockService.getUserLock();if(!lock.tryLock(1000))throw Error('현재 조회가 끝난 후 재시도하세요.');
  try{const job=posScanLoad_();if(!job)throw Error('조회 이력이 없습니다.');if(job.status==='RUNNING')throw Error('진행 중인 조회가 끝난 후 재시도하세요.');const ctx=posScanContext_(job);ctx.tasks.forEach((task,i)=>{if(task[4]==='FAILED'){task[4]='TODO';ctx.queue.getRange(i+2,1,1,8).setValues([task]);}});job.cursor=2;job.status='PAUSED';job.message='실패 항목 재시도';PropertiesService.getUserProperties().deleteProperty(POS_SCAN_CANCEL);posScanSave_(job);}finally{lock.releaseLock();}
  return resumePosSheetScan();
}
function recheckPosSheetFolders(){
  const lock=LockService.getUserLock();if(!lock.tryLock(1000))throw Error('현재 조회가 끝난 후 다시 확인하세요.');
  try{const job=posScanLoad_();if(!job)throw Error('먼저 startPosSheetScan을 실행하세요.');if(job.status==='RUNNING')throw Error('진행 중인 조회가 끝난 후 다시 확인하세요.');const ctx=posScanContext_(job);ctx.tasks.forEach((task,i)=>{if(task[0]==='FOLDER'){task[3]='';task[4]='TODO';task[6]='';ctx.queue.getRange(i+2,1,1,8).setValues([task]);}});job.cursor=2;job.status='PAUSED';job.message='기존 결과 유지 · 전체 하위 폴더 재확인';PropertiesService.getUserProperties().deleteProperty(POS_SCAN_CANCEL);posScanSave_(job);}finally{lock.releaseLock();}
  return resumePosSheetScan();
}
function cancelPosSheetScan(){
  const job=posScanLoad_();if(!job)return {status:'NONE'};PropertiesService.getUserProperties().setProperty(POS_SCAN_CANCEL,job.id);posScanDeleteTrigger_(job);
  const lock=LockService.getUserLock();if(lock.tryLock(1000)){try{job.status='CANCELLED';posScanSave_(job);posScanSummary_(posScanContext_(job));}finally{lock.releaseLock();}}
  return {status:'CANCEL_REQUESTED',url:job.url};
}
function posScanParseFolder_(value){
  const input=String(value||'').trim();let id=input,resourceKey='';
  if(/^https?:\/\//i.test(input)){if(!/^https:\/\/drive\.google\.com\//i.test(input))throw Error('Google Drive 폴더 URL만 입력하세요.');const m=input.match(/\/folders\/([\w-]+)/)||input.match(/[?&]id=([\w-]+)/);if(!m)throw Error('폴더 URL에서 ID를 찾을 수 없습니다.');id=m[1];const key=input.match(/[?&]resourcekey=([\w-]+)/i);if(key)resourceKey=key[1];}
  if(!/^[\w-]{10,}$/.test(id))throw Error('올바른 폴더 URL 또는 ID를 입력하세요.');return {id,resourceKey};
}
function posScanLoad_(){const text=PropertiesService.getUserProperties().getProperty(POS_SCAN_KEY);return text?JSON.parse(text):null;}
function posScanSave_(job){PropertiesService.getUserProperties().setProperty(POS_SCAN_KEY,JSON.stringify(job));}
function posScanLiteral_(value){const text=String(value||'');return /^[=+\-@]/.test(text)?"'"+text:text;}
function posScanEnsureTrigger_(job){
  if(!job.autoResume)return;const exists=job.triggerId&&ScriptApp.getProjectTriggers().some(t=>t.getUniqueId()===job.triggerId);if(!exists){try{job.triggerId=ScriptApp.newTrigger('resumePosSheetScan').timeBased().everyMinutes(1).create().getUniqueId();}catch(error){job.autoResume=false;job.triggerId='';job.message='자동 이어서 실행 설치 실패: 수동 resumePosSheetScan 사용. '+String(error.message||error).slice(0,300);}};
}
function posScanDeleteTrigger_(job){
  if(job.triggerId)ScriptApp.getProjectTriggers().filter(t=>t.getUniqueId()===job.triggerId&&t.getHandlerFunction()==='resumePosSheetScan').forEach(t=>ScriptApp.deleteTrigger(t));job.triggerId='';
}
function posScanContext_(job){
  const output=SpreadsheetApp.openById(job.outputId),get=id=>{const s=output.getSheets().find(s=>s.getSheetId()===id);if(!s)throw Error('결과 파일의 유틸리티 시트가 삭제됐습니다. 새 조회를 시작하세요.');return s;};
  const queue=get(job.queueId),results=get(job.resultsId),errors=get(job.errorsId),tasks=queue.getLastRow()>1?queue.getRange(2,1,queue.getLastRow()-1,8).getValues():[];
  results.getRange(1,3,1,1).setValues([['바로가기 URL (Excel은 원본 파일)']]);results.getRange(1,4,1,1).setValues([['내부 중복 키']]);results.hideColumns(4);const resultRows=results.getLastRow()>1?results.getRange(2,1,results.getLastRow()-1,4).getValues():[],urls=new Set(resultRows.map(r=>r[2]).filter(Boolean)),resultKeys=new Set(resultRows.filter(r=>r[2]).map(r=>r[3]||JSON.stringify([r[2],String(r[1]).replace(/^'(?=[=+\-@])/,'')]))),errorKeys=new Set(errors.getLastRow()>1?errors.getRange(2,7,errors.getLastRow()-1,1).getValues().flat().filter(Boolean):[]);
  function ensure(field,name,headers){if(job[field])return get(job[field]);const s=output.getSheets().find(s=>s.getName()===name)||output.insertSheet(name);s.getRange(1,1,1,headers.length).setValues([headers]);s.setFrozenRows(1);job[field]=s.getSheetId();posScanSave_(job);return s;}
  const audit=ensure('auditId','탐색 내역',['상위 폴더 ID','항목 ID','항목명','파일 형식(MIME)','처리 구분','바로가기 대상 ID','URL']),folders=ensure('foldersId','폴더별 탐색',['폴더명','폴더 URL','상태','발견 항목','시트 항목(바로가기 포함)','하위 폴더 항목','제외 항목']);
  const auditRows=audit.getLastRow()>1?audit.getRange(2,1,audit.getLastRow()-1,7).getValues():[];
  let migrated=false;auditRows.forEach(r=>{if(String(r[4]).startsWith('제외:')&&posScanIsExcel_(r[3],r[2])){r[4]=r[3]===POS_SCAN_SHORTCUT?'Excel 바로가기':'Excel 파일';migrated=true;}});if(migrated)audit.getRange(2,5,auditRows.length,1).setValues(auditRows.map(r=>[r[4]]));
  return {job,queue,results,errors,audit,folders,auditRows,auditSeen:new Set(auditRows.map(r=>r[0]+'|'+r[1])),verifiedFolders:new Set(),summary:get(job.summaryId),tasks,resultKeys,seen:new Set(tasks.map(t=>t[0]+'|'+t[1])),urls,errorKeys,lastSummary:Date.now()};
}
function posScanWriteRows_(sheet,row,values,width){const needed=row+values.length-1;if(sheet.getMaxRows()<needed)sheet.insertRowsAfter(sheet.getMaxRows(),Math.max(needed-sheet.getMaxRows(),500));sheet.getRange(row,1,values.length,width).setValues(values);}
function posScanWriteTask_(ctx,task){ctx.queue.getRange(ctx.job.cursor,1,1,8).setValues([task]);}
function posScanFolder_(ctx,task,deadline){
  if(!ctx.verifiedFolders.has(task[1])){const meta=posScanGet_('https://www.googleapis.com/drive/v3/files/'+task[1]+'?supportsAllDrives=true&fields=id,name,mimeType,driveId,resourceKey',task[5],task[1],deadline);if(meta.mimeType!==POS_SCAN_FOLDER)throw Error('폴더가 삭제됐거나 폴더가 아닙니다.');task[6]=meta.driveId||'user';task[5]=task[5]||meta.resourceKey||'';posScanWriteTask_(ctx,task);ctx.verifiedFolders.add(task[1]);}
  const query="'"+task[1]+"' in parents and trashed = false";
  const params={q:query,pageSize:POS_SCAN_OPTIONS.pageSize,fields:'nextPageToken,incompleteSearch,files(id,name,mimeType,resourceKey,driveId,shortcutDetails)',supportsAllDrives:true,includeItemsFromAllDrives:true,corpora:task[6]==='user'?'user':'drive'};if(task[6]!=='user')params.driveId=task[6];if(task[3])params.pageToken=task[3];
  const page=posScanGet_('https://www.googleapis.com/drive/v3/files?'+Object.keys(params).map(k=>encodeURIComponent(k)+'='+encodeURIComponent(params[k])).join('&'),task[5],task[1],deadline);if(page.incompleteSearch)throw Error('Drive가 불완전 탐색을 반환했습니다. 실패 폴더를 재시도하세요.');if(page.files!==undefined&&!Array.isArray(page.files))throw Error('Drive 파일 목록 응답 형식 오류');
  const additions=[],auditAdditions=[];(page.files||[]).forEach(file=>{
    const link=file.mimeType===POS_SCAN_SHORTCUT?file.shortcutDetails:null,mime=link?link.targetMimeType:file.mimeType,id=link?link.targetId:file.id;
    const excel=![POS_SCAN_FOLDER,POS_SCAN_SHEET].includes(mime)&&posScanIsExcel_(mime,file.name);const kind=id===ctx.job.outputId?'제외: 이번 결과 파일':mime===POS_SCAN_FOLDER?(link?'폴더 바로가기':'하위 폴더'):mime===POS_SCAN_SHEET?(link?'시트 바로가기':'Google 스프레드시트'):excel?(link?'Excel 바로가기':'Excel 파일'):file.mimeType===POS_SCAN_SHORTCUT?'제외: 다른/미확인 바로가기':/excel|spreadsheetml|ms-excel/i.test(file.mimeType||'')?'제외: Excel 파일':'제외: 기타 형식';
    const auditKey=task[1]+'|'+file.id;if(!ctx.auditSeen.has(auditKey)){ctx.auditSeen.add(auditKey);auditAdditions.push([task[1],file.id,posScanLiteral_(file.name),file.mimeType,kind,link?link.targetId||'':'',file.mimeType===POS_SCAN_FOLDER?'https://drive.google.com/drive/folders/'+file.id:'https://drive.google.com/file/d/'+file.id+'/view']);}
    if((![POS_SCAN_FOLDER,POS_SCAN_SHEET].includes(mime)&&!excel)||!id||id===ctx.job.outputId)return;
    const type=mime===POS_SCAN_FOLDER?'FOLDER':excel?'EXCEL':'SHEET',key=type+'|'+id;if(ctx.seen.has(key))return;ctx.seen.add(key);additions.push([type,id,posScanLiteral_(file.name),'','TODO',link?link.targetResourceKey||'':file.resourceKey||'',link?'':file.driveId||task[6]||'',0]);
  });
  if(additions.length){posScanWriteRows_(ctx.queue,ctx.tasks.length+2,additions,8);ctx.tasks.push(...additions);}
  if(auditAdditions.length){posScanWriteRows_(ctx.audit,ctx.auditRows.length+2,auditAdditions,7);ctx.auditRows.push(...auditAdditions);}
  task[3]=page.nextPageToken||'';task[4]=task[3]?'TODO':'DONE';posScanWriteTask_(ctx,task);
}
function posScanFile_(ctx,task,deadline){
  const meta=posScanGet_('https://sheets.googleapis.com/v4/spreadsheets/'+task[1]+'?includeGridData=false&fields=spreadsheetId,properties(title),sheets(properties(sheetId,title))',task[5],task[1],deadline),matches=[];
  if(!Array.isArray(meta.sheets))throw Error('시트 메타데이터 응답 누락');
  meta.sheets.forEach(sheet=>{const p=sheet.properties;if(!p||typeof p.title!=='string'||p.sheetId===undefined)throw Error('시트 이름 또는 ID 응답 누락');if(/pos/i.test(p.title))matches.push([meta.properties&&meta.properties.title||task[2],p.title,'https://docs.google.com/spreadsheets/d/'+task[1]+'/edit#gid='+p.sheetId]);});
  posScanMatches_(ctx,matches);task[4]='DONE';posScanWriteTask_(ctx,task);
}
function posScanMatches_(ctx,records){
  const rows=[],keys=new Set(ctx.resultKeys);records.forEach(([file,title,url])=>{const key=JSON.stringify([url,title]);if(!keys.has(key)){keys.add(key);rows.push([posScanLiteral_(file),posScanLiteral_(title),url,key]);}});
  if(rows.length){posScanWriteRows_(ctx.results,ctx.results.getLastRow()+1,rows,4);rows.forEach(r=>{ctx.urls.add(r[2]);ctx.resultKeys.add(r[3]);});}
}
function posScanIsExcel_(mime,name){return ['application/vnd.ms-excel','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet','application/vnd.ms-excel.sheet.macroenabled.12'].includes(String(mime||'').toLowerCase())||/\.(xls|xlsx|xlsm)$/i.test(String(name||''));}
function posScanExcel_(ctx,task,deadline){
  const meta=posScanGet_('https://www.googleapis.com/drive/v3/files/'+task[1]+'?supportsAllDrives=true&fields=id,name,mimeType,size',task[5],task[1],deadline);
  if(Number(meta.size)>POS_SCAN_OPTIONS.maxExcelMB*1024*1024)throw Error('Excel 크기 제한 초과: '+POS_SCAN_OPTIONS.maxExcelMB+'MB');
  const blob=posScanDownload_(task,deadline),names=posScanExcelNames_(blob,deadline),url='https://drive.google.com/file/d/'+task[1]+'/view';
  posScanMatches_(ctx,names.filter(name=>/pos/i.test(name)).map(name=>[meta.name||task[2],name,url]));task[4]='DONE';posScanWriteTask_(ctx,task);
}
function posScanDownload_(task,deadline){
  for(let attempt=0;attempt<4;attempt++){
    posScanExcelTime_(deadline);const headers={Authorization:'Bearer '+ScriptApp.getOAuthToken()};if(task[5])headers['X-Goog-Drive-Resource-Keys']=task[1]+'/'+task[5];let response;
    try{response=UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/'+task[1]+'?alt=media&supportsAllDrives=true',{method:'get',headers,muteHttpExceptions:true});}catch(error){if(attempt<3){Utilities.sleep(500*Math.pow(2,attempt));continue;}throw error;}
    const status=response.getResponseCode();if(status===200)return response.getBlob();let data={};try{data=JSON.parse(response.getContentText());}catch(ignored){}const reason=data.error&&data.error.errors&&data.error.errors[0]&&data.error.errors[0].reason;
    if(attempt<3&&(status===429||status>=500||status===403&&['rateLimitExceeded','userRateLimitExceeded'].includes(reason))){Utilities.sleep(500*Math.pow(2,attempt));continue;}const error=new Error('Excel 다운로드 HTTP '+status+': '+(data.error&&data.error.message||'원본을 읽을 수 없음'));error.httpStatus=status;throw error;
  }
}
function posScanFailure_(ctx,task,error){
  const key=task[0]+'|'+task[1]+'|'+(Number(task[7])+1);if(ctx.errorKeys.has(key))return;
  const url=task[0]==='FOLDER'?'https://drive.google.com/drive/folders/'+task[1]:task[0]==='EXCEL'?'https://drive.google.com/file/d/'+task[1]+'/view':'https://docs.google.com/spreadsheets/d/'+task[1]+'/edit';
  posScanWriteRows_(ctx.errors,ctx.errors.getLastRow()+1,[[task[0],task[2],task[1],url,posScanLiteral_(String(error.message||error).slice(0,1500)),new Date().toISOString(),key]],7);ctx.errorKeys.add(key);
}
function posScanSummary_(ctx){
  const files=ctx.tasks.filter(t=>['SHEET','EXCEL'].includes(t[0])),failedFiles=files.filter(t=>t[4]==='FAILED').length,failedFolders=ctx.tasks.filter(t=>t[0]==='FOLDER'&&t[4]==='FAILED').length,matchedFiles=new Set(Array.from(ctx.urls,url=>(url.match(/\/d\/([^/]+)/)||[])[1]).filter(Boolean));
  const label=ctx.job.status==='COMPLETE'?(failedFiles||failedFolders?'완료 · 일부 실패':'완료'):ctx.job.status==='RUNNING'?(ctx.job.autoResume?'진행 중 · 자동 계속':'진행 중 · 수동 이어서 실행 필요'):ctx.job.status;
  ctx.summary.getRange(1,1,15,2).setValues([['POS 시트 일괄 조회',label],['대상 폴더',posScanLiteral_(ctx.job.rootName)],['전체 탐색 파일 수 (시도 완료)',files.filter(t=>['DONE','FAILED'].includes(t[4])).length],['발견한 시트 파일 수 (Google·Excel)',files.length],['조건 충족 파일 수',matchedFiles.size],['조건 충족 시트 수',ctx.resultKeys.size],['조회 성공 파일 수',files.filter(t=>t[4]==='DONE').length],['실패 파일 수',failedFiles],['실패 폴더 수',failedFolders],['결과 파일',ctx.job.url],['시작 시각',ctx.job.started],['마지막 갱신',new Date().toISOString()],['진행 메시지',posScanLiteral_(ctx.job.message)],['집계 범위','접근 가능한 Google 시트·XLS·XLSX·XLSM. 실패 폴더 하위는 누락될 수 있음.'],['원본 보호','원본은 GET 조회·다운로드만 사용. Excel 변환·사본 생성 없음.']]);ctx.summary.setColumnWidth(1,270);ctx.summary.setColumnWidth(2,600);
  const byParent=new Map();ctx.auditRows.forEach(r=>{if(!byParent.has(r[0]))byParent.set(r[0],[0,0,0,0]);const g=byParent.get(r[0]);g[0]++;if(['Google 스프레드시트','시트 바로가기','Excel 파일','Excel 바로가기'].includes(r[4]))g[1]++;if(['하위 폴더','폴더 바로가기'].includes(r[4]))g[2]++;if(String(r[4]).startsWith('제외:'))g[3]++;});
  const folders=ctx.tasks.filter(t=>t[0]==='FOLDER'),folderRows=folders.map(t=>[t[2],'https://drive.google.com/drive/folders/'+t[1],t[4],...(byParent.get(t[1])||[0,0,0,0])]);if(folderRows.length)posScanWriteRows_(ctx.folders,2,folderRows,7);
  const extras=ctx.auditRows.filter(r=>String(r[4]).startsWith('제외:')&&r[5]!==ctx.job.outputId&&r[1]!==ctx.job.outputId);
  posScanWriteRows_(ctx.summary,16,[['대상 폴더 URL','https://drive.google.com/drive/folders/'+ctx.job.rootId],['발견한 폴더 수 (루트 포함)',folders.length],['탐색 완료 폴더 수',folders.filter(t=>t[4]==='DONE').length],['제외 항목 수 (조회 형식 아님)',extras.length],['Excel 파일 수 (탐색 대상)',files.filter(t=>t[0]==='EXCEL').length],['탐색 상세','폴더별 탐색 / 탐색 내역 탭에서 폴더·제외 파일을 확인하세요.']],2);
}
function posScanGet_(url,resourceKey,fileId,deadline){
  for(let attempt=0;attempt<4;attempt++){
    if(Date.now()+10000>=deadline){const error=new Error('실행시간 예산 도달');error.posYield=true;throw error;}
    const headers={Authorization:'Bearer '+ScriptApp.getOAuthToken()};if(resourceKey)headers['X-Goog-Drive-Resource-Keys']=fileId+'/'+resourceKey;
    let response;try{response=UrlFetchApp.fetch(url,{method:'get',headers,muteHttpExceptions:true});}catch(error){if(attempt<3){Utilities.sleep(500*Math.pow(2,attempt));continue;}throw error;}
    const status=response.getResponseCode();let data;try{data=JSON.parse(response.getContentText());if(!data||typeof data!=='object'||Array.isArray(data))throw Error('JSON 객체 아님');}catch(ignored){if(status>=200&&status<300)throw Error('원본 API가 올바른 JSON 응답을 반환하지 않았습니다.');data={};}
    if(status>=200&&status<300)return data;
    const reason=data.error&&data.error.errors&&data.error.errors[0]&&data.error.errors[0].reason,retry=status===429||status>=500||status===403&&['rateLimitExceeded','userRateLimitExceeded'].includes(reason);
    if(retry&&attempt<3){Utilities.sleep(500*Math.pow(2,attempt));continue;}
    const error=new Error('HTTP '+status+': '+(data.error&&data.error.message||'원본 조회 실패'));error.httpStatus=status;throw error;
  }
}
// Binary parsing is confined to workbook metadata. Cells, formulas and macros are never interpreted.
function posScanExcelTime_(deadline){if(Date.now()+1000>=deadline){const error=new Error('Excel 조회 시간 예산 도달');error.posYield=true;throw error;}}
function posScanU16_(a,p){if(p<0||p+2>a.length)throw Error('Excel 메타데이터 잘림');return a[p]|a[p+1]<<8;}
function posScanU32_(a,p){if(p<0||p+4>a.length)throw Error('Excel 메타데이터 잘림');return (a[p]|a[p+1]<<8|a[p+2]<<16|a[p+3]<<24)>>>0;}
function posScanPut16_(a,p,v){a[p]=v&255;a[p+1]=(v>>>8)&255;}
function posScanPut32_(a,p,v){posScanPut16_(a,p,v);posScanPut16_(a,p+2,v>>>16);}
function posScanSigned_(bytes){return Array.from(bytes,b=>b>127?b-256:b);}
function posScanUtf16_(a,p,n){if(p+n*2>a.length)throw Error('Excel 이름 문자열 잘림');let text='';for(let i=0;i<n;i++)text+=String.fromCharCode(posScanU16_(a,p+i*2));return text;}
function posScanExcelNames_(blob,deadline){
  posScanExcelTime_(deadline);const raw=blob.getBytes();if(raw.length>POS_SCAN_OPTIONS.maxExcelMB*1024*1024)throw Error('Excel 크기 제한 초과: '+POS_SCAN_OPTIONS.maxExcelMB+'MB');const a=Uint8Array.from(raw,b=>b&255);
  if(a[0]===0x50&&a[1]===0x4b)return posScanXlsxNames_(a,deadline);
  if(a[0]===0xd0&&a[1]===0xcf)return posScanBiffNames_(posScanCfbWorkbook_(a,deadline),deadline);
  if(posScanU16_(a,0)===0x0809)return posScanBiffNames_(a,deadline);
  if(a[0]===0xff&&a[1]===0xfe||a[0]===0xfe&&a[1]===0xff||a[0]===0xef||a[0]===0x3c||a[0]===0x20||a[0]===0x0a||a[0]===0x0d)return posScanWorkbookXml_(posScanXmlText_(blob),true);
  throw Error('지원하지 않거나 손상된 Excel 형식입니다. XLS(BIFF5/8), XLSX, XLSM만 지원합니다.');
}
function posScanXmlText_(blob){const b=blob.getBytes();return blob.getDataAsString(b[0]===-1&&b[1]===-2?'UTF-16LE':b[0]===-2&&b[1]===-1?'UTF-16BE':'UTF-8').replace(/^\uFEFF/,'');}
function posScanWorkbookXml_(xml,legacy){
  if(/<!DOCTYPE|<!ENTITY/i.test(xml))throw Error('외부 엔티티가 있는 Excel XML은 읽지 않습니다.');
  const root=XmlService.parse(xml).getRootElement(),ns=root.getNamespace(),uri=ns.getURI();let sheets,names;
  if(legacy){if(root.getName()!=='Workbook'||!['','urn:schemas-microsoft-com:office:spreadsheet'].includes(uri))throw Error('XLS 확장자이지만 실제 Excel 통합문서 XML이 아닙니다.');const ss=XmlService.getNamespace('urn:schemas-microsoft-com:office:spreadsheet');sheets=root.getChildren('Worksheet',ns);names=sheets.map(s=>{const a=s.getAttribute('Name',ss)||s.getAttribute('Name');if(!a)throw Error('XLS 시트명 누락');return a.getValue();});}
  else{if(root.getName()!=='workbook'||!['http://schemas.openxmlformats.org/spreadsheetml/2006/main','http://purl.oclc.org/ooxml/spreadsheetml/main'].includes(uri))throw Error('XLSX 통합문서 네임스페이스 오류');const container=root.getChild('sheets',ns);if(!container)throw Error('XLSX 시트 목록 누락');names=container.getChildren('sheet',ns).map(s=>{const a=s.getAttribute('name');if(!a)throw Error('XLSX 시트명 누락');return a.getValue();});}
  if(!names.length||names.some(n=>!n))throw Error('Excel 시트 목록이 비어 있거나 손상됐습니다.');return names;
}
function posScanXlsxNames_(a,deadline){
  // Repackage ONLY xl/workbook.xml into a tiny ZIP, avoiding inflation of cell data or images.
  let end=-1;for(let p=a.length-22;p>=Math.max(0,a.length-65557);p--){if(posScanU32_(a,p)===0x06054b50&&p+22+posScanU16_(a,p+20)===a.length){end=p;break;}}
  if(end<0)throw Error('XLSX ZIP 끝 정보 누락');if(posScanU16_(a,end+4)||posScanU16_(a,end+6))throw Error('분할 ZIP Excel은 지원하지 않습니다.');
  const count=posScanU16_(a,end+10),offset=posScanU32_(a,end+16),centralSize=posScanU32_(a,end+12);if(count===65535||offset===0xffffffff||centralSize===0xffffffff)throw Error('ZIP64 Excel은 지원하지 않습니다.');if(offset+centralSize>end)throw Error('XLSX ZIP 디렉터리 범위 오류');
  let p=offset,found=null;for(let i=0;i<count;i++){if(i%100===0)posScanExcelTime_(deadline);if(posScanU32_(a,p)!==0x02014b50)throw Error('XLSX ZIP 디렉터리 손상');const nl=posScanU16_(a,p+28),el=posScanU16_(a,p+30),cl=posScanU16_(a,p+32),next=p+46+nl+el+cl;if(next>offset+centralSize)throw Error('XLSX ZIP 항목 잘림');let name='';for(let j=0;j<nl;j++)name+=String.fromCharCode(a[p+46+j]);if(name.toLowerCase()==='xl/workbook.xml'){if(found)throw Error('XLSX 통합문서 정보 중복');found={flags:posScanU16_(a,p+8),method:posScanU16_(a,p+10),crc:posScanU32_(a,p+16),compressed:posScanU32_(a,p+20),size:posScanU32_(a,p+24),local:posScanU32_(a,p+42)};}p=next;}
  if(!found)throw Error('xl/workbook.xml이 없습니다. XLSB·암호화·비표준 파일은 실패 기록을 확인하세요.');if(found.flags&0x41)throw Error('암호화된 Excel ZIP은 조회할 수 없습니다.');if(![0,8].includes(found.method))throw Error('지원하지 않는 ZIP 압축 방식');if(found.size>POS_SCAN_OPTIONS.maxWorkbookXmlMB*1024*1024||found.compressed>POS_SCAN_OPTIONS.maxWorkbookXmlMB*1024*1024)throw Error('Excel 통합문서 메타데이터 크기 제한 초과');
  const local=found.local;if(posScanU32_(a,local)!==0x04034b50)throw Error('XLSX ZIP 로컬 항목 손상');if(posScanU16_(a,local+8)!==found.method)throw Error('XLSX ZIP 압축 정보 불일치');const data=local+30+posScanU16_(a,local+26)+posScanU16_(a,local+28);if(data+found.compressed>offset)throw Error('XLSX ZIP 데이터 범위 오류');
  const name=Array.from('xl/workbook.xml',c=>c.charCodeAt(0)),localLength=30+name.length+found.compressed,centralLength=46+name.length,zip=new Uint8Array(localLength+centralLength+22),flags=found.flags&0x800;
  posScanPut32_(zip,0,0x04034b50);posScanPut16_(zip,4,20);posScanPut16_(zip,6,flags);posScanPut16_(zip,8,found.method);posScanPut32_(zip,14,found.crc);posScanPut32_(zip,18,found.compressed);posScanPut32_(zip,22,found.size);posScanPut16_(zip,26,name.length);zip.set(name,30);zip.set(a.subarray(data,data+found.compressed),30+name.length);
  p=localLength;posScanPut32_(zip,p,0x02014b50);posScanPut16_(zip,p+4,20);posScanPut16_(zip,p+6,20);posScanPut16_(zip,p+8,flags);posScanPut16_(zip,p+10,found.method);posScanPut32_(zip,p+16,found.crc);posScanPut32_(zip,p+20,found.compressed);posScanPut32_(zip,p+24,found.size);posScanPut16_(zip,p+28,name.length);zip.set(name,p+46);
  p+=centralLength;posScanPut32_(zip,p,0x06054b50);posScanPut16_(zip,p+8,1);posScanPut16_(zip,p+10,1);posScanPut32_(zip,p+12,centralLength);posScanPut32_(zip,p+16,localLength);
  posScanExcelTime_(deadline);const parts=Utilities.unzip(Utilities.newBlob(posScanSigned_(zip),'application/zip','workbook.zip'));if(parts.length!==1)throw Error('Excel 메타데이터 압축 해제 오류');return posScanWorkbookXml_(posScanXmlText_(parts[0]),false);
}
function posScanCfbWorkbook_(a,deadline){
  const sig=[0xd0,0xcf,0x11,0xe0,0xa1,0xb1,0x1a,0xe1];if(a.length<512||sig.some((v,i)=>a[i]!==v)||posScanU16_(a,28)!==0xfffe)throw Error('XLS 복합 문서 헤더 오류');
  const major=posScanU16_(a,26),shift=posScanU16_(a,30);if(!(major===3&&shift===9||major===4&&shift===12)||posScanU16_(a,32)!==6||posScanU32_(a,56)!==4096)throw Error('지원하지 않는 XLS 복합 문서 버전');
  const sectorSize=Math.pow(2,shift),sectorCount=Math.floor(a.length/sectorSize)-1,fatCount=posScanU32_(a,44),END=0xfffffffe,FREE=0xffffffff;
  function sector(id){if(!Number.isInteger(id)||id<0||id>=sectorCount)throw Error('XLS 섹터 범위 오류');return a.subarray((id+1)*sectorSize,(id+2)*sectorSize);}
  if(fatCount>sectorCount)throw Error('XLS FAT 개수 오류');const fatIds=[];for(let i=0;i<109;i++){const id=posScanU32_(a,76+i*4);if(id!==FREE)fatIds.push(id);}
  let difat=posScanU32_(a,68);const seenDifat=new Set(),difatCount=posScanU32_(a,72);if(difatCount>sectorCount)throw Error('XLS DIFAT 개수 오류');
  for(let i=0;i<difatCount;i++){posScanExcelTime_(deadline);if(seenDifat.has(difat))throw Error('XLS DIFAT 순환');seenDifat.add(difat);const s=sector(difat);for(let j=0;j<sectorSize/4-1;j++){const id=posScanU32_(s,j*4);if(id!==FREE)fatIds.push(id);}difat=posScanU32_(s,sectorSize-4);}
  if(fatIds.length<fatCount||new Set(fatIds.slice(0,fatCount)).size!==fatCount)throw Error('XLS FAT 목록 오류');const fat=new Uint32Array(fatCount*sectorSize/4);for(let i=0;i<fatCount;i++){if(i%64===0)posScanExcelTime_(deadline);const s=sector(fatIds[i]);for(let j=0;j<sectorSize/4;j++)fat[i*sectorSize/4+j]=posScanU32_(s,j*4);}
  function chain(first,table,unit,reader,size){
    if(size===0)return new Uint8Array(0);if(size!==undefined&&(!Number.isSafeInteger(size)||size<0||size>a.length))throw Error('XLS 스트림 크기 오류');const chunks=[],visited=new Set();let id=first,total=0;
    while(id!==END){if(visited.size%128===0)posScanExcelTime_(deadline);if(id>=table.length||visited.has(id)||visited.size>Math.ceil(a.length/64))throw Error('XLS 섹터 체인 손상/순환');visited.add(id);const block=reader(id);chunks.push(block);total+=unit;if(size!==undefined&&total>=size)break;id=table[id];}
    if(size!==undefined&&total<size)throw Error('XLS 스트림 잘림');const out=new Uint8Array(size===undefined?total:size);let p=0;for(const chunk of chunks){out.set(chunk.subarray(0,Math.min(chunk.length,out.length-p)),p);p+=chunk.length;if(p>=out.length)break;}return out;
  }
  const directory=chain(posScanU32_(a,48),fat,sectorSize,sector),entries=[];for(let p=0;p+128<=directory.length;p+=128){const type=directory[p+66],length=posScanU16_(directory,p+64);if(type&&(!(length>=2&&length<=64)||length%2))throw Error('XLS 디렉터리 이름 오류');const high=major===4?posScanU32_(directory,p+124):0;entries.push({name:type?posScanUtf16_(directory,p,length/2-1):'',type,left:posScanU32_(directory,p+68),right:posScanU32_(directory,p+72),child:posScanU32_(directory,p+76),first:posScanU32_(directory,p+116),size:posScanU32_(directory,p+120)+high*4294967296});}
  const root=entries[0];if(!root||root.type!==5)throw Error('XLS 루트 디렉터리 누락');const children=[],pending=[root.child],seen=new Set();while(pending.length){const id=pending.pop();if(id===FREE)continue;if(id>=entries.length||seen.has(id))throw Error('XLS 디렉터리 연결 손상');seen.add(id);const e=entries[id];children.push(e);pending.push(e.left,e.right);}
  if(children.some(e=>e.name==='EncryptedPackage'||e.name==='EncryptionInfo'))throw Error('암호화된 Excel 파일은 조회할 수 없습니다.');const workbook=children.find(e=>e.type===2&&/^(workbook|book)$/i.test(e.name));if(!workbook)throw Error('XLS Workbook 스트림 누락');
  if(workbook.size>=4096)return chain(workbook.first,fat,sectorSize,sector,workbook.size);
  const miniCount=posScanU32_(a,64);if(miniCount>sectorCount)throw Error('XLS MiniFAT 개수 오류');const miniBytes=chain(posScanU32_(a,60),fat,sectorSize,sector,miniCount*sectorSize),miniFat=new Uint32Array(miniBytes.length/4);for(let i=0;i<miniFat.length;i++)miniFat[i]=posScanU32_(miniBytes,i*4);
  const miniStream=chain(root.first,fat,sectorSize,sector,root.size);return chain(workbook.first,miniFat,64,id=>{if(id*64+64>miniStream.length)throw Error('XLS 미니 섹터 범위 오류');return miniStream.subarray(id*64,id*64+64);},workbook.size);
}
function posScanBiffNames_(a,deadline){
  if(posScanU16_(a,0)!==0x0809||posScanU16_(a,6)!==5)throw Error('지원하지 않는 XLS BIFF 통합문서');const version=posScanU16_(a,4);if(![0x0500,0x0600].includes(version))throw Error('XLS BIFF5/BIFF8만 지원합니다.');
  const names=[];let p=0,codepage=1252,eof=false;while(p+4<=a.length){if(p%256===0)posScanExcelTime_(deadline);const type=posScanU16_(a,p),length=posScanU16_(a,p+2),q=p+4,next=q+length;if(next>a.length)throw Error('XLS BIFF 레코드 잘림');if(type===0x2f)throw Error('암호화된 XLS는 조회할 수 없습니다.');if(type===0x42&&length>=2)codepage=posScanU16_(a,q);
    if(type===0x85){if(length<(version===0x600?8:7))throw Error('XLS 시트 정보 잘림');const count=a[q+6];if(count<1||count>31)throw Error('XLS 시트명 길이 오류');let name='';if(version===0x600){const flags=a[q+7],wide=flags&1;if(flags&0xfe||8+count*(wide?2:1)>length)throw Error('XLS 유니코드 시트명 손상');name=wide?posScanUtf16_(a,q+8,count):Array.from(a.subarray(q+8,q+8+count),c=>String.fromCharCode(c)).join('');}
      else{if(7+count>length)throw Error('XLS 시트명 잘림');const bytes=a.subarray(q+7,q+7+count),charsets={949:'MS949',932:'Shift_JIS',936:'GBK',950:'Big5',65001:'UTF-8'},charset=charsets[codepage]||(codepage>=1250&&codepage<=1258?'windows-'+codepage:null);if(!charset)throw Error('지원하지 않는 XLS 문자 코드: '+codepage);name=Utilities.newBlob(posScanSigned_(bytes)).getDataAsString(charset);}names.push(name);}
    p=next;if(type===0x0a){eof=true;break;}
  }
  if(!eof||!names.length)throw Error('XLS 통합문서 시트 목록이 없거나 잘렸습니다.');return names;
}
