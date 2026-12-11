/** Independent utility. Source files are accessed exclusively with HTTP GET. */
const POS_SCAN_OPTIONS={folderInput:'',autoResume:true,maxRunMs:210000,pageSize:100};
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
    results.getRange(1,1,1,3).setValues([['파일명','시트명','시트 바로가기 URL']]);errors.getRange(1,1,1,7).setValues([['유형','파일/폴더명','ID','URL','오류','확인 시각','재시도 식별키']]);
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
      try{if(task[0]==='FOLDER')posScanFolder_(ctx,task,deadline);else posScanFile_(ctx,task,deadline);}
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
  const urls=new Set(results.getLastRow()>1?results.getRange(2,3,results.getLastRow()-1,1).getValues().flat().filter(Boolean):[]),errorKeys=new Set(errors.getLastRow()>1?errors.getRange(2,7,errors.getLastRow()-1,1).getValues().flat().filter(Boolean):[]);
  function ensure(field,name,headers){if(job[field])return get(job[field]);const s=output.getSheets().find(s=>s.getName()===name)||output.insertSheet(name);s.getRange(1,1,1,headers.length).setValues([headers]);s.setFrozenRows(1);job[field]=s.getSheetId();posScanSave_(job);return s;}
  const audit=ensure('auditId','탐색 내역',['상위 폴더 ID','항목 ID','항목명','파일 형식(MIME)','처리 구분','바로가기 대상 ID','URL']),folders=ensure('foldersId','폴더별 탐색',['폴더명','폴더 URL','상태','발견 항목','시트 항목(바로가기 포함)','하위 폴더 항목','제외 항목']);
  const auditRows=audit.getLastRow()>1?audit.getRange(2,1,audit.getLastRow()-1,7).getValues():[];
  return {job,queue,results,errors,audit,folders,auditRows,auditSeen:new Set(auditRows.map(r=>r[0]+'|'+r[1])),verifiedFolders:new Set(),summary:get(job.summaryId),tasks,seen:new Set(tasks.map(t=>t[0]+'|'+t[1])),urls,errorKeys,lastSummary:Date.now()};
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
    const kind=id===ctx.job.outputId?'제외: 이번 결과 파일':mime===POS_SCAN_FOLDER?(link?'폴더 바로가기':'하위 폴더'):mime===POS_SCAN_SHEET?(link?'시트 바로가기':'Google 스프레드시트'):file.mimeType===POS_SCAN_SHORTCUT?'제외: 다른/미확인 바로가기':/excel|spreadsheetml|ms-excel/i.test(file.mimeType||'')?'제외: Excel 파일':'제외: 기타 형식';
    const auditKey=task[1]+'|'+file.id;if(!ctx.auditSeen.has(auditKey)){ctx.auditSeen.add(auditKey);auditAdditions.push([task[1],file.id,posScanLiteral_(file.name),file.mimeType,kind,link?link.targetId||'':'',file.mimeType===POS_SCAN_FOLDER?'https://drive.google.com/drive/folders/'+file.id:'https://drive.google.com/file/d/'+file.id+'/view']);}
    if(![POS_SCAN_FOLDER,POS_SCAN_SHEET].includes(mime)||!id||id===ctx.job.outputId)return;
    const type=mime===POS_SCAN_FOLDER?'FOLDER':'SHEET',key=type+'|'+id;if(ctx.seen.has(key))return;ctx.seen.add(key);additions.push([type,id,posScanLiteral_(file.name),'','TODO',link?link.targetResourceKey||'':file.resourceKey||'',link?'':file.driveId||task[6]||'',0]);
  });
  if(additions.length){posScanWriteRows_(ctx.queue,ctx.tasks.length+2,additions,8);ctx.tasks.push(...additions);}
  if(auditAdditions.length){posScanWriteRows_(ctx.audit,ctx.auditRows.length+2,auditAdditions,7);ctx.auditRows.push(...auditAdditions);}
  task[3]=page.nextPageToken||'';task[4]=task[3]?'TODO':'DONE';posScanWriteTask_(ctx,task);
}
function posScanFile_(ctx,task,deadline){
  const meta=posScanGet_('https://sheets.googleapis.com/v4/spreadsheets/'+task[1]+'?includeGridData=false&fields=spreadsheetId,properties(title),sheets(properties(sheetId,title))',task[5],task[1],deadline),matches=[];
  if(!Array.isArray(meta.sheets))throw Error('시트 메타데이터 응답 누락');
  meta.sheets.forEach(sheet=>{const p=sheet.properties;if(!p||typeof p.title!=='string'||p.sheetId===undefined)throw Error('시트 이름 또는 ID 응답 누락');if(!/pos/i.test(p.title))return;const url='https://docs.google.com/spreadsheets/d/'+task[1]+'/edit#gid='+p.sheetId;if(!ctx.urls.has(url))matches.push([posScanLiteral_(meta.properties&&meta.properties.title||task[2]),posScanLiteral_(p.title),url]);});
  if(matches.length){posScanWriteRows_(ctx.results,ctx.results.getLastRow()+1,matches,3);matches.forEach(r=>ctx.urls.add(r[2]));}
  task[4]='DONE';posScanWriteTask_(ctx,task);
}
function posScanFailure_(ctx,task,error){
  const key=task[0]+'|'+task[1]+'|'+(Number(task[7])+1);if(ctx.errorKeys.has(key))return;
  const url=task[0]==='FOLDER'?'https://drive.google.com/drive/folders/'+task[1]:'https://docs.google.com/spreadsheets/d/'+task[1]+'/edit';
  posScanWriteRows_(ctx.errors,ctx.errors.getLastRow()+1,[[task[0],task[2],task[1],url,posScanLiteral_(String(error.message||error).slice(0,1500)),new Date().toISOString(),key]],7);ctx.errorKeys.add(key);
}
function posScanSummary_(ctx){
  const files=ctx.tasks.filter(t=>t[0]==='SHEET'),failedFiles=files.filter(t=>t[4]==='FAILED').length,failedFolders=ctx.tasks.filter(t=>t[0]==='FOLDER'&&t[4]==='FAILED').length,matchedFiles=new Set(Array.from(ctx.urls,url=>(url.match(/\/d\/([^/]+)/)||[])[1]).filter(Boolean));
  const label=ctx.job.status==='COMPLETE'?(failedFiles||failedFolders?'완료 · 일부 실패':'완료'):ctx.job.status==='RUNNING'?(ctx.job.autoResume?'진행 중 · 자동 계속':'진행 중 · 수동 이어서 실행 필요'):ctx.job.status;
  ctx.summary.getRange(1,1,15,2).setValues([['POS 시트 일괄 조회',label],['대상 폴더',posScanLiteral_(ctx.job.rootName)],['전체 탐색 파일 수 (시도 완료)',files.filter(t=>['DONE','FAILED'].includes(t[4])).length],['발견한 스프레드시트 수',files.length],['조건 충족 파일 수',matchedFiles.size],['조건 충족 시트 수',ctx.urls.size],['조회 성공 파일 수',files.filter(t=>t[4]==='DONE').length],['실패 파일 수',failedFiles],['실패 폴더 수',failedFolders],['결과 파일',ctx.job.url],['시작 시각',ctx.job.started],['마지막 갱신',new Date().toISOString()],['진행 메시지',posScanLiteral_(ctx.job.message)],['집계 범위','접근 가능한 Google 스프레드시트. 실패 폴더 하위는 누락될 수 있음.'],['원본 보호','원본 메타데이터 GET만 사용. 새 결과 파일 자체는 탐색에서 제외.']]);ctx.summary.setColumnWidth(1,270);ctx.summary.setColumnWidth(2,600);
  const byParent=new Map();ctx.auditRows.forEach(r=>{if(!byParent.has(r[0]))byParent.set(r[0],[0,0,0,0]);const g=byParent.get(r[0]);g[0]++;if(['Google 스프레드시트','시트 바로가기'].includes(r[4]))g[1]++;if(['하위 폴더','폴더 바로가기'].includes(r[4]))g[2]++;if(String(r[4]).startsWith('제외:'))g[3]++;});
  const folders=ctx.tasks.filter(t=>t[0]==='FOLDER'),folderRows=folders.map(t=>[t[2],'https://drive.google.com/drive/folders/'+t[1],t[4],...(byParent.get(t[1])||[0,0,0,0])]);if(folderRows.length)posScanWriteRows_(ctx.folders,2,folderRows,7);
  const extras=ctx.auditRows.filter(r=>String(r[4]).startsWith('제외:')&&r[5]!==ctx.job.outputId&&r[1]!==ctx.job.outputId);
  posScanWriteRows_(ctx.summary,16,[['대상 폴더 URL','https://drive.google.com/drive/folders/'+ctx.job.rootId],['발견한 폴더 수 (루트 포함)',folders.length],['탐색 완료 폴더 수',folders.filter(t=>t[4]==='DONE').length],['제외 항목 수 (조회 형식 아님)',extras.length],['그중 Excel 파일',extras.filter(r=>r[4]==='제외: Excel 파일').length],['탐색 상세','폴더별 탐색 / 탐색 내역 탭에서 폴더·제외 파일을 확인하세요.']],2);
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
