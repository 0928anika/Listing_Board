/** Screenshot-fixed extension. Independent of existing reports and live source data. */
const NODE50_FIXED_BASELINE={
  source:'첨부 화면 기준 고정',currentCrawlD:2,currentListingD:6.5,crawlVIperD:6730.8,listingVIperD:1355.4,
  rows:[
    {nodes:12,crawlD:2,listingD:6.58,leadDays:3.41},
    {nodes:13,crawlD:2,listingD:7.05,leadDays:5.45},
    {nodes:14,crawlD:2,listingD:7.53,leadDays:7.42},
    {nodes:15,crawlD:2,listingD:8.00,leadDays:9.63},
    {nodes:16,crawlD:2,listingD:8.48,leadDays:11.77},
    {nodes:17,crawlD:2,listingD:8.94,leadDays:13.76}
  ]
};
function node50FixedRows_(){
  const b=NODE50_FIXED_BASELINE,points=b.rows;
  function slope(field){const x=points.reduce((n,r)=>n+r.nodes,0)/points.length,y=points.reduce((n,r)=>n+r[field],0)/points.length;let a=0,d=0;points.forEach(r=>{a+=(r.nodes-x)*(r[field]-y);d+=(r.nodes-x)*(r.nodes-x);});return a/d;}
  const listingSlope=slope('listingD'),leadSlope=slope('leadDays'),last=points[points.length-1];
  return Array.from({length:39},(_,i)=>{const nodes=12+i,existing=points.find(r=>r.nodes===nodes),r=existing?{...existing}:{nodes,crawlD:b.currentCrawlD,listingD:last.listingD+listingSlope*(nodes-last.nodes),leadDays:last.leadDays+leadSlope*(nodes-last.nodes)};
    return {...r,listingAddD:r.listingD-b.currentListingD,kind:existing?'画面固定':'추세 연장',crawlSupplyCheck:r.listingD*b.listingVIperD>b.currentCrawlD*b.crawlVIperD};
  });
}
function buildNovemberNode50Fixed(){
  const ss=SpreadsheetApp.getActiveSpreadsheet(),name='11월 노드50_고정기준',title='11월 노드 50개 확장 | 첨부 화면 기준 고정';let sheet=ss.getSheetByName(name);
  if(sheet&&sheet.getRange('A1').getValue()!==title)throw Error('동명 수기 시트 보호: '+name);if(!sheet)sheet=ss.insertSheet(name);
  const rows=node50FixedRows_(),height=rows.length+14,cols=12,grid=Array.from({length:height},()=>Array(cols).fill('')),merges=[];
  function text(y,x,w,v){grid[y-1][x-1]=v;if(w>1)merges.push([y,x,1,w]);}
  text(1,1,12,title);
  text(2,1,12,'12~17노드의 첨부 숫자는 그대로 고정. 운영 원본·기존 보고·현재 날짜를 읽어 재계산하지 않음.');
  text(3,1,12,'18~50노드는 6개 점의 증가 기울기를 17노드 값에 이어 붙인 추세 외삽. 원래 대기모형의 재계산이나 3일 목표 달성 배정이 아님.');
  text(4,1,12,'크롤링 2d는 고정 기준일 뿐 충분 인력 판정이 아님. 리스팅 '+NODE50_FIXED_BASELINE.listingVIperD+' VI/d, 크롤링 '+NODE50_FIXED_BASELINE.crawlVIperD+' VI/d도 화면 기준.');
  [['노드 수',1,2],['크롤링 d (고정 기준)',3,2],['리스팅 d (화면/추세)',5,2],['현재보다 추가 리스팅 d',7,3],['현재 인원 평균 리드타임 (화면/추세)',10,3]].forEach(([v,x,w])=>text(6,x,w,v));
  rows.forEach((r,i)=>{const y=7+i;[[r.nodes+'개'+(r.nodes<=17?' (화면 고정)':' (추세)'),1,2],[r.crawlD+'d',3,2],[r.listingD.toFixed(2)+'d',5,2],['+'+r.listingAddD.toFixed(2)+'d',7,3],['약 '+r.leadDays.toFixed(2)+'일',10,3]].forEach(([v,x,w])=>text(y,x,w,v));});
  text(48,1,12,'방법: 12~17노드 전체 점에서 구한 선형 기울기를 사용하되 17노드 숫자에서 연장. 원래 12~17노드 행은 보정하지 않음.');
  const first=rows.find(r=>r.crawlSupplyCheck);text(49,1,12,first?'공급 단순 점검: '+first.nodes+'노드부터는 추세 리스팅 d의 처리량이 크롤링 2d 처리량보다 커짐. 이 이후 크롤링 2d 유지로 충분하다고 해석하면 안 됨.':'');
  text(50,1,12,'원래 계산식으로 정확히 연장하려면 이 화면을 만든 원본 코드와 당시 입력값이 필요함. 이 파일은 고정 기준의 추세 참고표.');
  if(sheet.getMaxRows()<height)sheet.insertRowsAfter(sheet.getMaxRows(),height-sheet.getMaxRows());if(sheet.getMaxColumns()<cols)sheet.insertColumnsAfter(sheet.getMaxColumns(),cols-sheet.getMaxColumns());
  sheet.getRange(1,1,sheet.getMaxRows(),sheet.getMaxColumns()).getMergedRanges().forEach(r=>r.breakApart());sheet.clear();sheet.setHiddenGridlines(true);sheet.setColumnWidths(1,cols,94);sheet.setRowHeights(1,height,28);sheet.setFrozenRows(6);
  const backgrounds=grid.map((_,i)=>Array(cols).fill(i===0?'#15364a':i===5?'#dce9ed':i>=6&&i<12?'#e2f0e9':i%2?'#ffffff':'#eaf0f5'));
  sheet.getRange(1,1,height,cols).setValues(grid).setNumberFormat('@').setBackgrounds(backgrounds).setFontFamily('Arial').setFontSize(10).setFontColor('#23324b').setVerticalAlignment('middle').setWrap(true);merges.forEach(r=>sheet.getRange(...r).merge());
  sheet.getRange(1,1,1,cols).setFontColor('#ffffff').setFontSize(18).setFontWeight('bold');sheet.setRowHeight(1,38);sheet.setRowHeight(3,42);sheet.setRowHeight(4,38);sheet.setRowHeight(6,42);sheet.setRowHeight(49,40);sheet.setRowHeight(50,38);ss.setActiveSheet(sheet);
}
