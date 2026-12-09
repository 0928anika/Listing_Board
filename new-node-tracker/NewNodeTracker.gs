// 새 집계용 스프레드시트의 Apps Script에 붙여 넣고 링크 입력 후 refreshNewNodeTracker를 실행하세요.
const NODE_TRACKER_LINKS = {
  operating: '', // 운영 스프레드시트 URL
  backups: [     // 중복 데이터가 있으면 위쪽 백업을 우선합니다. 최신 백업부터 입력하세요.
    '',          // 백업 스프레드시트 URL 1
    '',          // 백업 스프레드시트 URL 2
  ],
};

const TRACKED_NODES = ['NC_CW', 'NC_IC', 'SAVE_NW'];
const COMBINED_TYPE = '3P Listing 후 2P Lite 전환';
const TWO_P_TYPE = '2P Lite 전환';
const TRACKER_TAB = '신규오픈노드 집계';
const TRACKER_TASK_TABS = ['3P_TASKS', 'CRAWL_3P_TASKS', '2P_TASKS'];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('신규오픈노드')
    .addItem('PI·VI 새로고침', 'refreshNewNodeTracker').addToUi();
}

function refreshNewNodeTracker() {
  const report = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(1000)) throw Error('집계가 실행 중입니다. 잠시 후 다시 실행해 주세요.');
  try {
    const sources = trackerSources_(report.getId());
    const requests = trackerRequests_(sources);
    const counts = new Map(TRACKED_NODES.map(node => [node, {
      combined: { products: new Set(), vi: 0, missing: 0 },
      twoP: { products: new Set(), vi: 0, missing: 0 },
    }]));
    sources.forEach(source => {
      TRACKER_TASK_TABS.forEach(tab => trackerTasks_(source, tab, requests, counts));
    });
    requests.forEach((request, id) => {
      if (request.seen.size < request.archivedRows) {
        throw Error(id + '의 백업 태스크 ' + request.archivedRows + '개 중 ' +
          request.seen.size + '개만 찾았습니다. 백업 링크와 태스크 탭을 확인해 주세요.');
      }
    });
    trackerWrite_(report, counts, sources.length - 1);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

function trackerId_(link, label) {
  const input = String(link || '').trim();
  const url = input.match(/\/spreadsheets\/(?:u\/\d+\/)?d\/([\w-]+)/);
  if (url) return url[1];
  if (/^[\w-]{20,}$/.test(input)) return input;
  throw Error('코드 맨 위에 ' + label + ' 스프레드시트 링크를 입력해 주세요.');
}

function trackerSources_(reportId) {
  const liveId = trackerId_(NODE_TRACKER_LINKS.operating, '운영');
  const ids = [liveId].concat(NODE_TRACKER_LINKS.backups.map((v, i) => trackerId_(v, '백업 ' + (i + 1))));
  if (ids.includes(reportId)) throw Error('집계용 파일과 원본 파일의 링크가 같습니다.');
  if (new Set(ids).size !== ids.length) throw Error('운영·백업 링크 중 같은 파일이 두 번 입력되었습니다.');
  return ids.map((id, index) => {
    const label = index ? '백업 ' + index : '운영';
    const book = SpreadsheetApp.openById(id);
    const tabs = new Map(book.getSheets().map(sheet => [sheet.getName(), sheet]));
    // 아카이브 파일과 운영 탭을 그대로 복사한 백업 파일을 모두 읽습니다.
    const names = ['REQUESTS'].concat(TRACKER_TASK_TABS);
    const archived = index > 0 && names.some(name => tabs.has('ARCHIVE_' + name));
    const prefix = archived ? 'ARCHIVE_' : '';
    if ((!index && !tabs.has('REQUESTS')) || !names.some(name => tabs.has(prefix + name))) {
      throw Error(label + ' 파일에서 리스팅 보드 탭을 찾을 수 없습니다. 링크를 확인해 주세요.');
    }
    return { tabs, prefix, label, liveId };
  });
}

// 관심 요청이 적은 대용량 백업에서는 Request ID 열을 먼저 읽고 해당 구간만 상세 조회합니다.
function trackerRead_(source, tab, required, visit, wanted) {
  const sheet = source.tabs.get(source.prefix + tab);
  if (!sheet) return;
  const last = sheet.getLastRow();
  if (last < 2) return;
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
  const h = Object.create(null);
  headers.forEach((name, i) => { h[name.trim()] = i; });
  const fields = source.prefix ? required.concat('Source Spreadsheet ID') : required;
  const label = source.label + ' / ' + sheet.getName();
  fields.forEach(name => {
    if (h[name] === undefined) throw Error(label + '에 ' + name + ' 열이 없습니다.');
  });
  function read(start, size) {
    const rows = sheet.getRange(start, 1, size, headers.length).getDisplayValues();
    rows.forEach((row, i) => {
      if (source.prefix && row[h['Source Spreadsheet ID']].trim() !== source.liveId) return;
      const id = row[h['Request ID']].trim();
      if (id && (!wanted || wanted.has(id))) visit(row, h, id, label, start + i);
    });
  }
  if (!wanted) {
    for (let start = 2; start <= last; start += 2000) read(start, Math.min(2000, last - start + 1));
    return;
  }
  if (!wanted.size) return;
  for (let start = 2; start <= last; start += 25000) {
    const ids = sheet.getRange(start, h['Request ID'] + 1, Math.min(25000, last - start + 1), 1).getDisplayValues();
    for (let i = 0; i < ids.length; i += 2000) {
      let first = -1, end = -1;
      for (let j = i; j < Math.min(i + 2000, ids.length); j++) {
        if (!wanted.has(ids[j][0].trim())) continue;
        if (first < 0) first = j;
        end = j;
      }
      if (first >= 0) read(start + first, end - first + 1);
    }
  }
}

function trackerRequests_(sources) {
  const requests = new Map(), seen = new Set();
  sources.forEach(source => {
    trackerRead_(source, 'REQUESTS', ['Request ID', 'Status', 'Node', 'Request Type'], (row, h, id) => {
      if (seen.has(id)) return;
      seen.add(id); // 운영에서 재오픈 또는 DROP된 요청은 과거 DONE 사본으로 되살리지 않습니다.
      const node = row[h.Node].trim().toUpperCase();
      const type = row[h['Request Type']].trim();
      if (row[h.Status].trim().toUpperCase() !== 'DONE' || !TRACKED_NODES.includes(node)) return;
      if (type !== COMBINED_TYPE && type !== TWO_P_TYPE) return;
      const archivedRows = row[h['Archive Status']] === 'ARCHIVED'
        ? Number(String(row[h['Archived Task Rows']] || '').replace(/,/g, '')) : 0;
      requests.set(id, { node, type, archivedRows, seen: new Set() });
    });
  });
  return requests;
}

function trackerTasks_(source, tab, requests, counts) {
  const twoP = tab === '2P_TASKS';
  const productField = twoP ? '업체상품ID' : '품번';
  const required = ['Request ID', 'VI Status', '2P Completed', productField];
  if (!twoP) required.push('3P Completed');
  trackerRead_(source, tab, required, (row, h, id, label, rowNumber) => {
    const request = requests.get(id);
    const taskId = (row[h['Internal Task ID']] || '').trim();
    // 초기 백업은 Internal Task ID가 비었을 때도 원본 행 해시로 Archive Key를 생성했습니다.
    const archiveKey = (row[h['Archive Key']] || '').trim();
    const prefix = tab + '|' + id + '|';
    const key = taskId || (archiveKey.startsWith(prefix) ? archiveKey.slice(prefix.length) : archiveKey);
    if (!key) throw Error(label + ' ' + rowNumber + '행 (' + id + ')의 태스크 식별자가 비어 있습니다.');
    if (request.seen.has(key)) return;
    request.seen.add(key); // 무효·미완료인 운영 행도 오래된 완료 사본보다 우선합니다.
    if (request.type !== (twoP ? TWO_P_TYPE : COMBINED_TYPE)) return;
    if (row[h['VI Status']].trim().toUpperCase() !== 'VALID') return;
    if (row[h['2P Completed']].trim().toUpperCase() !== 'TRUE') return;
    if (!twoP && row[h['3P Completed']].trim().toUpperCase() !== 'TRUE') return;
    const group = counts.get(request.node)[twoP ? 'twoP' : 'combined'];
    group.vi++;
    const product = row[h[productField]].trim();
    if (product) group.products.add(product);
    else group.missing++;
  }, requests);
}

function trackerWrite_(report, counts, backupCount) {
  const rows = [['노드', '3P + 2P PI', '3P + 2P VI', '2P만 PI', '2P만 VI']];
  let missing = 0;
  counts.forEach(({ combined, twoP }, node) => {
    rows.push([node, combined.products.size, combined.vi, twoP.products.size, twoP.vi]);
    missing += combined.missing + twoP.missing;
  });
  rows.push(['', '', '', '', ''],
    ['갱신 시각 (한국)', Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'),
      '조회한 백업', backupCount, ''],
    ['PI 식별값 누락 VI', missing, '', '', '']);
  const sheet = report.getSheetByName(TRACKER_TAB) || report.insertSheet(TRACKER_TAB);
  sheet.getRange(1, 1, rows.length, 5).setValues(rows);
  sheet.getRange(1, 1, 1, 5).setBackground('#23475A').setFontColor('#ffffff').setFontWeight('bold');
  sheet.getRange(2, 2, TRACKED_NODES.length, 4).setNumberFormat('#,##0');
  sheet.getRange('B1').setNote('노드 내에서 요청·파일 전체를 통틀어 같은 품번은 1 PI입니다.');
  sheet.getRange('D1').setNote('노드 내에서 요청·파일 전체를 통틀어 같은 업체상품ID는 1 PI입니다.');
  sheet.getRange('A7').setNote('품번 또는 업체상품ID가 빈 완료 태스크는 VI에만 포함합니다.');
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, 5);
}
