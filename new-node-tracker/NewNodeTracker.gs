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
  const menu = SpreadsheetApp.getUi().createMenu('신규오픈노드')
    .addItem('PI·VI 새로고침', 'refreshNewNodeTracker');
  if (typeof refreshBrandNodeBenchmark === 'function') {
    menu.addItem('브랜드별 노드 비교 새로고침', 'refreshBrandNodeBenchmark');
  }
  if (typeof refreshNodeLaunchReport === 'function') {
    menu.addItem('신규 노드 오픈 리포트 새로고침', 'refreshNodeLaunchReport');
  }
  menu.addToUi();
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
  function breakdown(unit) {
    let allCombined = 0, allOnly = 0;
    function row(node, combined, only) {
      const total = combined + only;
      return [node, combined, only, total, total ? combined / total : '—'];
    }
    const rows = TRACKED_NODES.map(node => {
      const { combined, twoP } = counts.get(node);
      const a = unit === 'VI' ? combined.vi : combined.products.size;
      const b = unit === 'VI' ? twoP.vi : twoP.products.size;
      allCombined += a;
      allOnly += b;
      return row(node, a, b);
    });
    return { rows, total: row('Total', allCombined, allOnly) };
  }
  const vi = breakdown('VI'), pi = breakdown('PI');
  let overview = report.getSheetByName('Overview') || report.getSheetByName(TRACKER_TAB);
  let detail = report.getSheetByName('Node-level Breakdown');
  const blank = report.getSheets().find(s => /^(Sheet\s*1|시트\s*1)$/i.test(s.getName()) &&
    !s.getLastRow() && !s.getCharts().length && !s.getImages().length && !s.getDrawings().length);
  overview = overview || blank || report.insertSheet('Overview', 0);
  if (overview.getName() !== 'Overview') overview.setName('Overview');
  if (!detail) {
    detail = blank && blank.getSheetId() !== overview.getSheetId() ? blank.setName('Node-level Breakdown') :
      report.insertSheet('Node-level Breakdown', overview.getIndex());
  }
  // 처음 설치할 때 남은 빈 시트가 왼쪽에 있었다면 Overview를 먼저 표시합니다.
  if (overview.getIndex() > detail.getIndex()) {
    report.setActiveSheet(overview);
    report.moveActiveSheet(detail.getIndex());
  }
  const missing = Array.from(counts.values()).reduce((n, g) => n + g.combined.missing + g.twoP.missing, 0);
  trackerOverview_(overview, vi, pi);
  trackerDetail_(detail, vi, pi, missing, backupCount);
}

function trackerPrepare_(sheet, rows, cols) {
  if (sheet.getMaxColumns() < cols) sheet.insertColumnsAfter(sheet.getMaxColumns(), cols - sheet.getMaxColumns());
  if (sheet.getMaxRows() < rows) sheet.insertRowsAfter(sheet.getMaxRows(), rows - sheet.getMaxRows());
  sheet.setFrozenRows(0);
  sheet.setHiddenGridlines(true);
  const area = sheet.getRange(1, 1, rows, cols);
  area.breakApart().clear().clearNote();
  area.setBackground('#080808').setFontFamily('Arial').setFontSize(12).setFontColor('#eeeeee')
    .setVerticalAlignment('middle').setHorizontalAlignment('left');
  sheet.setRowHeights(1, rows, 30);
}

function trackerPercentFormat_(v) {
  return v === 0 || v === 1 ? '0%' : '0.0%';
}

function trackerOverview_(sheet, vi, pi) {
  // 막대의 80칸이 모든 노드에 공통인 VI 축입니다. 셀 값은 원래 정수로 보존합니다.
  const slots = 80, left = 3, half = slots / 2, right = left + half;
  const foot = 18 + vi.rows.length * 3, width = slots + 4;
  const panel = '#1c1c1c', muted = '#c5c5c5', blue = '#315d9b', lightBlue = '#a6bedb';
  trackerPrepare_(sheet, foot + 1, width);
  sheet.setColumnWidths(1, width, 12);
  [1, 2, width - 1, width].forEach(col => sheet.setColumnWidth(col, 22));
  sheet.getRange(4, 2, foot - 2, width - 2).setBackground(panel);
  function block(row, col, span, value) {
    const range = sheet.getRange(row, col, 1, span);
    if (span > 1) range.merge();
    return range.setValue(value);
  }
  function kpi(row, col, label, value, caption, percent) {
    block(row, col, half, label).setFontColor(muted);
    block(row + 1, col, half, value).setNumberFormat(percent ? trackerPercentFormat_(value) : '#,##0')
      .setFontWeight('bold').setFontSize(22);
    const sub = block(row + 2, col, half, caption).setFontColor(muted);
    if (typeof caption === 'number') sub.setNumberFormat('#,##0" PI"');
  }
  sheet.setRowHeight(1, 12);
  sheet.setRowHeight(2, 40);
  [3, 4, 9, 13, 15, foot + 1].forEach(row => sheet.setRowHeight(row, 12));
  [7, 11].forEach(row => sheet.setRowHeight(row, 43));
  block(2, 2, width - 2, 'Listing Volume Overview').setFontWeight('bold').setFontSize(18);
  block(5, left, slots, vi.rows.length + ' Nodes · Listing Summary').setFontColor(muted);
  kpi(6, left, 'Total 3P VI', vi.total[1], pi.total[1], false);
  kpi(6, right, 'Total 2P VI', vi.total[3], pi.total[3], false);
  kpi(10, left, '2P Only VI', vi.total[2], pi.total[2], false);
  kpi(10, right, '3P & 2P Overlap', vi.total[4], '전체 2P VI 기준', true);
  sheet.setRowHeight(14, 2);
  sheet.getRange(14, left, 1, slots).setBackground('#434343');
  block(16, left, slots, 'Listing Composition by Node').setFontSize(15).setFontWeight('bold');
  block(17, left, 9, '■  3P + 2P').setFontColor('#82a9df');
  block(17, left + 9, 12, '■  2P Only').setFontColor(lightBlue);
  const max = Math.max(...vi.rows.map(r => r[3]));
  vi.rows.forEach(([node, combined, only, total], i) => {
    const y = 18 + i * 3, scale = max ? slots / max : 0;
    const split = Math.round(combined * scale), end = Math.round(total * scale);
    const captions = [];
    function segment(start, length, n, label, fill, ink) {
      if (!n) return;
      const fits = length * 12 >= n.toLocaleString('en-US').length * 9 + 10;
      if (!fits) captions.push(label + ' ' + n.toLocaleString('en-US'));
      if (length) block(y + 1, left + start, length, fits ? n : '')
        .setBackground(fill).setFontColor(ink).setNumberFormat('#,##0').setHorizontalAlignment('center');
    }
    segment(0, split, combined, '3P + 2P', blue, '#ffffff');
    segment(split, end - split, only, '2P Only', lightBlue, '#23354b');
    block(y, left, half, [node].concat(captions).join('   ·   '));
    block(y, right, half, total).setHorizontalAlignment('right').setNumberFormat('#,##0');
    sheet.setRowHeight(y + 1, 34);
    sheet.setRowHeight(y + 2, 10);
  });
  block(foot, left, slots, 'Unit: VI').setFontColor(muted);
}

function trackerDetail_(sheet, vi, pi, missing, backupCount) {
  const piStart = 6 + vi.rows.length + 2, findings = piStart + pi.rows.length + 4;
  trackerPrepare_(sheet, findings + 5, 7);
  [24, 220, 170, 170, 170, 160, 24].forEach((w, i) => sheet.setColumnWidth(i + 1, w));
  function line(row, text, size, bold) {
    const cell = sheet.getRange(row, 2, 1, 5).merge().setValue(text).setFontSize(size);
    if (bold) cell.setFontWeight('bold');
    return cell;
  }
  sheet.setRowHeight(1, 14);
  line(2, 'Node-level Breakdown', 18, true);
  function table(start, title, data) {
    line(start, title, 15, true);
    const values = [['Node', '3P + 2P', '2P Only', 'Total 2P', '3P 비중']].concat(data.rows, [data.total]);
    sheet.getRange(start + 1, 2, values.length, 5).setValues(values);
    sheet.getRange(start + 1, 3, values.length, 4).setHorizontalAlignment('right');
    sheet.getRange(start + 2, 3, values.length - 1, 3).setNumberFormat('#,##0');
    sheet.getRange(start + 2, 6, values.length - 1, 1)
      .setNumberFormats(values.slice(1).map(r => [trackerPercentFormat_(r[4])]));
    sheet.getRange(start + 1, 2, values.length - 1, 5)
      .setBorder(null, null, true, null, null, true, '#2b2b2b', SpreadsheetApp.BorderStyle.SOLID);
    sheet.getRange(start + 1, 2, 1, 5).setFontWeight('bold');
    sheet.getRange(start + values.length, 2, 1, 5).setBackground('#1c1c1c').setFontWeight('bold');
    sheet.setRowHeights(start + 1, values.length, 37);
  }
  table(4, 'VI 기준', vi);
  table(piStart, 'PI 기준', pi);
  line(findings, 'Key Findings', 16, true);
  if (vi.total[3]) {
    const active = vi.rows.filter(r => r[3] > 0);
    function top(col) {
      const value = Math.max(...active.map(r => r[col]));
      return { names: active.filter(r => r[col] === value).map(r => r[0]).join(' · '), value };
    }
    const volume = top(3), share = top(4);
    line(findings + 1, '전체 2P VI가 가장 많은 노드   ·   ' + volume.names + '   ' +
      volume.value.toLocaleString('en-US') + ' VI', 12);
    line(findings + 2, '3P + 2P의 VI 비중이 가장 높은 노드   ·   ' + share.names + '   ' +
      Number((100 * share.value).toFixed(1)) + '%', 12);
  } else {
    line(findings + 1, '집계 조건을 충족한 완료 VI가 없습니다.', 12);
  }
  const stamp = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
  line(findings + 4, '갱신 ' + stamp + ' (한국)   ·   운영 1개 / 백업 ' + backupCount +
    '개   ·   PI 식별값 누락 VI ' + missing + '건', 10).setFontColor('#bdbdbd');
}
