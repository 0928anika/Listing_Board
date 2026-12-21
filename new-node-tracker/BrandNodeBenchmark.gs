// newnodetracker에 추가한 뒤 refreshBrandNodeBenchmark 실행.
// 세 칸을 모두 비워 두면 같은 프로젝트의 NODE_TRACKER_LINKS를 그대로 사용합니다.
const BRAND_NODE_LINKS = {
  operating: '', // 운영 스프레드시트 URL
  backups: [
    '',          // 백업 URL 1 (최신)
    '',          // 백업 URL 2
  ],
};

const BN_DASHBOARD = 'Brand × Node';
const BN_DATA = 'Brand-Node Data';
const BN_TZ = 'Asia/Seoul';

function refreshBrandNodeBenchmark() {
  const report = SpreadsheetApp.getActiveSpreadsheet();
  if (!report) throw Error('결과를 저장할 스프레드시트에서 Apps Script를 열어 실행하세요.');
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(1000)) throw Error('집계가 실행 중입니다. 잠시 후 다시 실행하세요.');
  try {
    const sources = bnSources_(report.getId());
    const weights = bnWeights_(report.getSheetByName('CONFIG') || sources[0].get('CONFIG'));
    const now = Utilities.formatDate(new Date(), BN_TZ, 'yyyy-MM-dd HH:mm');
    const result = bnBuild_(sources, weights, now.slice(0, 10));
    // 원본 세 파일을 모두 읽고 두 결과 탭을 확인한 뒤에만 기존 집계를 교체합니다.
    bnCheckOutput_(report, BN_DASHBOARD, ['Brand × Node']);
    bnCheckOutput_(report, BN_DATA, ['Brand', 'Node', 'VI/HC', 'HC']);
    bnWriteData_(report, result.rows);
    bnWriteDashboard_(report, result, now);
    SpreadsheetApp.flush();
    report.setActiveSheet(report.getSheetByName(BN_DASHBOARD));
  } finally {
    lock.releaseLock();
  }
}

function bnSources_(reportId) {
  let links = BRAND_NODE_LINKS;
  if (![links.operating, ...links.backups].some(v => String(v).trim()) &&
      typeof NODE_TRACKER_LINKS !== 'undefined') links = NODE_TRACKER_LINKS;
  const ids = new Set([reportId]);
  return [links.operating, ...links.backups].map((link, i) => {
    const label = i ? '백업 ' + i : '운영';
    const text = String(link || '').trim();
    const match = text.match(/\/spreadsheets\/(?:u\/\d+\/)?d\/([\w-]+)/);
    const id = match ? match[1] : text;
    if (!/^[\w-]{20,}$/.test(id)) throw Error(label + ' 스프레드시트 링크를 확인하세요.');
    if (ids.has(id)) throw Error(label + ' 링크가 결과 파일 또는 다른 원본과 중복됩니다.');
    ids.add(id);
    const tabs = new Map(SpreadsheetApp.openById(id).getSheets().map(s => [s.getName(), s]));
    const get = name => (i && tabs.get('ARCHIVE_' + name)) || tabs.get(name);
    if ((!i && !get('REQUESTS')) || !['REQUESTS', 'WORK_SESSIONS', 'LONG_TERM_SESSIONS'].some(get)) {
      throw Error(label + ' 파일에 리스팅 보드 탭이 없습니다.');
    }
    return { label, get, id };
  });
}

// 열 위치에 의존하지 않습니다. 날짜와 퍼센트는 표시 문자열 대신 원본 값을 사용합니다.
function bnRead_(source, liveId, tab, fields, visit) {
  const sheet = source.get(tab);
  if (!sheet || !sheet.getLastRow()) return;
  const archived = sheet.getName().startsWith('ARCHIVE_');
  const label = source.label + ' / ' + sheet.getName();
  const last = sheet.getLastRow(), width = sheet.getLastColumn();
  const header = sheet.getRange(1, 1, 1, width).getValues()[0].map(v => String(v).trim());
  const h = Object.create(null);
  header.forEach((name, i) => { h[name] = i; });
  const required = ['Request ID', ...fields];
  if (archived) required.push('Source Spreadsheet ID');
  required.forEach(name => {
    if (h[name] === undefined || header.indexOf(name) !== h[name]) {
      throw Error(label + '의 ' + name + ' 열이 없거나 중복됩니다.');
    }
  });
  for (let start = 2; start <= last; start += 3000) {
    sheet.getRange(start, 1, Math.min(3000, last - start + 1), width).getValues().forEach(row => {
      if (archived && String(row[h['Source Spreadsheet ID']]).trim() !== liveId) return;
      const id = String(row[h['Request ID']] || '').trim();
      if (id) visit(row, h, id);
    });
  }
}

function bnWeights_(sheet) {
  const weights = new Map();
  if (!sheet || !sheet.getLastRow()) return weights;
  const [header, ...rows] = sheet.getDataRange().getValues();
  const ratio = header.indexOf('근무비율');
  if (ratio < 0) return weights;
  const worker = header.includes('작업자') ? header.indexOf('작업자') : header.indexOf('Worker');
  if (worker < 0) throw Error('CONFIG의 근무비율에 대응하는 작업자 열이 없습니다.');
  rows.forEach(row => {
    const name = String(row[worker] || '').trim().toLowerCase();
    if (!name) return;
    const value = row[ratio] === '' ? 1 : Number(row[ratio]);
    if (!(value > 0 && value <= 1)) throw Error('CONFIG 근무비율은 0 초과 1 이하로 입력하세요. ' + name);
    if (weights.has(name)) throw Error('CONFIG 작업자 중복을 확인하세요. ' + name);
    weights.set(name, value);
  });
  return weights;
}

function bnDay_(value) {
  if (value instanceof Date && Number.isFinite(value.getTime())) {
    return Utilities.formatDate(value, BN_TZ, 'yyyy-MM-dd');
  }
  if (typeof value === 'number' && value > 0 && value < 2958466) {
    return new Date((Math.floor(value) - 25569) * 86400000).toISOString().slice(0, 10);
  }
  const m = String(value).trim().match(/^(\d{4})[-./]\s*(\d{1,2})[-./]\s*(\d{1,2})(?:$|[. T])/);
  if (!m) return '';
  const day = [m[1], m[2].padStart(2, '0'), m[3].padStart(2, '0')].join('-');
  const d = new Date(day + 'T00:00:00Z');
  return Number.isFinite(d.getTime()) && d.toISOString().slice(0, 10) === day ? day : '';
}

// 매칭 대상은 REQUESTS의 전체 노드입니다. PI·VI 탭의 노드·요청유형·DONE 제한과 독립적입니다.
function bnBuild_(sources, weights, today) {
  const liveId = sources[0].id, requests = new Map(), brands = new Map(), allNodes = new Set();
  const stats = { skipped: 0, missing: 0, fallback: 0, first: '', last: '', weighted: new Set() };
  sources.forEach(source => bnRead_(source, liveId, 'REQUESTS', ['Brand', 'Node'], (row, h, id) => {
    if (requests.has(id)) return;
    const name = String(row[h.Brand] || '').trim().replace(/\s+/g, ' ');
    const node = String(row[h.Node] || '').trim().toUpperCase();
    if (node && node !== '미지정') allNodes.add(node);
    const key = name.toLowerCase();
    if (!brands.has(key)) brands.set(key, name);
    requests.set(id, name && node && name !== '미지정' && node !== '미지정'
      ? { brand: brands.get(key), node } : null);
  }));
  if (!sources.some(s => s.get('WORK_SESSIONS') || s.get('LONG_TERM_SESSIONS'))) {
    throw Error('원본에서 WORK_SESSIONS 또는 LONG_TERM_SESSIONS 탭을 찾을 수 없습니다.');
  }

  // 같은 Session ID는 운영 → 최신 백업 → 이전 백업 순으로 한 번만 반영합니다.
  // 상세 세션과 장기 집계의 중복 여부는 요청·작업자·단계·일자 단위로 판단합니다.
  const groups = new Map(), seen = new Set();
  function readSessions(source, longTerm) {
    const tab = longTerm ? 'LONG_TERM_SESSIONS' : 'WORK_SESSIONS';
    const dateCol = longTerm ? 'Work Date' : 'Ended At';
    const idCol = longTerm ? 'Aggregate ID' : 'Session ID';
    const fields = ['Worker', 'Stage', 'Status', dateCol, 'Completed VI Delta'];
    const manual = new Map();
    bnRead_(source, liveId, tab, fields, (row, h, id) => {
      const stage = String(row[h.Stage]).trim().toUpperCase();
      const worker = String(row[h.Worker]).trim().toLowerCase();
      const status = String(row[h.Status]).trim().toUpperCase();
      if (longTerm && status !== 'COMMITTED') return;
      const end = row[h[dateCol]], value = row[h['Completed VI Delta']];
      let sid = String(row[h[idCol]] || '').trim();
      if (!sid && longTerm) throw Error(source.label + ' 장기 집계 ID 누락 ' + id);
      if (!sid) {
        // 수기 세션은 동일 내용이 한 파일 안에 여러 번 있는 경우까지 보존합니다.
        const signature = JSON.stringify([id, worker, stage, row[h['Started At']], end, value]);
        manual.set(signature, (manual.get(signature) || 0) + 1);
        sid = 'manual:' + signature + '/' + manual.get(signature);
      }
      const identity = tab + '|' + sid;
      if (seen.has(identity)) return;
      seen.add(identity);
      if (status === 'ACTIVE' || (stage !== '3P' && stage !== '2P')) return;
      const day = bnDay_(end);
      if (!requests.get(id) || !worker || !day || day > today) { stats.skipped++; return; }
      const key = JSON.stringify([id, worker, day, stage]);
      if (!groups.has(key)) groups.set(key, { id, worker, day, stage });
      const group = groups.get(key), kind = longTerm ? 'summary' : 'raw';
      const total = group[kind] || (group[kind] = { vi: 0, count: 0, known: 0, missing: 0 });
      total.count += longTerm ? Math.max(1, Number(row[h['Session Count']]) || 1) : 1;
      const number = typeof value === 'number' ? value : Number(String(value).trim().replace(/,/g, ''));
      if (String(value).trim() && Number.isFinite(number)) { total.vi += number; total.known++; }
      else total.missing++;
    });
  }
  sources.forEach(s => readSessions(s, false));
  sources.forEach(s => readSessions(s, true));

  const byBrand = new Map();
  groups.forEach(g => {
    const { brand, node } = requests.get(g.id);
    if (!byBrand.has(brand)) byBrand.set(brand, new Map());
    const nodes = byBrand.get(brand);
    if (!nodes.has(node)) nodes.set(node, {
      brand, node, hc: 0, days: new Set(), requests: new Set(), workers: new Set(),
      v3: 0, v2: 0, k3: 0, k2: 0, missing: 0, first: '', last: '',
    });
    const row = nodes.get(node), dateKey = g.worker + '|' + g.day;
    if (!row.days.has(dateKey)) {
      const ratio = weights.get(g.worker) || 1;
      row.hc += ratio;
      if (ratio !== 1) stats.weighted.add(g.worker);
      row.days.add(dateKey);
    }
    // 잠정 집계는 배제하고, 상세행이 부족한 경우에만 확정된 일 합계로 대체합니다.
    const total = !g.raw || (g.summary && g.summary.known && g.summary.count > g.raw.count) ? g.summary : g.raw;
    if (total === g.summary) stats.fallback++;
    row.requests.add(g.id);
    row.workers.add(g.worker);
    row[g.stage === '3P' ? 'v3' : 'v2'] += total.vi;
    row[g.stage === '3P' ? 'k3' : 'k2'] += total.known;
    row.missing += total.missing;
    stats.missing += total.missing;
    [row, stats].forEach(obj => {
      if (!obj.first || obj.first > g.day) obj.first = g.day;
      if (obj.last < g.day) obj.last = g.day;
    });
  });
  return bnCompare_(byBrand, stats, allNodes);
}

function bnCompare_(byBrand, stats, allNodes) {
  const rows = [], matrix = [];
  let matched = 0;
  byBrand.forEach((nodes, brand) => {
    const list = Array.from(nodes.values());
    list.forEach(r => {
      r.hc = Number(r.hc.toFixed(10));
      r.total = r.k3 + r.k2 ? r.v3 + r.v2 : '';
      r.rate = r.total === '' ? '' : r.total / r.hc;
      r.three = r.k3 ? r.v3 / r.hc : '';
      r.two = r.k2 ? r.v2 / r.hc : '';
    });
    let median = '', count = 0;
    [['전체', 'rate'], ['3P', 'three'], ['2P', 'two']].forEach(([label, field], index) => {
      const valid = list.filter(r => r[field] !== '').sort((a, b) => a[field] - b[field]);
      const n = valid.length;
      if (!index) count = n;
      if (n < 2) return;
      if (!index) {
        matched++;
        median = (valid[Math.floor((n - 1) / 2)].rate + valid[Math.floor(n / 2)].rate) / 2;
      }
      const low = valid[0][field], high = valid[n - 1][field];
      const names = value => valid.filter(r => r[field] === value).map(r => r.node).sort().join(', ');
      matrix.push({
        brand, label, index, n, low, high, gap: high - low,
        top: low === high ? '동률' : names(high), bottom: low === high ? '동률' : names(low),
        rates: new Map(valid.map(r => [r.node, r[field]])),
      });
    });
    list.forEach(r => {
      const diff = median > 0 && r.rate !== '' ? r.rate / median - 1 : '';
      rows.push([bnText_(brand), bnText_(r.node), r.rate, r.hc, r.total, r.k3 ? r.v3 : '', r.k2 ? r.v2 : '',
        r.three, r.two, median, diff, count, r.requests.size, r.workers.size, r.days.size, r.missing, r.first, r.last]);
    });
  });
  rows.sort((a, b) => a[0].localeCompare(b[0], 'ko') || a[1].localeCompare(b[1], 'ko'));
  matrix.sort((a, b) => a.index - b.index || b.gap - a.gap || a.brand.localeCompare(b.brand, 'ko'));
  return { rows, matrix, nodes: Array.from(allNodes).sort(), matched, brandCount: byBrand.size, stats };
}

function bnText_(s) {
  return s.startsWith('=') ? "'" + s : s;
}

function bnCheckOutput_(report, name, signature) {
  const tab = report.getSheetByName(name);
  if (!tab || !tab.getLastRow()) return;
  const first = tab.getRange(1, 1, 1, signature.length).getValues()[0];
  if (signature.some((s, i) => first[i] !== s)) {
    throw Error(name + ' 탭에 다른 내용이 있어 새로고침을 중단했습니다. 기존 탭 이름을 변경하세요.');
  }
}

function bnPrepare_(report, name, height, width, freeze) {
  const sheet = report.getSheetByName(name) || report.insertSheet(name);
  const filter = sheet.getFilter();
  if (filter) filter.remove();
  if (sheet.getMaxColumns() < width) sheet.insertColumnsAfter(sheet.getMaxColumns(), width - sheet.getMaxColumns());
  if (sheet.getMaxRows() < height) sheet.insertRowsAfter(sheet.getMaxRows(), height - sheet.getMaxRows());
  sheet.setFrozenColumns(0);
  sheet.setFrozenRows(0);
  sheet.getRange(1, 1, Math.max(height, sheet.getLastRow()), Math.max(width, sheet.getLastColumn()))
    .breakApart().clear();
  sheet.setHiddenGridlines(true);
  sheet.setFrozenRows(freeze);
  sheet.setFrozenColumns(2);
  sheet.getRange(1, 1, height, width).setFontFamily('Arial').setFontSize(10)
    .setVerticalAlignment('middle').setHorizontalAlignment('center');
  sheet.setRowHeights(1, height, 31);
  return sheet;
}

function bnWriteData_(report, rows) {
  const titles = ['Brand', 'Node', 'VI/HC', 'HC', 'Total VI', '3P VI', '2P VI', '3P VI/HC', '2P VI/HC',
    '중앙값 VI/HC', '중앙값 대비', '비교 노드 수', '요청 수', '작업자 수', '작업자·일', 'VI 누락', '첫 작업일', '마지막 작업일'];
  const width = titles.length, n = rows.length;
  const sheet = bnPrepare_(report, BN_DATA, n + 1, width, 1);
  sheet.setTabColor('#3478bc');
  sheet.setColumnWidths(1, width, 115);
  sheet.setColumnWidth(1, 220);
  sheet.setColumnWidth(2, 150);
  sheet.setColumnWidths(17, 2, 138);
  sheet.setRowHeight(1, 40);
  const table = sheet.getRange(1, 1, n + 1, width);
  table.setValues([titles, ...rows]).setFontColor('#22354c');
  sheet.getRange(1, 1, 1, width).setBackground('#17334e').setFontColor('#ffffff').setFontWeight('bold');
  if (!n) return;
  const body = sheet.getRange(2, 1, n, width);
  body.setBackgrounds(rows.map((_, i) => titles.map((_, j) => j === 2 ? '#d9edff' : i % 2 ? '#f0f5fa' : '#ffffff')));
  sheet.getRange(2, 1, n, 2).setHorizontalAlignment('left');
  sheet.getRange(2, 3, n, 14).setHorizontalAlignment('right').setNumberFormat('#,##0');
  sheet.getRange(2, 3, n, 1).setFontWeight('bold').setFontColor('#135189').setNumberFormat('#,##0.00');
  sheet.getRange(2, 4, n, 1).setNumberFormat('0.00##');
  sheet.getRange(2, 8, n, 3).setNumberFormat('#,##0.00');
  sheet.getRange(2, 11, n, 1).setNumberFormat('+0.0%;-0.0%;0.0%');
  table.createFilter();
}

function bnWriteDashboard_(report, result, now) {
  const { matrix, nodes, stats } = result;
  const width = Math.max(9, 7 + nodes.length), n = matrix.length;
  const sheet = bnPrepare_(report, BN_DASHBOARD, 7 + Math.max(1, n), width, 7);
  const ink = '#101b2b', muted = '#afc2d9', white = '#eef5ff', blue = '#1d5387', rust = '#663829';
  sheet.setTabColor('#42cbb9');
  sheet.setColumnWidths(1, width, 125);
  [220, 90, 85, 105, 95, 140, 140].forEach((v, i) => sheet.setColumnWidth(i + 1, v));
  sheet.setRowHeight(1, 48);
  sheet.setRowHeight(4, 42);
  sheet.setRowHeight(7, 40);
  sheet.getRange(1, 1, 7, width).setBackground(ink).setFontColor(white);
  function cell(y, x, span, value, size, color) {
    const c = sheet.getRange(y, x, 1, span);
    if (span > 1) c.merge();
    return c.setValue(value).setFontSize(size).setFontColor(color);
  }
  cell(1, 1, 2, 'Brand × Node', 18, white).setFontWeight('bold');
  cell(1, 3, 5, '브랜드별 노드 생산성   /   VI/HC', 14, white).setFontWeight('bold');
  const url = 'https://docs.google.com/spreadsheets/d/' + report.getId() + '/export?format=xlsx';
  cell(1, 8, 2, '', 11, white).setRichTextValue(SpreadsheetApp.newRichTextValue()
    .setText('전체 파일 Excel 다운로드 ↗').setLinkUrl(url).build()).setBackground('#cef2ed').setFontColor('#12463e');
  cell(2, 1, 2, stats.first ? stats.first + '  –  ' + stats.last : '작업 기록 없음', 10, muted);
  cell(2, 3, 5, 'HC = 작업자별 고유 작업일 × 근무비율의 합계  ·  같은 브랜드와 노드에서는 하루 한 번 집계', 10, muted);
  cell(2, 8, 2, now + '  KST 갱신', 10, muted);
  const cards = [
    [1, 2, '전체 노드', nodes.length], [3, 2, '작업 기록이 있는 브랜드', result.brandCount],
    [5, 3, '두 노드 이상 비교 가능', result.matched], [8, 2, '브랜드 × 노드 조합', result.rows.length],
  ];
  cards.forEach(([x, span, title, value], i) => {
    const bg = i === 2 ? '#15463f' : i % 2 ? '#1e3048' : '#192b40';
    cell(3, x, span, title, 10, i === 2 ? '#a7ede3' : muted).setBackground(bg);
    cell(4, x, span, value, 19, white).setBackground(bg).setNumberFormat('#,##0').setFontWeight('bold');
  });
  cell(5, 1, 2, '구분별 격차가 큰 순서  ·  단위 VI/HC', 10, muted);
  cell(5, 3, 5, '전체 VI = 3P + 2P 처리량  ·  단계별로 같은 HC 사용  ·  격차율 = (최고 − 최저) ÷ 최저', 10, muted);
  cell(5, 8, 1, '최고', 10, white).setBackground(blue);
  cell(5, 9, 1, '최저', 10, white).setBackground(rust);
  cell(6, 1, 2, '단일 노드 포함 전체 내역은 ' + BN_DATA, 10, '#95caff');
  cell(6, 3, 5, '근무비율 보정 ' + stats.weighted.size + '명  ·  기본값 1  ·  장기 집계 사용 ' + stats.fallback + '건', 10, muted);
  cell(6, 8, 2, 'VI 누락 ' + stats.missing + '건  ·  매칭·날짜 제외 ' + stats.skipped + '건', 10,
    stats.missing || stats.skipped ? '#ffd395' : muted);
  const headers = ['Brand', '구분', '노드 수', '격차', '격차율', '최고 노드', '최저 노드', ...nodes.map(bnText_)];
  sheet.getRange(7, 1, 1, headers.length).setValues([headers]).setBackground('#253f5b').setFontWeight('bold');
  if (!n) {
    cell(8, 1, 2, '비교 가능한 브랜드가 없습니다.', 11, ink).setBackground('#e8f0fa');
    cell(8, 3, 5, '같은 브랜드에 VI와 HC가 확인된 노드가 두 곳 이상이어야 합니다.', 11, ink).setBackground('#e8f0fa');
    return;
  }
  const values = [], colors = [];
  matrix.forEach((m, i) => {
    const row = [bnText_(m.brand), m.label, m.n, m.gap, m.low > 0 ? m.gap / m.low : '',
      bnText_(m.top), bnText_(m.bottom)];
    const base = i % 2 ? '#1b2a3c' : '#142235';
    const backgrounds = [base, '#243e59', base, base, base, base, base];
    nodes.forEach(node => {
      const v = m.rates.has(node) ? m.rates.get(node) : '';
      row.push(v);
      backgrounds.push(m.gap && v === m.high ? blue : m.gap && v === m.low ? rust : base);
    });
    values.push(row);
    colors.push(backgrounds);
  });
  sheet.getRange(8, 1, n, width).setValues(values).setBackgrounds(colors).setFontColor(white);
  sheet.getRange(8, 1, n, 1).setHorizontalAlignment('left').setFontWeight('bold');
  sheet.getRange(8, 4, n, 1).setNumberFormat('#,##0.00').setFontWeight('bold').setFontColor('#85ebd5');
  sheet.getRange(8, 5, n, 1).setNumberFormat('0.0%');
  sheet.getRange(8, 6, n, 2).setWrap(true);
  sheet.getRange(8, 8, n, nodes.length).setNumberFormat('#,##0.00').setFontWeight('bold');
  sheet.getRange(7, 1, n + 1, width).createFilter();
}
