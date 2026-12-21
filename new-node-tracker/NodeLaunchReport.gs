// 기존 NewNodeTracker.gs와 같은 프로젝트에 이 파일을 추가하고 refreshNodeLaunchReport 실행.
// 운영·백업 링크는 기존 NODE_TRACKER_LINKS를 사용합니다. 오픈 당일은 포함하지 않습니다.
const NODE_LAUNCH_DATE = '2026-12-14'; // 한국 시간
const NL_OVERVIEW = 'Launch Overview';
const NL_DETAIL = 'Launch Details';
const NL_NODES = ['NC_CW', 'NC_IC', 'SAVE_NW'];
const NL_HOUR = 3600000, NL_DAY = 24 * NL_HOUR;
const NL_EPOCH = Date.UTC(1899, 11, 30) - 9 * NL_HOUR;

function refreshNodeLaunchReport() {
  const report = SpreadsheetApp.getActiveSpreadsheet();
  if (!report || typeof trackerSources_ !== 'function') {
    throw Error('newnodetracker의 기존 NewNodeTracker.gs와 같은 프로젝트에 추가하세요.');
  }
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(1000)) throw Error('집계가 실행 중입니다. 잠시 후 다시 실행하세요.');
  try {
    const opening = nlTime_(NODE_LAUNCH_DATE);
    if (!opening || !/^\d{4}-\d{2}-\d{2}$/.test(NODE_LAUNCH_DATE)) throw Error('오픈일을 YYYY-MM-DD로 입력하세요.');
    nlCheck_(report, NL_OVERVIEW, ['신규 노드 오픈 리포트']);
    nlCheck_(report, NL_DETAIL, ['Node', 'Request ID', '집계 여부', '최종 VI']);
    const result = nlBuild_(trackerSources_(report.getId()), opening);
    const overview = report.getSheetByName(NL_OVERVIEW) || report.insertSheet(NL_OVERVIEW);
    const detail = report.getSheetByName(NL_DETAIL) || report.insertSheet(NL_DETAIL);
    nlDetail_(detail, result.detail);
    nlOverview_(overview, result);
    SpreadsheetApp.flush();
    report.setActiveSheet(overview);
  } finally {
    lock.releaseLock();
  }
}

function nlCheck_(report, name, signature) {
  const sheet = report.getSheetByName(name);
  if (!sheet || !sheet.getLastRow()) return;
  const header = sheet.getRange(1, 1, 1, signature.length).getValues()[0];
  if (signature.some((v, i) => v !== header[i])) throw Error(name + ' 탭에 다른 자료가 있어 덮어쓰지 않았습니다.');
}

// 내부 계산은 시각(ms), 출력은 KST 기준 스프레드시트 날짜 일련번호입니다.
function nlTime_(v) {
  if (v instanceof Date) return Number.isFinite(v.getTime()) ? v.getTime() : null;
  if (typeof v === 'number' && v >= 1 && v < 2958466) return NL_EPOCH + Math.round(v * NL_DAY);
  const text = String(v || '').trim();
  if (/^\d{4}-\d\d-\d\dT.*(?:Z|[+-]\d\d:?\d\d)$/i.test(text)) {
    const t = Date.parse(text);
    return Number.isFinite(t) ? t : null;
  }
  const m = text.match(/^(\d{4})[-./]\s*(\d\d?)[-./]\s*(\d\d?)\.?(?:[T\s]+(오전|오후|AM|PM)?\s*(\d\d?):(\d\d)(?::(\d\d)(?:\.(\d+))?)?)?$/i);
  if (!m) return null;
  const [, y, mo, d, half, hh = 0, mm = 0, ss = 0, ms = ''] = m;
  if (half && (+hh < 1 || +hh > 12)) return null;
  const h = half ? +hh % 12 + (/오후|PM/i.test(half) ? 12 : 0) : +hh;
  const day = Date.UTC(+y, +mo - 1, +d);
  if (+d < 1 || new Date(day).getUTCMonth() !== +mo - 1 || h > 23 || +mm > 59 || +ss > 59) return null;
  return day + (h - 9) * NL_HOUR + +mm * 60000 + +ss * 1000 + Number(ms.padEnd(3, '0').slice(0, 3));
}

function nlSerial_(t) { return t == null ? '' : (t - NL_EPOCH) / NL_DAY; }
function nlDay_(t) { return Math.floor(nlSerial_(t)); }
function nlSafe_(v) {
  const s = String(v == null ? '' : v).trim();
  return s.startsWith('=') ? "'" + s : s;
}

// 표시 서식으로 시·분이 유실되지 않도록 요청과 세션은 원본 값으로 읽습니다.
function nlRead_(src, tab, fields, visit) {
  const archived = src.prefix && src.tabs.get(src.prefix + tab);
  const sheet = archived || src.tabs.get(tab);
  if (!sheet || sheet.getLastRow() < 2) return;
  const last = sheet.getLastRow(), width = sheet.getLastColumn(), h = Object.create(null);
  const headers = sheet.getRange(1, 1, 1, width).getValues()[0].map(s => String(s).trim());
  headers.forEach((name, i) => { h[name] = i; });
  ['Request ID', ...fields, ...(archived ? ['Source Spreadsheet ID'] : [])].forEach(name => {
    if (h[name] === undefined || headers.indexOf(name) !== h[name]) {
      throw Error(src.label + ' / ' + sheet.getName() + '의 ' + name + ' 열이 없거나 중복됩니다.');
    }
  });
  for (let start = 2; start <= last; start += 2500) {
    sheet.getRange(start, 1, Math.min(2500, last - start + 1), width).getValues().forEach(row => {
      const value = key => row[h[key]];
      if (archived && String(value('Source Spreadsheet ID')).trim() !== src.liveId) return;
      const id = String(value('Request ID') || '').trim();
      if (id) visit(id, value);
    });
  }
}

function nlBuild_(sources, opening) {
  const requests = new Map(), seen = new Set(), exceptions = [];
  sources.forEach(src => nlRead_(src, 'REQUESTS', ['Status', 'Node', 'Request Type', 'Completed At'], (id, v) => {
    if (seen.has(id)) return;
    seen.add(id); // 운영본에서 재오픈된 요청을 이전 DONE 사본으로 대체하지 않습니다.
    const node = String(v('Node')).trim().toUpperCase(), type = String(v('Request Type')).trim();
    if (!NL_NODES.includes(node) || ![COMBINED_TYPE, TWO_P_TYPE].includes(type) ||
        String(v('Status')).trim().toUpperCase() !== 'DONE') return;
    const done = nlTime_(v('Completed At')), am = nlTime_(v('Requested At'));
    if (done >= opening || (done == null && am >= opening)) return;
    const r = { id, node, type, done, am, source: src.label, brand: v('Brand'), requestor: v('Requestor'),
      fallback: nlTime_(v('Started At')), start: null, vi: 0, tasks: new Set(), workers: new Map(),
      days: new Set(), notes: [], expected: v('Archive Status') === 'ARCHIVED'
        ? Number(String(v('Archived Task Rows') || 0).replace(/,/g, '')) : 0 };
    if (done == null) {
      r.notes.push('완료일 확인 필요');
      exceptions.push(r);
      return;
    }
    if (am == null || am > done) { r.am = null; r.notes.push('AM 요청일 확인 필요'); }
    requests.set(id, r);
  }));
  if (requests.size) {
    sources.forEach(src => TRACKER_TASK_TABS.forEach(tab => nlTasks_(src, tab, requests)));
    nlSessions_(sources, requests, opening);
  }
  requests.forEach(r => {
    if (r.tasks.size < r.expected) {
      throw Error(r.id + ' 백업 태스크 ' + r.expected + '건 중 ' + r.tasks.size + '건만 확인했습니다. 백업 링크를 확인하세요.');
    }
    if (!r.tasks.size) { r.vi = null; r.notes.push('태스크 미확인'); }
    if (r.start == null && r.fallback != null && r.fallback <= r.done && (r.am == null || r.fallback >= r.am)) {
      r.start = r.fallback;
      r.notes.push('요청 시작 시각 사용');
    }
    if (r.start == null) r.notes.push('착수일 미확인');
    if (!r.workers.size) r.notes.push('작업자 미확인');
    if (!r.days.size) r.notes.push('세션 작업일 미확인');
    r.lead = r.am == null ? null : (r.done - r.am) / NL_HOUR;
    r.tasks.clear();
  });
  const rows = Array.from(requests.values()).sort((a, b) => NL_NODES.indexOf(a.node) - NL_NODES.indexOf(b.node)
    || a.done - b.done || a.id.localeCompare(b.id));
  const nodes = NL_NODES.map(node => nlSummary_(node, rows.filter(r => r.node === node), opening));
  return { opening, nodes, total: nlSummary_('전체', rows, opening), excluded: exceptions.length,
    flagged: rows.filter(r => r.notes.length).length, detail: rows.concat(exceptions).map(nlDetailRow_) };
}

// 최종 VI는 단계별 세션 증분을 더하지 않고 기존 PI·VI 집계와 동일한 완료 태스크를 한 번씩 셉니다.
function nlTasks_(src, tab, requests) {
  const two = tab === '2P_TASKS';
  const fields = ['Request ID', 'VI Status', '2P Completed'];
  if (!two) fields.push('3P Completed');
  trackerRead_(src, tab, fields, (row, h, id, label, line) => {
    const r = requests.get(id);
    const get = name => (row[h[name]] || '').trim();
    const key = get('Archive Key'), prefix = tab + '|' + id + '|';
    const task = get('Internal Task ID') || (key.startsWith(prefix) ? key.slice(prefix.length) : key);
    if (!task) throw Error(label + ' ' + line + '행 태스크 식별자 누락');
    if (r.tasks.has(task)) return;
    r.tasks.add(task);
    if (r.type !== (two ? TWO_P_TYPE : COMBINED_TYPE)) return;
    if (get('VI Status').toUpperCase() === 'VALID' && get('2P Completed').toUpperCase() === 'TRUE' &&
        (two || get('3P Completed').toUpperCase() === 'TRUE')) r.vi++;
  }, requests);
}

function nlSessions_(sources, requests, opening) {
  const seen = new Set(), groups = new Set();
  // 상세 세션 우선. 장기 집계는 상세 세션이 없는 작업자·단계·일자만 보완합니다.
  [false, true].forEach(long => sources.forEach(src => {
    const tab = long ? 'LONG_TERM_SESSIONS' : 'WORK_SESSIONS';
    nlRead_(src, tab, ['Worker', 'Stage', 'Status', long ? 'Work Date' : 'Ended At'], (id, v) => {
      const r = requests.get(id);
      if (!r) return;
      const status = String(v('Status')).trim().toUpperCase(), stage = String(v('Stage')).trim().toUpperCase();
      if (long && status !== 'COMMITTED') return;
      const session = String(v(long ? 'Aggregate ID' : 'Session ID') || '').trim();
      const key = JSON.stringify([tab, id, session]);
      if (session && seen.has(key)) return;
      if (session) seen.add(key);
      if (!['3P', '2P'].includes(stage) || ['ACTIVE', 'CANCELLED', 'CANCELED'].includes(status)) return;
      const recordedEnd = nlTime_(v(long ? 'Last Ended At' : 'Ended At'));
      const end = recordedEnd == null && long ? nlTime_(v('Work Date')) : recordedEnd;
      if (end == null || end >= opening || nlDay_(end) > nlDay_(r.done) ||
          (r.am != null && nlDay_(end) < nlDay_(r.am))) return;
      const name = String(v('Worker') || '').trim(), worker = name.toLowerCase();
      const group = JSON.stringify([id, worker, stage, nlDay_(end)]);
      if (long && groups.has(group)) return;
      if (!long) groups.add(group);
      if (worker && !r.workers.has(worker)) r.workers.set(worker, name);
      if (!worker && !r.notes.includes('일부 작업자 누락')) r.notes.push('일부 작업자 누락');
      r.days.add(nlDay_(end));
      const start = nlTime_(v(long ? 'First Started At' : 'Started At'));
      if (start != null && start <= r.done && (recordedEnd == null ? nlDay_(start) <= nlDay_(end) : start <= end) &&
          (r.am == null || start >= r.am) &&
          (r.start == null || start < r.start)) r.start = start;
    });
  }));
}

function nlSummary_(node, rows, opening) {
  const workers = new Set(), days = new Set();
  let combined = 0, only = 0, am = null, start = null, done = null, sum = 0;
  rows.forEach(r => {
    r.workers.forEach((_, name) => workers.add(name));
    r.days.forEach(d => days.add(d));
    if (r.am != null && (am == null || r.am < am)) am = r.am;
    if (r.start != null && (start == null || r.start < start)) start = r.start;
    if (done == null || done < r.done) done = r.done;
    if (r.type === COMBINED_TYPE) combined += r.vi || 0;
    else only += r.vi || 0;
    sum += r.lead || 0;
  });
  // 확인된 최초 날짜는 남기되 누락 시각이 필요한 시간 지표는 계산하지 않습니다.
  const completeAM = am != null && rows.every(r => r.am != null);
  const completeStart = start != null && rows.every(r => r.start != null || (r.am != null && r.am >= start));
  if (rows.some(r => r.vi == null && r.type === COMBINED_TYPE)) combined = null;
  if (rows.some(r => r.vi == null && r.type === TWO_P_TYPE)) only = null;
  const vi = combined == null || only == null ? null : combined + only;
  const lead = completeAM ? (done - am) / NL_HOUR : null;
  return { node, count: rows.length, workers: workers.size || null, days: days.size || null, vi, combined, only,
    am, start, done, lead, sum: completeAM ? sum : null, per: vi && lead != null ? lead * 60 / vi : null,
    pooled: vi && completeAM ? sum * 60 / vi : null,
    elapsed: completeStart ? nlDay_(done) - nlDay_(start) + 1 : null,
    before: done == null ? null : nlDay_(opening) - nlDay_(done) };
}

function nlDetailRow_(r) {
  const valid = r.done != null, lead = r.lead;
  return [r.node, nlSafe_(r.id), valid ? '포함' : '제외', valid && r.vi != null ? r.vi : '',
    r.workers.size || '', r.days.size || '', nlSerial_(r.am), nlSerial_(r.start), nlSerial_(r.done),
    r.start == null ? '' : nlDay_(r.done) - nlDay_(r.start) + 1,
    r.am == null || r.start == null ? '' : (r.start - r.am) / NL_HOUR,
    r.start == null ? '' : (r.done - r.start) / NL_HOUR, lead == null ? '' : lead, r.vi && lead != null ? lead * 60 / r.vi : '',
    r.type === COMBINED_TYPE ? '3P + 2P' : '2P Only', nlSafe_(r.brand), nlSafe_(r.requestor),
    nlSafe_(Array.from(r.workers.values()).sort().join(', ')), r.source, r.notes.join(' · ')];
}

function nlPrepare_(sheet, height, width) {
  const filter = sheet.getFilter();
  if (filter) filter.remove();
  if (sheet.getMaxColumns() < width) sheet.insertColumnsAfter(sheet.getMaxColumns(), width - sheet.getMaxColumns());
  if (sheet.getMaxRows() < height) sheet.insertRowsAfter(sheet.getMaxRows(), height - sheet.getMaxRows());
  sheet.setFrozenColumns(0);
  sheet.setFrozenRows(0);
  sheet.getRange(1, 1, Math.max(height, sheet.getLastRow()), Math.max(width, sheet.getLastColumn()))
    .breakApart().clear();
  sheet.setHiddenGridlines(true);
  sheet.setRowHeights(1, height, 32);
  return sheet.getRange(1, 1, height, width).setFontFamily('Arial').setFontSize(10)
    .setVerticalAlignment('middle').setHorizontalAlignment('center');
}

function nlDetail_(sheet, rows) {
  const titles = ['Node', 'Request ID', '집계 여부', '최종 VI', '작업자 수', '작업일 수', 'AM 요청', '최초 작업',
    '최종 완료', '소요일', '착수 대기(h)', '착수~완료(h)', '리드타임(h)', '분/VI', '요청 유형', '브랜드',
    '요청 AM', '작업자 명단', '요청 원본', '확인 사항'];
  const n = rows.length, w = titles.length;
  const area = nlPrepare_(sheet, n + 1, w);
  sheet.setTabColor('#3874bd');
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(2);
  sheet.setRowHeight(1, 43);
  sheet.setColumnWidths(1, w, 116);
  sheet.setColumnWidth(2, 156);
  sheet.setColumnWidths(7, 3, 172);
  sheet.setColumnWidth(16, 176);
  sheet.setColumnWidth(18, 280);
  sheet.setColumnWidth(20, 305);
  area.setValues([titles, ...rows]).setFontColor('#1e354e');
  sheet.getRange(1, 1, 1, w).setBackground('#16334d').setFontColor('#ffffff').setFontWeight('bold');
  if (!n) return;
  const data = sheet.getRange(2, 1, n, w);
  data.setBackgrounds(rows.map((r, i) => titles.map((_, j) =>
    r[2] === '제외' || (j === 19 && r[19]) ? '#ffecd5' : j === 3 ? '#def5ef' :
      j === 12 || j === 13 ? '#e2eeff' : i % 2 ? '#f2f6fa' : '#ffffff')));
  sheet.getRange(2, 4, n, 3).setNumberFormat('#,##0');
  sheet.getRange(2, 4, n, 1).setFontWeight('bold').setFontColor('#116754');
  sheet.getRange(2, 7, n, 3).setNumberFormat('yyyy-mm-dd hh:mm');
  sheet.getRange(2, 11, n, 4).setNumberFormat('#,##0.00');
  sheet.getRange(2, 16, n, 5).setHorizontalAlignment('left').setWrap(true);
  area.createFilter();
}

function nlOverview_(sheet, result) {
  const { total, nodes, opening } = result;
  const ink = '#0d1b2c', card = '#172b42', alt = '#132439', header = '#223b55';
  const white = '#f1f6fc', muted = '#b3c7dd', mint = '#79e3cc', amber = '#ffca84';
  const wait = '#d9a35d', active = '#3a8bef', ready = '#28b7a3';
  const integer = '#,##0', hours = '#,##0.00', date = 'mm/dd', empty = '—';
  const area = nlPrepare_(sheet, 30, 60);
  area.setBackground(ink).setFontColor(white);
  sheet.setTabColor(ready);
  sheet.setColumnWidths(1, 60, 19);
  sheet.setRowHeight(1, 52);
  sheet.setRowHeight(5, 48);
  [3, 6, 12, 18, 24, 30].forEach(y => sheet.setRowHeight(y, 12));
  [7, 13, 19, 25].forEach(y => sheet.setRowHeight(y, 40));
  function block(y, x, span, v, color, size, bold) {
    const cell = sheet.getRange(y, x, 1, span).merge().setValue(v == null ? empty : v);
    if (color) cell.setFontColor(color);
    if (size) cell.setFontSize(size);
    if (bold) cell.setFontWeight('bold');
    return cell;
  }
  function title(y, text, note) {
    block(y, 1, 20, text, white, 13, true).setHorizontalAlignment('left');
    block(y, 21, 40, note, muted).setHorizontalAlignment('right');
  }
  block(1, 1, 40, '신규 노드 오픈 리포트', white, 19, true).setHorizontalAlignment('left');
  block(1, 41, 20, 'OPEN    ' + NODE_LAUNCH_DATE.replace(/-/g, '.'), mint, 14, true).setBackground('#123e40');
  block(2, 1, 60, 'NC_CW     /     NC_IC     /     SAVE_NW        ·        오픈일 00시 이전 완료 요청 기준     (한국 시간)', muted)
    .setHorizontalAlignment('left');
  [
    ['최종 완료 VI', total.vi, integer], ['완료 요청', total.count, '#,##0"건"'],
    ['중복 제외 작업 인원', total.workers, '#,##0"명"'], ['마지막 완료', total.done == null ? null : nlSerial_(total.done), 'mm/dd hh:mm'],
  ].forEach(([label, value, format], i) => {
    const x = i * 15 + 1, bg = i === 0 ? '#134642' : i % 2 ? card : header;
    block(4, x, 15, label, i ? muted : '#a4eadd', 11).setBackground(bg);
    block(5, x, 15, value, i ? white : mint, 20, true).setBackground(bg).setNumberFormat(format);
  });

  // 각 표는 한 번에 쓰고 열 단위로 병합하여 큰 요청 목록에서도 호출 수가 일정합니다.
  function table(y, columns) {
    const values = Array.from({ length: 4 }, () => Array(60).fill(''));
    let x = 0;
    columns.forEach(([span, label, read]) => {
      values[0][x] = label;
      nodes.forEach((n, i) => { const value = read(n); values[i + 1][x] = value == null ? empty : value; });
      x += span;
    });
    if (x !== 60) throw Error('오버뷰 열 너비 설정을 확인하세요.');
    sheet.getRange(y, 1, 4, 60).setValues(values);
    sheet.getRange(y, 1, 1, 60).setBackground(header).setFontColor(muted).setFontWeight('bold');
    nodes.forEach((_, i) => sheet.getRange(y + i + 1, 1, 1, 60).setBackground(i % 2 ? alt : card));
    sheet.setRowHeights(y + 1, 3, 39);
    x = 1;
    columns.forEach(([span, , , format, highlight], i) => {
      sheet.getRange(y, x, 4, span).mergeAcross();
      const data = sheet.getRange(y + 1, x, 3, span);
      if (format) data.setNumberFormat(format);
      if (highlight || !i) data.setFontWeight('bold').setFontColor(highlight || white).setFontSize(11);
      x += span;
    });
  }

  const asDate = t => t == null ? null : nlSerial_(t);
  title(7, '01    노드별 완료 실적', '소요일은 최초 작업부터 완료까지 양 끝 날짜 포함    ·    작업일은 세션 종료일 중복 제외');
  table(8, [
    [6, '노드', n => n.node], [6, 'AM 최초 요청', n => asDate(n.am), date],
    [6, '최초 작업', n => asDate(n.start), date], [6, '최종 완료', n => asDate(n.done), date],
    [4, '소요일', n => n.elapsed, '0"일"'], [4, '작업일', n => n.days, '0"일"'],
    [4, '인원', n => n.workers, '0"명"'], [5, '완료 요청', n => n.count, integer],
    [6, '3P + 2P VI', n => n.combined, integer], [6, '2P Only VI', n => n.only, integer],
    [7, '최종 VI', n => n.vi, integer, mint],
  ]);
  title(13, '02    리드타임 비교', '총 시간은 최초 AM 요청부터 마지막 완료까지    ·    요청별 합계에는 병행한 시간도 각각 포함');
  table(14, [
    [6, '노드', n => n.node],
    [8, '착수 대기(h)', n => n.lead == null || n.elapsed == null ? null : (n.start - n.am) / NL_HOUR, hours],
    [8, '착수~완료(h)', n => n.elapsed == null ? null : (n.done - n.start) / NL_HOUR, hours],
    [8, '총 리드타임(h)', n => n.lead, hours, mint], [7, '1 VI당(분)', n => n.per, hours, mint],
    [9, '요청별 합계(h)', n => n.sum, hours], [7, '합산 분/VI', n => n.pooled, hours],
    [7, '완료 시점', n => n.before, '"D-"0', amber],
  ]);

  block(19, 1, 24, '03    오픈 준비 일정', white, 13, true).setHorizontalAlignment('left');
  block(19, 25, 11, '■  착수 대기', amber);
  block(19, 36, 12, '■  착수~완료', '#82baff');
  block(19, 48, 13, '■  완료 후 여유', mint);
  const origin = Math.min(opening - NL_DAY, ...nodes.map(n => n.am || n.start || n.done || opening));
  const slots = 42, scale = t => Math.round((t - origin) * slots / (opening - origin));
  block(20, 1, 9, '노드', muted);
  block(20, 10, 14, nlSerial_(origin), muted).setNumberFormat('mm/dd hh:mm').setHorizontalAlignment('left');
  block(20, 24, 14, nlSerial_((origin + opening) / 2), muted).setNumberFormat('mm/dd hh:mm');
  block(20, 38, 14, nlSerial_(opening), muted).setNumberFormat('mm/dd hh:mm').setHorizontalAlignment('right');
  block(20, 52, 9, '오픈 전 여유', muted);
  nodes.forEach((n, i) => {
    const y = 21 + i;
    block(y, 1, 9, n.node, white, 11, true);
    if (n.lead == null || n.elapsed == null) {
      block(y, 10, slots, n.count ? '요청일 또는 착수일 확인 필요' : '대상 요청 없음', muted).setBackground(card);
    } else {
      const a = Math.min(slots - 1, scale(n.am)), b = Math.min(slots - 1, scale(n.start));
      const c = Math.max(b + 1, scale(n.done));
      sheet.getRange(y, 10, 1, slots).setBackgrounds([Array.from({ length: slots }, (_, j) =>
        j < a ? card : j < b ? wait : j < c ? active : ready)]);
    }
    const minutes = n.done == null ? null : (opening - n.done) / 60000;
    const label = minutes == null ? null : minutes < 1 ? '1분 미만' : minutes < 60 ? Math.floor(minutes) + '분' : minutes / 60;
    block(y, 52, 9, label, mint, 11, true).setNumberFormat('#,##0.0" h"');
  });
  sheet.getRange(21, 10, 3, slots).setBorder(null, null, null, null, null, true, ink, SpreadsheetApp.BorderStyle.SOLID);

  title(25, '04    비교 요약', '작업자 수는 노드 내 중복 제외    ·    상단 인원은 세 노드 전체에서 중복 제외');
  const candidates = nodes.filter(n => n.vi > 0 && n.per != null);
  const metric = (key, best, digits, unit) => {
    const v = best(...candidates.map(n => n[key]));
    return candidates.filter(n => n[key] === v).map(n => n.node).join(' · ') + '   ' +
      v.toLocaleString('en-US', { minimumFractionDigits: digits, maximumFractionDigits: digits }) + unit;
  };
  const summary = candidates.length === nodes.length
    ? '최다 완료    ' + metric('vi', Math.max, 0, ' VI') + '          /          VI당 총 경과시간 최단    ' + metric('per', Math.min, 2, '분')
    : '세 노드의 완료 VI와 요청 시각이 모두 확인되면 최다 완료 노드와 VI당 경과시간이 가장 짧은 노드를 표시합니다.';
  block(26, 1, 60, summary, mint, 11, true).setBackground(card);
  block(27, 1, 60, '1 VI당(분) = 총 경과시간(분) ÷ 최종 VI     ·     합산 분/VI = 각 요청 리드타임 합계(분) ÷ 최종 VI     ·     대기와 휴일을 포함한 경과시간입니다.', muted);
  block(28, 1, 60, '최종 VI는 VALID 완료 태스크 기준    ·    최초 날짜와 인원은 확인된 기록 기준    ·    3P·2P 작업 기록이 누락되면 인원과 작업일이 적게 표시될 수 있습니다.', muted);
  block(29, 1, 60, 'Launch Details    /    완료일 미확인 제외 ' + result.excluded + '건    ·    보완 또는 확인할 요청 ' +
    result.flagged + '건    ·    갱신 ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') + ' KST',
    result.excluded || result.flagged ? amber : muted).setBackground(alt);
}
