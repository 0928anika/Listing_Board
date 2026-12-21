// 기존 NewNodeTracker.gs와 같은 프로젝트에 이 파일을 추가하고 refreshNodeLaunchReport 실행.
// 운영·백업 링크는 기존 NODE_TRACKER_LINKS를 사용합니다. 오픈 당일은 포함하지 않습니다.
const NODE_LAUNCH_DATE = '2026-12-14'; // 한국 시간
const NL_OVERVIEW = 'Launch Overview';
const NL_DETAIL = 'Launch Details';
const NL_DAILY = 'Launch Daily';
const NL_DAILY_TITLE = '일별 노드 작업량';
const NL_NODES = ['NC_CW', 'NC_IC', 'SAVE_NW'];
const NL_HOUR = 3600000, NL_DAY = 24 * NL_HOUR;
const NL_MINUTES_PER_DAY = 1440;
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
    nlCheck_(report, NL_DAILY, [NL_DAILY_TITLE]);
    const result = nlBuild_(trackerSources_(report.getId()), opening);
    const overview = report.getSheetByName(NL_OVERVIEW) || report.insertSheet(NL_OVERVIEW);
    const detail = report.getSheetByName(NL_DETAIL) || report.insertSheet(NL_DETAIL);
    const daily = report.getSheetByName(NL_DAILY) || report.insertSheet(NL_DAILY);
    nlDetail_(detail, result.detail);
    nlWriteDaily_(daily, result.daily);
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
// KST 날짜 일련번호 2가 월요일입니다. 완료일·오픈일은 여유 근무일에 포함하지 않습니다.
function nlWeekday_(day) { return (day + 5) % 7 < 5; }
function nlSlack_(done, opening) {
  if (done == null) return null;
  const begin = nlDay_(done) + 1, end = nlDay_(opening);
  const weeks = Math.floor(Math.max(0, end - begin) / 7);
  let days = weeks * 5;
  for (let d = begin + weeks * 7; d < end; d++) if (nlWeekday_(d)) days++;
  return days;
}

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
    const rows = sheet.getRange(start, 1, Math.min(2500, last - start + 1), width).getValues();
    const idCol = h['Request ID'];
    // 태스크의 Request ID도 표시값으로 읽으므로 숫자에 REQ-000 서식을 적용한 경우를 맞춥니다.
    const ids = rows.some(row => typeof row[idCol] === 'number')
      ? sheet.getRange(start, idCol + 1, rows.length, 1).getDisplayValues() : null;
    rows.forEach((row, i) => {
      const value = key => row[h[key]];
      if (archived && String(value('Source Spreadsheet ID')).trim() !== src.liveId) return;
      const id = String(ids ? ids[i][0] : row[idCol] || '').trim();
      if (id) visit(id, value);
    });
  }
}

// 빈 셀은 미확인, 숫자 0은 확인된 실적입니다. 오류나 음수는 완료 수로 쓰지 않습니다.
function nlCount_(value) {
  if (typeof value === 'string') {
    const s = value.trim();
    if (!/^(?:\d+|\d{1,3}(?:,\d{3})+)$/.test(s)) return null;
    value = Number(s.replace(/,/g, ''));
  }
  return Number.isSafeInteger(value) && value >= 0 ? value : null;
}

// 두 요청 유형 모두 2P가 마지막 단계입니다. 3P와 2P를 더하면 중복됩니다.
function nlRequestVI_(r, v, label) {
  const two = nlCount_(v('2P Completed VI')), three = nlCount_(v('3P Completed VI'));
  const total = nlCount_(v('Total VI')), completed = nlCount_(v('Completed VI'));
  const combined = r.type === COMBINED_TYPE;
  const conflict = combined && three != null && two != null && three < two;
  let count = two, field = '2P Completed VI';
  if (two == null || conflict) {
    count = completed;
    field = 'Completed VI';
  }
  // 완료 열이 없는 구형 DONE 사본만 Total VI로 보완합니다.
  const blank = key => v(key) == null || String(v(key)).trim() === '';
  if (count == null && blank('2P Completed VI') && blank('Completed VI') &&
      (!combined || three == null || three === total)) {
    count = total;
    field = 'Total VI';
  }
  if (count == null || (combined && three != null && count > three)) return;
  r.vi = count;
  r.viSource = label + ' / ' + field;
  if (field === 'Total VI') r.notes.push('완료 열 누락 · DONE 총량 사용');
  if (total != null && total !== count) r.notes.push('완료 VI와 Total VI 상이');
}

function nlBuild_(sources, opening) {
  const requests = new Map(), seen = new Set(), exceptions = [];
  sources.forEach(src => nlRead_(src, 'REQUESTS', ['Status', 'Node', 'Request Type', 'Completed At'], (id, v) => {
    if (seen.has(id)) {
      // 운영 요청의 VI가 비었을 때만 동일 완료 건의 백업 수치로 보완합니다.
      const prior = requests.get(id);
      if (prior && prior.vi == null && String(v('Status')).trim().toUpperCase() === 'DONE' &&
          String(v('Node')).trim().toUpperCase() === prior.node && String(v('Request Type')).trim() === prior.type &&
          nlTime_(v('Completed At')) === prior.done) nlRequestVI_(prior, v, src.label);
      return;
    }
    seen.add(id); // 운영본에서 재오픈된 요청을 이전 DONE 사본으로 대체하지 않습니다.
    const node = String(v('Node')).trim().toUpperCase(), type = String(v('Request Type')).trim();
    if (!NL_NODES.includes(node) || ![COMBINED_TYPE, TWO_P_TYPE].includes(type) ||
        String(v('Status')).trim().toUpperCase() !== 'DONE') return;
    const done = nlTime_(v('Completed At')), am = nlTime_(v('Requested At'));
    if (done >= opening || (done == null && am >= opening)) return;
    const r = { id, node, type, done, am, source: src.label, brand: v('Brand'), requestor: v('Requestor'),
      fallback: nlTime_(v('Started At')), start: null, vi: null, viSource: '', workers: new Map(),
      days: new Set(), notes: [], expected: v('Archive Status') === 'ARCHIVED'
        ? Number(String(v('Archived Task Rows') || 0).replace(/,/g, '')) : 0 };
    if (done == null) {
      r.notes.push('완료일 확인 필요');
      exceptions.push(r);
      return;
    }
    if (am == null || am > done) { r.am = null; r.notes.push('AM 요청일 확인 필요'); }
    nlRequestVI_(r, v, src.label);
    requests.set(id, r);
  }));
  // 백업으로 태스크가 이동했어도 요청 요약이 있으면 태스크 조회·행 수 검사를 생략합니다.
  const missing = new Map();
  requests.forEach(r => {
    if (r.vi != null) return;
    r.tasks = new Set();
    r.vi = 0;
    missing.set(r.id, r);
  });
  if (missing.size) sources.forEach(src => TRACKER_TASK_TABS.forEach(tab => nlTasks_(src, tab, missing)));
  missing.forEach(r => {
    if (r.tasks.size && r.tasks.size < r.expected) {
      throw Error(r.id + ' 백업 태스크 ' + r.expected + '건 중 ' + r.tasks.size + '건만 확인했습니다. 백업 링크를 확인하세요.');
    }
    if (r.tasks.size) r.viSource = '완료 태스크 직접 집계';
    else { r.vi = null; r.viSource = '미확인'; r.notes.push('요청 VI 및 태스크 미확인'); }
    r.tasks.clear();
  });
  const groups = requests.size ? nlSessions_(sources, requests, opening) : new Map();
  requests.forEach(r => {
    if (r.start == null && r.fallback != null && r.fallback <= r.done && (r.am == null || r.fallback >= r.am)) {
      r.start = r.fallback;
      r.notes.push('요청 시작 시각 사용');
    }
    if (r.start == null) r.notes.push('착수일 미확인');
    if (!r.workers.size) r.notes.push('작업자 미확인');
    if (!r.days.size) r.notes.push('세션 작업일 미확인');
    r.lead = r.am == null ? null : (r.done - r.am) / NL_DAY;
  });
  const rows = Array.from(requests.values()).sort((a, b) => NL_NODES.indexOf(a.node) - NL_NODES.indexOf(b.node)
    || a.done - b.done || a.id.localeCompare(b.id));
  const nodes = NL_NODES.map(node => nlSummary_(node, rows.filter(r => r.node === node), opening));
  return { opening, nodes, total: nlSummary_('전체', rows, opening), daily: nlDaily_(groups, rows, opening),
    excluded: exceptions.length,
    flagged: rows.filter(r => r.notes.length).length, detail: rows.concat(exceptions).map(r => nlDetailRow_(r, opening)) };
}

// 요청에 쓸 수 있는 수치가 없을 때만 기존 PI·VI 집계와 동일한 완료 태스크를 한 번씩 셉니다.
function nlTasks_(src, tab, requests) {
  const two = tab === '2P_TASKS';
  const fields = ['Request ID', 'VI Status', '2P Completed'];
  if (!two) fields.push('3P Completed');
  const source = src.prefix && !src.tabs.has(src.prefix + tab) ? { ...src, prefix: '' } : src;
  trackerRead_(source, tab, fields, (row, h, id, label, line) => {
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

function nlDelta_(v) {
  const delta = v('Completed VI Delta');
  const raw = typeof delta === 'string' ? delta.trim() : delta;
  if (Number.isSafeInteger(raw)) return raw;
  if (typeof raw === 'string' && /^-?(?:\d+|\d{1,3}(?:,\d{3})+)$/.test(raw)) {
    const number = Number(raw.replace(/,/g, ''));
    if (Number.isSafeInteger(number)) return number;
  }
  const start = nlCount_(v('Start Completed VI')), end = nlCount_(v('End Completed VI'));
  return start != null && end != null ? end - start : null;
}

function nlSessions_(sources, requests, opening) {
  const seen = new Set(), groups = new Map();
  [false, true].forEach(long => sources.forEach(src => {
    const tab = long ? 'LONG_TERM_SESSIONS' : 'WORK_SESSIONS';
    const occurrences = new Map();
    nlRead_(src, tab, ['Worker', 'Stage', 'Status', long ? 'Work Date' : 'Ended At'], (id, v) => {
      const r = requests.get(id);
      if (!r) return;
      const status = String(v('Status')).trim().toUpperCase(), stage = String(v('Stage')).trim().toUpperCase();
      if (long && status !== 'COMMITTED') return;
      let session = String(v(long ? 'Aggregate ID' : 'Session ID') || '').trim();
      const name = String(v('Worker') || '').trim(), worker = name.toLowerCase();
      const start = nlTime_(v(long ? 'First Started At' : 'Started At'));
      const recordedEnd = nlTime_(v(long ? 'Last Ended At' : 'Ended At'));
      const end = recordedEnd == null && long ? nlTime_(v('Work Date')) : recordedEnd;
      const delta = nlDelta_(v);
      if (!session) {
        // ID 없는 구형 세션도 사본 간에는 중복을 제거하고 한 파일 속 동일 행은 보존합니다.
        const signature = JSON.stringify([id, worker, stage, start, end, delta]);
        occurrences.set(signature, (occurrences.get(signature) || 0) + 1);
        session = signature + '/' + occurrences.get(signature);
      }
      const key = JSON.stringify([tab, id, session]);
      if (seen.has(key)) return;
      seen.add(key);
      if (!['3P', '2P'].includes(stage) || ['ACTIVE', 'CANCELLED', 'CANCELED'].includes(status)) return;
      if (end == null || end >= opening || nlDay_(end) > nlDay_(r.done) ||
          (r.am != null && nlDay_(end) < nlDay_(r.am))) return;
      const day = nlDay_(end), group = JSON.stringify([id, worker, stage, day]);
      if (!groups.has(group)) groups.set(group, { node: r.node, stage, day });
      const g = groups.get(group), kind = long ? 'summary' : 'raw';
      const part = g[kind] || (g[kind] = { vi: 0, count: 0, missing: 0 });
      part.count += long ? nlCount_(v('Session Count')) || 1 : 1;
      if (delta == null) part.missing++;
      else part.vi += delta;
      if (long && g.raw) return;
      if (worker && !r.workers.has(worker)) r.workers.set(worker, name);
      if (!worker && !r.notes.includes('일부 작업자 누락')) r.notes.push('일부 작업자 누락');
      r.days.add(nlDay_(end));
      if (start != null && start <= r.done && (recordedEnd == null ? nlDay_(start) <= nlDay_(end) : start <= end) &&
          (r.am == null || start >= r.am) &&
          (r.start == null || start < r.start)) r.start = start;
    });
  }));
  return groups;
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
  const knownVI = combined + only, missingVI = rows.filter(r => r.vi == null).length;
  if (rows.some(r => r.vi == null && r.type === COMBINED_TYPE)) combined = null;
  if (rows.some(r => r.vi == null && r.type === TWO_P_TYPE)) only = null;
  const vi = combined == null || only == null ? null : combined + only;
  const lead = completeAM ? (done - am) / NL_DAY : null;
  return { node, count: rows.length, workers: workers.size || null, days: days.size || null, vi, combined, only, knownVI, missingVI,
    am, start, done, lead, sum: completeAM ? sum : null, per: vi && lead != null ? lead * NL_MINUTES_PER_DAY / vi : null,
    pooled: vi && completeAM ? sum * NL_MINUTES_PER_DAY / vi : null,
    elapsed: completeStart ? nlDay_(done) - nlDay_(start) + 1 : null,
    slack: nlSlack_(done, opening) };
}

function nlDetailRow_(r, opening) {
  const valid = r.done != null, lead = r.lead;
  return [r.node, nlSafe_(r.id), valid ? '포함' : '제외', valid && r.vi != null ? r.vi : '',
    r.workers.size || '', r.days.size || '', nlSerial_(r.am), nlSerial_(r.start), nlSerial_(r.done),
    r.start == null ? '' : nlDay_(r.done) - nlDay_(r.start) + 1,
    r.am == null || r.start == null ? '' : (r.start - r.am) / NL_DAY,
    r.start == null ? '' : (r.done - r.start) / NL_DAY, lead == null ? '' : lead,
    r.vi && lead != null ? lead * NL_MINUTES_PER_DAY / r.vi : '',
    r.type === COMBINED_TYPE ? '3P + 2P' : '2P Only', nlSafe_(r.brand), nlSafe_(r.requestor),
    nlSafe_(Array.from(r.workers.values()).sort().join(', ')), r.source, r.notes.join(' · '), r.viSource,
    valid ? nlSlack_(r.done, opening) : ''];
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
    '최종 완료', '작업 리드타임(일)', '착수 대기(일)', '착수~완료(일)', '총 리드타임(일)', '분/VI', '요청 유형', '브랜드',
    '요청 AM', '작업자 명단', '요청 원본', '확인 사항', 'VI 출처', '여유 근무일'];
  const n = rows.length, w = titles.length;
  const area = nlPrepare_(sheet, n + 1, w);
  sheet.setTabColor('#3874bd');
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(2);
  sheet.setRowHeight(1, 43);
  sheet.setColumnWidths(1, w, 116);
  sheet.setColumnWidth(2, 156);
  sheet.setColumnWidths(7, 3, 172);
  sheet.setColumnWidths(10, 4, 148);
  sheet.setColumnWidth(16, 176);
  sheet.setColumnWidth(18, 280);
  sheet.setColumnWidth(20, 305);
  sheet.setColumnWidth(21, 235);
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
  sheet.getRange(2, 16, n, 6).setHorizontalAlignment('left').setWrap(true);
  sheet.getRange(2, 22, n, 1).setNumberFormat('0"일"');
  area.createFilter();
}


// 일별 작업량은 종료일별 3P와 2P 순증입니다. 요청의 최종 VI를 날짜에 나눠 넣지 않습니다.
function nlVolume_() {
  return { vi: 0, p3: 0, p2: 0, unknown3: false, unknown2: false, known: 0, missing: 0, days: 0 };
}

function nlMix_(cells) {
  const total = cells.reduce((sum, c) => sum + c.vi, 0);
  const known = cells.some(c => c.known), partial = cells.some(c => c.missing);
  // 음수 정정은 순증에 유지합니다. 100% 막대로 표현할 수 없는 구성은 비워 둡니다.
  const comparable = total > 0 && cells.every(c => c.vi >= 0);
  return { cells, total, known, partial, comparable,
    shares: cells.map(c => comparable && (c.known || !c.missing) ? c.vi / total : null) };
}

function nlCombine_(days) {
  const cells = NL_NODES.map(nlVolume_);
  days.forEach(d => d.cells.forEach((c, i) => {
    const s = cells[i];
    s.vi += c.vi;
    s.p3 += c.p3;
    s.p2 += c.p2;
    s.unknown3 = s.unknown3 || c.unknown3;
    s.unknown2 = s.unknown2 || c.unknown2;
    s.known += c.known;
    s.missing += c.missing;
    if (c.known || c.missing) s.days++;
  }));
  return nlMix_(cells);
}

function nlDaily_(groups, requests, opening) {
  const byDay = new Map(), end = nlDay_(opening);
  let first = end, missing = 0, peak = 0;
  groups.forEach(g => {
    // 원본과 확정 장기 집계를 더하지 않습니다. 원본이 일부만 남았을 때는 온전한 합계를 사용합니다.
    let s = g.raw || g.summary;
    if (g.raw && g.summary && !g.summary.missing && g.summary.count >= g.raw.count &&
        (g.summary.count > g.raw.count || g.raw.missing)) s = g.summary;
    first = Math.min(first, g.day);
    if (!byDay.has(g.day)) byDay.set(g.day, NL_NODES.map(nlVolume_));
    const c = byDay.get(g.day)[NL_NODES.indexOf(g.node)];
    c.vi += s.vi;
    c[g.stage === '3P' ? 'p3' : 'p2'] += s.vi;
    if (s === g.raw ? s.count > s.missing : !s.missing) c.known++;
    if (s.missing || (s === g.raw && g.summary && g.summary.count > s.count)) {
      c[g.stage === '3P' ? 'unknown3' : 'unknown2'] = true;
      c.missing++;
      missing++;
    }
  });
  const days = [], weeks = [], peaks = NL_NODES.map(() => null);
  let week;
  for (let day = first; day < end; day++) {
    const mix = nlMix_(byDay.get(day) || NL_NODES.map(nlVolume_));
    mix.day = day;
    days.push(mix);
    const weekday = (day + 5) % 7;
    if (!week || !weekday) {
      week = { monday: day - weekday, dates: Array(7).fill(null) };
      weeks.push(week);
    }
    week.dates[weekday] = mix;
    mix.cells.forEach((c, i) => {
      if (c.vi > 0 && (!peaks[i] || c.vi > peaks[i].vi)) peaks[i] = { day, vi: c.vi };
      peak = Math.max(peak, c.vi);
    });
  }
  weeks.forEach(w => { w.sum = nlCombine_(w.dates.filter(Boolean)); });
  const lastFive = days.filter(d => nlWeekday_(d.day)).slice(-5);
  return { days, weeks, peaks, peak, total: nlCombine_(days), recent: nlCombine_(lastFive),
    missing, untracked: requests.filter(r => !r.days.size).length };
}

const NL_COLORS = ['#377dd3', '#8964ce', '#109683'];
const NL_WEEK = ['월', '화', '수', '목', '금', '토', '일'];
function nlDateLabel_(day) {
  return new Date((day - 25569) * NL_DAY).toISOString().slice(5, 10).replace('-', '/');
}
function nlAmount_(c) { return c.known ? c.vi : c.missing ? '?' : '—'; }
function nlShare_(v) { return v == null ? '—' : v; }
function nlCoverage_(daily) {
  if (!daily.days.length) return '종료된 3P·2P 세션을 찾지 못했습니다. 운영본과 백업본의 WORK_SESSIONS, LONG_TERM_SESSIONS를 확인하세요.';
  const parts = ['세션 없는 요청 ' + daily.untracked + '건', 'VI 기록 누락 ' + daily.missing + '건'];
  return parts.join('   ·   ') + '     /     확인된 순증 기준    ·    — 기록 없음    ·    0 순증 없음    ·    ? VI 미확인    ·    음수는 정정';
}

// 일자별 세 노드 실적과 100% 구성 막대. 입력 건수와 관계없이 행 단위 API 호출 없이 씁니다.
function nlWriteDaily_(sheet, daily) {
  const slots = 30, width = 9 + slots, height = 9 + daily.days.length;
  const ink = '#0d1b2c', light = '#eff6ff', muted = '#b8cce0', title = '#1c354f';
  const area = nlPrepare_(sheet, height, width);
  area.setBackground(ink).setFontColor(light);
  sheet.setTabColor('#8964ce');
  [117, 54, 112, 103, 88, 103, 88, 103, 88].forEach((w, i) => sheet.setColumnWidth(i + 1, w));
  sheet.setColumnWidths(10, slots, 10);
  sheet.setRowHeight(1, 48);
  sheet.setRowHeights(4, 3, 36);
  sheet.setRowHeight(9, 41);
  sheet.setFrozenRows(9);
  function block(y, x, span, text, color, size, bold) {
    const c = sheet.getRange(y, x, 1, span).merge().setValue(text).setFontColor(color).setFontSize(size);
    if (bold) c.setFontWeight('bold');
    return c;
  }
  const { days, total, recent, peaks } = daily;
  block(1, 1, 9, NL_DAILY_TITLE, light, 18, true).setHorizontalAlignment('left');
  const range = days.length ? nlDateLabel_(days[0].day) + '  –  ' + nlDateLabel_(days[days.length - 1].day) : '세션 기록 없음';
  block(1, 10, slots, range + '    /    KST', '#84e9d4', 12, true);
  block(2, 1, width, '세션 종료일별 3P + 2P 순증 VI    ·    같은 상품의 두 단계는 각각 집계    ·    일별 비중은 당일 세 노드 합계, 전체 비중은 기간 합계 기준', muted, 10);
  sheet.getRange(3, 1, 1, width).setBackground(title).setFontWeight('bold');
  block(3, 1, 2, '노드', light, 10);
  sheet.getRange(3, 3, 1, 7).setValues([['3P VI', '2P VI', '작업 VI', '전체 비중', '작업일', '최다 작업일', '최다 VI']]);
  block(3, 10, slots, '오픈 직전 평일 5일  ·  VI / 노드 내 비중', light, 10);
  total.cells.forEach((c, i) => {
    const y = 4 + i, tail = recent.cells[i];
    block(y, 1, 2, NL_NODES[i], '#ffffff', 11, true).setBackground(NL_COLORS[i]);
    sheet.getRange(y, 3, 1, 7).setValues([[c.unknown3 ? '?' : c.known ? c.p3 : '—', c.unknown2 ? '?' : c.known ? c.p2 : '—', nlAmount_(c),
      nlShare_(total.shares[i]), c.days, peaks[i] ? peaks[i].day : '—', peaks[i] ? peaks[i].vi : '—']])
      .setBackground(i % 2 ? '#132439' : '#172b42');
    const pct = c.vi > 0 && tail.vi >= 0 && tail.vi <= c.vi && (!tail.missing || tail.known)
      ? (tail.vi * 100 / c.vi).toFixed(1) + '%' : '—';
    const tailLabel = !c.known || (tail.missing && !tail.known) ? '—' : tail.vi.toLocaleString('en-US') + ' VI';
    block(y, 10, slots, tailLabel + '    /    ' + pct, light, 11, true).setBackground('#213752');
  });
  sheet.getRange(4, 3, 3, 3).setNumberFormat('#,##0');
  sheet.getRange(4, 5, 3, 2).setFontWeight('bold').setFontColor('#91ead9');
  sheet.getRange(4, 6, 3, 1).setNumberFormat('0.0%');
  sheet.getRange(4, 7, 3, 1).setNumberFormat('0"일"');
  sheet.getRange(4, 8, 3, 1).setNumberFormat('mm/dd');
  sheet.getRange(4, 9, 3, 1).setNumberFormat('#,##0');
  block(7, 1, width, nlCoverage_(daily), daily.missing || daily.untracked ? '#ffd092' : muted, 10);
  sheet.getRange(8, 1, 1, width).setBackground(title).setFontWeight('bold');
  sheet.getRange(8, 1, 1, 9).setValues([['날짜', '요일', '작업 VI', 'NC_CW', '비중', 'NC_IC', '비중', 'SAVE_NW', '비중']]);
  NL_COLORS.forEach((color, i) => sheet.getRange(8, 4 + i * 2, 1, 2).setBackground(color).setFontColor('#ffffff'));
  block(8, 10, slots, '세 노드 작업 비중  ·  100%', light, 10);
  const values = [], colors = [];
  [total, ...days].forEach((mix, i) => {
    const row = [i ? mix.day : '전체 기간', i ? NL_WEEK[(mix.day + 5) % 7] : '',
      mix.known ? mix.total : mix.partial ? '?' : '—'];
    mix.cells.forEach((c, j) => row.push(nlAmount_(c), nlShare_(mix.shares[j])));
    const bg = !i ? '#244561' : !nlWeekday_(mix.day) ? '#2b2d40' : i % 2 ? '#132439' : '#192e45';
    const fill = Array(9).fill(bg);
    if (mix.partial) fill[2] = '#704428';
    const ends = mix.comparable ? [mix.cells[0].vi / mix.total, (mix.cells[0].vi + mix.cells[1].vi) / mix.total] : [];
    for (let j = 0; j < slots; j++) {
      const point = (j + 0.5) / slots;
      fill.push(mix.comparable ? NL_COLORS[point < ends[0] ? 0 : point < ends[1] ? 1 : 2] : '#101e2f');
    }
    values.push(row);
    colors.push(fill);
  });
  sheet.getRange(9, 1, values.length, 9).setValues(values);
  sheet.getRange(9, 1, values.length, width).setBackgrounds(colors)
    .setBorder(null, null, null, null, null, true, ink, SpreadsheetApp.BorderStyle.SOLID);
  sheet.getRange(9, 1, 1, 9).setFontWeight('bold').setFontSize(11);
  if (days.length) sheet.getRange(10, 1, days.length, 1).setNumberFormat('mm/dd');
  sheet.getRange(9, 3, values.length, 7).setNumberFormat('#,##0');
  sheet.getRange(9, 3, values.length, 1).setFontWeight('bold');
  ['#9bcaff', '#d9bdff', '#85ebd5'].forEach((color, i) =>
    sheet.getRange(9, 5 + i * 2, values.length, 1).setNumberFormat('0.0%').setFontColor(color));
}


// 월~일 달력은 세 노드에 공통인 VI 색상 척도를 사용합니다. 미기록과 0을 구분합니다.
function nlCalendar_(sheet, daily) {
  const ink = '#0d1b2c', faded = '#142437', header = '#243c56';
  const palettes = [
    ['#203c5b', '#28558a', '#306cb0', NL_COLORS[0]],
    ['#342f55', '#4c417a', '#644d9a', NL_COLORS[1]],
    ['#123c41', '#105456', '#127572', NL_COLORS[2]],
  ];
  sheet.setRowHeight(31, 44);
  sheet.getRange(31, 1, 1, 20).merge().setValue('05    날짜별 실제 작업량').setHorizontalAlignment('left')
    .setFontWeight('bold').setFontSize(13);
  sheet.getRange(31, 21, 1, 40).merge().setHorizontalAlignment('right').setFontColor('#bfcee0')
    .setValue('3P + 2P 세션 순증 VI   ·   밝은 색일수록 물량이 많음   ·   일별 비중은 Launch Daily에서 확인');
  sheet.getRange(32, 1, 1, 60).merge().setValue(nlCoverage_(daily))
    .setFontColor(daily.missing || daily.untracked ? '#ffd092' : '#b3c7dd');
  if (!daily.weeks.length) return;
  const values = [], colors = [];
  function write(items, fills) {
    const row = Array(60).fill(''), bg = [];
    items.forEach((item, j) => {
      row[bg.length] = item;
      bg.push(...Array(j === 0 ? 7 : j === 9 ? 5 : 6).fill(fills[j]));
    });
    values.push(row);
    colors.push(bg);
  }
  daily.weeks.forEach(w => {
    const dates = w.dates.map((d, j) => d ? nlDateLabel_(d.day) + ' ' + NL_WEEK[j] : '');
    write(['노드', ...dates, '주간 VI', '주 비중'],
      [header, header, header, header, header, header, '#443a4c', '#443a4c', header, header]);
    NL_NODES.forEach((node, i) => {
      const row = [node], bg = [palettes[i][1]];
      w.dates.forEach(d => {
        const c = d && d.cells[i];
        row.push(c ? nlAmount_(c) : '');
        if (!c) bg.push(ink);
        else if (c.missing || c.vi < 0) bg.push('#704428');
        else if (!c.known || !c.vi) bg.push(faded);
        else bg.push(palettes[i][Math.min(3, Math.floor(4 * Math.sqrt(c.vi / daily.peak)))]);
      });
      row.push(nlAmount_(w.sum.cells[i]), nlShare_(w.sum.shares[i]));
      bg.push('#1c344e', '#1c344e');
      write(row, bg);
    });
  });
  const body = sheet.getRange(33, 1, values.length, 60);
  body.setValues(values).setBackgrounds(colors).setNumberFormat('#,##0');
  let x = 1;
  [7, 6, 6, 6, 6, 6, 6, 6, 6, 5].forEach(span => {
    sheet.getRange(33, x, values.length, span).mergeAcross();
    x += span;
  });
  sheet.getRange(33, 1, values.length, 7).setFontWeight('bold');
  sheet.getRange(33, 50, values.length, 11).setFontWeight('bold');
  sheet.getRange(33, 56, values.length, 5).setNumberFormat('0.0%');
  body.setBorder(null, null, null, null, true, true, ink, SpreadsheetApp.BorderStyle.SOLID);
}

function nlOverview_(sheet, result) {
  const { total, nodes, opening } = result;
  const ink = '#0d1b2c', card = '#172b42', alt = '#132439', header = '#223b55';
  const white = '#f1f6fc', muted = '#b3c7dd', mint = '#79e3cc', amber = '#ffca84';
  const wait = '#d9a35d', active = '#3a8bef', ready = '#28b7a3', idle = '#2a4059';
  const integer = '#,##0', decimal = '#,##0.00', date = 'mm/dd', empty = '—';
  const area = nlPrepare_(sheet, 32 + 4 * result.daily.weeks.length, 60);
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
  const showVI = n => !n.missingVI ? n.vi : n.missingVI === n.count ? '미확인' :
    n.knownVI.toLocaleString('en-US') + ' 이상';
  [
    [total.missingVI ? '확인된 VI · 미확인 요청 ' + total.missingVI + '건' : '최종 완료 VI', showVI(total), integer],
    ['완료 요청', total.count, '#,##0"건"'],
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
  title(7, '01    노드별 완료 실적', '작업 리드타임은 최초 작업일과 완료일을 포함한 일수    ·    작업일은 세션 종료일 중복 제외');
  table(8, [
    [6, '노드', n => n.node], [6, 'AM 최초 요청', n => asDate(n.am), date],
    [6, '최초 작업', n => asDate(n.start), date], [6, '최종 완료', n => asDate(n.done), date],
    [6, '작업 리드타임', n => n.elapsed, '0"일"'], [4, '작업일', n => n.days, '0"일"'],
    [4, '인원', n => n.workers, '0"명"'], [5, '완료 요청', n => n.count, integer],
    [5, '3P + 2P VI', n => n.combined, integer], [5, '2P Only VI', n => n.only, integer],
    [7, '최종 VI', showVI, integer, mint],
  ]);
  title(13, '02    리드타임 비교', '총 리드타임은 최초 AM 요청부터 최종 완료까지의 경과일    ·    24시간을 1일로 환산');
  table(14, [
    [6, '노드', n => n.node],
    [8, '착수 대기(일)', n => n.lead == null || n.elapsed == null ? null : (n.start - n.am) / NL_DAY, decimal],
    [8, '착수~완료(일)', n => n.elapsed == null ? null : (n.done - n.start) / NL_DAY, decimal],
    [8, '총 리드타임(일)', n => n.lead, decimal, mint], [7, '1 VI당(분)', n => n.per, decimal, mint],
    [9, '요청별 합계(일)', n => n.sum, decimal], [7, '합산 분/VI', n => n.pooled, decimal],
    [7, '완료 일시', n => asDate(n.done), 'mm/dd hh:mm', amber],
  ]);

  block(19, 1, 18, '03    오픈 준비 일정   ·   평일', white, 13, true).setHorizontalAlignment('left');
  block(19, 19, 9, '■  착수 대기', amber);
  block(19, 28, 10, '■  세션 기록', '#82baff');
  block(19, 38, 10, '□  기록 없음', muted);
  block(19, 48, 13, '■  완료 후 여유', mint);
  const origin = Math.min(...nodes.map(n => n.am || n.start || n.done || opening));
  const slots = 42, dates = [];
  for (let d = nlDay_(origin); d < nlDay_(opening); d++) if (nlWeekday_(d)) dates.push(d);
  const activity = new Map(result.daily.days.map(d => [d.day, d.cells]));
  block(20, 1, 9, '노드', muted);
  block(20, 10, 14, dates[0] || '', muted).setNumberFormat(date).setHorizontalAlignment('left');
  block(20, 24, 14, dates.length > 2 ? dates[Math.floor(dates.length / 2)] : '', muted).setNumberFormat(date);
  block(20, 38, 14, dates.length > 1 ? dates[dates.length - 1] : '', muted).setNumberFormat(date).setHorizontalAlignment('right');
  block(20, 52, 9, '여유 근무일', muted);
  nodes.forEach((n, i) => {
    const y = 21 + i;
    block(y, 1, 9, n.node, white, 11, true);
    if (n.lead == null || n.elapsed == null || !dates.length) {
      const message = !n.count ? '대상 요청 없음' : !dates.length ? '기간 내 평일 없음' : '요청일 또는 착수일 확인 필요';
      block(y, 10, slots, message, muted).setBackground(card);
    } else {
      const first = nlDay_(n.am), started = nlDay_(n.start), last = nlDay_(n.done);
      sheet.getRange(y, 10, 1, slots).setBackgrounds([Array.from({ length: slots }, (_, j) => {
        const day = dates[Math.floor((j + 0.5) * dates.length / slots)];
        if (day < first) return card;
        if (day < started) return wait;
        if (day > last) return ready;
        const c = activity.has(day) && activity.get(day)[i];
        return c && (c.known || c.missing) ? active : idle;
      })]);
    }
    block(y, 52, 9, n.slack, n.slack === 0 ? amber : mint, 11, true).setNumberFormat('0"일"');
  });
  sheet.getRange(21, 10, 3, slots).setBorder(null, null, null, null, null, true, ink, SpreadsheetApp.BorderStyle.SOLID);

  title(25, '04    비교 요약', '여유 근무일은 완료 다음 날부터 오픈 전날까지의 월~금만 집계    ·    완료 당일과 주말 제외');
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
  block(28, 1, 60, '최종 VI는 REQUESTS의 2P 완료 수 우선    ·    출처는 Launch Details의 VI 출처 열에서 확인    ·    세션 누락 시 작업 인원과 작업일이 적게 표시될 수 있습니다.', muted);
  block(29, 1, 60, 'Launch Details    /    완료일 미확인 제외 ' + result.excluded + '건    ·    보완 또는 확인할 요청 ' +
    result.flagged + '건    ·    갱신 ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') + ' KST',
    result.excluded || result.flagged ? amber : muted).setBackground(alt);
  nlCalendar_(sheet, result.daily);
}
