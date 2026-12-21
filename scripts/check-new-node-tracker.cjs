const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

const liveId = 'live-listing-spreadsheet', newId = 'new-archive-spreadsheet', oldId = 'old-archive-spreadsheet';
const combined = '3P Listing 후 2P Lite 전환', twoP = '2P Lite 전환';
const requests = ['Request ID', 'Node', 'Request Type', 'Status', 'Archive Status', 'Archived Task Rows'];
const threeFields = ['Request ID', 'Internal Task ID', '품번', '3P Completed', '2P Completed', 'VI Status'];
const twoFields = ['Request ID', 'Internal Task ID', '업체상품ID', '2P Completed', 'VI Status'];
const meta = ['Archive Key', 'Source Spreadsheet ID'];
const book = (...sheets) => ({ getSheets: () => sheets });
function sheet(name, headers, data) {
  return {
    data, getName: () => name, getLastRow: () => data.length + 1, getLastColumn: () => headers.length,
    getDataRange() { return this.getRange(1, 1, data.length + 1, headers.length); },
    getRange(row, col, height, width) {
      assert.ok(row >= 1 && height > 0 && row + height <= data.length + 2);
      const getValues = () => Array.from({ length: height }, (_, i) => {
        const cells = row + i === 1 ? headers : data[row + i - 2];
        return Array.from({ length: width }, (_, j) => cells[col + j - 1] ?? '');
      });
      return { getValues, getDisplayValues: () => getValues().map(r => r.map(String)) };
    },
  };
}
function archive(name, headers, rows) {
  return sheet('ARCHIVE_' + name, meta.concat(headers), rows.map(row =>
    [name + '|' + row[0] + '|' + row[1], liveId].concat(row)));
}
const valid = (req, task, pi) => [req, task, pi, true, true, 'VALID'];
const statuses = ['ONGOING', 'ONHOLD', 'ON HOLD', 'TODO', 'TO DO', 'DROP'];
const liveReq = sheet('REQUESTS', requests, [
  ['C', 'NC_CW', combined, 'DONE', 'ARCHIVED', 8], ['C2', 'NC_CW', combined, 'DONE'],
  ['P', 'NC_CW', twoP, 'DONE'], ['I', 'NC_IC', combined, 'DONE'],
  ['other', 'OTHER', combined, 'DONE'], ['3only', 'NC_CW', '3P Listing', 'DONE'],
  ...statuses.map(s => [s, 'NC_CW', combined, s]),
]);
const live = book(liveReq, sheet('3P_TASKS', threeFields, [
  valid('C', 'c1', '001'), ['C', 'invalid', 'x', true, true, 'INVALID'],
  ['C', 'unfinished', 'y', false, true, 'VALID'], ['C', 'no2p', 'y', true, false, 'VALID'],
  ['C', 'blankStatus', 'z', true, true, ''], valid('C2', 'c2a', '001'),
  valid('I', 'ic', '001'), valid('other', 'other1', 'x'), valid('3only', '3only1', 'x'),
  ...statuses.map(s => valid(s, 't', 'x')),
]), sheet('2P_TASKS', twoFields, [['P', 'p1', '00042', true, 'VALID']]));
const newTasks = archive('3P_TASKS', threeFields, [
  valid('C', 'c1', '001'), valid('C', 'invalid', 'x'), valid('C', 'unfinished', 'y'),
  valid('C', 'c2', '001'), valid('C', 'c3', '1'), valid('C', 'c4', ''),
  ['C2', 'new-invalid', 'old', true, true, 'INVALID'], valid('ONGOING', 'reopened', 'x'),
]);
newTasks.data[0][meta.length + threeFields.indexOf('Internal Task ID')] = ''; // Archive Key still identifies c1.
const newer = book(archive('REQUESTS', requests, [['ONGOING', 'NC_CW', combined, 'DONE']]),
  newTasks, archive('2P_TASKS', twoFields, [
    ['P', 'p2', '00042', 'TRUE', 'VALID'], ['P', 'p3', '42', true, 'VALID'],
    ['P', 'p4', 'unused', true, 'INVALID'], ['P', 'p5', 'unused', false, 'VALID'],
  ]));
const oldTasks = archive('CRAWL_3P_TASKS', threeFields, [valid('B', 'crawl1', '001')]);
const older = book(archive('REQUESTS', requests, [['B', 'SAVE_NW', combined, 'DONE']]),
  archive('3P_TASKS', threeFields, [valid('C', 'c3', '1'), valid('C2', 'new-invalid', 'old')]),
  oldTasks, archive('2P_TASKS', twoFields, [['P', 'p3', '42', true, 'VALID']]));
oldTasks.data.push(['foreign', 'different-source', ...valid('B', 'foreign', 'foreign')]);
// Cross the ID scan page boundary without reading unrelated task details.
oldTasks.data.unshift(...Array(25001).fill(['other', liveId, ...valid('ignored', 'task', 'irrelevant')]));
const books = new Map([[liveId, live], [newId, newer], [oldId, older]]);
function workbook(initialNames) {
  const tabs = [];
  let active, nextId = 0;
  function insertSheet(name, index = tabs.length) {
    let columns = 26, rowCount = 1000;
    const id = ++nextId;
    const tab = {
      name, grid: [], merges: [], colors: [], getName: () => tab.name,
      getSheetId: () => id, getIndex: () => 1 + tabs.indexOf(tab),
      setName(n) { tab.name = n; return tab; }, getMaxColumns: () => columns, getMaxRows: () => rowCount,
      insertRowsAfter(at, n) { assert.equal(at, rowCount); rowCount += n; },
      getLastColumn: () => tab.grid.reduce((max, r) => Math.max(max, r.length), 0),
      setFrozenColumns(n) { tab.frozen = n; }, setTabColor() {}, getFilter: () => tab.filter,
      insertColumnsAfter(at, n) { assert.equal(at, columns); columns += n; },
      getLastRow: () => tab.grid.length, getCharts: () => [], getImages: () => [], getDrawings: () => [],
      setFrozenRows() {}, setHiddenGridlines() {}, setRowHeights() {}, setRowHeight() {},
      setColumnWidth() {}, setColumnWidths() {},
      getRange(row, col, h = 1, w = 1) {
        assert.ok(row >= 1 && col >= 1 && h > 0 && w > 0 && col + w - 1 <= columns && row + h - 1 <= rowCount);
        const range = {
          getValues: () => Array.from({ length: h }, (_, i) =>
            Array.from({ length: w }, (_, j) => tab.grid[row - 1 + i]?.[col - 1 + j] ?? '')),
          setRichTextValue(v) { tab.link = v.url; return range.setValue(v.text); },
          createFilter() {
            assert.ok(!tab.filter);
            tab.filter = { row, h, w, remove() { tab.filter = null; } };
          },
          setBackgrounds(v) {
            assert.equal(v.length, h);
            v.forEach(r => assert.equal(r.length, w));
            (tab.fills ||= {})[row + ',' + col] = v;
            tab.backgrounds = v;
            return range;
          },
          setValues(values) {
            assert.equal(values.length, h);
            values.forEach((r, i) => {
              assert.equal(r.length, w);
              const target = tab.grid[row - 1 + i] ||= [];
              r.forEach((v, j) => target[col - 1 + j] = v);
            });
            return range;
          },
          setValue(v) { (tab.grid[row - 1] ||= [])[col - 1] = v; return range; },
          mergeAcross() {
            for (let i = 0; i < h; i++) tab.getRange(row + i, col, 1, w).merge();
            return range;
          },
          merge() {
            assert.ok(!tab.frozen || col > tab.frozen || col + w - 1 <= tab.frozen);
            assert.ok(!tab.merges.some(([y, x, span]) => y === row && x < col + w && col < x + span));
            tab.merges.push([row, col, w]); return range;
          },
          breakApart() { tab.merges = []; return range; },
          clear() { tab.grid = []; tab.colors = []; tab.fills = {}; return range; },
          setBackground(color) { tab.colors.push([row, col, w, color]); return range; },
        };
        for (const key of ['setWrap', 'clearNote', 'setFontColor', 'setFontWeight', 'setFontSize', 'setFontFamily',
          'setNumberFormat', 'setNumberFormats', 'setHorizontalAlignment', 'setVerticalAlignment', 'setBorder']) {
          range[key] = () => range;
        }
        return range;
      },
    };
    tabs.splice(index, 0, tab);
    return tab;
  }
  initialNames.forEach(n => insertSheet(n));
  return {
    getId: () => 'report-only-spreadsheet', getSheetByName: n => tabs.find(t => t.name === n),
    getSheets: () => tabs.slice(), insertSheet, setActiveSheet(s) { active = s; },
    moveActiveSheet(position) { tabs.splice(tabs.indexOf(active), 1); tabs.splice(position - 1, 0, active); },
  };
}
let lockHeld = false;
const report = workbook(['시트1', '신규오픈노드 집계']);
const originalTab = report.getSheets()[1];
const ctx = vm.createContext({
  LockService: { getDocumentLock: () => ({
    tryLock() { assert.equal(lockHeld, false); lockHeld = true; return true; },
    releaseLock() { lockHeld = false; },
  }) },
  SpreadsheetApp: { getActiveSpreadsheet: () => report, openById: id => books.get(id), flush() {}, BorderStyle: { SOLID: 'SOLID' } },
  Utilities: { formatDate: () => '2026-12-09 12:00:00' },
});
vm.runInContext(fs.readFileSync('new-node-tracker/NewNodeTracker.gs', 'utf8'), ctx);
assert.throws(() => ctx.refreshNewNodeTracker(), /운영 스프레드시트 링크/);
const links = vm.runInContext('NODE_TRACKER_LINKS', ctx);
links.operating = 'https://docs.google.com/spreadsheets/d/' + liveId + '/edit#gid=123';
links.backups = [newId, oldId];
ctx.refreshNewNodeTracker();
const [overview, detail] = report.getSheets();
assert.deepEqual(report.getSheets().map(t => t.name), ['Overview', 'Node-level Breakdown']);
assert.equal(overview, originalTab);
function tableAt(tab, row) { return tab.grid.slice(row - 1, row + 3).map(r => r.slice(1, 6)); }
assert.deepEqual(tableAt(detail, 6), [
  ['NC_CW', 5, 3, 8, 5/8], ['NC_IC', 1, 0, 1, 1], ['SAVE_NW', 1, 0, 1, 1], ['Total', 7, 3, 10, 0.7],
]);
assert.deepEqual(tableAt(detail, 13)[3], ['Total', 4, 2, 6, 4/6]);
assert.ok(detail.grid.flat().some(v => String(v).includes('PI 식별값 누락 VI 1건')));
const snapshot = JSON.stringify([overview.grid, detail.grid]);
ctx.refreshNewNodeTracker();
assert.equal(JSON.stringify([overview.grid, detail.grid]), snapshot);
assert.equal(report.getSheets().length, 2);
liveReq.data[0][5] = 9;
assert.throws(() => ctx.refreshNewNodeTracker(), /9개 중 8개/);
assert.equal(JSON.stringify([overview.grid, detail.grid]), snapshot);
liveReq.data[0][5] = 8;
// A backup containing plain operating tabs also works. A DONE request can
// exist only in an archive while its task resides in a different file.
books.set(oldId, book(sheet('REQUESTS', requests, [['B', 'SAVE_NW', twoP, 'DONE']]),
  sheet('2P_TASKS', twoFields, [['B', 'b1', 'alpha', true, 'VALID']])));
newTasks.data.push(['archive-only', liveId, ...valid('C2', 'across', 'across')]);
newer.getSheets().find(s => s.getName() === 'ARCHIVE_2P_TASKS').data.push(
  ['p', liveId, 'B', 'b2', 'alpha', true, 'VALID']);
ctx.refreshNewNodeTracker();
assert.deepEqual(tableAt(detail, 6)[2], ['SAVE_NW', 0, 2, 2, 0]);
assert.deepEqual(tableAt(detail, 13)[0], ['NC_CW', 3, 2, 5, 0.6]);
assert.equal(lockHeld, false);

const example = workbook(['Sheet1']);
function sampleCounts(values) {
  return new Map(values.map(([node, a, b, ap, bp]) => [node, {
    combined: { vi: a, products: { size: ap }, missing: 0 }, twoP: { vi: b, products: { size: bp }, missing: 0 },
  }]));
}
const sample = [
  ['NC_CW', 7107, 6861, 1193, 1086], ['NC_IC', 3976, 14624, 945, 2031], ['SAVE_NW', 12578, 0, 1635, 0],
];
ctx.trackerWrite_(example, sampleCounts(sample), 2);
const [o, d] = example.getSheets();
assert.deepEqual(example.getSheets().map(t => t.name), ['Overview', 'Node-level Breakdown']);
assert.deepEqual(tableAt(d, 6)[3], ['Total', 23661, 21485, 45146, 23661/45146]);
assert.deepEqual(tableAt(d, 13)[3], ['Total', 3773, 3117, 6890, 3773/6890]);
assert.deepEqual([o.grid[6][2], o.grid[6][42], o.grid[10][2], o.grid[10][42]], [23661, 45146, 21485, 23661/45146]);
assert.deepEqual([o.grid[7][2], o.grid[7][42], o.grid[11][2]], [3773, 6890, 3117]);
const bars = o.colors.filter(r => ['#315d9b', '#a6bedb'].includes(r[3]));
assert.deepEqual(bars.map(([y, x, w]) => [y, x, w]), [[19, 3, 31], [19, 34, 29], [22, 3, 17], [22, 20, 63], [25, 3, 54]]);
assert.ok(d.grid.flat().some(v => String(v).includes('NC_IC   18,600 VI')));
assert.ok(d.grid.flat().some(v => String(v).includes('SAVE_NW   100%')));
ctx.trackerWrite_(example, sampleCounts(sample.map(([n]) => [n, 0, 0, 0, 0])), 2);
assert.equal(o.grid[10][42], '—');
assert.equal(tableAt(d, 6)[3][4], '—');
assert.ok(!o.colors.some(r => ['#315d9b', '#a6bedb'].includes(r[3])));
console.log('PASS source aggregation, two-tab migration/refresh, screenshot totals, bar scale, findings and empty data');

// The optional benchmark runs independently of the three-node PI/VI refresh.
const benchmarkCode = fs.readFileSync('new-node-tracker/BrandNodeBenchmark.gs', 'utf8');
ctx.Date = Date;
ctx.Utilities.formatDate = (date, tz, fmt) => {
  assert.equal(tz, 'Asia/Seoul');
  return fmt === 'yyyy-MM-dd' ? new Date(date.getTime() + 9 * 3600000).toISOString().slice(0, 10)
    : '2026-12-09 12:00';
};
ctx.SpreadsheetApp.newRichTextValue = () => ({
  setText(text) { this.text = text; return this; }, setLinkUrl(url) { this.url = url; return this; },
  build() { return this; },
});
vm.runInContext(benchmarkCode, ctx);
const bnLinks = vm.runInContext('BRAND_NODE_LINKS', ctx);
const saved = JSON.stringify([overview.grid, detail.grid]);
const requestFields = ['Brand', 'Request ID', 'Node', 'Status'];
const raw = ['Request ID', 'Session ID', 'Stage', 'Worker', 'Status', 'Ended At', 'Completed VI Delta'];
const long = ['Request ID', 'Aggregate ID', 'Stage', 'Worker', 'Status', 'Work Date', 'Completed VI Delta', 'Session Count'];
const day = '2026-11-30';
const end = new Date('2026-11-29T16:00:00Z'); // next day KST
const series = sheet('WORK_SESSIONS', raw, [
  ['a', 's1', '3P', 'Kim', 'PAUSED', end, 10],
  ['a', 's2', '2P', 'KIM ', 'PAUSED', day, 15],
  ['a2', 's3', '2P', 'kim', 'PAUSED', day, -5],
  ['a', 's4', '3P', 'Kim', 'PAUSED', '2026-12-01', 10],
  ['a', 'active', '3P', 'Kim', 'ACTIVE', day, 999],
  ['a', 'crawl', 'CRAWL', 'Lee', 'PAUSED', day, 999],
  ['a', 'future', '2P', 'Lee', 'PAUSED', '2027-01-01', 999],
  ['a', 'bad', '2P', 'Lee', 'PAUSED', '2026-02-30', 999],
  ['a', 'missing', '2P', 'Lee', 'PAUSED', day, ''],
  ['other', 'sid', '3P', 'Lee', 'PAUSED', day, 7],
  ['skip', 'skip1', '3P', 'Lee', 'PAUSED', day, 888],
  ['orphan', 'skip2', '3P', 'Lee', 'PAUSED', day, 888],
  ['noVI', 'only-missing', '2P', 'Lee', 'PAUSED', day, ''],
  ['formula', 'inline', '2P', 'Lee', 'PAUSED', day, 2],
]);
const liveRequests = sheet('REQUESTS', requestFields, [
  ['Alpha', 'a', 'EAST', 'ONGOING'], [' ALPHA ', 'a2', 'east', 'DONE'],
  ['Beta', 'other', 'HQ', 'DONE'], ['Alpha', 'skip', '', 'DONE'],
  ['Gamma', 'noVI', 'HQ', 'DONE'], ['=1+2', 'formula', 'HQ', 'DONE'],
  ['Alpha', 'not-started', 'ZERO', 'TODO'],
]);
const longRows = sheet('LONG_TERM_SESSIONS', long, [
  ['b', 'g1', '3P', 'park', 'COMMITTED', day, 20, 1], // duplicate of backup detail
  ['c', 'g2', '3P', 'Lee', 'PENDING', day, 900, 1],
  ['c', 'g3', '2P', 'Lee', 'COMMITTED', day, 6, 2], // partial backup
  ['d', 'g4', '2P', 'Lee', 'COMMITTED', day, 12, 1], // no detail
]);
const weights = sheet('CONFIG', ['근무비율', '작업자'], [[0.5, 'Kim'], ['', 'Lee']]);
const rawArchive = archive('WORK_SESSIONS', raw, [
  ['b', 's5', '3P', 'Park', 'PAUSED', day, 20],
  ['a', 's1', '3P', 'Kim', 'PAUSED', end, 999],
  ['a', 'active', '3P', 'Kim', 'PAUSED', day, 999],
  ['c', 's6', '2P', 'Lee', 'PAUSED', day, 1],
]);
rawArchive.data.push(['key', 'foreign-book', 'a', 's7', '3P', 'Lee', 'PAUSED', day, 500]);
books.set(liveId, book(liveRequests, series, longRows, weights));
books.set(newId, book(rawArchive, archive('REQUESTS', requestFields, [
  ['alpha', 'b', 'WEST'], ['alpha', 'c', 'SOUTH'], ['Wrong', 'a', 'OLD'],
])));
books.set(oldId, book(sheet('REQUESTS', requestFields, [['Alpha', 'd', 'NORTH']]),
  sheet('WORK_SESSIONS', raw, [['b', 's5', '3P', 'Park', 'PAUSED', day, 555]])));
ctx.refreshBrandNodeBenchmark();
const dashboard = report.getSheetByName('Brand × Node'), data = report.getSheetByName('Brand-Node Data');
assert.deepEqual(report.getSheets().map(s => s.name), ['Overview', 'Node-level Breakdown', 'Brand-Node Data', 'Brand × Node']);
assert.equal(JSON.stringify([overview.grid, detail.grid]), saved);
assert.equal(dashboard.link, 'https://docs.google.com/spreadsheets/d/' + report.getId() + '/export?format=xlsx');
assert.equal(dashboard.filter.row, 7);
assert.equal(data.filter.row, 1);
assert.equal(dashboard.grid[3][0], 6);
assert.equal(dashboard.grid[3][4], 1);
assert.deepEqual(dashboard.grid[6].slice(7), ['EAST', 'HQ', 'NORTH', 'SOUTH', 'WEST', 'ZERO']);
assert.deepEqual(dashboard.grid[7], ['Alpha', '전체', 4, 14, 14 / 6, 'WEST', 'SOUTH', 15, '', 12, 6, 20, '']);
assert.deepEqual(dashboard.grid[8].slice(7), [10, '', '', '', 20, '']);
assert.deepEqual(dashboard.grid[9].slice(7), [5, '', 12, 6, '', '']);
assert.deepEqual(data.grid.find(r => r[1] === 'EAST'), [
  'Alpha', 'EAST', 15, 2, 30, 20, 10, 10, 5, 13.5, 15 / 13.5 - 1, 4, 2, 2, 3, 1, day, '2026-12-01',
]);
assert.equal(data.grid.find(r => r[0] === 'Beta')[2], 7);
assert.equal(data.grid.find(r => r[0] === 'Gamma')[2], '');
assert.ok(data.grid.some(r => r[0] === "'=1+2"));
assert.equal(ctx.bnDay_(25570.75), '1970-01-02');
const prior = JSON.stringify([dashboard.grid, data.grid]);
ctx.refreshBrandNodeBenchmark();
assert.equal(JSON.stringify([dashboard.grid, data.grid]), prior);
weights.data[0][0] = 1.1;
assert.throws(() => ctx.refreshBrandNodeBenchmark(), /근무비율/);
weights.data[0][0] = 0.5;
bnLinks.operating = report.getId();
assert.throws(() => ctx.refreshBrandNodeBenchmark(), /중복/);
bnLinks.operating = liveId;
bnLinks.backups = [newId, newId];
assert.throws(() => ctx.refreshBrandNodeBenchmark(), /중복/);
bnLinks.backups = [newId, oldId];
assert.equal(JSON.stringify([dashboard.grid, data.grid]), prior);
assert.equal(lockHeld, false);

// Scale beyond the default sheet width, shrink back, then test a fresh standalone installation.
const n = 1100;
books.set(liveId, book(
  sheet('REQUESTS', requestFields, Array.from({length:n}, (_, i) => ['Many', 'r' + i, 'N' + i])),
  sheet('WORK_SESSIONS', raw, Array.from({length:n}, (_, i) => ['r' + i, 'id' + i, '3P', 'Worker', 'PAUSED', day, i]))
));
books.set(newId, book(sheet('REQUESTS', requestFields, [])));
books.set(oldId, book(sheet('REQUESTS', requestFields, [])));
ctx.refreshBrandNodeBenchmark();
assert.equal(dashboard.grid[6].length, n + 7);
assert.equal(data.grid.length, n + 1);
assert.equal(dashboard.grid[7][4], ''); // zero denominator
books.set(liveId, book(liveRequests, sheet('WORK_SESSIONS', raw, [])));
ctx.refreshBrandNodeBenchmark();
assert.equal(data.grid.length, 1);
assert.equal(dashboard.grid.length, 8);
assert.deepEqual(dashboard.grid[6].slice(7), ['EAST', 'HQ', 'ZERO']);
assert.ok(!dashboard.filter && !data.filter);
assert.equal(JSON.stringify([overview.grid, detail.grid]), saved);
const separate = workbook(['Sheet1']);
const standalone = vm.createContext({
  SpreadsheetApp: { ...ctx.SpreadsheetApp, getActiveSpreadsheet: () => separate },
  Utilities: ctx.Utilities, LockService: ctx.LockService, Date,
});
vm.runInContext(benchmarkCode, standalone);
assert.throws(() => standalone.refreshBrandNodeBenchmark(), /운영 스프레드시트/);
Object.assign(vm.runInContext('BRAND_NODE_LINKS', standalone), bnLinks);
standalone.refreshBrandNodeBenchmark();
assert.equal(separate.getSheets().length, 3);
separate.getSheetByName('Brand-Node Data').grid[0][0] = 'Manual data';
assert.throws(() => standalone.refreshBrandNodeBenchmark(), /다른 내용/);
assert.equal(separate.getSheetByName('Brand-Node Data').grid[0][0], 'Manual data');
assert.equal(lockHeld, false);
console.log('PASS all-node VI/HC, archives, KST, weights, original tabs, Excel link, standalone and repeat refresh');

// 12/14 오픈 전 3개 노드 리포트. 기존 탭은 변경하지 않고 이 두 탭만 갱신해야 합니다.
const launchCode = fs.readFileSync('new-node-tracker/NodeLaunchReport.gs', 'utf8');
vm.runInContext(launchCode, ctx);
const launchRequestFields = ['Request ID', 'Node', 'Request Type', 'Status', 'Requested At', 'Started At',
  'Completed At', 'Brand', 'Requestor', 'Archive Status', 'Archived Task Rows'];
const launchSessionFields = ['Request ID', 'Session ID', 'Worker', 'Stage', 'Status', 'Started At', 'Ended At'];
const launchLongFields = ['Request ID', 'Aggregate ID', 'Worker', 'Stage', 'Status', 'First Started At',
  'Last Ended At', 'Work Date'];
const launchRequests = sheet('REQUESTS', launchRequestFields, [
  ['A', 'NC_CW', combined, 'DONE', '2026-12-01 09:00', '2026-12-01 12:00', '2026-12-02 18:00', 'Alpha', 'AM1'],
  ['B', 'NC_CW', twoP, 'DONE', '2026-12-02 09:00', '2026-12-02 12:00', '2026-12-03 09:00', 'Beta', 'AM2'],
  ['C', 'NC_IC', twoP, 'DONE', '2026-12-02 16:00', '', new Date('2026-12-13T14:59:59Z'), 'Gamma', 'AM3'],
  ['E', 'NC_IC', twoP, 'DONE', '2026-12-01', '', new Date('2026-12-13T15:00:00Z')],
  ['F', 'SAVE_NW', twoP, 'ONGOING', '2026-12-01', '', '2026-12-13'],
  ['G', 'SAVE_NW', twoP, 'DONE', '2026-12-01', '', ''],
  ['H', 'NC_CW', '3P Listing', 'DONE', '2026-12-01', '', '2026-12-12'],
  ['I', 'OTHER', combined, 'DONE', '2026-12-01', '', '2026-12-12'],
]);
const launchLive = book(launchRequests, sheet('3P_TASKS', threeFields, [
  valid('A', 'a1', 'shirt'), ['A', 'a2', 'pants', true, false, 'VALID'],
  ['A', 'a3', 'hat', true, true, 'INVALID'],
]), sheet('2P_TASKS', twoFields, [
  ['B', 'b1', '0001', true, 'VALID'], ['B', 'b2', '0001', true, 'VALID'], ['B', 'b3', '0001', false, 'VALID'],
  ['C', 'c1', '0002', true, 'VALID'], ['C', 'c2', '0002', true, 'INVALID'],
]), sheet('WORK_SESSIONS', launchSessionFields, [
  ['A', 'a1', 'Kim', '3P', 'PAUSED', '2026-12-01 14:00', '2026-12-01 19:00'],
  ['A', 'a2', ' KIM ', '2P', 'PAUSED', '2026-12-02 09:00', '2026-12-02 18:00'],
  ['A', 'a3', 'Crawl', 'CRAWL', 'PAUSED', '2026-12-01 12:00', '2026-12-01 13:00'],
  ['A', 'a4', 'Active', '2P', 'ACTIVE', '2026-12-01 11:00', '2026-12-01 15:00'],
  ['B', 'b1', 'Kim', '2P', 'PAUSED', '2026-12-02 14:00', '2026-12-02 17:00'],
  ['B', 'b2', 'Park', '2P', 'PAUSED', '2026-12-03 08:00', '2026-12-03 09:00'],
]), sheet('LONG_TERM_SESSIONS', launchLongFields, [
  ['C', 'c1', 'Kim', '2P', 'COMMITTED', '2026-12-04 09:00', '2026-12-04 11:00', '2026-12-04'],
  ['C', 'c2', 'temp', '2P', 'PENDING', '2026-12-04 01:00', '2026-12-04 16:00', '2026-12-04'],
  ['A', 'long1', 'kim', '3P', 'COMMITTED', '2026-12-01 10:00', '2026-12-01 19:00', '2026-12-01'],
]));
const launchArchiveRequest = archive('REQUESTS', launchRequestFields, [
  ['D', 'SAVE_NW', combined, 'DONE', '2026. 12. 5. 오전 9:00:00', '', '2026. 12. 10. 오후 5:00:00',
    'Delta', 'AM4', 'ARCHIVED', 1],
  ['F', 'SAVE_NW', twoP, 'DONE', '2026-12-01', '', '2026-12-13'],
]);
const launchArchiveTasks = archive('3P_TASKS', threeFields, [
  valid('A', 'a1', 'shirt'), valid('A', 'a2', 'pants'), valid('A', 'a3', 'hat'), valid('A', 'a4', 'cap'),
]);
launchArchiveTasks.data.push(['k', 'foreign-sheet', ...valid('A', 'other', 'other')]);
const launchArchive = book(launchArchiveRequest, launchArchiveTasks, archive('WORK_SESSIONS', launchSessionFields, [
  ['D', 'd1', 'Lee', '3P', 'PAUSED', '2026-12-07 10:00', '2026-12-07 13:00'],
  ['D', 'd2', 'Park', '2P', 'PAUSED', '2026-12-10 10:00', '2026-12-10 16:00'],
  ['A', 'a1', 'old worker', '3P', 'PAUSED', '2026-12-01 11:00', '2026-12-01 14:00'],
]));
const launchOld = book(sheet('CRAWL_3P_TASKS', threeFields, [valid('D', 'd1', 'outfit')]));
books.set(liveId, launchLive);
books.set(newId, launchArchive);
books.set(oldId, launchOld);
const existingTabs = report.getSheets().map(s => JSON.stringify(s.grid));
const opening = ctx.nlTime_('2026-12-14');
assert.equal(opening, Date.parse('2026-12-13T15:00:00Z'));
assert.equal(ctx.nlTime_('2026-02-30'), null);
assert.equal(ctx.nlTime_(ctx.nlSerial_(opening)), opening);
const launch = () => ctx.nlBuild_(ctx.trackerSources_(report.getId()), opening);
const res = launch();
assert.equal(res.excluded, 1);
assert.equal(res.total.count, 4);
assert.equal(res.total.vi, 6);
assert.equal(res.total.workers, 3);
assert.equal(res.total.days, 6);
const [cw, ic, nw] = res.nodes;
assert.deepEqual([cw.count, cw.combined, cw.only, cw.vi, cw.workers, cw.days, cw.elapsed, cw.slack],
  [2, 2, 2, 4, 2, 3, 3, 6]);
assert.equal(cw.start, ctx.nlTime_('2026-12-01 14:00'));
assert.deepEqual([cw.lead, cw.sum, cw.per, cw.pooled], [2, 57 / 24, 720, 855]);
assert.deepEqual([ic.count, ic.vi, ic.slack, ic.days, ic.elapsed, ic.workers], [1, 1, 0, 1, 10, 1]);
assert.deepEqual([nw.count, nw.vi, nw.workers, nw.days, nw.elapsed, nw.lead], [1, 1, 2, 2, 4, 128 / 24]);
for (const [day, slack] of [[4, 5], [9, 2], [10, 1], [11, 0], [12, 0], [13, 0]]) {
  assert.equal(ctx.nlSlack_(ctx.nlTime_('2026-12-' + day + ' 08:00'), opening), slack);
}
assert.equal(res.detail.find(r => r[1] === 'G')[2], '제외');
assert.equal(res.detail.find(r => r[1] === 'A')[13], 990);
assert.equal(res.detail.find(r => r[1] === 'D')[17], 'Lee, Park');
ctx.refreshNodeLaunchReport();
const lo = report.getSheetByName('Launch Overview'), ld = report.getSheetByName('Launch Details');
const dailyTab = report.getSheetByName('Launch Daily');
assert.equal(dailyTab.grid[0][0], '일별 노드 작업량');
assert.equal(dailyTab.grid[9][3], '?'); // session exists but VI was not recorded
assert.equal(dailyTab.grid[9][5], '—'); // no session for this node
assert.equal(lo.grid[4][0], 6);
assert.equal(lo.grid[4][30], 3);
assert.equal(lo.grid[8][53], 4);
assert.equal(lo.grid[14][22], 2);
assert.equal(lo.grid[14][30], 720);
assert.equal(lo.grid[21][51], 0);
assert.equal(lo.grid[22][51], 1);
assert.equal(ld.grid[1][12], 33 / 24);
assert.equal(ld.grid[1][21], 7);
assert.ok(![...lo.grid.flat(), ...ld.grid.flat()].some(v => /소요일|\(h\)/.test(String(v))));
assert.equal(ld.filter.h, 6);
const snapshotLaunch = () => JSON.stringify([lo.grid, ld.grid, dailyTab.grid]);
const firstLaunch = snapshotLaunch();
ctx.refreshNodeLaunchReport();
assert.equal(snapshotLaunch(), firstLaunch);
launchArchiveRequest.data[0][meta.length + 10] = 2;
assert.throws(() => ctx.refreshNodeLaunchReport(), /백업 태스크/);
assert.equal(snapshotLaunch(), firstLaunch);
launchArchiveRequest.data[0][meta.length + 10] = 1;
launchRequests.data[1][4] = '';
const partial = launch().nodes[0];
assert.equal(partial.am, cw.am);
assert.equal(partial.lead, null);
assert.equal(partial.per, null);
launchRequests.data[1][4] = '2026-12-02 09:00';
launchRequests.data.push(['J', 'NC_IC', twoP, 'DONE', '2026-12-10 08:00', '2026-12-10 10:00', '2026-12-10 12:00']);
const noTask = launch();
assert.equal(noTask.nodes[1].vi, null);
assert.equal(noTask.total.vi, null);
assert.equal(noTask.nodes[1].per, null);
ctx.refreshNodeLaunchReport();
assert.equal(lo.grid[4][0], '6 이상');
assert.equal(lo.grid[9][53], '1 이상');
assert.equal(lo.grid[15][30], '—');
assert.equal(noTask.detail.find(r => r[1] === 'J')[7], ctx.nlSerial_(ctx.nlTime_('2026-12-10 10:00')));
launchRequests.data.pop();
// Archived requests must be reportable even when no task rows remain.
const summaryFields = ['2P Completed VI', '3P Completed VI', 'Total VI', ...launchRequestFields];
const summaryLive = sheet('REQUESTS', summaryFields, [
  ['1,200', 1200, 1200, 'A', 'NC_CW', combined, 'DONE', '2026-12-09', '2026-12-10', '2026-12-11', '', '', 'ARCHIVED', 1500],
  [0, 0, 99, 'B', 'NC_CW', twoP, 'DONE', '2026-12-09', '2026-12-10', '2026-12-11'],
  ['', '', 31, 'C', 'NC_IC', twoP, 'DONE', '2026-12-08', '2026-12-09', '2026-12-10'],
  ['', '', '', 'D', 'SAVE_NW', combined, 'DONE', '2026-12-10', '2026-12-11', '2026-12-11 16:00'],
  [99, 99, 99, 'F', 'NC_CW', combined, 'ONGOING', '2026-12-08', '', ''],
]);
const summaryOld = sheet('ARCHIVE_REQUESTS', [...meta, ...summaryFields], [
  ['A', liveId, 42, 42, 42, 'A', 'NC_CW', combined, 'DONE', '2026-12-09', '', '2026-12-11'],
  ['D', liveId, 20, 20, 20, 'D', 'SAVE_NW', combined, 'DONE', '2026-12-10', '', '2026-12-11 16:00'],
  ['F', liveId, 99, 99, 99, 'F', 'NC_CW', combined, 'DONE', '2026-12-08', '', '2026-12-09'],
]);
const taskSentinel = { getName: () => '3P_TASKS', getLastRow() { assert.fail('Unnecessary task read'); } };
books.set(liveId, book(summaryLive, taskSentinel));
books.set(newId, book(summaryOld));
books.set(oldId, book(sheet('REQUESTS', summaryFields, [])));
ctx.refreshNodeLaunchReport();
assert.equal(lo.grid[4][0], 1251);
assert.deepEqual(lo.grid.slice(8, 11).map(r => r[53]), [1200, 31, 20]);
assert.deepEqual(lo.grid.slice(20, 23).map(r => r[51]), [0, 1, 0]);
assert.ok(!lo.fills['23,10'][0].includes('#28b7a3')); // Friday completion has no green slack bar.
assert.equal(dailyTab.grid.length, 9);
assert.match(dailyTab.grid[6][0], /세션을 찾지 못했습니다/);
assert.equal(lo.grid[14][30], 2.4);
assert.equal(ld.grid[0][20], 'VI 출처');
assert.deepEqual(ld.grid.slice(1).map(r => r[3]), [1200, 0, 31, 20]);
assert.deepEqual(ld.grid.slice(1).map(r => r[20]), ['운영 / 2P Completed VI', '운영 / 2P Completed VI',
  '운영 / Total VI', '백업 1 / 2P Completed VI']);
assert.equal(ld.grid[2][13], '');
assert.equal(ld.grid[1][12], 2);
assert.equal(ld.grid[1][13], 2.4);
assert.equal(ld.grid[1][21], 0);
// Plain task tabs can coexist with ARCHIVE_REQUESTS in a manual backup.
books.set(liveId, book(sheet('REQUESTS', launchRequestFields, [
  ['Mixed', 'NC_CW', combined, 'DONE', '2026-12-01', '', '2026-12-10'],
])));
books.set(newId, book(sheet('ARCHIVE_REQUESTS', [...meta, ...summaryFields], []),
  sheet('3P_TASKS', threeFields, [valid('Mixed', 'task', 'product')])));
assert.equal(launch().total.vi, 1);
books.set(liveId, launchLive);
books.set(oldId, launchOld);
const backupRecords = launchRequests.data.splice(0);
books.set(newId, book(sheet('REQUESTS', launchRequestFields, [])));
ctx.refreshNodeLaunchReport();
assert.equal(ld.grid.length, 1);
assert.equal(ld.filter, null);
assert.equal(lo.grid[4][0], 0);
assert.equal(lo.grid[14][30], '—');
assert.equal(report.getSheets().length, existingTabs.length + 3);
assert.deepEqual(report.getSheets().slice(0, existingTabs.length).map(s => JSON.stringify(s.grid)), existingTabs);
launchRequests.data.push(...backupRecords);
books.set(newId, launchArchive);

// Daily mix uses actual session dates. A early on Monday, then idle until next Thursday.
const dailyFields = [...launchSessionFields, 'Completed VI Delta', 'Start Completed VI', 'End Completed VI'];
const dailyLong = [...launchLongFields, 'Completed VI Delta', 'Session Count'];
const work = (id, sid, stage, day, delta, who) => [id, sid, who, stage, 'PAUSED', day + ' 09:00', day + ' 14:00', delta];
const totalsSource = sheet('REQUESTS', summaryFields, [
  [400, 400, 400, 'A', 'NC_CW', combined, 'DONE', '2026-11-29', '', '2026-12-11 17:00'],
  [600, 0, 600, 'B', 'NC_IC', twoP, 'DONE', '2026-11-29', '', '2026-12-09 18:00'],
  [500, 500, 500, 'C', 'SAVE_NW', combined, 'DONE', '2026-11-30', '', '2026-12-10 16:00'],
  [100, 0, 100, 'X', 'NC_IC', twoP, 'DONE', '2026-11-29', '', '2026-12-14 00:00'],
]);
const workRows = sheet('WORK_SESSIONS', dailyFields, [
  work('A','a1','3P','2026-11-30',10,'Ahn'),
  work('A','a2','3P','2026-12-10',390,'Ahn'),
  work('A','a3','2P','2026-12-11',400,'Ahn'),
  work('A','crawl','CRAWL','2026-12-01',900,'Ahn'),
  work('X','excluded','2P','2026-12-02',50,'Ahn'),
  work('A','late','2P','2026-12-14',777,'Ahn'),
  ['A','active','Ahn','3P','ACTIVE','2026-12-01','2026-12-01',1000],
  work('B','b1','2P','2026-11-30',40,'Kim'),
  [...work('B','b2','2P','2026-12-01','','Kim'),40,190],
  work('B','b3','2P','2026-12-02',200,'Kim'),
  work('B','b4','2P','2026-12-03',90,'Kim'),
  work('B','b5','2P','2026-12-04',20,'Kim'),
  work('B','b6','2P','2026-12-09',100,'Kim'),
  work('C','c1','3P','2026-11-30',50,'Seo'),
  work('C','c2','3P','2026-12-02',0,'Seo'),
  work('C','c3','3P','2026-12-03',60,'Seo'),
]);
const committed = sheet('LONG_TERM_SESSIONS', dailyLong, [
  ['A','same','ahn','3P','COMMITTED','2026-11-30 09:00','2026-11-30 12:00','2026-11-30',10,1],
  ['C','c4','Seo','3P','COMMITTED','','','2026-12-04',90,2],
  ['C','c5','Seo','3P','COMMITTED','','','2026-12-07',100,1],
  ['C','pending','Seo','3P','PENDING','','','2026-12-01',500,1],
]);
const dailyBackup = archive('WORK_SESSIONS', dailyFields, [
  work('C','c4partial','3P','2026-12-04',25,'Seo'), // only 1 of 2 sessions remains
  work('C','c6','3P','2026-12-08',200,'Seo'),
  work('C','c7','2P','2026-12-09',100,'Seo'),
  work('C','c8','2P','2026-12-10',400,'Seo'),
  work('A','a1','3P','2026-11-30',999,'Ahn'),
]);
dailyBackup.data.push(['foreign','foreign-id', ...work('A','bad','3P','2026-11-30',999,'Ahn')]);
books.set(liveId, book(totalsSource, workRows, committed, taskSentinel));
books.set(newId, book(sheet('ARCHIVE_REQUESTS', [...meta, ...summaryFields], []), dailyBackup));
books.set(oldId, book(sheet('REQUESTS', summaryFields, [])));
const sampleDayResult = launch(), daily = sampleDayResult.daily;
assert.equal(sampleDayResult.total.vi, 1500); // unique final 2P volume stays untouched
assert.equal(daily.total.total, 2400);
assert.deepEqual(Array.from(daily.total.shares), [800/2400, 600/2400, 1000/2400]);
assert.equal(daily.days.length, 14);
assert.equal(daily.weeks.length, 2);
assert.equal(daily.missing, 0);
assert.deepEqual(Array.from(daily.days[0].shares), [0.1,0.4,0.5]);
assert.equal(daily.days[1].cells[1].vi, 150);
assert.equal(daily.days[4].cells[2].vi, 90);
assert.equal(daily.days[5].known, false);
assert.equal(daily.days[5].shares[1], null);
assert.equal(daily.days[7].cells[2].vi, 100);
assert.equal(daily.days[10].cells[0].vi, 390);
assert.equal(daily.total.cells[0].days, 3);
assert.equal(daily.total.cells[0].p3, 400);
assert.equal(daily.total.cells[0].p2, 400);
assert.equal(daily.recent.cells[0].vi, 790);
assert.equal(daily.weeks[0].sum.total + daily.weeks[1].sum.total, 2400);
assert.equal(daily.total.cells.reduce((s,c)=>s+c.p2,0), 1500);
ctx.refreshNodeLaunchReport();
assert.equal(dailyTab.grid[8][2], 2400);
assert.equal(dailyTab.grid[9][3], 10);
assert.equal(dailyTab.grid[9][4], 0.1);
assert.equal(dailyTab.grid[10][3], '—');
assert.equal(dailyTab.grid[11][7], 0);
assert.equal(dailyTab.grid[11][8], 0);
assert.equal(dailyTab.grid[14][2], '—');
assert.equal(dailyTab.grid[3][9], '790 VI    /    98.8%');
assert.equal(lo.grid[33][7], 10);
assert.equal(lo.grid[33][13], '—');
assert.equal(lo.grid[37][25], 390);
assert.equal(lo.grid[37][31], 400);
const timeline = lo.fills['21,10'][0];
assert.equal(timeline[0], '#3a8bef');
assert.equal(timeline[12], '#2a4059'); // first touch and last rush must not appear continuous
assert.equal(timeline[41], '#3a8bef');
assert.equal(dailyTab.fills['9,1'][1].filter(c => c === '#377dd3').length, 3);
const dailyGrid = snapshotLaunch();
ctx.refreshNodeLaunchReport();
assert.equal(snapshotLaunch(), dailyGrid);
workRows.data.push(work('A','reversal','3P','2026-12-05',-10,'Ahn'));
const correction = launch().daily;
assert.equal(correction.days[5].cells[0].vi, -10);
assert.equal(correction.days[5].shares[0], null);
assert.equal(correction.total.total, 2390);
workRows.data.pop();
dailyTab.grid[0][0] = 'User content';
assert.throws(() => ctx.refreshNodeLaunchReport(), /Launch Daily/);
assert.equal(dailyTab.grid[0][0], 'User content');
dailyTab.grid[0][0] = '일별 노드 작업량';
books.set(liveId, launchLive);
books.set(newId, launchArchive);
books.set(oldId, launchOld);
console.log('PASS daily and weekly stage volumes, weighted mix, work gaps, archived sessions and corrections');
ld.grid[0][0] = 'Do not overwrite';
assert.throws(() => ctx.refreshNodeLaunchReport(), /다른 자료/);
assert.equal(ld.grid[0][0], 'Do not overwrite');
assert.equal(lockHeld, false);
console.log('PASS launch cutoff, dedup, archived REQUESTS, workday slack, daily lead times, timeline and preservation');
