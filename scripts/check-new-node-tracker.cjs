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
    getRange(row, col, height, width) {
      assert.ok(row >= 1 && height > 0 && row + height <= data.length + 2);
      return { getDisplayValues: () => Array.from({ length: height }, (_, i) => {
        const cells = row + i === 1 ? headers : data[row + i - 2];
        return Array.from({ length: width }, (_, j) => String(cells[col + j - 1] ?? ''));
      }) };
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
    let columns = 26;
    const id = ++nextId;
    const tab = {
      name, grid: [], merges: [], colors: [], getName: () => tab.name,
      getSheetId: () => id, getIndex: () => 1 + tabs.indexOf(tab),
      setName(n) { tab.name = n; return tab; }, getMaxColumns: () => columns, getMaxRows: () => 1000,
      insertColumnsAfter(at, n) { assert.equal(at, columns); columns += n; },
      getLastRow: () => tab.grid.length, getCharts: () => [], getImages: () => [], getDrawings: () => [],
      setFrozenRows() {}, setHiddenGridlines() {}, setRowHeights() {}, setRowHeight() {},
      setColumnWidth() {}, setColumnWidths() {},
      getRange(row, col, h = 1, w = 1) {
        assert.ok(row >= 1 && col >= 1 && h > 0 && w > 0 && col + w - 1 <= columns);
        const range = {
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
          merge() {
            assert.ok(!tab.merges.some(([y, x, span]) => y === row && x < col + w && col < x + span));
            tab.merges.push([row, col, w]); return range;
          },
          breakApart() { tab.merges = []; return range; },
          clear() { tab.grid = []; tab.colors = []; return range; },
          setBackground(color) { tab.colors.push([row, col, w, color]); return range; },
        };
        for (const key of ['clearNote', 'setFontColor', 'setFontWeight', 'setFontSize', 'setFontFamily',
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
