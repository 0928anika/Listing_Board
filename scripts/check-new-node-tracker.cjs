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
let grid, created = 0, lockHeld = false;
const reportTab = {
  getRange() {
    const range = {
      setValues(values) { grid = JSON.parse(JSON.stringify(values)); return range; },
      setBackground() { return range; }, setFontColor() { return range; }, setFontWeight() { return range; },
      setNumberFormat() { return range; }, setNote() { return range; },
    };
    return range;
  },
  setFrozenRows() {}, autoResizeColumns() {},
};
const report = {
  getId: () => 'report-only-spreadsheet', getSheetByName: () => created ? reportTab : null,
  insertSheet(name) { assert.equal(name, '신규오픈노드 집계'); created++; return reportTab; },
};
const ctx = vm.createContext({
  LockService: { getDocumentLock: () => ({
    tryLock() { assert.equal(lockHeld, false); lockHeld = true; return true; },
    releaseLock() { lockHeld = false; },
  }) },
  SpreadsheetApp: { getActiveSpreadsheet: () => report, openById: id => books.get(id), flush() {} },
  Utilities: { formatDate: () => '2026-12-09 12:00:00' },
});
vm.runInContext(fs.readFileSync('new-node-tracker/NewNodeTracker.gs', 'utf8'), ctx);
assert.throws(() => ctx.refreshNewNodeTracker(), /운영 스프레드시트 링크/);
const links = vm.runInContext('NODE_TRACKER_LINKS', ctx);
links.operating = 'https://docs.google.com/spreadsheets/d/' + liveId + '/edit#gid=123';
links.backups = [newId, oldId];
ctx.refreshNewNodeTracker();
assert.deepEqual(grid.slice(1, 4), [
  ['NC_CW', 2, 5, 2, 3], ['NC_IC', 1, 1, 0, 0], ['SAVE_NW', 1, 1, 0, 0],
]);
assert.equal(grid[6][1], 1);
const snapshot = grid;
ctx.refreshNewNodeTracker();
assert.deepEqual(grid, snapshot);
assert.equal(created, 1);
liveReq.data[0][5] = 9;
assert.throws(() => ctx.refreshNewNodeTracker(), /9개 중 8개/);
assert.deepEqual(grid, snapshot);
liveReq.data[0][5] = 8;
// A backup containing plain operating tabs also works. A DONE request can
// exist only in an archive while its task resides in a different file.
books.set(oldId, book(sheet('REQUESTS', requests, [['B', 'SAVE_NW', twoP, 'DONE']]),
  sheet('2P_TASKS', twoFields, [['B', 'b1', 'alpha', true, 'VALID']])));
newTasks.data.push(['archive-only', liveId, ...valid('C2', 'across', 'across')]);
newer.getSheets().find(s => s.getName() === 'ARCHIVE_2P_TASKS').data.push(
  ['p', liveId, 'B', 'b2', 'alpha', true, 'VALID']);
ctx.refreshNewNodeTracker();
assert.deepEqual(grid[3], ['SAVE_NW', 0, 0, 1, 2]);
assert.deepEqual(grid[1], ['NC_CW', 3, 6, 2, 3]);
assert.equal(lockHeld, false);
console.log('PASS new-node tracker: live + two backups, provenance, precedence, PI/VI filters, paging, refresh and incomplete archive');
