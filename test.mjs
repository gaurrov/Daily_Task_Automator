// Runs Code.gs in Node with stubbed Apps Script services: live API fetches + an in-memory sheet.
import { readFileSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import vm from 'node:vm';
import assert from 'node:assert/strict';

const fmt = (d, tz, f) => {
  const p = Object.fromEntries(new Intl.DateTimeFormat('en-GB', { timeZone: tz, year: 'numeric', month: '2-digit', day: '2-digit' })
    .formatToParts(d).map(x => [x.type, x.value]));
  return f.replace(/'([^']*)'|yyyy|MM|dd/g, (m, lit) => lit ?? { yyyy: p.year, MM: p.month, dd: p.day }[m]);
};
const fetchSync = (url, o = {}) => ({ getContentText: () => execFileSync('curl', ['-sf', '--compressed', url,
  ...(o.payload ? ['-H', 'Content-Type: application/json', '-H', 'Referer: https://leetcode.com', '-d', o.payload] : [])],
  { maxBuffer: 1 << 26 }).toString() });

function fakeSheet(grid) {
  const ops = [];
  const cell = (r, c) => ((grid[r - 1] ??= [])[c - 1] ?? '');
  const range = (r, c, nr, nc) => ({
    getValues: () => Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => cell(r + i, c + j))),
    setValues: v => { v.forEach((row, i) => row.forEach((x, j) => { (grid[r + i - 1] ??= [])[c + j - 1] = x; })); },
    setValue: x => { (grid[r - 1] ??= [])[c - 1] = x; },
    setNumberFormat() { return this; },
    breakApart() { ops.push(['break', r, nr]); },
    merge() { ops.push(['merge', r, c, nr]); },
    copyTo(t) { ops.push(['look', r, t.r, t.nr]); },
    r, nr,
  });
  return { grid, ops, getLastRow: () => grid.length,
    getRange: (a, ...rest) => a === 'B:B' ? range(1, 2, grid.length, 1) : range(a, ...rest.map((x, i) => x ?? 1)) };
}

const ctx = vm.createContext({ console, UrlFetchApp: { fetch: fetchSync }, Utilities: { formatDate: fmt }, SpreadsheetApp: { CopyPasteType: { PASTE_FORMAT: 'fmt' } },
  PropertiesService: { getScriptProperties: () => ({ getProperty: k => ({ ROLL_NO: 'R123' })[k] }) } });
vm.runInContext(readFileSync(new URL('./Code.gs', import.meta.url), 'utf8'), ctx);
const run = s => vm.runInContext(s, ctx);

// 1. Live fetchers (last 60 days for CF/AtCoder, today for LeetCode); OFFLINE=1 skips them
const ago = Math.floor(Date.now() / 1000) - 60 * 86400;
if (!process.env.OFFLINE) for (const [name, since] of [['leetcode', run('startOfToday()')], ['codeforces', ago], ['atcoder', ago]]) {
  const rows = ctx[name](since);
  console.log(`${name}: ${rows.length} AC`, rows.slice(-2));
  rows.forEach(r => assert.ok(r.t > since && r.title && r.link.startsWith('https://') && ['Easy', 'Medium', 'Hard'].includes(r.diff)));
}

// 2. appendRows against a synthetic copy of the log's shape
const today = fmt(new Date(), 'Asia/Kolkata', 'dd-MM-yyyy');
const grid = Array.from({ length: 13 }, () => []);
grid.push([new Date(2026, 9, 12), '1. Old', '', 'Easy', 'Leetcode', '', 1]); // typed 12-10-2026, misparsed as Oct 12
grid.push([today, '7. Already Logged By Hand', '', 'Easy', 'Leetcode', '', 1]);
const log = fakeSheet(grid), lu = fakeSheet([[], ['', 'Regn Num'], ['', 'r123']]);
const ss = { getSheetByName: n => (n.startsWith('DAily') ? lu : log), getSpreadsheetTimeZone: () => 'Asia/Kolkata' };
const now = Math.floor(Date.now() / 1000), sub = (t, title) => ({ t, title, link: 'https://x/', diff: 'Easy', platform: 'Leetcode', topic: 'Array' });
ctx.appendRows(ss, [sub(now - 5, '7. already logged by hand'), sub(now - 4, '9. New One'), sub(now - 3, '9. New One'), sub(now - 2, 'A-Fresh')]);
assert.equal(log.grid.length, 17, 'dedupes hand-logged + same-day repeat, appends 2');
assert.deepEqual(log.grid.slice(14).map(r => [r[0], r[1], r[6]]), [[today, '7. Already Logged By Hand', 3], ['', '9. New One', ''], ['', 'A-Fresh', '']]);
assert.equal(log.grid[13][6], 1, 'older day COUNT untouched');
assert.deepEqual(log.ops, [['break', 15, 3], ['look', 15, 16, 2], ['merge', 15, 1, 3], ['merge', 15, 7, 3]], 'new rows styled, day merged in A and G');
assert.equal(run("topic(['Array', 'Depth-First Search', 'Union-Find', 'Graph Theory', 'Heap (Priority Queue)'])"), 'Array,DFS,DSU,graph');
assert.equal(run("topic(['Depth-First Search', 'Breadth-First Search', 'Graph Theory', 'Heap (Priority Queue)', 'Shortest Path'])"), 'DFS,BFS,graph,heap');
assert.equal(run("topic(['Array', 'Dynamic Programming', 'Matrix'])"), 'Array,DP,matrix');
assert.equal(run("topic(['dp', 'dfs and similar', 'greedy'])"), 'DP,DFS,greedy', 'Codeforces tags');
assert.equal(lu.grid[2][6], fmt(new Date(), 'Asia/Kolkata', 'dd.MM.yyyy'));
assert.equal(run("dayText(new Date(2026, 9, 12), 'Asia/Kolkata')"), '10-12-2026', 'misparsed date recovered');
console.log('all checks passed');
