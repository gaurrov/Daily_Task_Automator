// Auto-logs accepted LeetCode / Codeforces / AtCoder solves into your tab of the class tracker.
// Run install() once; a 15-minute trigger then calls sync().
// SHEET_ID and ROLL_NO live in Script Properties, not here: this repo is public and the sheet holds classmates' contact details.
const CFG = {
  tab: 'GAURROV S NARAYANAN_AIML_ENGG',
  lastUpdatedTab: 'DAily  Tracker sheet last updated dates',
  leetcode: 'Gaurrov', codeforces: 'gaurrov2007', atcoder: 'gaurrov',
  tz: 'Asia/Kolkata',
  firstRow: 14, // first log row (row 13 is the DATE | PROGRAM TITLE | ... header)
};
const FETCHERS = { lc: leetcode, cf: codeforces, ac: atcoder };

function install() {
  if (!PropertiesService.getScriptProperties().getProperty('SHEET_ID')) throw new Error('Set Script Property SHEET_ID first (Project Settings > Script Properties)');
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sync').timeBased().everyMinutes(15).create();
  sync();
}

function sync() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  try {
    const props = PropertiesService.getScriptProperties();
    const subs = [], marks = {};
    for (const [k, fn] of Object.entries(FETCHERS)) {
      try {
        const s = fn(Number(props.getProperty(k)) || startOfToday());
        subs.push(...s);
        if (s.length) marks[k] = String(Math.max(...s.map(x => x.t)));
      } catch (e) { console.error(`${k} failed: ${e}`); } // one platform down must not block the others
    }
    if (subs.length) appendRows(SpreadsheetApp.openById(props.getProperty('SHEET_ID')), subs.sort((a, b) => a.t - b.t));
    props.setProperties(marks); // only after the sheet write succeeded, so failures retry next run
  } finally { lock.releaseLock(); }
}

// Last logged row and the first row of its day (A is blank below a day's first row, merged or not).
function tail(sh) {
  const data = sh.getRange(1, 1, Math.max(sh.getLastRow(), CFG.firstRow), 2).getValues();
  let last = data.length; while (last >= CFG.firstRow && data[last - 1][1] === '') last--;
  let dayRow = Math.max(last, CFG.firstRow); while (dayRow > CFG.firstRow && data[dayRow - 1][0] === '') dayRow--;
  return { data, last, dayRow };
}

// COUNT = rows per day; DATE and COUNT merged down each day's rows, like the hand-entered days.
function groupDays(sh, from, to) {
  const a = sh.getRange(from, 1, to - from + 1, 1).getValues().map(([v]) => v);
  const starts = a.flatMap((v, i) => (v !== '' ? [i] : []));
  const g = a.map(() => ['']);
  starts.forEach((s, k) => { g[s][0] = (starts[k + 1] ?? a.length) - s; });
  sh.getRange(from, 7, g.length, 1).setValues(g);
  starts.forEach(s => { const n = g[s][0]; if (n > 1) [1, 7].forEach(c => sh.getRange(from + s, c, n, 1).merge()); });
}

// Nearest row at/above `from` that is a clean style source: readable title (some pasted rows have grey-on-grey B
// hidden under a link), a DIFFICULTY dropdown, and no merged cells (copying part of a merge fails).
function template(sh, from) {
  for (let r = from; r >= Math.max(CFG.firstRow, from - 60); r--) {
    const g = sh.getRange(r, 1, 1, 7);
    if (g.getFontColors()[0][1] !== g.getBackgrounds()[0][1] && g.getDataValidations()[0][3] && !g.getMergedRanges().length) return r;
  }
  return from;
}

// Copies the look (borders, colours) and the Easy/Medium/Hard + platform dropdown chips onto rows from+1..from+rows.
// PASTE_FORMAT leaves data validation behind, so the chips need their own paste.
function copyLook(sh, from, rows) {
  const src = sh.getRange(template(sh, from), 1, 1, 7), dst = sh.getRange(from + 1, 1, rows, 7);
  src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
}

// One-off: run from the editor to repair rows written before formatting/merging existed (the last logged day).
function fixLastDay() {
  const sh = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')).getSheetByName(CFG.tab);
  const { last, dayRow } = tail(sh);
  if (last <= dayRow) return;
  sh.getRange(dayRow, 1, last - dayRow + 1, 7).breakApart();
  copyLook(sh, dayRow, last - dayRow);
  groupDays(sh, dayRow, last);
}

function appendRows(ss, subs) {
  const sh = ss.getSheetByName(CFG.tab);
  const { data, last, dayRow } = tail(sh);
  const tz = ss.getSpreadsheetTimeZone();
  let day = dayText(data[dayRow - 1][0], tz);
  const seen = new Set(data.slice(dayRow - 1, last).map(r => day + norm(r[1])));
  const rows = [];
  for (const s of subs) {
    const d = Utilities.formatDate(new Date(s.t * 1000), CFG.tz, 'dd-MM-yyyy');
    if (seen.has(d + norm(s.title))) continue;
    seen.add(d + norm(s.title));
    rows.push([d === day ? '' : d, s.title, s.link, s.diff, s.platform, s.topic]);
    day = d;
  }
  if (!rows.length) return;
  const end = last + rows.length;
  sh.getRange(dayRow, 1, end - dayRow + 1, 7).breakApart();
  if (last >= CFG.firstRow) copyLook(sh, last, rows.length);
  // '@' keeps dd-MM-yyyy as text: the sheet's US locale turns 05-12-2026 into May 12
  sh.getRange(last + 1, 1, rows.length, 6).setNumberFormat('@').setValues(rows);
  groupDays(sh, dayRow, end);

  const lu = ss.getSheetByName(CFG.lastUpdatedTab);
  if (!lu) return console.warn(`Tab "${CFG.lastUpdatedTab}" not found; log rows were written, last-updated date skipped`);
  const r = lu.getRange('B:B').getValues().findIndex(([v]) => String(v).toUpperCase() === PropertiesService.getScriptProperties().getProperty('ROLL_NO'));
  if (r >= 0) lu.getRange(r + 1, 7).setNumberFormat('@').setValue(Utilities.formatDate(new Date(), CFG.tz, 'dd.MM.yyyy'));
}

// Hand-typed DD-MM dates with day <= 12 were stored as swapped real dates; MM-dd recovers what was typed.
function dayText(v, tz) { return v instanceof Date ? Utilities.formatDate(v, tz, 'MM-dd-yyyy') : String(v).trim(); }
function norm(t) { return String(t).toLowerCase().replace(/\s+/g, ''); }
function startOfToday() { return Math.floor(new Date(Utilities.formatDate(new Date(), CFG.tz, "yyyy-MM-dd'T00:00:00+05:30'")).getTime() / 1000); }
function getJson(url, opts) { return JSON.parse(UrlFetchApp.fetch(url, opts).getContentText()); }

// Your own labelling habit from 798 logged rows: AtCoder A-B Easy, C-E Medium; Codeforces A Easy, B-C Medium.
function level(idx, mediumFrom, hardFrom) { const c = idx[0].toUpperCase(); return c < mediumFrom ? 'Easy' : c < hardFrom ? 'Medium' : 'Hard'; }

// Tag names in the short style you type ("Array,DP,matrix", "DFS,BFS,graph"): acronyms upper, Array/String/Math/Hashing
// capitalised, everything else lower case; first 4 keep the TOPIC cell readable. Keys are lower-cased LeetCode + Codeforces tags.
const ABBR = { 'depth-first search': 'DFS', 'breadth-first search': 'BFS', 'dynamic programming': 'DP', 'union-find': 'DSU',
  'hash table': 'Hashing', 'heap (priority queue)': 'heap', 'graph theory': 'graph', 'two pointers': 'two pointer', database: 'MySQL',
  array: 'Array', string: 'String', strings: 'String', math: 'Math', dp: 'DP', dsu: 'DSU', 'dfs and similar': 'DFS', graphs: 'graph' };
function topic(tags) { return tags.slice(0, 4).map(t => ABBR[t.toLowerCase()] || t.toLowerCase()).join(','); }

function gql(query, variables) {
  return getJson('https://leetcode.com/graphql', {
    method: 'post', contentType: 'application/json', headers: { Referer: 'https://leetcode.com' },
    payload: JSON.stringify({ query, variables }),
  }).data;
}

// shortcut: LeetCode only exposes the last 20 accepted solves; fine at a 15-min poll, not for backfilling history.
function leetcode(since) {
  return gql('query($u:String!){recentAcSubmissionList(username:$u,limit:20){id titleSlug timestamp}}', { u: CFG.leetcode })
    .recentAcSubmissionList.filter(s => +s.timestamp > since).map(s => {
      const q = gql('query($s:String!){question(titleSlug:$s){questionFrontendId title difficulty topicTags{name}}}', { s: s.titleSlug }).question;
      return {
        t: +s.timestamp, title: `${q.questionFrontendId}. ${q.title}`,
        link: `https://leetcode.com/problems/${s.titleSlug}/submissions/${s.id}/`,
        diff: q.difficulty, platform: 'Leetcode', topic: topic(q.topicTags.map(x => x.name)),
      };
    });
}

function codeforces(since) {
  return getJson(`https://codeforces.com/api/user.status?handle=${CFG.codeforces}&from=1&count=100`).result
    .filter(s => s.verdict === 'OK' && s.creationTimeSeconds > since).map(({ id, creationTimeSeconds: t, problem: p }) => ({
      t, title: `${p.index}-${p.name}`,
      link: `https://codeforces.com/${p.contestId >= 100000 ? 'gym' : 'contest'}/${p.contestId}/submission/${id}`,
      diff: level(p.index, 'B', 'D'), platform: 'Codeforces Contest', topic: topic(p.tags),
    }));
}

// shortcut: AtCoder has no API; kenkoooo mirrors it with minutes-to-hours of lag and the watermark assumes it crawls in order.
function atcoder(since) {
  const subs = getJson(`https://kenkoooo.com/atcoder/atcoder-api/v3/user/submissions?user=${CFG.atcoder}&from_second=${since + 1}`)
    .filter(s => s.result === 'AC');
  if (!subs.length) return [];
  const names = Object.fromEntries(getJson('https://kenkoooo.com/atcoder/resources/problems.json').map(p => [p.id, p.name]));
  return subs.map(s => {
    const idx = s.problem_id.split('_').pop().toUpperCase();
    return {
      t: s.epoch_second, title: `${idx}-${names[s.problem_id] || s.problem_id}`,
      link: `https://atcoder.jp/contests/${s.contest_id}/submissions/${s.id}`,
      diff: level(idx, 'C', 'F'), platform: 'Atcoder', topic: '',
    };
  });
}
