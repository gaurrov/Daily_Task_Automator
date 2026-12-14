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

function appendRows(ss, subs) {
  const sh = ss.getSheetByName(CFG.tab);
  const data = sh.getRange(1, 1, Math.max(sh.getLastRow(), CFG.firstRow), 2).getValues();
  let last = data.length; while (last >= CFG.firstRow && data[last - 1][1] === '') last--;
  let dayRow = Math.max(last, CFG.firstRow); while (dayRow > CFG.firstRow && data[dayRow - 1][0] === '') dayRow--;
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
  // '@' keeps dd-MM-yyyy as text: the sheet's US locale turns 05-12-2026 into May 12
  sh.getRange(last + 1, 1, rows.length, 6).setNumberFormat('@').setValues(rows);
  // Recount COUNT (col G) = rows per day, from the last existing day onward
  const a = sh.getRange(dayRow, 1, last + rows.length - dayRow + 1, 1).getValues();
  const g = a.map(() => ['']);
  let start = 0;
  a.forEach(([v], i) => { if (v !== '') start = i; g[start][0] = (Number(g[start][0]) || 0) + 1; });
  sh.getRange(dayRow, 7, g.length, 1).setValues(g);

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
        diff: q.difficulty, platform: 'Leetcode', topic: q.topicTags.map(x => x.name).join(','),
      };
    });
}

function codeforces(since) {
  return getJson(`https://codeforces.com/api/user.status?handle=${CFG.codeforces}&from=1&count=100`).result
    .filter(s => s.verdict === 'OK' && s.creationTimeSeconds > since).map(({ id, creationTimeSeconds: t, problem: p }) => ({
      t, title: `${p.index}-${p.name}`,
      link: `https://codeforces.com/${p.contestId >= 100000 ? 'gym' : 'contest'}/${p.contestId}/submission/${id}`,
      diff: level(p.index, 'B', 'D'), platform: 'Codeforces Contest', topic: p.tags.join(','),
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
