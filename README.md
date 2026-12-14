# Daily Task Automator

Google Apps Script that logs every accepted LeetCode, Codeforces and AtCoder solve into my tab of the class daily-tracker Google Sheet, every 15 minutes.

Each solve becomes one row — `DATE | PROGRAM TITLE | submission link | DIFFICULTY | PLATFORM | TOPIC | COUNT` — and the day's COUNT and the "last updated" date are refreshed.

| Platform | Source | Difficulty | Topic |
|---|---|---|---|
| LeetCode | `leetcode.com/graphql` (last 20 accepted) | LeetCode's own | LeetCode tags |
| Codeforces | `codeforces.com/api/user.status` | problem letter: A Easy, B–C Medium, D+ Hard | Codeforces tags |
| AtCoder | [kenkoooo AtCoder Problems API](https://github.com/kenkoooo/AtCoderProblems) | problem letter: A–B Easy, C–E Medium, F+ Hard | — |

## Setup
1. [script.google.com](https://script.google.com) → **New project** (standalone, so the code stays private to you), paste `Code.gs`.
2. Edit the handles and tab name in `CFG` if you're not me.
3. **Project Settings → Script Properties** → add `SHEET_ID` = the ID from the sheet's URL (`/spreadsheets/d/<SHEET_ID>/edit`) and `ROLL_NO` = your Regn Num (used to stamp the "last updated" tab; skipped if unset).
4. Pick `install` in the function dropdown → **Run** → grant access. The first run backfills today's solves; after that the trigger runs on its own.

Execution logs: **Executions** in the left sidebar.

## Notes
- Same problem solved twice on the same day is logged once; re-solves on other days are logged again.
- Dates are written as `dd-MM-yyyy` text, because the sheet's US locale turns hand-typed `05-12-2026` into May 12.
- AtCoder data comes via kenkoooo, which lags AtCoder by minutes to hours.
- TUF, CSES, GeeksforGeeks and HackerRank have no usable public solve feed — log those by hand.

## Test
`node test.mjs` runs `Code.gs` in Node with stubbed Apps Script services: live API calls plus an in-memory sheet (needs `curl`). `OFFLINE=1 node test.mjs` skips the live API calls and checks only the sheet logic.
