# AGENTS.md — AI Agent Guide for VTC CAS Automation

This repository automates VTC Class Attendance System (`https://cas.vtc.edu.hk/`) workflows using **Node.js** + **`playwright-core`** driving locally installed Chrome (with Edge fallback).

Read this file before running, debugging, or adding scripts.

---

## 1. Repository Architecture

```text
CAS Automation/
├── .agents/skills/vtc-cas-automation/ # Workspace-scoped Antigravity Skill (SKILL.md + references/)
├── config.yaml                        # Shared report/analysis config: academicYear, semesters, targets[], outputDir
├── take-attendance.config.yaml        # Take-attendance config: modules, mode, scope, thresholdPct, uncheckLate, dateFrom/To
├── lib/
│   ├── cas-browser.js                 # Shared browser, login, campus resolution, ASP.NET postback & logging helpers
│   ├── cas-excel-parser.js            # Parses CAS non-standard exported .xlsx XML & =minutes/60/hours formulas
│   └── pii-crypto.js                  # AES-256-GCM + scryptSync PII cell encryption/decryption helper
├── scripts/
│   ├── setup-login.js                 # Opens persistent Chrome profile on port 19222 for password save / live reuse
│   ├── export-attendance-report.js    # R2: Report on Class (Class Tutor) attendance exporter (export only)
│   ├── analyze-attendance-report.js   # Standalone post-export Year 1/2/3+ Excel analyzer (offline, supports --json)
│   ├── take-attendance.js             # summary.aspx -> Show all -> lesson popup attendance taker (dry-run default, --apply to save)
│   └── pii-excel.js                   # Encrypt/decrypt PII (Student Name, Chinese Name, Student No) in .xlsx reports
├── docs/
│   ├── USAGE.md                       # End-user guide (humans)
│   └── ADDING-SCRIPTS.md              # Script authoring template & lib/cas-browser.js API
├── Run-Attendance-Report.bat          # Interactive desktop launcher for humans
├── package.json                       # npm scripts (attendance, attendance:s1..s3, attendance:all, attendance:list)
├── .gitignore                         # Ignores node_modules, .chrome-profile, exports, *.xlsx, *.log, error*.png
└── exports/                           # Ignored output root; each script writes to exports/<report-name>/
```

---

## 2. Critical Constraints & Gotchas (Read Before Executing)

1. **Interactive Login Requires the User's Desktop Session (Windows):**
   - Processes started from background/headless agent shells run in a hidden Windows session—Playwright's Chrome window **will not appear on the user's desktop** for them to type their password.
   - CAS clears `ASP.NET_SessionId` when Chrome closes. However, if the user has already opened **`Setup-Login.bat`** (which starts Chrome on `127.0.0.1:19222`) and signed in, `openCasSession()` automatically attaches over CDP and reuses that live session without re-logging in.
   - **Rule:** Never launch a script expecting the user to log into a hidden popup. Validate with `node --check`, and ask the user to run `Setup-Login.bat` / `Run-Attendance-Report.bat` from their desktop (or confirm `Setup-Login.bat` is already open and logged in before running an export).
2. **Do Not Use Sandboxed/Built-in Agent Browsers for CAS Excel Downloads:**
   - `cas.vtc.edu.hk` serves `ModuleActivityReport.xlsx` with MIME type `application/octet-stream`, which sandboxed agent browsers block (`DOWNLOAD_BLOCKED`). Always use the Playwright scripts here with local Chrome/Edge.
3. **Never Bypass Authentication or Store Credentials:**
   - Never ask for, log, or hardcode VTC CNA passwords. Users always sign in manually in the visible Chrome window (`.chrome-profile/` is local-only and gitignored).
4. **ASP.NET WebForms Postbacks (`__doPostBack`):**
   - Selecting dropdowns (`ddlAY`, `ddlCampus`, `ddlCourse`, `ddlYear`, `ddlClass`) or toggling radios/checkboxes triggers full or partial ASP.NET postbacks.
   - Always use `selectDropdownIfNeeded`, `ensureChecked`, and `waitUntilCondition` from `lib/cas-browser.js`—they catch transient `Execution context was destroyed` errors during postbacks.
   - Always navigate to reports via `openCasReportFromMenu(page, reportRowText, roleColumnIndex, readySelector, logger)` rather than `page.goto()` directly to a report `.aspx` URL.
5. **Windows-Safe Filenames:**
   - CAS class names contain `:` (e.g. `S1:1A`), which is illegal in Windows filenames. Always pass class/campus/course names through `sanitizeFilename()` (replaces `:` and `[<>:"/\\|?*]` with `_`).
   - Always save the download with its default filename first (`download.suggestedFilename()`) and then rename it via `fs.renameSync`.
6. **Student PII & Git Safety:**
   - Exported `.xlsx` files contain student names, student IDs, and attendance data. Never commit anything in `exports/`, `.chrome-profile/`, `*.xlsx`, `*.log`, or `error*.png`.

---

## 3. How to Operate Existing Scripts (Agent Checklist)

- **Inspect configuration:** Read `config.yaml` (and `take-attendance.config.yaml`) before modifying targets, semesters, or output paths.
- **Edit targets without numeric campus codes:** Prefer `"HKIIT"`, `"IVE (LWL)"`, full/partial campus names, or `"AUTO"` (auto-discovers which campus holds each course).
- **Syntax & CLI verification (safe to run from agent shell):**
  ```powershell
  node --check lib/cas-browser.js
  node --check scripts/export-attendance-report.js
  node scripts/export-attendance-report.js --help
  ```
- **Debugging a failed user run:**
  - Read `<script-name>.log` (e.g. `attendance-report.log`) in the project root for timestamped steps and stack traces.
  - Inspect `error-<script-name>.png` (e.g. `error-attendance-report.png`) to see the exact CAS page state when the failure happened.
  - Check for locked `.chrome-profile` (stale `chrome.exe` process with `CAS Automation` in its command line).

---

## 4. How to Add a New CAS Script

See `docs/ADDING-SCRIPTS.md` for the full API reference and boilerplate. Summary checklist:

1. Create `scripts/export-<report-name>.js` importing shared helpers from `../lib/cas-browser`.
2. Call `loadSharedConfig(cliArgs, { reportSubdir: '<report-name>', logFileName: '<report-name>.log', errorScreenshotName: 'error-<report-name>.png' })` so outputs, logs, and error screenshots never collide with other scripts.
3. Navigate via `ensureCasLoggedIn` + `openCasReportFromMenu`.
4. Add npm script(s) to `package.json` and a matching `Run-<Report-Name>.bat` launcher at the repo root.
5. Verify with `node --check` and `--help`, and document the new script in `README.md` and `docs/USAGE.md`.
