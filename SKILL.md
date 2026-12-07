---
name: vtc-cas-automation
description: >-
  Automates VTC Class Attendance System (cas.vtc.edu.hk) workflows using local
  Chrome/Edge via Playwright: exporting Class Tutor attendance reports (R2)
  across campuses, courses, and S1-S3; generating Year 1/2/3+ Excel analysis
  workbooks; and taking or updating student attendance on summary.aspx (ticking
  <70% students, Select All, unchecking Late, and filtering by date). Use this
  skill whenever the user asks to export CAS attendance reports, analyze CAS
  attendance Excel files, or take/update student attendance in VTC CAS.
---

# VTC CAS Automation

Automates `https://cas.vtc.edu.hk/` using local Chrome (Edge fallback) and `playwright-core`.

- **Skill code & dependencies:** This directory (`./scripts/`, `./lib/`, `./resources/`, `./references/`)
- **User data & configs (`WORK_DIR`):** Resolved via `--work-dir <path>`, `CAS_WORK_DIR`, or the current working directory.

---

## Critical Guardrails

1. **Never use the sandboxed agent browser for CAS Excel downloads:** CAS serves `ModuleActivityReport.xlsx` as `application/octet-stream`, which the agent browser blocks (`DOWNLOAD_BLOCKED`). Always use the Playwright scripts in `./scripts/`.
2. **Windows interactive login constraint:** Subprocesses launched from an agent shell run in a hidden Windows session, so Chrome windows they open are **invisible** to the user.
   - Before running any browser script (`export-attendance-report.js` or `take-attendance.js`), check if the user already has Chrome open on CDP (`127.0.0.1:19222` or `[::1]:9222`).
   - If Chrome is **not** already open and logged in, ask the user to double-click `Setup-Login.bat` in `<work-dir>` and sign in first.
3. **Prefer CLI parameters over editing YAML:** For one-off agent runs, pass explicit CLI flags (`--campus`, `--course`, `--semester`, `--module`, `--from`, `--to`, etc.) instead of modifying the user's `config.yaml` or `take-attendance.config.yaml`.
4. **Never auto-save attendance without confirmation:** Always run `take-attendance.js` in `--dry-run` mode first, show the exact lessons and student counts/names, and pass `--apply` **only** after explicit user approval.

---

## Workflows

### 1. Check Live Chrome Session (Preflight for Browser Scripts)

```powershell
Invoke-RestMethod -Uri 'http://127.0.0.1:19222/json/version' -TimeoutSec 2
```

If unavailable, check `http://[::1]:9222/json/version`. If neither responds, ask the user to double-click `Setup-Login.bat` in `<work-dir>` and sign in to CAS before continuing.

### 2. Export Attendance Reports (R2: Report on Class — Class Tutor)

Run [export-attendance-report.js](./scripts/export-attendance-report.js):

```powershell
node "<skill-dir>/scripts/export-attendance-report.js" --work-dir "<work-dir>" --campus HKIIT --course IT114115,IT314115 --semester S1 --years 0
```

- Outputs Windows-safe `.xlsx` files (replaces `:` with `_`) to `<WORK_DIR>/exports/attendance-report/<Campus>/<Course>/<Semester>/`.
- To discover available Campus & Course names/codes, pass `--list`.

### 3. Analyze Exported Attendance (Year 1, Year 2, Year 3+ Excel)

Run [analyze-attendance-report.js](./scripts/analyze-attendance-report.js) (100% offline, no browser needed):

```powershell
node "<skill-dir>/scripts/analyze-attendance-report.js" --work-dir "<work-dir>" --json
```

- Parses CAS's `=minutes/60/hours` formulas directly via [cas-excel-parser.js](./lib/cas-excel-parser.js).
- Writes formatted workbooks (`Overview`, `At-Risk (<70%)`, `Year 1`, `Year 2`, `Year 3`...) to `<WORK_DIR>/exports/attendance-analysis/`.

### 4. Take Attendance (`summary.aspx`)

Run [take-attendance.js](./scripts/take-attendance.js) — **dry-run first**:

```powershell
# Step 1: Preview (no Save)
node "<skill-dir>/scripts/take-attendance.js" --work-dir "<work-dir>" --module ITE4116M --mode below-threshold --scope overall --dry-run

# Step 2: Apply only after user confirms the dry-run output
node "<skill-dir>/scripts/take-attendance.js" --work-dir "<work-dir>" --module ITE4116M --mode below-threshold --scope overall --apply
```

- Automatically clicks **Show all** for both Modules and Lessons, skips future-dated lessons (`skipFutureLessons: true` by default), and handles both `#AttendList1` and `#AttendList2`.
- Supports `--mode select-all`, `--uncheck-late`, `--from YYYY-MM-DD`, `--to YYYY-MM-DD`, and `--config <file>`.

---

## References & Templates

- Full CLI flags & examples: [cli-reference.md](./references/cli-reference.md)
- CAS DOM selectors, ASP.NET postbacks & Excel XML quirks: [cas-dom-and-quirks.md](./references/cas-dom-and-quirks.md)
- Config templates: [config.example.yaml](./resources/config.example.yaml), [take-attendance.config.example.yaml](./resources/take-attendance.config.example.yaml)
