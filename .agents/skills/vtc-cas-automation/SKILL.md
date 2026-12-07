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

- **Skill & repo root:** `../../../` (`../../../scripts/`, `../../../lib/`, `../../../resources/`)
- **User data & configs (`WORK_DIR`):** Resolved via `--work-dir <path>`, `CAS_WORK_DIR`, or the current working directory.

---

## Core Rules for the Agent

1. **Run all commands yourself — never ask the user to run `.bat`, `npm`, or `node` commands.** Treat the user as non-technical: execute every script directly (`BypassSandbox: true` for browser/network commands).
2. **Never use the sandboxed agent browser for CAS Excel downloads:** CAS serves `ModuleActivityReport.xlsx` as `application/octet-stream`, which the agent browser blocks (`DOWNLOAD_BLOCKED`). Always run the Playwright scripts in `../../../scripts/`.
3. **Handle login (Windows hidden-shell constraint):**
   - On Windows, Chrome processes launched directly by the agent's `run_command` shell run in a hidden session and are **invisible** to the user.
   - Therefore, before running any browser script (`export-attendance-report.js` or `take-attendance.js`), **always check** if a live CAS Chrome session is already open on CDP (`http://127.0.0.1:19222/json/version` or `http://[::1]:9222/json/version`).
   - **If CDP responds:** Run the browser script directly (`BypassSandbox: true`); it attaches to the user's visible Chrome window and finishes automatically.
   - **If CDP does NOT respond:** Do **not** launch Chrome from `run_command` (it will be invisible), and **do not** output a clickable `file://` link to `Setup-Login.bat` (clicking a file link in chat opens the batch source code in the editor, which confuses non-technical users). Instead, give plain-language File Explorer steps:
     *"To sign in to VTC CAS, please open Windows **File Explorer** → go to **`E:\working\CAS Automation`** (or your CAS folder) → **double-click `Setup-Login.bat`** → sign in to the Chrome window that opens (keep it open), then reply here so I can finish everything automatically."*
4. **Prefer CLI parameters over editing YAML:** For one-off runs, pass explicit CLI flags (`--campus`, `--course`, `--semester`, `--module`, `--from`, `--to`, etc.) instead of modifying `config.yaml` or `take-attendance.config.yaml`.
5. **Never auto-save attendance without confirmation:** Always run `take-attendance.js` with `--dry-run` first, show a plain-English summary of lessons and students, and pass `--apply` **only** after the user confirms.

---

## Workflows

### 1. Analyze Attendance & Show Summary

Run [analyze-attendance-report.js](../../../scripts/analyze-attendance-report.js) directly:

```powershell
node "scripts/analyze-attendance-report.js" --json
```

- If `.xlsx` files already exist under `exports/attendance-report/`, this completes offline in ~1 second—do **not** open Chrome or ask the user to log in.
- If `exports/attendance-report/` has **no** `.xlsx` files (or the user asks for *fresh/latest* CAS data), run **Workflow 2 (Export)** first, then run **Workflow 1 (Analyze)** and present the summary + links to the generated workbooks.

### 2. Export Attendance Reports (R2: Report on Class — Class Tutor)

Run [export-attendance-report.js](../../../scripts/export-attendance-report.js) directly (with `BypassSandbox: true`, `NotificationTimeoutSeconds: 300`):

```powershell
node "scripts/export-attendance-report.js" --campus HKIIT --course IT114115,IT314115 --semester S1 --years 0
```

- Outputs Windows-safe `.xlsx` files (replaces `:` with `_`) to `<WORK_DIR>/exports/attendance-report/<Campus>/<Course>/<Semester>/`.
- To discover available Campus & Course names/codes, pass `--list`.

### 3. Take Attendance (`summary.aspx`)

Run [take-attendance.js](../../../scripts/take-attendance.js) directly (with `BypassSandbox: true`) — **dry-run first**:

```powershell
# Step 1: Preview (no Save)
node "scripts/take-attendance.js" --module ITE4116M --mode below-threshold --scope overall --dry-run

# Step 2: Apply only after user confirms the preview
node "scripts/take-attendance.js" --module ITE4116M --mode below-threshold --scope overall --apply
```

- Automatically clicks **Show all** for both Modules and Lessons, skips future-dated lessons (`skipFutureLessons: true` by default), and handles both `#AttendList1` and `#AttendList2`.
- Supports `--mode select-all`, `--uncheck-late`, `--from YYYY-MM-DD`, `--to YYYY-MM-DD`, and `--config <file>`.

---

## References & Templates

- Full CLI flags & examples: [cli-reference.md](./references/cli-reference.md)
- CAS DOM selectors, ASP.NET postbacks & Excel XML quirks: [cas-dom-and-quirks.md](./references/cas-dom-and-quirks.md)
- Config templates: [config.example.yaml](../../../resources/config.example.yaml), [take-attendance.config.example.yaml](../../../resources/take-attendance.config.example.yaml)
