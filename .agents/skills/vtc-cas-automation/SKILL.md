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

1. **Run all commands yourself — NEVER ask or suggest that the user run `.bat`, `npm`, `node`, or PowerShell commands** (not even as an "either run X or reply" alternative). Treat the user as non-technical: execute every script directly (`BypassSandbox: true` for browser/network commands).
2. **Never use the sandboxed agent browser for CAS Excel downloads:** CAS serves `ModuleActivityReport.xlsx` as `application/octet-stream`, which the agent browser blocks (`DOWNLOAD_BLOCKED`). Always run the Playwright scripts in `../../../scripts/`.
3. **Handle login (Windows hidden-shell constraint):**
   - On Windows, Chrome processes launched directly by the agent's `run_command` shell run in a hidden session and are **invisible** to the user.
   - Therefore, before running any browser script (`export-attendance-report.js` or `take-attendance.js`), **always check** if a live CAS Chrome session is already open on CDP (`http://127.0.0.1:19222/json/version` or `http://[::1]:9222/json/version`).
   - **If CDP responds:** Run the browser script directly (`BypassSandbox: true`); it attaches to the user's visible Chrome window and finishes automatically.
   - **If CDP does NOT respond:** Do **not** launch Chrome or `explorer.exe` from `run_command` (both run in a hidden session and will be invisible to the user), and **do not** output a clickable `file://` link to `Setup-Login.bat` (clicking a file link in chat opens the batch source code in the editor, which confuses non-technical users). Instead, give plain-language File Explorer steps:
     *"To sign in to VTC CAS, please open Windows **File Explorer** → go to **`<WORK_DIR>`** → **double-click `Setup-Login.bat`** → sign in to the Chrome window that opens (keep it open), then reply here so I can finish everything automatically."*
4. **Prefer CLI parameters over editing YAML:** For one-off runs, pass explicit CLI flags (`--campus`, `--course`, `--semester`, `--module`, `--from`, `--to`, etc.) instead of modifying `config.yaml` or `take-attendance.config.yaml`.
5. **Confirm broad updates with `--dry-run`, but honor explicit save/apply requests:**
   - If the user asks to update attendance **without** explicitly saying "save" or "apply" (e.g. *"Update ITE4116M attendance"*), always run `take-attendance.js` with `--dry-run` first, show the **source report files used** and the **per-student update plan** (each student's current %, needed hours, exact lesson dates to tick, and projected %), and **ask the user** which students/lessons to apply and whether they want a full `--backup-only` snapshot first.
   - If the user **explicitly instructs to save/apply** specific lessons or confirms after a preview (e.g. *"select all and save for 10/Sep"* or *"apply it"*), run with `--apply` directly (do **not** force another dry-run-only turn; `--apply` still saves a pre-save rollback snapshot automatically unless `--no-backup` is passed).
6. **When config files are missing (or options are unspecified), ask with generated options:**
   - Before running a workflow, check if `config.yaml` (for Export/Analysis) or `take-attendance.config.yaml` (for Take Attendance) exists in `WORK_DIR`.
   - If the config file is missing and the user did not specify the required parameters on the command, **never guess**—use `ask_question` to let the user pick from concrete, pre-populated options rather than asking open-ended questions.
   - **Discover & build available options dynamically (read from CAS when needed):**
     - **Export / Programmes (`config.yaml` missing):** Run `node "scripts/export-attendance-report.js" --list` (with `BypassSandbox: true`, `NotificationTimeoutSeconds: 300`) to read the user's actual Academic Years, Campuses, and Programmes/Courses directly from CAS, then present `ask_question` choices for Campus, Programme/Course(s), Semester (`S1`, `S2`, `S3`, `ALL`), and Year (`0`, `ALL`).
     - **Analysis (`config.yaml` missing):** Scan `exports/attendance-report/` on disk to build selectable options from the actual `<Campus>`, `<Course>`, and `<Semester>` folders found, plus warning threshold presets (`70% (Recommended)`, `75%`, `80%`).
     - **Take Attendance / Modules (`take-attendance.config.yaml` missing):** Run `node "scripts/take-attendance.js" --work-dir "<WORK_DIR>" --list` (with `BypassSandbox: true`, `NotificationTimeoutSeconds: 300`) to read the user's actual modules directly from CAS `summary.aspx` ("Show all"), then present `ask_question` choices for **Module(s)** (the discovered modules; only use `ALL` if explicitly requested), **Mode** (`below-threshold (Recommended)`, `select-all`), **Scope** (`module (Recommended)`, `overall`, `either`), **Threshold** (`70% (Recommended)`, `75%`, `80%`), **Late checkbox** (`Keep Late unchanged (Recommended)`, `Uncheck Late`), and **Date filter** (`All lessons up to today (Recommended)`, `Today only`, `Custom date range`).
   - After the user picks their options, pass them as CLI flags and offer to save a new `config.yaml` / `take-attendance.config.yaml` in `WORK_DIR` using [config.example.yaml](../../../resources/config.example.yaml) or [take-attendance.config.example.yaml](../../../resources/take-attendance.config.example.yaml) as the template.

---

## Workflows

### 1. Analyze Attendance & Show Summary

- **Always pull fresh CAS data first:** Whenever the user asks about attendance, at-risk students, or marginal cases, **always run Workflow 2 (Export)** first to pull the latest `.xlsx` reports from CAS, then run **Workflow 1 (Analyze)**—do not rely on stale cached `.xlsx` files unless the user explicitly asks for offline analysis of existing files.
- Run [analyze-attendance-report.js](../../../scripts/analyze-attendance-report.js) after exporting:

```powershell
node "scripts/analyze-attendance-report.js" --work-dir "<WORK_DIR>" --json
```

- **"Marginal case" definition (strictly module-level):** **Never care about or use overall/weighted average** when checking marginal cases—evaluate **strictly at the individual module level** only. A marginal case is any active student's **individual module** attendance that is just below 70% (`60.0%–69.9%`). Never include or flag cases `>= 70%`, and do not filter, group, or judge by overall average.
- **Include course name, module name & module lecturer contact:**
  - `parseCasAttendanceWorkbook` extracts `meta.courseFull` (full course name) and `moduleLecturers` from the `Module Lecturer(s):` footer of each CAS `.xlsx` report (with each teacher's name, role, CNA username, and `<cna>@vtc.edu.hk` email), and `analyze-attendance-report.js` writes them to the **`Module Lecturers`** sheet.
  - Because R2 `.xlsx` exports only contain module codes (not descriptive module titles), when reporting marginal/at-risk module cases, also look up the full **Module Names** from `#ctl00_ContentHolder_ddlModuleCode` on CAS **R1 (`Module/ Activity Attendance Report`, `display.aspx`)** after selecting `ddlCampus` (each option is `<CODE>-<Module Name>`).
  - Always include **Course Name**, **Module Code + Module Name**, and **Module Lecturer(s) with `<cna>@vtc.edu.hk` email** when reporting marginal or at-risk module cases.

### 2. Export Attendance Reports (R2: Report on Class — Class Tutor)

Run [export-attendance-report.js](../../../scripts/export-attendance-report.js) directly (with `BypassSandbox: true`, `NotificationTimeoutSeconds: 300`):

```powershell
node "scripts/export-attendance-report.js" --work-dir "<WORK_DIR>" --campus HKIIT --course IT114115,IT314115 --semester S1 --years 0
```

- Outputs Windows-safe `.xlsx` files (replaces `:` with `_`) to `<WORK_DIR>/exports/attendance-report/<Campus>/<Course>/<Semester>/`.
- To discover available Campus & Course names/codes, pass `--list`.

### 3. List Owned Modules & Take Attendance (`summary.aspx`)

**Important rules before opening lesson popups:**
- **Never open lesson popups across all modules unprompted.** If the user did not specify which module(s), run `--list` first (~3s, no popups) and **ask the user** which module(s), date range, and mode (`below-threshold` vs `select-all`, `uncheck-late` or not) they want. When the user says "all" for a module or backup, interpret that as **all lessons in that module** (and confirm whether to include future lessons), never all modules at once unless explicitly requested.
- **Ensure exported reports cover all classes for `below-threshold`:** Before running `take-attendance.js` in `below-threshold` mode, if `exports/attendance-report/` has no `.xlsx` files (or only a subset of classes/campuses), run **Workflow 2 (Export)** first so `<70%` students are calculated from up-to-date CAS reports. If the dry-run logs `[WARNING] ... student(s) in CAS lesson sheet(s) were NOT found in exports/attendance-report/`, alert the user that some classes are missing from the exported reports and offer to export them first.
- **Never open lesson popups just to count or list lessons.** Use `--list-lessons --module <CODE>` to read lesson dates and activity names directly from the `summary.aspx` table with zero popups (note: the `Present` column on `summary.aspx` like `10/19` is a cached/stale count and may lag behind live saved changes inside the lesson popup).

Run [take-attendance.js](../../../scripts/take-attendance.js) directly (after Browser Preflight; always pass `--work-dir "<WORK_DIR>"` when running from outside the repo root):

```powershell
# List all modules the user owns on summary.aspx -> Show all (no popups)
node "scripts/take-attendance.js" --work-dir "<WORK_DIR>" --list

# List lesson dates & counts for a specific module (no popups)
node "scripts/take-attendance.js" --work-dir "<WORK_DIR>" --list-lessons --module ITE4116M

# Preview taking attendance for a specific module (opens popups for matching dates, no Save)
node "scripts/take-attendance.js" --work-dir "<WORK_DIR>" --module ITE4116M --mode below-threshold --scope module --dry-run

# Apply only after user confirms the preview (auto-backs up each modified lesson first)
node "scripts/take-attendance.js" --work-dir "<WORK_DIR>" --module ITE4116M --mode below-threshold --scope module --apply

# List existing backup folders (offline, no Chrome needed)
node "scripts/take-attendance.js" --work-dir "<WORK_DIR>" --list-backups

# Backup all lessons of a module without modifying anything (#Button3 .xls + manifest.json)
node "scripts/take-attendance.js" --work-dir "<WORK_DIR>" --module ITE4116M --backup-only

# Rollback from a backup folder or "latest" (dry-run preview first, then --apply; supports --from / --to / --modules filters)
node "scripts/take-attendance.js" --work-dir "<WORK_DIR>" --rollback latest --module ITE4116M --from YYYY-MM-DD --to YYYY-MM-DD --dry-run
node "scripts/take-attendance.js" --work-dir "<WORK_DIR>" --rollback latest --module ITE4116M --from YYYY-MM-DD --to YYYY-MM-DD --apply
```

- Automatically clicks **Show all** for both Modules and Lessons, skips future-dated lessons (`skipFutureLessons: true` by default), and handles both `#AttendList1` and `#AttendList2`.
- In `below-threshold` mode, automatically stops ticking each student individually once their added lesson hours reach `targetPct` (default `70%`: `(targetPct/100 * contactHours) - attendedHours`), so students closer to `70%` get fewer classes than students further below.
- **Report sync delay (~1 day):** CAS's R2 Excel report (`Report on Class`) is a delayed snapshot (e.g. `updated as at` the previous day) and does **not** reflect attendance saved in `timeattend.aspx` until the next day. Never re-export R2 immediately after `--apply` expecting to verify the updated `%` in Excel.
- **Co-teaching shortfall:** Some modules are co-taught, so one teacher only sees their own assigned lessons on `summary.aspx`. If the dry-run plan shows `[SHORTFALL: ...]` (not enough unticked lessons owned by this teacher to reach `70%`), clearly remind the user that the module may be co-taught and the remaining hours belong to another teacher's sessions.
- Supports `--target-pct`, `--students`, `--exclude`, `--mode select-all`, `--uncheck-late`, `--from YYYY-MM-DD`, `--to YYYY-MM-DD`, and `--config <file>`.

### 4. Encrypt / Decrypt PII in Excel Reports (Offline — Password Required)

Run [pii-excel.js](../../../scripts/pii-excel.js) to encrypt or decrypt `Student Name`, `Chinese Name`, and `Student No` in exported/analysis `.xlsx` files using AES-256-GCM:

```powershell
# Ask the user for a password first (never invent or hardcode a password)
$env:CAS_PII_PASSWORD = "<user-password>"
node "scripts/pii-excel.js" encrypt --work-dir "<WORK_DIR>" --input "./exports/attendance-analysis"
node "scripts/pii-excel.js" decrypt --work-dir "<WORK_DIR>" --input "./exports/attendance-analysis" --in-place
Remove-Item Env:CAS_PII_PASSWORD
```

- Always ask the user for the password before encrypting/decrypting, pass it via `CAS_PII_PASSWORD` (not logged), and clear `Env:CAS_PII_PASSWORD` afterward.

---

## References & Templates

- Full CLI flags & examples: [cli-reference.md](./references/cli-reference.md)
- CAS DOM selectors, ASP.NET postbacks & Excel XML quirks: [cas-dom-and-quirks.md](./references/cas-dom-and-quirks.md)
- Config templates: [config.example.yaml](../../../resources/config.example.yaml), [take-attendance.config.example.yaml](../../../resources/take-attendance.config.example.yaml)
