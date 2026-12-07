# VTC CAS DOM & File Format Quirks

1. **ASP.NET WebForms Postbacks:**
   - Dropdowns (`#ctl00_ContentHolder_ddlAY`, `ddlCampus`, `ddlCourse`, `ddlYear`, `ddlClass`) and radios/checkboxes trigger `__doPostBack`, destroying the JS execution context mid-action.
   - Always use `selectDropdownIfNeeded`, `ensureChecked`, and `waitUntilCondition` from `lib/cas-browser.js`.
2. **Non-Standard Exported `.xlsx` XML:**
   - CAS exports `ModuleActivityReport.xlsx` with `xl/worksheets/sheet.xml` (instead of `sheet1.xml`) and `x:`-prefixed XML tags (`<x:row>`, `<x:c>`), which breaks `exceljs`'s default `readFile()`.
   - Attendance cells contain un-cached formulas (`=1546/60/26` = `minutes / 60 / contactHours`), `EX`, or `-`.
   - Always parse CAS exports using `lib/cas-excel-parser.js`.
3. **Study Year Mapping:**
   - The CAS `Year` dropdown (`ddlYear`) is `Year 0` (`"0"`). Actual student study year comes from the class prefix (`S1:1A` → Year 1, `S1:2B` → Year 2, `S1:3R` → Year 3).
4. **`summary.aspx` Two "Show all" Controls:**
   - `#ctl00_ContentHolder_lkbMAll` expands all Modules.
   - `#ctl00_ContentHolder_lkbAShowall` expands all Lessons/Activities for the selected module (default is `m_recent`).
5. **`timeattend.aspx` Attendance Popup Quirks:**
   - **Two side-by-side tables:** Students 1–10 are in `#AttendList1` and students 11+ are in `#AttendList2`. Always query both.
   - **Masked Student IDs:** Displayed as `XX012345X` instead of `200123456`. Match using `fullId.slice(2, -1) === maskedId.slice(2, -1)` plus normalized English/Chinese name.
   - **`#selectAll` toggles:** Clicking `#selectAll` toggles based on `#hfSelectAll`. Only click it when `hfSelectAll === "true"` to avoid accidentally deselecting everyone.
   - **`DG_Late` enablement:** `DG_Late` is disabled when `DG_Present` is unchecked and becomes enabled once `DG_Present` is checked—re-query `DG_Late:checked:not(:disabled)` after ticking Present.
   - **Dialogs:** Both `Select All` (`Would you like to select/deselect all?`) and `Save` (`Saved Successfully`) trigger browser `alert`/`confirm` dialogs.
6. **Chrome Password Manager & CDP:**
   - `launchCasBrowser()` removes `--enable-automation`, `--password-store=basic`, and `--use-mock-keychain` so Chrome's native Password Manager works in `.chrome-profile`.
   - `Setup-Login.bat` binds `--remote-debugging-address=127.0.0.1 --remote-debugging-port=19222` to avoid port `9222` collisions.
7. **1-Day Report Refresh Delay:**
   - CAS R2 (`Report on Class`) and the `summary.aspx` `Present` column (`10/19`) lag behind live `timeattend.aspx` saves (the R2 report footer states `The student attendance record is updated as at <previous day>`).
   - Wait until the next day's CAS refresh before re-exporting R2 to see newly saved attendance reflected in the Excel percentages.
8. **Co-Teaching Modules:**
   - On `summary.aspx`, a lecturer only sees the lessons/activities assigned to their own CNA account. For co-taught modules, one teacher cannot mark attendance for the co-teacher's sessions, so `take-attendance.js` flags `[SHORTFALL: ...]` if a student still cannot reach `targetPct` with this teacher's available lessons.
9. **Popup vs Same-Tab Lesson Navigation & `.loadmask`:**
   - Depending on browser/session state, clicking a lesson (`a[id$="_Label13"]`) either opens a child popup window (~1–2s per lesson) or navigates in the same tab (~15–18s per lesson because `summary.aspx` must reload and re-select the module).
   - ASP.NET UpdatePanel renders `<div class="loadmask"></div>` during postbacks; `take-attendance.js` waits for `.loadmask` to clear, re-expands `"Show all"` Modules/Lessons when needed, and verifies the target module code on every opened sheet.
