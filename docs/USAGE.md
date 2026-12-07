# User Guide — VTC CAS Automation

This guide explains how to set up, configure, run, and troubleshoot the VTC CAS Automation tools.

---

## 1. Prerequisites

- **Windows** with **Google Chrome** (or **Microsoft Edge**) installed
- **Node.js** (v18+ recommended)
- Install dependencies once from `E:\working\CAS Automation`:
  ```powershell
  npm install
  ```

---

## 2. One-Time Password Save & Live Session Reuse (Recommended)

Because VTC CAS expires its session cookie when Chrome closes, you can save your password once and/or keep one Chrome window open across multiple scripts:

1. Double-click **`Setup-Login.bat`** (or run `npm run setup-login`).
2. Sign in to `https://cas.vtc.edu.hk/` in the Chrome window that opens.
3. Click **Save** when Chrome offers *"Save password?"* (saved encrypted inside `.chrome-profile`).
4. **Either:**
   - **Keep Chrome open** while running `Run-Attendance-Report.bat` (or any future script)—every script automatically attaches to that open Chrome window on port `19222`, reuses your already-logged-in CAS session without re-logging in, and leaves Chrome open when finished; **or**
   - **Close Chrome**—on future runs, Chrome will autofill your saved password so you only click **Login** once.

---

## 3. Running the Attendance Report Exporter

### Option A: Double-Click Launcher (Uses `config.json` Directly)
1. Edit `config.json` with your Academic Year, Semesters (`S1`–`S3`), Campuses, and Courses.
2. Double-click **`Run-Attendance-Report.bat`**—it runs immediately with your `config.json` settings (no interactive prompts).
3. If `Setup-Login.bat` is already open and logged in, exports begin immediately; otherwise Chrome opens at `https://cas.vtc.edu.hk/` for you to click **Login**.
4. Once logged in, the script automatically:
   - Opens **Reports → Report on Class (Class Tutor)**
   - Applies the report settings:
     - **Show attendance in:** `Percentage` → `Attendance Percentage`, **Hide Exempted Modules** checked
     - **Filter By:** `Semester` (`Semester 1` / `2` / `3`)
     - **Advanced settings:** `No highlight`, **De-registered Student(s)** and **Suspended / Deferred Student(s)** checked, all other options unchecked
   - Loops through every matching class (`S1:*`, `S2:*`, or `S3:*`), clicks **Export to Excel**, downloads the default `ModuleActivityReport.xlsx`, and renames each file cleanly without `:`.

### Option B: Command Line / PowerShell

```powershell
cd "E:\working\CAS Automation"

npm run attendance             # Run using config.json
npm run attendance:s1          # Export Semester 1 only
npm run attendance:s2          # Export Semester 2 only
npm run attendance:s3          # Export Semester 3 only
npm run attendance:all         # Export S1, S2, and S3
npm run attendance:list        # Log in and list all available Campuses & Courses
```

#### One-Off Overrides (Without Editing `config.json`)
```powershell
node scripts/export-attendance-report.js --semester S2
node scripts/export-attendance-report.js --campus HKIIT --course IT114115,IT114118 --semester S1,S2
node scripts/export-attendance-report.js --campus AUTO --course IT114115 --semester ALL
node scripts/export-attendance-report.js --ay 2026 --years ALL --out "D:\Reports"
```

| Flag | Short | Description | Example |
| :--- | :--- | :--- | :--- |
| `--semester` | `-s` | Semester(s): `S1`, `S2`, `S3`, comma list, or `ALL` | `--semester S1,S2` |
| `--all-semesters` | | Shortcut for `S1,S2,S3` | `--all-semesters` |
| `--campus` | | Campus alias, name/substring, `AUTO`, `ALL`, or code | `--campus "IVE (LWL)"` |
| `--course` | `-c` | Course code(s), comma-separated, or `ALL` | `--course IT114115,IT114118` |
| `--ay` | | Academic Year value (`2026` = `2026/2027`) | `--ay 2026` |
| `--years` | | Year value(s) (`0` = `Year 0`), comma list, or `ALL` | `--years 0,1` |
| `--out` | | Custom output directory | `--out "D:\CAS_Exports"` |
| `--list` | | Log in and print all available Campuses & Courses | `--list` |
| `--help` | `-h` | Show CLI usage help | `--help` |

---

## 3. Configuring `config.json`

Edit `config.json` in the project root to set your defaults.

### Field Reference

| Field | Type | Description |
| :--- | :--- | :--- |
| `academicYear` | string | Academic year value (e.g. `"2026"` for `2026/2027`) |
| `semesters` | string[] | Semesters to export: `["S1"]`, `["S1", "S2", "S3"]`, or `"ALL"` |
| `targets` | array | List of `{ campus, courses, years }` groups to export |
| `outputDir` | string | Base export folder (default `"./exports"`; attendance script writes to `./exports/attendance-report`) |
| `groupBySubfolders` | boolean | If `true`, groups files into `<Campus>/<Course>/<Semester>/` |
| `includeCampusInFolder` | boolean | If `true`, includes readable campus folder name (e.g. `HKIIT`, `IVE_Lee_Wai_Lee`) |
| `includeCourseInFilename` | boolean | If `true`, prefixes filenames with course code (`IT114115_S1_1A.xlsx`) |

### Campus Values (No Numeric Codes Needed)

| You Can Write | What It Matches |
| :--- | :--- |
| `"HKIIT"` or `"HKIIT (LWL)"` | Hong Kong Institute of Information Technology |
| `"IVE (LWL)"`, `"IVE (TY)"`, `"IVE (ST)"`, `"IVE (TM)"`, `"IVE (CW)"`, `"IVE (MH)"`, `"IVE (KT)"`, `"IVE (HW)"` | Corresponding IVE campus |
| Any unique name/substring (e.g. `"Lee Wai Lee"`) | Matching campus in CAS dropdown |
| `"AUTO"` (or omit `"campus"`) | Automatically scans campuses to find each course |
| `"ALL"` | Exports across every campus in your account |

### Example Recipes

**1. Single Campus, Multiple Courses (S1 only):**
```json
{
  "academicYear": "2026",
  "semesters": ["S1"],
  "targets": [
    {
      "campus": "HKIIT",
      "courses": ["IT114115", "IT114118"],
      "years": ["0"]
    }
  ],
  "outputDir": "./exports",
  "groupBySubfolders": true,
  "includeCampusInFolder": true,
  "includeCourseInFilename": true
}
```

**2. Auto-Detect Campus by Course (Don't Care Which Campus):**
```json
{
  "academicYear": "2026",
  "semesters": ["S1", "S2", "S3"],
  "targets": [
    {
      "campus": "AUTO",
      "courses": ["IT114115", "IT114118"],
      "years": ["0"]
    }
  ],
  "outputDir": "./exports",
  "groupBySubfolders": true,
  "includeCampusInFolder": true,
  "includeCourseInFilename": true
}
```

**3. Multiple Campuses with Different Courses:**
```json
{
  "academicYear": "2026",
  "semesters": ["S1"],
  "targets": [
    {
      "campus": "HKIIT",
      "courses": ["IT114115"],
      "years": ["0"]
    },
    {
      "campus": "IVE (LWL)",
      "courses": ["ALL"],
      "years": ["ALL"]
    }
  ],
  "outputDir": "./exports",
  "groupBySubfolders": true,
  "includeCampusInFolder": true,
  "includeCourseInFilename": true
}
```

---

## 4. Where Exported Files Go

By default, Attendance Report exports are saved to:

```text
exports\attendance-report\<CampusName>\<CourseCode>\<Semester>\<CourseCode>_<Class>.xlsx
```

Example:
```text
exports\attendance-report\HKIIT\IT114115\S1\IT114115_S1_1A.xlsx
exports\attendance-report\HKIIT\IT114115\S1\IT114115_S1_1B.xlsx
...
```

Colons (`:`) in CAS class names (`S1:1A`) are automatically replaced with `_` (`S1_1A`) so Windows filenames are always valid.

---

## 5. Troubleshooting

| Issue | Cause & Fix |
| :--- | :--- |
| **Timed out waiting for login** | You have 5 minutes to log in after Chrome opens. Re-run `Run-Attendance-Report.bat` and sign in promptly. |
| **Chrome failed to launch / profile locked** | Close any open automation Chrome window using `.chrome-profile` and re-run. |
| **Course or Campus not found** | Run `npm run attendance:list` to print exact Campus and Course values available to your CAS account, or set `"campus": "AUTO"`. |
| **Script stopped with an error** | Check `attendance-report.log` for the exact error line and `error-attendance-report.png` for a screenshot of the page where it stopped. |
| **No classes found for `S2:` or `S3:`** | The script logs a warning and skips semesters that don't have matching classes yet rather than crashing. |
