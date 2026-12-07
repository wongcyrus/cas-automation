# CLI Reference — `vtc-cas-automation`

All scripts accept `--work-dir <path>` (or `CAS_WORK_DIR` env var) to specify where `config.yaml`, `take-attendance.config.yaml`, `.chrome-profile/`, `exports/`, and logs live.

---

## 1. `scripts/export-attendance-report.js`

| Flag | Short | Description | Example |
| :--- | :--- | :--- | :--- |
| `--work-dir` | | Working directory with configs/exports | `--work-dir "E:\working\CAS Automation"` |
| `--semester` | `-s` | `S1`, `S2`, `S3`, comma list, or `ALL` | `--semester S1,S2` |
| `--all-semesters` | | Shortcut for `S1,S2,S3` | `--all-semesters` |
| `--campus` | | Alias (`HKIIT`, `IVE (LWL)`), name, `AUTO`, `ALL`, or code | `--campus HKIIT` |
| `--course` | `-c` | Course code(s), comma-separated, or `ALL` | `--course IT114115,IT314115` |
| `--ay` | | Academic Year value (`2026` = `2026/2027`) | `--ay 2026` |
| `--years` | | Year value(s) (`0` = `Year 0`), comma list, or `ALL` | `--years 0` |
| `--out` | | Custom output directory | `--out "D:\CAS_Exports"` |
| `--list` | | Print available Academic Years, Campuses & Courses | `--list` |

---

## 2. `scripts/analyze-attendance-report.js`

| Flag | Short | Description | Example |
| :--- | :--- | :--- | :--- |
| `--work-dir` | | Working directory | `--work-dir "E:\working\CAS Automation"` |
| `--input` | `-i` | Input folder of exported CAS Excel files | `--input ./exports/attendance-report` |
| `--out` | `-o` | Output folder for analysis workbooks | `--out ./exports/attendance-analysis` |
| `--campus` | | Filter by campus folder/name substring | `--campus HKIIT` |
| `--course` | `-c` | Filter by course code (comma-separated) | `--course IT114115` |
| `--semester` | `-s` | Filter by semester (`S1`, `S2`, `S3`, `ALL`) | `--semester S1` |
| `--threshold` | `-t` | Low-attendance warning threshold % (default `70`) | `--threshold 70` |
| `--json` | | Print machine-readable JSON summary | `--json` |

---

## 3. `scripts/take-attendance.js`

| Flag | Short | Description | Example |
| :--- | :--- | :--- | :--- |
| `--work-dir` | | Working directory | `--work-dir "E:\working\CAS Automation"` |
| `--config` | | Custom YAML/JSON config file | `--config ./take-attendance.config.yaml` |
| `--module` | `-m` | Module code(s) or `ALL` | `--module ITE4116M,ITP4124` |
| `--mode` | | `below-threshold` (default) or `select-all` | `--mode select-all` |
| `--scope` | | `<threshold%` source: `module`, `overall`, or `either` | `--scope overall` |
| `--threshold` | `-t` | Threshold percentage (default `70`) | `--threshold 70` |
| `--uncheck-late` | | Uncheck `DG_Late` for matched/selected students | `--uncheck-late` |
| `--keep-late` | | Keep `DG_Late` unchanged (overrides config) | `--keep-late` |
| `--from` | | Include lessons on/after `YYYY-MM-DD` or `today` | `--from 2026-12-01` |
| `--to` | | Include lessons on/before `YYYY-MM-DD` or `today` | `--to 2026-12-07` |
| `--include-future` | | Include future-dated lessons (default skips them) | `--include-future` |
| `--limit` | | Max lesson rows per module | `--limit 2` |
| `--dry-run` | | Preview only, never clicks Save (default) | `--dry-run` |
| `--apply` | | Actually tick/uncheck and click Save | `--apply` |
