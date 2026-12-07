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
| `--target-pct` | | Auto-stop ticking each student once they reach this % (default `70`; `0` = no cap) | `--target-pct 70` |
| `--students` | | Only include these Student IDs (comma-separated) | `--students 200123456` |
| `--exclude` | | Exclude these Student IDs (comma-separated) | `--exclude 200654321` |
| `--uncheck-late` | | Uncheck `DG_Late` for matched/selected students | `--uncheck-late` |
| `--keep-late` | | Keep `DG_Late` unchanged (overrides config) | `--keep-late` |
| `--from` | | Include lessons on/after `YYYY-MM-DD` or `today` | `--from 2026-12-01` |
| `--to` | | Include lessons on/before `YYYY-MM-DD` or `today` | `--to 2026-12-07` |
| `--include-future` | | Include future-dated lessons (default skips them) | `--include-future` |
| `--limit` | | Max lesson rows per module | `--limit 2` |
| `--list` | | List all owned modules from `summary.aspx` -> Show all (no popups) | `--list` |
| `--list-lessons` | | List lesson dates/counts for target module(s) (no popups) | `--list-lessons --module ITE4116M` |
| `--list-backups` | | List available backup folders under `exports/attendance-backups/` (offline) | `--list-backups` |
| `--backup-only` | | Export lesson backups (`#Button3` `.xls` + `manifest.json`) without modifying | `--backup-only --module ITE4116M` |
| `--no-backup` | | Skip automatic pre-save backup when running `--apply` | `--no-backup` |
| `--rollback` | | Restore `DG_Present`/`DG_Late` from a backup folder or `latest` (dry-run default) | `--rollback latest --module ITE4116M --from 2026-09-10 --to 2026-09-10` |
| `--dry-run` | | Preview only, never clicks Save (default) | `--dry-run` |
| `--apply` | | Actually tick/uncheck and click Save | `--apply` |

---

## 4. `scripts/pii-excel.js`

| Flag | Short | Description | Example |
| :--- | :--- | :--- | :--- |
| `<encrypt\|decrypt>` | | Action subcommand (required) | `encrypt` |
| `--input` | `-i` | `.xlsx` file or folder to process recursively | `--input "./exports/attendance-analysis"` |
| `--out` | `-o` | Output file or folder (default adds `_encrypted` / `_decrypted`) | `--out "./protected"` |
| `--in-place` | | Overwrite input file(s) directly | `--in-place` |
| `--password` | `-p` | Password (or use `CAS_PII_PASSWORD` env var / interactive prompt) | `--password "..."` |
| `--columns` | | Comma-separated headers (default: `Student Name,Chinese Name,Student No`) | `--columns "Student Name,Student No"` |
| `--work-dir` | | Working directory | `--work-dir "."` |
| `--list` | | Print available modules from CAS `summary.aspx` | `--list` |
