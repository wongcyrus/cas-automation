# VTC CAS Automation (Agent Skill & CLI Toolkit)

Playwright-based automation suite and Antigravity **Agent Skill** (`vtc-cas-automation`) for the VTC Class Attendance System (`https://cas.vtc.edu.hk/`).

## Documentation

- **For Humans (Usage, Config & Troubleshooting):** [docs/USAGE.md](./docs/USAGE.md)
- **For Developers & Extending (Adding New Scripts):** [docs/ADDING-SCRIPTS.md](./docs/ADDING-SCRIPTS.md)
- **For AI Agents (Workspace Skill & Repo Rules):** [.agents/skills/vtc-cas-automation/SKILL.md](./.agents/skills/vtc-cas-automation/SKILL.md) and [AGENTS.md](./AGENTS.md)

## Quick Start (After Cloning from GitHub)

1. **Install dependencies:**
   ```powershell
   npm install
   ```
2. **Create your local YAML configs** from the tracked templates (these local files are gitignored so your course codes and settings stay private):
   ```powershell
   Copy-Item resources/config.example.yaml config.yaml
   Copy-Item resources/take-attendance.config.example.yaml take-attendance.config.yaml
   ```
3. **Open this folder as your Antigravity workspace:**
   The skill at `.agents/skills/vtc-cas-automation/SKILL.md` is automatically discovered at the workspace level—no global installation needed.
4. **Run:**
   - Double-click **`Setup-Login.bat`** and sign in to CAS (optionally save your password in Chrome's `.chrome-profile`).
   - Double-click **`Run-Attendance-Full.bat`** to export all configured classes and build Year 1/2/3+ Excel analysis workbooks, or **`Run-Take-Attendance.bat`** to preview/take attendance.

## Available Scripts

| Script | Launcher / Command | Purpose / Output |
| :--- | :--- | :--- |
| **Setup Login / Live Session** | `Setup-Login.bat` / `npm run setup-login` | Opens Chrome (`.chrome-profile` on port `19222`) so you can save your password and keep a live session open |
| **Attendance Report (R2 Class Tutor)** | `Run-Attendance-Report.bat` / `npm run attendance` | Exports to `exports\attendance-report\<Campus>\<Course>\<Semester>\` |
| **Whole-Year Analysis (Year 1, 2, 3+)** | `Run-Attendance-Analysis.bat` / `npm run analyze` | Builds Year 1/2/3+ workbooks under `exports\attendance-analysis\` |
| **Full Pipeline (Export → Analyze)** | `Run-Attendance-Full.bat` / `npm run attendance:full` | Runs export first, then analysis |
| **Take Attendance (<70% / Select All)** | `Run-Take-Attendance.bat` / `npm run take-attendance` | Opens `summary.aspx` → Show all → lesson popups; dry-run default, `--apply` to save |
| **Encrypt / Decrypt Excel PII** | `Run-PII-Protect.bat` / `npm run pii:encrypt` | Encrypts or decrypts `Student Name`, `Chinese Name`, and `Student No` using a password (AES-256-GCM) |

## Project Structure

```text
CAS Automation/
├── .agents/
│   └── skills/vtc-cas-automation/     # Workspace-level Antigravity Agent Skill
│       ├── SKILL.md
│       └── references/                # cli-reference.md, cas-dom-and-quirks.md
├── AGENTS.md                          # Repo-level agent instructions
├── LICENSE                            # MIT License
├── package.json
├── resources/                         # Tracked YAML config templates
│   ├── config.example.yaml
│   └── take-attendance.config.example.yaml
├── docs/                              # Human & developer guides
│   ├── USAGE.md
│   └── ADDING-SCRIPTS.md
├── lib/                               # Shared Playwright, CDP, YAML & Excel parser helpers
├── scripts/                           # Runnable automation scripts
└── *.bat                              # Windows desktop launchers
```
