# Developer & Agent Guide — Adding New CAS Scripts

This project separates shared CAS/Playwright infrastructure (`lib/cas-browser.js`) from individual report/task scripts (`scripts/*.js`).

---

## 1. Shared Helper API (`lib/cas-browser.js`)

Import only what your script needs:

```js
const {
  ROOT_DIR,
  sanitizeFilename,
  isPlaceholderOption,
  getCampusFolderName,
  parseSemesterList,
  parseCommonCliArgs,
  loadSharedConfig,
  createLogger,
  waitUntilCondition,
  waitForPageReady,
  getDropdownOptions,
  resolveOptionValue,
  selectDropdownIfNeeded,
  ensureChecked,
  launchCasBrowser,
  openCasSession,
  ensureCasLoggedIn,
  openCasReportFromMenu,
} = require('../lib/cas-browser');
```

### Key Functions

| Function | Purpose |
| :--- | :--- |
| `parseCommonCliArgs(argv)` | Parses `--semester`, `--all-semesters`, `--campus`, `--course`, `--ay`, `--years`, `--out`, `--list`, `--help`. |
| `loadSharedConfig(cliArgs, opts)` | Merges `config.json` + CLI overrides. Pass `{ reportSubdir, logFileName, errorScreenshotName }` so each script gets its own `exports/<reportSubdir>/`, `<name>.log`, and `error-<name>.png`. |
| `createLogger(logPath, title)` | Returns `{ log(msg), error(msg, err) }` that writes timestamped output to both console and log file. |
| `openCasSession(config, logger)` | Recommended entry point: attaches to an existing Chrome session on `cdpPort` (`19222`, started by `Setup-Login.bat`) if open—leaving Chrome open on `session.close()`—or launches `.chrome-profile` directly. |
| `launchCasBrowser(profileDir, logger)` | Launches visible Chrome (Edge fallback) with persistent `.chrome-profile`, native Password Manager enabled, and `acceptDownloads: true`. |
| `ensureCasLoggedIn(page, config, logger)` | Opens `https://cas.vtc.edu.hk/` and waits up to 5 minutes until user signs in (`Logout` / `Reports` link visible). |
| `openCasReportFromMenu(page, rowText, roleIdx, readySelector, logger)` | Clicks **Reports**, finds row matching `rowText` (e.g. `'Absence Report'`), clicks the `roleIdx`-th `View` link (`0` = first `View` link in that row), and waits for `readySelector`. |
| `selectDropdownIfNeeded(page, sel, target, nextSel, logger)` | Safely selects a `<select>` by code, alias, prefix, or substring; waits through ASP.NET `__doPostBack` reloads until `nextSel` is enabled. |
| `ensureChecked(page, sel, desired, logger)` | Safely checks/unchecks a radio or checkbox and waits through any postback. |
| `getDropdownOptions(page, sel)` | Returns `[{ value, text }]` from a `<select>`. Filter placeholders with `!isPlaceholderOption(opt)`. |
| `getCampusFolderName(resolvedCampus)` | Converts a CAS campus option into a clean folder name (`HKIIT`, `IVE_Lee_Wai_Lee`, etc.). |
| `waitUntilCondition(page, fn, arg, label, timeoutMs)` | Polls `page.evaluate(fn, arg)` while ignoring transient `Execution context was destroyed` errors during ASP.NET postbacks. |
| `sanitizeFilename(str)` | Replaces `:`, `/`, `\`, `*`, `?`, `"`, `<`, `>`, `|` with `_`. |

---

## 2. Template for a New Script

Create `scripts/export-<name>.js`:

```js
const fs = require('fs');
const path = require('path');
const {
  sanitizeFilename,
  parseCommonCliArgs,
  loadSharedConfig,
  createLogger,
  selectDropdownIfNeeded,
  openCasSession,
  ensureCasLoggedIn,
  openCasReportFromMenu,
} = require('../lib/cas-browser');

async function main() {
  const cliArgs = parseCommonCliArgs(process.argv.slice(2));
  const config = loadSharedConfig(cliArgs, {
    reportSubdir: 'my-report',
    logFileName: 'my-report.log',
    errorScreenshotName: 'error-my-report.png',
  });
  const logger = createLogger(config.logFile, 'CAS My Report Export');
  fs.mkdirSync(config.outputDir, { recursive: true });

  const session = await openCasSession(config, logger);
  const { page } = session;

  try {
    await ensureCasLoggedIn(page, config, logger);
    await openCasReportFromMenu(page, 'Absence Report', 0, '#ctl00_ContentHolder_ddlAY', logger);

    // 1. Select dropdowns with selectDropdownIfNeeded(...)
    // 2. Trigger download with Promise.all([page.waitForEvent('download'), click])
    // 3. Save default download filename -> fs.renameSync() using sanitizeFilename()
  } catch (err) {
    logger.error('Export failed!', err);
    await page.screenshot({ path: config.errorScreenshot, fullPage: true }).catch(() => {});
    throw err;
  } finally {
    await session.close();
  }
}

if (require.main === module) {
  main().catch((err) => {
    console.error('Fatal error:', err);
    process.exit(1);
  });
}
```

---

## 3. Checklist When Adding a New Script

1. Place the script in `scripts/export-<name>.js` with its own `reportSubdir`, `logFileName`, and `errorScreenshotName`.
2. Add npm script entries in `package.json` (e.g. `"absence": "node scripts/export-absence-report.js"`).
3. Create a matching desktop launcher `Run-<Name>.bat` in the repo root (remember: on Windows, users must launch interactively from their desktop so Chrome is visible for login).
4. Run `node --check scripts/export-<name>.js` and test `--help`.
5. Document the new script in `README.md` and `docs/USAGE.md`.
