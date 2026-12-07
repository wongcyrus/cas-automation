const fs = require('fs');
const path = require('path');
const {
  resolveWorkDir,
  sanitizeFilename,
  parseStructuredConfigFile,
  resolveConfigFile,
  parseCommonCliArgs,
  loadSharedConfig,
  createLogger,
  waitUntilCondition,
  waitForPageReady,
  openCasSession,
  ensureCasLoggedIn,
} = require('../lib/cas-browser');
const { parseCasAttendanceWorkbook } = require('../lib/cas-excel-parser');

function parseCliArgs(argv) {
  const base = parseCommonCliArgs(argv);
  const args = {
    ...base,
    configPath: null,
    inputDir: null,
    modules: null,
    mode: null,
    scope: null,
    thresholdPct: null,
    targetPct: null,
    students: null,
    excludeStudents: null,
    uncheckLate: null,
    dateFrom: null,
    dateTo: null,
    activity: null,
    skipFutureLessons: null,
    apply: null, // Safety: dry-run by default unless --apply (or config.apply=true) is set
    limitLessons: null,
    listLessons: false,
    listBackups: false,
    backupOnly: false,
    noBackup: false,
    rollbackDir: null,
  };

  for (let i = 0; i < argv.length; i++) {
    const token = argv[i];
    const next = argv[i + 1];

    if (token === '--config' && next) {
      i++;
      args.configPath = next.trim();
    } else if ((token === '--input' || token === '-i') && next) {
      i++;
      args.inputDir = next.trim();
    } else if ((token === '--module' || token === '--modules' || token === '-m') && next) {
      i++;
      args.modules = next
        .split(',')
        .map((s) => s.trim().toUpperCase())
        .filter(Boolean);
    } else if (token === '--mode' && next) {
      i++;
      const m = next.trim().toLowerCase();
      if (m !== 'below-threshold' && m !== 'select-all') {
        throw new Error(`Invalid --mode "${next}". Use "below-threshold" or "select-all".`);
      }
      args.mode = m;
    } else if (token === '--scope' && next) {
      i++;
      const sc = next.trim().toLowerCase();
      if (sc !== 'module' && sc !== 'overall' && sc !== 'either') {
        throw new Error(`Invalid --scope "${next}". Use "module", "overall", or "either".`);
      }
      args.scope = sc;
    } else if ((token === '--threshold' || token === '-t') && next) {
      i++;
      const val = parseFloat(next);
      if (!Number.isFinite(val) || val <= 0 || val > 100) {
        throw new Error(`Invalid --threshold "${next}". Must be between 1 and 100.`);
      }
      args.thresholdPct = val;
    } else if (token === '--target-pct' && next) {
      i++;
      const val = parseFloat(next);
      if (!Number.isFinite(val) || val < 0 || val > 100) {
        throw new Error(`Invalid --target-pct "${next}". Must be between 0 and 100 (0 = no cap).`);
      }
      args.targetPct = val;
    } else if (token === '--students' && next) {
      i++;
      args.students = next
        .split(',')
        .map((s) => s.trim())
        .filter(Boolean);
    } else if (token === '--exclude' && next) {
      i++;
      args.excludeStudents = next
        .split(',')
        .map((s) => s.trim())
        .filter(Boolean);
    } else if ((token === '--from' || token === '--date-from') && next) {
      i++;
      args.dateFrom = next.trim();
    } else if ((token === '--to' || token === '--date-to') && next) {
      i++;
      args.dateTo = next.trim();
    } else if (token === '--activity' && next) {
      i++;
      args.activity = next.trim();
    } else if (token === '--uncheck-late') {
      args.uncheckLate = true;
    } else if (token === '--keep-late') {
      args.uncheckLate = false;
    } else if (token === '--include-future') {
      args.skipFutureLessons = false;
    } else if (token === '--skip-future') {
      args.skipFutureLessons = true;
    } else if (token === '--limit' && next) {
      i++;
      args.limitLessons = parseInt(next, 10);
    } else if (token === '--list-lessons') {
      args.listLessons = true;
    } else if (token === '--list-backups') {
      args.listBackups = true;
    } else if (token === '--backup-only' || token === '--backup') {
      args.backupOnly = true;
    } else if (token === '--no-backup') {
      args.noBackup = true;
    } else if (token === '--rollback' && next) {
      i++;
      args.rollbackDir = next.trim();
    } else if (token === '--apply') {
      args.apply = true;
    } else if (token === '--dry-run') {
      args.apply = false;
    }
  }

  return args;
}

function printHelp() {
  console.log(`
VTC CAS Attendance Taker (summary.aspx -> Show all -> Module -> Lesson Popup)

Safety: Runs in DRY-RUN mode by default (does NOT click Save). Pass --apply to save changes.

Usage:
  node scripts/take-attendance.js [options]

Options:
      --config <file>       Config file path (default: ./take-attendance.config.yaml)
  -m, --module <list>       Module code(s) to process (e.g. ITE3101,ITP4120), or ALL
      --mode <mode>         "below-threshold" (default, ticks <threshold% students) or "select-all"
      --scope <scope>       Which <threshold% rule to use: "module" (default), "overall", or "either"
  -t, --threshold <pct>     Attendance threshold % (default: 70)
      --target-pct <pct>    Auto-stop ticking each student once they reach this % (default: 70; 0 = no cap)
      --students <list>     Only include these Student IDs (comma-separated)
      --exclude <list>      Exclude these Student IDs (comma-separated)
  -i, --input <dir>         Exported attendance Excel folder (default: ./exports/attendance-report)
      --from <YYYY-MM-DD>   Only process lessons on/after this date (also accepts "today")
      --to <YYYY-MM-DD>     Only process lessons on/before this date (also accepts "today")
      --activity <text>     Only process lessons whose activity name contains <text> (case-insensitive)
      --uncheck-late        Also uncheck the Late checkbox for matched students (or all in select-all)
      --keep-late           Do not uncheck Late checkboxes (overrides config)
      --include-future      Include future-dated lessons (default skips lessons after today)
      --limit <n>           Max lesson rows per module (useful for testing)
      --list                List all modules you own from summary.aspx -> Show all (no popups)
      --list-lessons        List lesson rows/dates/counts for target module(s) (no popups)
      --list-backups        List available backup folders under exports/attendance-backups/ (offline)
      --backup-only         Export lesson backups (#Button3 .xls + manifest.json) without modifying anything
      --no-backup           Skip automatic pre-save backup when running --apply
      --rollback <dir|latest>
                            Restore checkboxes from a backup folder or "latest" (dry-run default; add --apply to save)
      --dry-run             Preview matches without ticking or clicking Save (default)
      --apply               Actually tick checkboxes / Select All and click Save
      --list                Print available modules from CAS summary.aspx
  -h, --help                Show this help message

Defaults are loaded from take-attendance.config.yaml (if present), with CLI flags overriding.
`);
}

function walkXlsxFiles(dir) {
  const results = [];
  if (!fs.existsSync(dir)) return results;
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      results.push(...walkXlsxFiles(full));
    } else if (entry.isFile() && /\.xlsx$/i.test(entry.name) && !entry.name.startsWith('~$')) {
      results.push(full);
    }
  }
  return results.sort();
}

const MONTHS = {
  jan: 1,
  feb: 2,
  mar: 3,
  apr: 4,
  may: 5,
  jun: 6,
  jul: 7,
  aug: 8,
  sep: 9,
  oct: 10,
  nov: 11,
  dec: 12,
};

function parseFilterDate(raw) {
  if (!raw) return null;
  const text = String(raw).trim().toLowerCase();
  if (!text) return null;
  if (text === 'today') {
    const now = new Date();
    return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
  }
  const m = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (!m) {
    throw new Error(`Invalid date "${raw}". Use YYYY-MM-DD (e.g. 2026-12-03) or "today".`);
  }
  return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
}

function parseCasLessonDate(label, academicYear) {
  // CAS format: "03/Dec (Thu) 09:30" or "2026/12/03"
  const text = String(label || '').trim();
  const ddmmyyyy = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (ddmmyyyy) {
    return `${ddmmyyyy[3]}-${ddmmyyyy[2].padStart(2, '0')}-${ddmmyyyy[1].padStart(2, '0')}`;
  }

  const ddmmm = text.match(/^(\d{1,2})\/([A-Za-z]{3})\b/);
  if (!ddmmm) return null;

  const day = parseInt(ddmmm[1], 10);
  const month = MONTHS[ddmmm[2].toLowerCase()];
  if (!month) return null;

  const baseYear = parseInt(academicYear, 10) || new Date().getFullYear();
  // VTC Academic Year starts in September (Sep-Dec = baseYear, Jan-Aug = baseYear + 1)
  const year = month >= 9 ? baseYear : baseYear + 1;
  return `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
}

function getTodayYmd() {
  const now = new Date();
  return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
}

function isLessonInDateRange(lessonDateYmd, dateFromYmd, dateToYmd, skipFutureLessons) {
  const effectiveTo = skipFutureLessons
    ? dateToYmd && dateToYmd < getTodayYmd()
      ? dateToYmd
      : getTodayYmd()
    : dateToYmd;
  if (!dateFromYmd && !effectiveTo) return true;
  if (!lessonDateYmd) return false;
  if (dateFromYmd && lessonDateYmd < dateFromYmd) return false;
  if (effectiveTo && lessonDateYmd > effectiveTo) return false;
  return true;
}

function normalizeName(str) {
  return String(str || '')
    .replace(/,/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function studentMatchesRow(student, row) {
  // 1. Match masked Student ID (e.g. "200123456" vs "XX012345X")
  const fullId = String(student.studentNo || '').trim();
  const maskedId = String(row.maskedId || '').trim();
  if (fullId.length >= 6 && maskedId.length === fullId.length) {
    if (fullId.slice(2, -1) === maskedId.slice(2, -1)) {
      return true;
    }
  }

  // 2. Fallback: exact normalized English name + Chinese name (if present)
  const normStudent = normalizeName(student.name);
  const normRow = normalizeName(row.name);
  if (normStudent && normRow && normStudent === normRow) {
    if (!student.chineseName || !row.nickname || student.chineseName.trim() === row.nickname.trim()) {
      return true;
    }
  }

  return false;
}

async function loadLowAttendanceIndex(inputDir, thresholdPct, targetPct, scope, includeIds, excludeIds, logger) {
  const files = walkXlsxFiles(inputDir);
  if (files.length === 0) {
    throw new Error(
      `No exported attendance Excel files found in ${inputDir}. Run "npm run attendance" first.`
    );
  }

  const thresholdRatio = thresholdPct / 100;
  const targetRatio = targetPct > 0 ? targetPct / 100 : 0;
  const includeSet = includeIds && includeIds.length > 0 ? new Set(includeIds) : null;
  const excludeSet = excludeIds && excludeIds.length > 0 ? new Set(excludeIds) : null;
  const byModule = new Map(); // moduleCode -> Map<studentNo, studentSummary>
  const allActive = new Map(); // studentNo -> studentSummary
  const allActiveLow = new Map(); // studentNo -> studentSummary (overall weightedAvg < threshold)

  for (const filePath of files) {
    const parsed = await parseCasAttendanceWorkbook(filePath, thresholdRatio);
    for (const s of parsed.students) {
      if (!s.isActive) continue;
      if (includeSet && !includeSet.has(s.studentNo)) continue;
      if (excludeSet && excludeSet.has(s.studentNo)) continue;

      if (!allActive.has(s.studentNo)) {
        allActive.set(s.studentNo, {
          studentNo: s.studentNo,
          name: s.name,
          chineseName: s.chineseName,
          className: s.className,
          weightedAvg: s.weightedAvg,
          totalAttendedHours: s.totalAttendedHours,
          totalContactHours: s.totalContactHours,
        });
      }

      const overallLow = s.weightedAvg !== null && s.weightedAvg < thresholdRatio;
      if (overallLow && !allActiveLow.has(s.studentNo)) {
        const neededOverall =
          targetRatio > 0 && s.totalContactHours > 0
            ? Math.max(0, targetRatio * s.totalContactHours - s.totalAttendedHours)
            : Infinity;
        allActiveLow.set(s.studentNo, {
          studentNo: s.studentNo,
          name: s.name,
          chineseName: s.chineseName,
          className: s.className,
          weightedAvg: s.weightedAvg,
          attendedHours: s.totalAttendedHours,
          contactHours: s.totalContactHours,
          neededHours: neededOverall,
        });
      }

      for (const [modCode, cell] of Object.entries(s.modules)) {
        if (cell.kind !== 'attendance') continue;
        const modLow = cell.ratio < thresholdRatio;

        let include = false;
        if (scope === 'module') include = modLow;
        else if (scope === 'overall') include = overallLow;
        else include = modLow || overallLow;

        if (!include) continue;

        const baseAttended = scope === 'overall' ? s.totalAttendedHours : cell.attendedHours;
        const baseContact = scope === 'overall' ? s.totalContactHours : cell.contactHours;
        const neededHours =
          targetRatio > 0 && baseContact > 0 ? Math.max(0, targetRatio * baseContact - baseAttended) : Infinity;

        const key = modCode.toUpperCase();
        if (!byModule.has(key)) byModule.set(key, new Map());
        byModule.get(key).set(s.studentNo, {
          studentNo: s.studentNo,
          name: s.name,
          chineseName: s.chineseName,
          className: s.className,
          moduleRatio: cell.ratio,
          weightedAvg: s.weightedAvg,
          attendedHours: baseAttended,
          contactHours: baseContact,
          neededHours,
        });
      }
    }
  }

  logger.log(
    `Loaded attendance data from ${files.length} Excel file(s) (${allActive.size} active students, scope="${scope}", threshold=<${thresholdPct}%, target=${
      targetPct > 0 ? `${targetPct}%` : 'unlimited'
    }).`
  );
  return { byModule, allActive, allActiveLow, files };
}

function listBackupRuns(backupsRoot) {
  if (!fs.existsSync(backupsRoot)) return [];
  const entries = fs
    .readdirSync(backupsRoot, { withFileTypes: true })
    .filter((d) => d.isDirectory())
    .map((d) => {
      const dir = path.join(backupsRoot, d.name);
      const manifestPath = path.join(dir, 'manifest.json');
      if (!fs.existsSync(manifestPath)) return null;
      try {
        const manifest = JSON.parse(fs.readFileSync(manifestPath, 'utf8'));
        const lessons = Array.isArray(manifest.lessons) ? manifest.lessons : [];
        const modules = Array.isArray(manifest.modules)
          ? manifest.modules.map((m) => String(m).toUpperCase())
          : Array.from(new Set(lessons.map((l) => String(l.moduleCode || '').toUpperCase()).filter(Boolean)));
        return {
          name: d.name,
          dir,
          createdAt: manifest.createdAt || d.name,
          modules,
          lessonCount: lessons.length,
          firstLesson: lessons[0]?.label || '',
          lastLesson: lessons[lessons.length - 1]?.label || '',
        };
      } catch (_) {
        return null;
      }
    })
    .filter(Boolean);
  entries.sort((a, b) => String(b.createdAt).localeCompare(String(a.createdAt)));
  return entries;
}

function resolveRollbackDir(workDir, backupsRoot, rollbackArg, moduleFilters) {
  if (String(rollbackArg).trim().toLowerCase() !== 'latest') {
    return path.resolve(workDir, rollbackArg);
  }
  const runs = listBackupRuns(backupsRoot);
  const filtered =
    moduleFilters && moduleFilters.length > 0 && !moduleFilters.includes('ALL')
      ? runs.filter((r) => r.modules.some((m) => moduleFilters.includes(m)))
      : runs;
  if (filtered.length === 0) {
    throw new Error(
      `No matching backup found under ${backupsRoot}` +
        (moduleFilters && moduleFilters.length > 0 ? ` for module(s) ${moduleFilters.join(', ')}` : '')
    );
  }
  return filtered[0].dir;
}

function filterRollbackManifestLessons(allBackedLessons, moduleFilters, dateFrom, dateTo, skipFutureLessons, academicYear) {
  const lessonsByModule = new Map();
  let matchedCount = 0;
  for (const entry of allBackedLessons || []) {
    const key = String(entry.moduleCode || '').toUpperCase();
    if (moduleFilters && moduleFilters.length > 0 && !moduleFilters.includes('ALL') && !moduleFilters.includes(key)) {
      continue;
    }
    const ymd = parseCasLessonDate(entry.label, academicYear);
    if (!isLessonInDateRange(ymd, dateFrom, dateTo, skipFutureLessons)) {
      continue;
    }
    if (!lessonsByModule.has(key)) lessonsByModule.set(key, []);
    lessonsByModule.get(key).push(entry);
    matchedCount++;
  }
  return { lessonsByModule, matchedCount };
}

async function capturePopupSnapshot(popupPage) {
  return popupPage.evaluate(() => {
    const tables = [document.querySelector('#AttendList1'), document.querySelector('#AttendList2')].filter(Boolean);
    const rows = [];
    for (const tbl of tables) {
      for (const tr of Array.from(tbl.querySelectorAll('tr'))) {
        const cb = tr.querySelector('input[id$="_DG_Present"]');
        if (!cb) continue;
        const lateCb = tr.querySelector('input[id$="_DG_Late"]');
        const tds = Array.from(tr.querySelectorAll('td')).map((td) => td.innerText.replace(/\s+/g, ' ').trim());
        rows.push({
          cbId: cb.id,
          presentChecked: Boolean(cb.checked),
          presentDisabled: Boolean(cb.disabled),
          lateCbId: lateCb ? lateCb.id : null,
          lateChecked: lateCb ? Boolean(lateCb.checked) : false,
          lateDisabled: lateCb ? Boolean(lateCb.disabled) : true,
          name: tds[3] || '',
          nickname: tds[4] || '',
          maskedId: tds[5] || '',
        });
      }
    }
    return rows;
  });
}

async function exportPopupBackup(popupPage, backupDir, lessonIdx, moduleCode, lesson, logger) {
  fs.mkdirSync(backupDir, { recursive: true });
  const snapshot = await capturePopupSnapshot(popupPage);

  let exportedFile = null;
  const exportBtn = popupPage.locator('#Button3');
  if ((await exportBtn.count()) > 0) {
    try {
      const [dl] = await Promise.all([
        popupPage.waitForEvent('download', { timeout: 12000 }),
        exportBtn.click(),
      ]);
      const origName = dl.suggestedFilename() || `${moduleCode}.xls`;
      const ext = path.extname(origName) || '.xls';
      const prefix = String(lessonIdx + 1).padStart(2, '0');
      const safeLabel = sanitizeFilename(`${moduleCode}_${lesson.label}_${lesson.activity || ''}`).slice(0, 80);
      const destName = `${prefix}_${safeLabel}${ext}`;
      const destPath = path.join(backupDir, destName);
      await dl.saveAs(destPath);
      exportedFile = destName;
      logger.log(`  Backup exported -> ${destName}`);
    } catch (err) {
      logger.log(`  [WARN] Backup .xls download skipped (${err.message.split('\n')[0]}); JSON snapshot still saved.`);
    }
  }

  return {
    moduleCode,
    label: lesson.label,
    activity: lesson.activity || '',
    durationHours: lesson.durationHours,
    exportedFile,
    rows: snapshot,
  };
}

async function restoreLessonFromSnapshot(popupPage, backupLesson, args, logger) {
  await popupPage.waitForLoadState('domcontentloaded');
  await waitUntilCondition(
    popupPage,
    () => Boolean((document.querySelector('#AttendList1') || document.querySelector('#AttendList2')) && document.querySelector('#submit1')),
    null,
    `attendance sheet for rollback (${backupLesson.label})`,
    20000
  );

  const currentRows = await capturePopupSnapshot(popupPage);
  const currentById = new Map(currentRows.map((r) => [r.cbId, r]));
  const changes = [];

  for (const savedRow of backupLesson.rows || []) {
    const cur = currentById.get(savedRow.cbId);
    if (!cur || cur.presentDisabled) continue;

    const needPresentChange = cur.presentChecked !== savedRow.presentChecked;
    const needLateChange =
      savedRow.lateCbId &&
      cur.lateCbId &&
      !savedRow.lateDisabled &&
      (savedRow.presentChecked ? cur.lateChecked !== savedRow.lateChecked : false);

    if (needPresentChange || needLateChange) {
      changes.push({ cur, savedRow, needPresentChange, needLateChange });
    }
  }

  logger.log(`  Rollback "${backupLesson.label} | ${backupLesson.activity}": ${changes.length} student row(s) differ from backup.`);
  if (changes.length === 0) {
    return { restoredRows: 0, saved: false };
  }

  for (const ch of changes) {
    const desc = [];
    if (ch.needPresentChange) desc.push(`Present ${ch.cur.presentChecked}->${ch.savedRow.presentChecked}`);
    if (ch.needLateChange) desc.push(`Late ${ch.cur.lateChecked}->${ch.savedRow.lateChecked}`);
    if (!args.apply) {
      logger.log(`  [DRY-RUN] Would restore ${ch.savedRow.maskedId} (${ch.savedRow.name}): ${desc.join(', ')}`);
    } else {
      logger.log(`  Restoring ${ch.savedRow.maskedId} (${ch.savedRow.name}): ${desc.join(', ')}`);
      if (ch.needPresentChange) {
        if (ch.savedRow.presentChecked) {
          await popupPage.locator(`#${ch.savedRow.cbId}`).check();
        } else {
          await popupPage.locator(`#${ch.savedRow.cbId}`).uncheck();
        }
        await popupPage.waitForTimeout(120);
      }
      if (ch.needLateChange && ch.savedRow.presentChecked) {
        const lateLoc = popupPage.locator(`#${ch.savedRow.lateCbId}`);
        if (!(await lateLoc.isDisabled())) {
          if (ch.savedRow.lateChecked) {
            await lateLoc.check();
          } else {
            await lateLoc.uncheck();
          }
          await popupPage.waitForTimeout(120);
        }
      }
    }
  }

  if (!args.apply) {
    return { restoredRows: changes.length, saved: false };
  }

  const onDialog = async (dialog) => {
    logger.log(`  [Dialog] ${dialog.message()} -> accepting`);
    await dialog.accept().catch(() => {});
  };
  popupPage.on('dialog', onDialog);
  try {
    logger.log('  Clicking Save (#submit1)...');
    await Promise.all([
      popupPage.waitForLoadState('domcontentloaded').catch(() => {}),
      popupPage.locator('#submit1').click(),
    ]);
    await waitForPageReady(popupPage, 1000);
    return { restoredRows: changes.length, saved: true };
  } finally {
    popupPage.off('dialog', onDialog);
  }
}

async function processLessonPopup(popupPage, moduleCode, lesson, targetStudentsMap, addedHoursByStudent, backupInfo, args, logger) {
  const lessonLabel = `${lesson.label} (${lesson.durationHours}h)`;
  await popupPage.waitForLoadState('domcontentloaded');
  await waitUntilCondition(
    popupPage,
    () => Boolean((document.querySelector('#AttendList1') || document.querySelector('#AttendList2')) && document.querySelector('#submit1')),
    null,
    `attendance sheet (#AttendList1/#AttendList2) for ${lessonLabel}`,
    20000
  );

  // Auto-accept any confirm() dialogs inside the popup (e.g. Select All confirmation)
  const onDialog = async (dialog) => {
    logger.log(`  [Dialog] ${dialog.message()} -> accepting`);
    await dialog.accept().catch(() => {});
  };
  popupPage.on('dialog', onDialog);

  try {
    if (args.mode === 'select-all') {
      const selectAllState = await popupPage.evaluate(() => {
        const presentEnabled = Array.from(
          document.querySelectorAll('#AttendList1 input[id$="_DG_Present"]:not(:disabled), #AttendList2 input[id$="_DG_Present"]:not(:disabled)')
        );
        const uncheckedPresent = presentEnabled.filter((el) => !el.checked).map((el) => el.id);
        const checkedLate = Array.from(
          document.querySelectorAll('#AttendList1 input[id$="_DG_Late"]:checked, #AttendList2 input[id$="_DG_Late"]:checked')
        ).map((el) => ({
          id: el.id,
          disabled: Boolean(el.disabled),
        }));
        const hf = document.querySelector('#hfSelectAll');
        return {
          totalPresentEnabled: presentEnabled.length,
          uncheckedPresentIds: uncheckedPresent,
          checkedLate,
          hfSelectAll: hf ? hf.value : null,
        };
      });

      const enabledLateIds = selectAllState.checkedLate.filter((x) => !x.disabled).map((x) => x.id);

      if (!args.apply) {
        logger.log(
          `  [DRY-RUN] Would ensure all ${selectAllState.totalPresentEnabled} Present checkbox(es) are ticked (${selectAllState.uncheckedPresentIds.length} currently unticked)` +
            (args.uncheckLate ? `, uncheck ${enabledLateIds.length} Late checkbox(es)` : '') +
            ` and Save.`
        );
        return {
          ticked: 0,
          wouldTick: selectAllState.uncheckedPresentIds.length,
          uncheckedLate: 0,
          wouldUncheckLate: enabledLateIds.length,
          saved: false,
        };
      }

      if (selectAllState.uncheckedPresentIds.length === 0 && (!args.uncheckLate || enabledLateIds.length === 0)) {
        logger.log(`  All ${selectAllState.totalPresentEnabled} Present checkbox(es) already ticked and no Late to uncheck; skipping Save.`);
        return { ticked: 0, wouldTick: 0, uncheckedLate: 0, wouldUncheckLate: 0, saved: false };
      }

      if (backupInfo) {
        const snap = await exportPopupBackup(popupPage, backupInfo.dir, backupInfo.lessonIdx, moduleCode, lesson, logger);
        backupInfo.entries.push(snap);
      }

      let tickedCount = 0;
      if (selectAllState.uncheckedPresentIds.length > 0) {
        if (String(selectAllState.hfSelectAll).toLowerCase() === 'true' && (await popupPage.locator('#selectAll').count()) > 0) {
          logger.log(`  Clicking "Select All" (${selectAllState.uncheckedPresentIds.length} unticked of ${selectAllState.totalPresentEnabled})...`);
          await popupPage.locator('#selectAll').click();
          await popupPage.waitForTimeout(600);
          tickedCount = selectAllState.uncheckedPresentIds.length;
        } else {
          for (const id of selectAllState.uncheckedPresentIds) {
            logger.log(`  Ticking Present -> #${id}`);
            await popupPage.locator(`#${id}`).check();
            await popupPage.waitForTimeout(100);
            tickedCount++;
          }
        }
      }

      let uncheckedLate = 0;
      if (args.uncheckLate) {
        // Re-query after Select All in case enabling Present also enabled Late checkboxes
        const lateIdsNow = await popupPage
          .locator('#AttendList1 input[id$="_DG_Late"]:checked:not(:disabled), #AttendList2 input[id$="_DG_Late"]:checked:not(:disabled)')
          .evaluateAll((els) => els.map((e) => e.id).filter(Boolean));
        for (const lateId of lateIdsNow) {
          logger.log(`  Unchecking Late -> #${lateId}`);
          await popupPage.locator(`#${lateId}`).uncheck();
          await popupPage.waitForTimeout(100);
          uncheckedLate++;
        }
      }

      logger.log('  Clicking Save (#submit1)...');
      await Promise.all([
        popupPage.waitForLoadState('domcontentloaded').catch(() => {}),
        popupPage.locator('#submit1').click(),
      ]);
      await waitForPageReady(popupPage, 1000);
      return {
        ticked: tickedCount,
        wouldTick: selectAllState.uncheckedPresentIds.length,
        uncheckedLate,
        wouldUncheckLate: enabledLateIds.length,
        saved: true,
      };
    }

    // Mode: below-threshold (tick matching <70% students one by one)
    const rows = await popupPage.evaluate(() => {
      const tables = [document.querySelector('#AttendList1'), document.querySelector('#AttendList2')].filter(Boolean);
      const allRows = [];
      for (const tbl of tables) {
        for (const tr of Array.from(tbl.querySelectorAll('tr'))) {
          const cb = tr.querySelector('input[id$="_DG_Present"]');
          if (!cb) continue;
          const lateCb = tr.querySelector('input[id$="_DG_Late"]');
          const tds = Array.from(tr.querySelectorAll('td')).map((td) => td.innerText.replace(/\s+/g, ' ').trim());
          allRows.push({
            cbId: cb.id,
            checked: Boolean(cb.checked),
            disabled: Boolean(cb.disabled),
            lateCbId: lateCb ? lateCb.id : null,
            lateChecked: lateCb ? Boolean(lateCb.checked) : false,
            lateDisabled: lateCb ? Boolean(lateCb.disabled) : true,
            name: tds[3] || '',
            nickname: tds[4] || '',
            maskedId: tds[5] || '',
          });
        }
      }
      return allRows;
    });

    const targetList = targetStudentsMap ? Array.from(targetStudentsMap.values()) : [];
    const allActiveList = Array.isArray(args.allActiveStudents) ? args.allActiveStudents : [];
    const matchedToTick = [];
    const matchedToUncheckLate = [];
    const unmatchedRows = [];
    let alreadyCheckedCount = 0;

    for (const row of rows) {
      if (allActiveList.length > 0 && !allActiveList.some((st) => studentMatchesRow(st, row))) {
        unmatchedRows.push({ maskedId: row.maskedId, name: row.name });
      }
      const matchedStudent = targetList.find((st) => studentMatchesRow(st, row));
      if (!matchedStudent) continue;

      if (row.disabled) {
        logger.log(`  [SKIP disabled] ${matchedStudent.studentNo} ${matchedStudent.name}`);
      } else if (row.checked) {
        alreadyCheckedCount++;
      } else {
        const alreadyAdded = addedHoursByStudent.get(matchedStudent.studentNo) || 0;
        const remainingNeeded = matchedStudent.neededHours - alreadyAdded;
        if (args.targetPct > 0 && remainingNeeded <= 0) {
          // Student already reached targetPct from earlier lessons in this run
        } else {
          matchedToTick.push({ row, student: matchedStudent, remainingNeeded });
        }
      }

      if (args.uncheckLate && row.lateCbId && row.lateChecked && !row.lateDisabled) {
        matchedToUncheckLate.push({ row, student: matchedStudent });
      }
    }

    logger.log(
      `  Popup "${lessonLabel}": ${rows.length} rows | ${matchedToTick.length} to tick | ${alreadyCheckedCount} already ticked` +
        (args.uncheckLate ? ` | ${matchedToUncheckLate.length} Late to uncheck` : '')
    );

    if (matchedToTick.length === 0 && matchedToUncheckLate.length === 0) {
      return {
        ticked: 0,
        wouldTick: 0,
        uncheckedLate: 0,
        wouldUncheckLate: 0,
        alreadyChecked: alreadyCheckedCount,
        unmatchedRows,
        saved: false,
      };
    }

    const plannedTicks = [];
    for (const { row, student, remainingNeeded } of matchedToTick) {
      const pctStr =
        args.scope === 'overall' || student.moduleRatio === undefined
          ? `overall=${student.weightedAvg !== null ? (student.weightedAvg * 100).toFixed(1) + '%' : 'N/A'}`
          : `${moduleCode}=${(student.moduleRatio * 100).toFixed(1)}%`;
      const needStr = Number.isFinite(remainingNeeded) ? `, need=${remainingNeeded.toFixed(1)}h, +${lesson.durationHours}h` : '';
      if (!args.apply) {
        logger.log(`  [DRY-RUN] Would tick ${student.studentNo} (${student.name}, ${student.className}, ${pctStr}${needStr}) -> #${row.cbId}`);
      } else {
        logger.log(`  Ticking ${student.studentNo} (${student.name}, ${student.className}, ${pctStr}${needStr}) -> #${row.cbId}`);
        await popupPage.locator(`#${row.cbId}`).check();
        await popupPage.waitForTimeout(150);
      }
      addedHoursByStudent.set(student.studentNo, (addedHoursByStudent.get(student.studentNo) || 0) + lesson.durationHours);
      plannedTicks.push({ student, lessonLabel: lesson.label, durationHours: lesson.durationHours, cbId: row.cbId });
    }

    const plannedUncheckLates = [];
    for (const { row, student } of matchedToUncheckLate) {
      if (!args.apply) {
        logger.log(`  [DRY-RUN] Would uncheck Late for ${student.studentNo} (${student.name}) -> #${row.lateCbId}`);
      } else {
        logger.log(`  Unchecking Late for ${student.studentNo} (${student.name}) -> #${row.lateCbId}`);
        await popupPage.locator(`#${row.lateCbId}`).uncheck();
        await popupPage.waitForTimeout(150);
      }
      plannedUncheckLates.push({ student, lessonLabel: lesson.label, lateCbId: row.lateCbId });
    }

    const matchedStudentsSummary = new Map();
    for (const { student } of [...matchedToTick, ...matchedToUncheckLate]) {
      if (!matchedStudentsSummary.has(student.studentNo)) {
        matchedStudentsSummary.set(student.studentNo, student);
      }
    }

    if (!args.apply) {
      return {
        ticked: 0,
        wouldTick: matchedToTick.length,
        uncheckedLate: 0,
        wouldUncheckLate: matchedToUncheckLate.length,
        alreadyChecked: alreadyCheckedCount,
        matchedStudents: Array.from(matchedStudentsSummary.values()),
        unmatchedRows,
        plannedTicks,
        plannedUncheckLates,
        saved: false,
      };
    }

    if (backupInfo && (matchedToTick.length > 0 || matchedToUncheckLate.length > 0)) {
      const snap = await exportPopupBackup(popupPage, backupInfo.dir, backupInfo.lessonIdx, moduleCode, lesson, logger);
      backupInfo.entries.push(snap);
    }

    logger.log('  Clicking Save (#submit1)...');
    await Promise.all([
      popupPage.waitForLoadState('domcontentloaded').catch(() => {}),
      popupPage.locator('#submit1').click(),
    ]);
    await waitForPageReady(popupPage, 1000);
    return {
      ticked: matchedToTick.length,
      wouldTick: matchedToTick.length,
      uncheckedLate: matchedToUncheckLate.length,
      wouldUncheckLate: matchedToUncheckLate.length,
      alreadyChecked: alreadyCheckedCount,
      matchedStudents: Array.from(matchedStudentsSummary.values()),
      unmatchedRows,
      plannedTicks,
      plannedUncheckLates,
      saved: true,
    };
  } finally {
    popupPage.off('dialog', onDialog);
  }
}

async function waitForLoadMaskGone(page, timeoutMs = 15000) {
  await waitUntilCondition(
    page,
    () => {
      const masks = Array.from(document.querySelectorAll('.loadmask'));
      return masks.every((m) => m.offsetParent === null || getComputedStyle(m).display === 'none' || getComputedStyle(m).visibility === 'hidden');
    },
    null,
    'CAS loadmask to clear',
    timeoutMs
  ).catch(() => {});
}

async function ensureAllModulesShown(page) {
  await waitForLoadMaskGone(page);
  const showAllBtn = page.locator('#ctl00_ContentHolder_lkbMAll');
  if ((await showAllBtn.count()) > 0) {
    await showAllBtn.click({ timeout: 10000 });
    await waitUntilCondition(
      page,
      () => {
        const masks = Array.from(document.querySelectorAll('.loadmask'));
        const masked = masks.some((m) => m.offsetParent !== null && getComputedStyle(m).display !== 'none');
        if (masked) return false;
        return document.querySelector('#ctl00_ContentHolder_hidMFilterFlag')?.value === 'm_all';
      },
      null,
      'All Modules (hidMFilterFlag=m_all)',
      20000
    );
    await waitForPageReady(page, 400);
  }
}

async function selectModuleAndShowAll(page, mod, logger, targetLesson = null) {
  await ensureAllModulesShown(page);
  await waitForLoadMaskGone(page);
  const modLinkId = await page.evaluate((code) => {
    const links = Array.from(document.querySelectorAll('a[id*="Linkbutton2"]'));
    const match = links.find((a) => (a.textContent || '').trim().toUpperCase() === code.toUpperCase());
    return match ? match.id : null;
  }, mod.code);
  if (!modLinkId) {
    throw new Error(`Module ${mod.code} not found on summary.aspx after Show all.`);
  }
  await page.locator(`#${modLinkId}`).click();
  await waitUntilCondition(
    page,
    (code) => {
      const masks = Array.from(document.querySelectorAll('.loadmask'));
      const masked = masks.some((m) => m.offsetParent !== null && getComputedStyle(m).display !== 'none');
      if (masked) return false;
      const tbl = document.querySelector('#ctl00_ContentHolder_Test');
      if (!tbl) return false;
      const labels = Array.from(tbl.querySelectorAll('a[id$="_Label16"]'));
      if (labels.some((el) => (el.textContent || '').toUpperCase().includes(code.toUpperCase()))) {
        return true;
      }
      // Handle modules with "Recent Activities (0)" before clicking "Show all"
      const bodyText = (document.body.innerText || '').toUpperCase();
      return bodyText.includes(`${code.toUpperCase()} - `) && bodyText.includes('RECENT ACTIVITIES (0)');
    },
    mod.code,
    `lesson table for ${mod.code}`,
    15000
  );
  await waitForLoadMaskGone(page);
  await waitForPageReady(page, 500);

  if (targetLesson) {
    const alreadyVisible = await page.evaluate((target) => {
      const tbl = document.querySelector('#ctl00_ContentHolder_Test');
      if (!tbl) return false;
      return Array.from(tbl.querySelectorAll('tr')).some((tr) => {
        const lbl = (tr.querySelector('a[id$="_Label13"]')?.textContent || '').trim();
        const act = (tr.querySelector('a[id$="_Label16"]')?.textContent || '').trim();
        return lbl === target.label && (!target.activity || act === target.activity);
      });
    }, targetLesson);
    if (alreadyVisible) return;
  }

  // Expand "Show all" for Lessons/Activities if only recent lessons are shown
  const showAllLessonsBtn = page.locator('#ctl00_ContentHolder_lkbAShowall');
  if ((await showAllLessonsBtn.count()) > 0) {
    logger.log(`Clicking "Show all" lessons for ${mod.code}...`);
    const isAllShown = () => {
      const masks = Array.from(document.querySelectorAll('.loadmask'));
      const masked = masks.some((m) => m.offsetParent !== null && getComputedStyle(m).display !== 'none');
      if (masked) return false;
      return (
        document.querySelector('#ctl00_ContentHolder_hidAFilterFlag')?.value === 'm_all' ||
        !document.querySelector('#ctl00_ContentHolder_lkbAShowall')
      );
    };
    await showAllLessonsBtn.click({ timeout: 10000 }).catch(() => {});
    try {
      await waitUntilCondition(
        page,
        isAllShown,
        null,
        `All Activities for ${mod.code} (hidAFilterFlag=m_all)`,
        15000
      );
    } catch (err) {
      const alreadyShown = await page.evaluate(isAllShown).catch(() => false);
      if (!alreadyShown && (await showAllLessonsBtn.count()) > 0) {
        logger.log(`Retrying "Show all" lessons click for ${mod.code}...`);
        await waitForLoadMaskGone(page);
        await showAllLessonsBtn.click({ timeout: 10000 }).catch(() => {});
        await waitUntilCondition(
          page,
          isAllShown,
          null,
          `All Activities for ${mod.code} (hidAFilterFlag=m_all)`,
          15000
        );
      } else if (!alreadyShown) {
        throw err;
      }
    }
    await waitForPageReady(page, 400);
  }
}

async function openLessonSheet(context, page, lessonId, label, modCode) {
  const beforeUrl = page.url();
  const popupPromise = context
    .waitForEvent('page', { timeout: 20000 })
    .then((p) => ({ kind: 'popup', targetPage: p }))
    .catch(() => null);
  const sameTabPromise = waitUntilCondition(
    page,
    (prev) =>
      window.location.href !== prev &&
      Boolean((document.querySelector('#AttendList1') || document.querySelector('#AttendList2')) && document.querySelector('#Button3')),
    beforeUrl,
    `lesson attendance sheet (${label})`,
    20000
  )
    .then(() => ({ kind: 'same-tab', targetPage: page }))
    .catch(() => null);

  await page.locator(`#${lessonId}`).click();
  let opened = await Promise.race([popupPromise, sameTabPromise]);
  if (!opened) {
    opened = await Promise.all([popupPromise, sameTabPromise]).then((res) => res.find(Boolean) || null);
  }
  if (!opened) {
    throw new Error(`Timed out waiting for lesson sheet (${modCode} | ${label}) to open in popup or same tab.`);
  }
  const lessonPage = opened.targetPage;
  await lessonPage.waitForLoadState('domcontentloaded');
  await waitUntilCondition(
    lessonPage,
    () => Boolean((document.querySelector('#AttendList1') || document.querySelector('#AttendList2')) && document.querySelector('#Button3')),
    null,
    `attendance sheet (${modCode} | ${label})`,
    20000
  );
  const openedModuleText = await lessonPage.evaluate(() => (document.body?.innerText || '').slice(0, 600));
  if (!openedModuleText.toUpperCase().includes(modCode.toUpperCase())) {
    throw new Error(
      `Module mismatch on opened attendance sheet! Expected ${modCode}, got: ${openedModuleText.replace(/\s+/g, ' ').slice(0, 140)}`
    );
  }
  return opened;
}

async function main() {
  const args = parseCliArgs(process.argv.slice(2));
  if (args.help) {
    printHelp();
    return;
  }

  const config = loadSharedConfig(
    { ...args, listOptions: true },
    {
      logFileName: 'take-attendance.log',
      errorScreenshotName: 'error-take-attendance.png',
    }
  );
  const workDir = config.workDir || resolveWorkDir(args.workDir);
  const takeCfgPath = args.configPath
    ? path.resolve(workDir, args.configPath)
    : resolveConfigFile(path.join(workDir, 'take-attendance.config'));
  let fileTakeCfg = {};
  if (takeCfgPath && fs.existsSync(takeCfgPath)) {
    fileTakeCfg = parseStructuredConfigFile(takeCfgPath);
  } else if (args.configPath) {
    throw new Error(`Take-attendance config file not found: ${takeCfgPath}`);
  }
  const takeCfg = { ...(config.takeAttendance || {}), ...fileTakeCfg };

  const mode = args.mode || takeCfg.mode || 'below-threshold';
  const scope = args.scope || takeCfg.scope || 'module';
  const thresholdPct = args.thresholdPct ?? takeCfg.thresholdPct ?? 70;
  const targetPct = args.targetPct ?? takeCfg.targetPct ?? 70;
  const includeStudents = args.students || (Array.isArray(takeCfg.students) ? takeCfg.students.map(String) : null);
  const excludeStudents =
    args.excludeStudents || (Array.isArray(takeCfg.excludeStudents) ? takeCfg.excludeStudents.map(String) : null);
  const uncheckLate = args.uncheckLate ?? Boolean(takeCfg.uncheckLate);
  const skipFutureLessons = args.skipFutureLessons ?? (takeCfg.skipFutureLessons !== false);
  const applyChanges = args.apply ?? Boolean(takeCfg.apply);
  const dateFrom = parseFilterDate(args.dateFrom ?? takeCfg.dateFrom);
  const dateTo = parseFilterDate(args.dateTo ?? takeCfg.dateTo);
  const inputDir = args.inputDir
    ? path.resolve(workDir, args.inputDir)
    : path.join(config.baseOutputDir, takeCfg.inputSubdir || 'attendance-report');
  const configuredModules = Array.isArray(takeCfg.modules)
    ? takeCfg.modules.map((m) => String(m).trim().toUpperCase()).filter(Boolean)
    : null;
  const moduleFilters = args.modules || configuredModules;
  const summaryUrl = new URL(takeCfg.summaryPath || 'summary.aspx', config.casUrl).toString();

  const effectiveArgs = { ...args, apply: applyChanges, mode, scope, thresholdPct, targetPct, uncheckLate, inputDir, dateFrom, dateTo };
  const logger = createLogger(config.logFile, 'CAS Take Attendance');
  const backupsRoot = path.join(config.baseOutputDir, 'attendance-backups');

  if (args.listBackups) {
    const runs = listBackupRuns(backupsRoot);
    if (runs.length === 0) {
      logger.log(`No backup folders with manifest.json found under ${backupsRoot}`);
    } else {
      logger.log(`\nAvailable attendance backups (${runs.length}) under ${backupsRoot}:`);
      for (const r of runs) {
        const range = r.firstLesson && r.lastLesson ? `${r.firstLesson} .. ${r.lastLesson}` : 'N/A';
        logger.log(
          `  - ${r.name} | Modules: ${r.modules.join(', ') || 'N/A'} | Lessons: ${r.lessonCount} | Range: ${range}`
        );
      }
    }
    return;
  }

  const dateRangeLabel = `${dateFrom || '*'} .. ${
    skipFutureLessons ? (dateTo && dateTo < getTodayYmd() ? dateTo : `${getTodayYmd()} (no future)`) : dateTo || '*'
  }`;
  logger.log(`Config: ${takeCfgPath && fs.existsSync(takeCfgPath) ? path.basename(takeCfgPath) : 'config.yaml (fallback)'}`);
  logger.log(
    `Mode: ${mode} | Scope: ${scope} | Threshold: <${thresholdPct}% | Target: ${targetPct > 0 ? `${targetPct}%` : 'unlimited'} | Uncheck Late: ${uncheckLate} | Dates: ${dateRangeLabel} | Apply: ${
      applyChanges ? 'YES (LIVE SAVE)' : 'NO (DRY-RUN)'
    }`
  );

  let attendanceIndex = { byModule: new Map(), allActive: new Map(), files: [] };
  if (!args.listOptions && !args.listLessons && !args.backupOnly && !args.rollbackDir && mode === 'below-threshold') {
    attendanceIndex = await loadLowAttendanceIndex(
      inputDir,
      thresholdPct,
      targetPct,
      scope,
      includeStudents,
      excludeStudents,
      logger
    );
    effectiveArgs.allActiveStudents = Array.from(attendanceIndex.allActive.values());
  }

  const session = await openCasSession(config, logger);
  const { context, page } = session;

  try {
    logger.log(`Opening ${summaryUrl}...`);
    await page.goto(summaryUrl, { waitUntil: 'domcontentloaded' });
    await ensureCasLoggedIn(page, config, logger);
    await waitForPageReady(page, 800);

    await ensureAllModulesShown(page);

    const modules = await page.evaluate(() => {
      return Array.from(document.querySelectorAll('a[id*="Linkbutton2"]')).map((a) => ({
        id: a.id,
        code: (a.textContent || '').trim(),
        rowText: a.closest('tr') ? a.closest('tr').innerText.replace(/\s+/g, ' ').trim() : '',
      }));
    });

    if (args.listOptions) {
      const owned = modules.filter((m) => m.code && m.code.toLowerCase() !== 'other modules');
      logger.log(`\nOwned modules (${owned.length}):`);
      for (const m of owned) {
        logger.log(`  - ${m.rowText || m.code}`);
      }
      return;
    }

    // Handle --rollback <backup-dir|latest>
    if (args.rollbackDir) {
      const resolvedBackupDir = resolveRollbackDir(workDir, backupsRoot, args.rollbackDir, args.modules);
      const manifestPath = path.join(resolvedBackupDir, 'manifest.json');
      if (!fs.existsSync(manifestPath)) {
        throw new Error(`Backup manifest not found: ${manifestPath}`);
      }
      const manifest = JSON.parse(fs.readFileSync(manifestPath, 'utf8'));
      const allBackedLessons = manifest.lessons || [];
      const { lessonsByModule, matchedCount: matchedRollbackLessons } = filterRollbackManifestLessons(
        allBackedLessons,
        args.modules,
        dateFrom,
        dateTo,
        skipFutureLessons,
        config.academicYear
      );

      logger.log(
        `Loaded rollback manifest (${allBackedLessons.length} lesson(s); ${matchedRollbackLessons} matching ${dateRangeLabel}) from: ${resolvedBackupDir}`
      );
      if (matchedRollbackLessons === 0) {
        logger.log('No backed-up lessons match the current module/date filter.');
        return;
      }
      let totalRestored = 0;
      let totalSavedRollback = 0;

      for (const [modCode, backedLessons] of lessonsByModule.entries()) {
        const mod = modules.find((m) => m.code.toUpperCase() === modCode);
        if (!mod) {
          logger.log(`Module ${modCode} not found on summary.aspx; skipping.`);
          continue;
        }
        await selectModuleAndShowAll(page, mod, logger);

        const liveLessons = await page.evaluate(() => {
          const tbl = document.querySelector('#ctl00_ContentHolder_Test');
          if (!tbl) return [];
          return Array.from(tbl.querySelectorAll('tr'))
            .map((tr) => {
              const a = tr.querySelector('a[id$="_Label13"]');
              if (!a) return null;
              return {
                id: a.id,
                label: (a.textContent || '').trim(),
                activity: tr.querySelector('a[id$="_Label16"]')?.textContent?.trim() || '',
              };
            })
            .filter(Boolean);
        });

        for (const bl of backedLessons) {
          const match = liveLessons.find((l) => l.label === bl.label && (!bl.activity || l.activity === bl.activity));
          if (!match) {
            logger.log(`Could not find live lesson row for ${modCode} | ${bl.label} | ${bl.activity}`);
            continue;
          }
          const opened = await openLessonSheet(context, page, match.id, bl.label, mod.code);
          const lessonPage = opened.targetPage;
          try {
            const res = await restoreLessonFromSnapshot(lessonPage, bl, effectiveArgs, logger);
            totalRestored += res.restoredRows;
            if (res.saved) totalSavedRollback++;
          } finally {
            if (opened.kind === 'popup') {
              await lessonPage.close().catch(() => {});
            } else {
              await page.goto(summaryUrl, { waitUntil: 'domcontentloaded' });
              const nextBl = backedLessons[backedLessons.indexOf(bl) + 1] || null;
              await selectModuleAndShowAll(page, mod, logger, nextBl);
            }
          }
          await waitForPageReady(page, 500);
        }
      }

      logger.log('\n============================================================');
      logger.log(
        `ROLLBACK DONE (${applyChanges ? 'APPLIED' : 'DRY-RUN'})! Rows ${applyChanges ? 'restored' : 'to restore'}: ${totalRestored} | Saved popups: ${totalSavedRollback}`
      );
      logger.log('============================================================');
      return;
    }

    if (args.listOptions) {
      const availableModules = modules
        .map((m) => m.code)
        .filter((code) => code && code.toLowerCase() !== 'other modules');
      logger.log('\nAvailable Modules on summary.aspx:');
      for (const code of availableModules) {
        logger.log(`  - ${code}`);
      }
      return;
    }

    if (!moduleFilters || moduleFilters.length === 0) {
      const available = modules
        .map((m) => m.code)
        .filter((code) => code && code.toLowerCase() !== 'other modules');
      throw new Error(
        `No module specified. Pass --modules <CODE> (e.g. --modules ITE4116M) or set modules in take-attendance.config.yaml. Available: ${available.join(', ')}`
      );
    }

    const targetModules = modules.filter((m) => {
      if (m.code.toLowerCase() === 'other modules') return false;
      if (moduleFilters.includes('ALL')) return true;
      return moduleFilters.includes(m.code.toUpperCase());
    });

    if (targetModules.length === 0) {
      throw new Error(`No matching modules found. Available: ${modules.map((m) => m.code).join(', ')}`);
    }

    logger.log(`Target modules (${targetModules.length}): ${targetModules.map((m) => m.code).join(', ')}`);

    let totalLessonsVisited = 0;
    let totalSaved = 0;
    let totalTicked = 0;
    let totalWouldTick = 0;
    let totalUncheckedLate = 0;
    let totalWouldUncheckLate = 0;
    const allMatchedStudents = new Map();
    const unmatchedStudentMap = new Map();
    const studentPlanMap = new Map(); // studentNo -> { student, ticks: [], uncheckLates: [], addedHours: 0 }

    const backupStamp = new Date().toISOString().replace(/[:.]/g, '-').slice(0, 19);
    const backupRunDir =
      args.backupOnly || (applyChanges && !args.noBackup)
        ? path.join(config.baseOutputDir, 'attendance-backups', `${backupStamp}_${targetModules.map((m) => sanitizeFilename(m.code)).join('-')}`)
        : null;
    const backupEntries = [];

    for (const mod of targetModules) {
      logger.log(`\n============================================================`);
      logger.log(`Module: ${mod.code}`);
      logger.log(`============================================================`);

      const modTargets =
        scope === 'overall' ? attendanceIndex.allActiveLow : attendanceIndex.byModule.get(mod.code.toUpperCase());
      if (!args.listLessons && !args.backupOnly && mode === 'below-threshold') {
        const count = modTargets ? modTargets.size : 0;
        logger.log(`Students <${thresholdPct}% for ${mod.code} (scope=${scope}): ${count}`);
        if (count === 0) {
          logger.log(`Skipping ${mod.code} (no matching students below ${thresholdPct}%).`);
          continue;
        }
      }

      await selectModuleAndShowAll(page, mod, logger);

      const lessonLinks = await page.evaluate(() => {
        const tbl = document.querySelector('#ctl00_ContentHolder_Test');
        if (!tbl) return [];
        return Array.from(tbl.querySelectorAll('tr'))
          .map((tr) => {
            const a = tr.querySelector('a[id$="_Label13"]');
            if (!a) return null;
            const status = tr.querySelector('a[id$="_Label11"]')?.textContent?.trim() || '';
            const activity = tr.querySelector('a[id$="_Label16"]')?.textContent?.trim() || '';
            const durText = tr.querySelector('a[id$="_LinkButton1"]')?.textContent?.trim() || tr.innerText || '';
            const durMatch = durText.match(/\(([0-9.]+)\s*hr/i);
            const durationHours = durMatch ? parseFloat(durMatch[1]) : 2;
            return {
              id: a.id,
              label: (a.textContent || '').trim(),
              status,
              activity,
              durationHours,
            };
          })
          .filter(Boolean);
      });

      const activityFilter = (args.activity || '').trim().toLowerCase();
      const filteredLessons = lessonLinks.filter((l) => {
        const ymd = parseCasLessonDate(l.label, config.academicYear);
        if (!isLessonInDateRange(ymd, dateFrom, dateTo, skipFutureLessons)) return false;
        if (activityFilter && !(l.activity || '').toLowerCase().includes(activityFilter)) return false;
        return true;
      });

      if (args.listLessons) {
        logger.log(`Lessons for ${mod.code}: ${lessonLinks.length} total | ${filteredLessons.length} matching (${dateRangeLabel}):`);
        for (const l of filteredLessons) {
          logger.log(`  - ${l.label} | cached table count: ${l.status} | ${l.activity}`);
        }
        continue;
      }

      const lessonsToProcess = args.limitLessons ? filteredLessons.slice(0, args.limitLessons) : filteredLessons;
      logger.log(
        `Found ${lessonLinks.length} lesson row(s); ${filteredLessons.length} match date filter (${dateRangeLabel}); processing ${lessonsToProcess.length}...`
      );

      const addedHoursByStudent = new Map();

      for (let lessonIdx = 0; lessonIdx < lessonsToProcess.length; lessonIdx++) {
        const lesson = lessonsToProcess[lessonIdx];
        if (!args.backupOnly && mode === 'below-threshold' && targetPct > 0 && !uncheckLate && modTargets) {
          const anyoneStillNeeds = Array.from(modTargets.values()).some(
            (st) => st.neededHours - (addedHoursByStudent.get(st.studentNo) || 0) > 0
          );
          if (!anyoneStillNeeds) {
            logger.log(`All matched students for ${mod.code} have reached target ${targetPct}%; stopping early.`);
            break;
          }
        }

        totalLessonsVisited++;
        logger.log(`\n-> Opening lesson: ${mod.code} | ${lesson.label} (${lesson.durationHours}h)`);

        const opened = await openLessonSheet(context, page, lesson.id, lesson.label, mod.code);
        const lessonPage = opened.targetPage;

        try {
          if (args.backupOnly) {
            const snap = await exportPopupBackup(lessonPage, backupRunDir, lessonIdx, mod.code, lesson, logger);
            backupEntries.push(snap);
          } else {
            const backupInfo = backupRunDir ? { dir: backupRunDir, lessonIdx, entries: backupEntries } : null;
            const res = await processLessonPopup(
              lessonPage,
              mod.code,
              lesson,
              modTargets,
              addedHoursByStudent,
              backupInfo,
              effectiveArgs,
              logger
            );
            totalTicked += res.ticked || 0;
            totalWouldTick += res.wouldTick || 0;
            totalUncheckedLate += res.uncheckedLate || 0;
            totalWouldUncheckLate += res.wouldUncheckLate || 0;
            if (Array.isArray(res.matchedStudents)) {
              for (const st of res.matchedStudents) {
                if (!allMatchedStudents.has(st.studentNo)) {
                  allMatchedStudents.set(st.studentNo, st);
                }
              }
            }
            for (const item of res.plannedTicks || []) {
              if (!studentPlanMap.has(item.student.studentNo)) {
                studentPlanMap.set(item.student.studentNo, {
                  student: item.student,
                  ticks: [],
                  uncheckLates: [],
                  addedHours: 0,
                });
              }
              const entry = studentPlanMap.get(item.student.studentNo);
              entry.ticks.push(`${item.lessonLabel} (${item.durationHours}h)`);
              entry.addedHours += item.durationHours;
            }
            for (const item of res.plannedUncheckLates || []) {
              if (!studentPlanMap.has(item.student.studentNo)) {
                studentPlanMap.set(item.student.studentNo, {
                  student: item.student,
                  ticks: [],
                  uncheckLates: [],
                  addedHours: 0,
                });
              }
              studentPlanMap.get(item.student.studentNo).uncheckLates.push(item.lessonLabel);
            }
            for (const u of res.unmatchedRows || []) {
              const key = `${u.maskedId}|${u.name}`;
              if (!unmatchedStudentMap.has(key)) {
                unmatchedStudentMap.set(key, u);
              }
            }
            if (res.saved) totalSaved++;
          }
        } finally {
          if (opened.kind === 'popup') {
            await lessonPage.close().catch(() => {});
          } else {
            await page.goto(summaryUrl, { waitUntil: 'domcontentloaded' });
            const nextLesson = lessonsToProcess[lessonIdx + 1] || null;
            await selectModuleAndShowAll(page, mod, logger, nextLesson);
          }
        }

        await waitForPageReady(page, 600);
      }
    }

    let manifestWritten = false;
    const flushBackupManifest = () => {
      if (manifestWritten || !backupRunDir || backupEntries.length === 0) return;
      fs.mkdirSync(backupRunDir, { recursive: true });
      const manifestPath = path.join(backupRunDir, 'manifest.json');
      fs.writeFileSync(
        manifestPath,
        JSON.stringify(
          {
            createdAt: new Date().toISOString(),
            modules: Array.from(new Set(backupEntries.map((e) => e.moduleCode))),
            lessons: backupEntries,
          },
          null,
          2
        ),
        'utf8'
      );
      manifestWritten = true;
      logger.log(`\nBackup saved (${backupEntries.length} lesson(s)): ${backupRunDir}`);
      logger.log(`To rollback later: node scripts/take-attendance.js --rollback "${path.relative(workDir, backupRunDir)}" --apply`);
    };

    flushBackupManifest();

    if (unmatchedStudentMap.size > 0) {
      const sample = Array.from(unmatchedStudentMap.values())
        .slice(0, 8)
        .map((u) => `${u.maskedId} ${u.name}`)
        .join(', ');
      logger.log(
        `\n[WARNING] ${unmatchedStudentMap.size} student(s) in CAS lesson sheet(s) were NOT found in exports/attendance-report/ ` +
          `(possible missing class Excel exports; loaded ${attendanceIndex.files ? attendanceIndex.files.length : 0} file(s)): ${sample}` +
          (unmatchedStudentMap.size > 8 ? ` ... (+${unmatchedStudentMap.size - 8} more)` : '')
      );
    }

    if (studentPlanMap.size > 0) {
      logger.log(`\nPer-student update plan (${studentPlanMap.size} student(s), target=${targetPct > 0 ? `${targetPct}%` : 'unlimited'}):`);
      for (const entry of Array.from(studentPlanMap.values()).sort((a, b) => a.student.studentNo.localeCompare(b.student.studentNo))) {
        const st = entry.student;
        const curPct =
          scope === 'overall' || st.moduleRatio === undefined
            ? st.weightedAvg !== null
              ? `${(st.weightedAvg * 100).toFixed(1)}%`
              : 'N/A'
            : `${(st.moduleRatio * 100).toFixed(1)}%`;
        const hoursInfo =
          st.contactHours > 0 ? ` (${st.attendedHours.toFixed(1)}h/${st.contactHours.toFixed(1)}h)` : '';
        const needInfo = Number.isFinite(st.neededHours) ? ` | Need: ${st.neededHours.toFixed(1)}h` : '';
        const projPct =
          st.contactHours > 0
            ? ` -> Projected: ${(((st.attendedHours + entry.addedHours) / st.contactHours) * 100).toFixed(1)}%`
            : '';
        const shortfall =
          targetPct > 0 && Number.isFinite(st.neededHours) && entry.addedHours + 0.001 < st.neededHours
            ? ` [SHORTFALL: ${(st.neededHours - entry.addedHours).toFixed(1)}h short of ${targetPct}% — co-taught or insufficient unticked lessons]`
            : '';
        logger.log(
          `  - ${st.studentNo} | ${st.name} (${st.className}) | Current: ${curPct}${hoursInfo}${needInfo} | Add: +${entry.addedHours.toFixed(1)}h (${entry.ticks.length} lesson(s))${projPct}${shortfall}`
        );
        if (entry.ticks.length > 0) {
          logger.log(`      Tick Present: ${entry.ticks.join(', ')}`);
        }
        if (entry.uncheckLates.length > 0) {
          logger.log(`      Uncheck Late: ${entry.uncheckLates.join(', ')}`);
        }
      }
    }

    logger.log('\n============================================================');
    logger.log(
      `DONE (${applyChanges ? 'APPLIED' : 'DRY-RUN'})! Lessons visited: ${totalLessonsVisited} | ` +
        (applyChanges
          ? `Ticked Present: ${totalTicked} | Unchecked Late: ${totalUncheckedLate} | Saved popups: ${totalSaved}`
          : `Would tick Present: ${totalWouldTick} | Would uncheck Late: ${totalWouldUncheckLate} (re-run with --apply to save)`)
    );
    logger.log('============================================================');
  } catch (err) {
    logger.error('Take attendance failed!', err);
    await page.screenshot({ path: config.errorScreenshot, fullPage: true }).catch(() => {});
    throw err;
  } finally {
    if (typeof backupRunDir !== 'undefined' && backupRunDir && typeof backupEntries !== 'undefined' && backupEntries.length > 0) {
      const manifestPath = path.join(backupRunDir, 'manifest.json');
      if (!fs.existsSync(manifestPath)) {
        fs.mkdirSync(backupRunDir, { recursive: true });
        fs.writeFileSync(
          manifestPath,
          JSON.stringify(
            {
              createdAt: new Date().toISOString(),
              modules: Array.from(new Set(backupEntries.map((e) => e.moduleCode))),
              lessons: backupEntries,
            },
            null,
            2
          ),
          'utf8'
        );
        logger.log(`\nPartial backup manifest saved (${backupEntries.length} lesson(s)): ${backupRunDir}`);
      }
    }
    await session.close();
  }
}

if (require.main === module) {
  main().catch((err) => {
    console.error('Fatal error:', err);
    process.exit(1);
  });
}

module.exports = {
  parseCasLessonDate,
  isLessonInDateRange,
  filterRollbackManifestLessons,
  listBackupRuns,
  resolveRollbackDir,
};
