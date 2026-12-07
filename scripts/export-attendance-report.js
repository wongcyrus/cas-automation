const fs = require('fs');
const path = require('path');
const {
  sanitizeFilename,
  isPlaceholderOption,
  getCampusFolderName,
  parseCommonCliArgs,
  loadSharedConfig,
  createLogger,
  waitUntilCondition,
  waitForPageReady,
  getDropdownOptions,
  resolveOptionValue,
  selectDropdownIfNeeded,
  ensureChecked,
  openCasSession,
  ensureCasLoggedIn,
  openCasReportFromMenu,
} = require('../lib/cas-browser');

function printHelp() {
  console.log(`
VTC CAS Attendance Report Exporter (R2: Report on Class - Class Tutor)
Supports Multi-Campus, Multi-Course, and Semesters S1 - S3

Usage:
  node scripts/export-attendance-report.js [options]

Options:
  -s, --semester <list>     Semester(s) to export: S1, S2, S3, S1,S2, or ALL
      --all-semesters       Shortcut for --semester S1,S2,S3
      --campus <list>       Campus name/alias (e.g. HKIIT, "IVE (LWL)"), AUTO, ALL, or code
  -c, --course <list>       Course code(s), comma-separated (e.g. IT114115,IT114118), or ALL
      --ay <year>           Academic Year value (e.g. 2026 for 2026/2027)
      --years <list>        Year value(s) (e.g. 0 or 0,1 or ALL)
      --out <dir>           Output folder path (default: ./exports/attendance-report)
      --list                Log in and print available Academic Years, Campuses, Courses, Semesters
  -h, --help                Show this help message

Defaults are loaded from config.json in the project root.
`);
}

async function applyAttendanceReportOptions(page, reportCfg, semesterCode, logger) {
  // Show attendance in: Percentage -> configured mode + Hide Exempted Modules
  await ensureChecked(page, '#ctl00_ContentHolder_rbPercent', true, logger);
  await selectDropdownIfNeeded(
    page,
    '#ctl00_ContentHolder_ddlPercentage',
    reportCfg.percentageMode || 'Attendance Percentage',
    null,
    logger
  );
  await ensureChecked(page, '#ctl00_ContentHolder_chkHideExempt', reportCfg.hideExemptedModules !== false, logger);

  // Filter By: Semester -> target semester (S1 / S2 / S3)
  await ensureChecked(page, '#ctl00_ContentHolder_rbSemester', true, logger);
  await selectDropdownIfNeeded(page, '#ctl00_ContentHolder_ddlSemester', semesterCode, null, logger);

  // Advanced settings
  await ensureChecked(page, '#ctl00_ContentHolder_rdoNoHighlight', true, logger);
  await ensureChecked(page, '#ctl00_ContentHolder_chkHighlight', false, logger);
  await ensureChecked(page, '#ctl00_ContentHolder_chkHighlight2', false, logger);

  // 3. Show: De-registered, Suspended/Deferred, Current Possible Maximum Attendance
  await ensureChecked(page, '#ctl00_ContentHolder_chklFlag_0', reportCfg.includeDeregistered !== false, logger);
  await ensureChecked(page, '#ctl00_ContentHolder_chklFlag_1', reportCfg.includeSuspended !== false, logger);
  await ensureChecked(page, '#ctl00_ContentHolder_chklFlag_2', Boolean(reportCfg.includeCurrentPossibleMax), logger);

  // 4. Show attendance warning
  await ensureChecked(page, '#ctl00_ContentHolder_chkShowAttWarning', Boolean(reportCfg.showAttendanceWarning), logger);
}

async function listAvailableOptions(page, config, logger) {
  const ays = await getDropdownOptions(page, '#ctl00_ContentHolder_ddlAY');
  logger.log('\nAvailable Academic Years:');
  ays.forEach((o) => logger.log(`  ${o.value}  ->  ${o.text}`));

  await selectDropdownIfNeeded(
    page,
    '#ctl00_ContentHolder_ddlAY',
    config.academicYear,
    '#ctl00_ContentHolder_ddlCampus',
    logger
  );
  const campuses = (await getDropdownOptions(page, '#ctl00_ContentHolder_ddlCampus')).filter(
    (o) => !isPlaceholderOption(o)
  );
  logger.log('\nAvailable Campuses and Courses:');
  for (const camp of campuses) {
    const folderLabel = getCampusFolderName(camp);
    logger.log(`\n  Campus: "${camp.text}" [folder: ${folderLabel}, code: ${camp.value}]`);
    await selectDropdownIfNeeded(
      page,
      '#ctl00_ContentHolder_ddlCampus',
      camp.value,
      '#ctl00_ContentHolder_ddlCourse',
      logger
    );
    const courses = (await getDropdownOptions(page, '#ctl00_ContentHolder_ddlCourse')).filter(
      (o) => !isPlaceholderOption(o)
    );
    for (const c of courses) {
      logger.log(`    Course: ${c.value}  ->  ${c.text}`);
    }
  }

  const semesters = await getDropdownOptions(page, '#ctl00_ContentHolder_ddlSemester');
  logger.log('\nAvailable Semesters:');
  semesters.forEach((o) => logger.log(`  ${o.value}  ->  ${o.text}`));
}

async function exportForCampus(
  page,
  config,
  resolvedCampus,
  courseSpecs,
  yearSpecs,
  exported,
  skipped,
  logger,
  isAutoMode = false
) {
  const campusLabel = getCampusFolderName(resolvedCampus);
  const allCourseOptions = (await getDropdownOptions(page, '#ctl00_ContentHolder_ddlCourse')).filter(
    (o) => !isPlaceholderOption(o)
  );

  const wantsAllCourses = courseSpecs.some((c) => String(c).toUpperCase() === 'ALL');
  let matchedCourses;

  if (wantsAllCourses) {
    matchedCourses = allCourseOptions;
  } else {
    matchedCourses = [];
    for (const spec of courseSpecs) {
      const found = resolveOptionValue(allCourseOptions, spec, false);
      if (found) {
        matchedCourses.push(found);
      } else if (!isAutoMode) {
        const available = allCourseOptions.map((o) => `${o.value} (${o.text})`).join(', ');
        throw new Error(`Course "${spec}" not found under campus "${resolvedCampus.text}". Available: ${available}`);
      }
    }
  }

  if (matchedCourses.length === 0) {
    return 0;
  }

  let matchedCount = 0;

  for (const courseOpt of matchedCourses) {
    matchedCount++;
    logger.log(`\n--- Campus ${campusLabel} | Course ${courseOpt.value} (${courseOpt.text}) ---`);
    const resolvedCourse = await selectDropdownIfNeeded(
      page,
      '#ctl00_ContentHolder_ddlCourse',
      courseOpt.value,
      '#ctl00_ContentHolder_ddlYear',
      logger
    );

    const validYearOptions = (await getDropdownOptions(page, '#ctl00_ContentHolder_ddlYear')).filter(
      (o) => !isPlaceholderOption(o)
    );
    const targetYears = yearSpecs.some((y) => String(y).toUpperCase() === 'ALL')
      ? validYearOptions.map((o) => o.value)
      : yearSpecs;

    for (const yearVal of targetYears) {
      logger.log(`Selecting Year ${yearVal} for ${resolvedCourse.value}...`);
      await selectDropdownIfNeeded(
        page,
        '#ctl00_ContentHolder_ddlYear',
        yearVal,
        '#ctl00_ContentHolder_ddlClass',
        logger
      );

      const allClasses = await getDropdownOptions(page, '#ctl00_ContentHolder_ddlClass');

      for (const semesterCode of config.semesters) {
        const classPrefix = `${semesterCode}:`;
        const matchingClasses = allClasses.filter(
          (o) =>
            o.text.toUpperCase().startsWith(classPrefix) ||
            o.value.toUpperCase().startsWith(classPrefix)
        );

        if (matchingClasses.length === 0) {
          logger.log(
            `No classes found with prefix "${classPrefix}" for ${campusLabel} / ${resolvedCourse.value} Year ${yearVal}; skipping.`
          );
          skipped.push({
            campus: campusLabel,
            course: resolvedCourse.value,
            year: yearVal,
            semester: semesterCode,
            reason: 'No matching classes',
          });
          continue;
        }

        logger.log(
          `Found ${matchingClasses.length} ${semesterCode} classes for ${resolvedCourse.value}: ${matchingClasses
            .map((c) => c.text)
            .join(', ')}`
        );

        const safeCourse = sanitizeFilename(resolvedCourse.value);
        const safeSemester = sanitizeFilename(semesterCode);

        let targetDir = config.outputDir;
        if (config.groupBySubfolders) {
          targetDir = config.includeCampusInFolder
            ? path.join(config.outputDir, campusLabel, safeCourse, safeSemester)
            : path.join(config.outputDir, safeCourse, safeSemester);
        }
        fs.mkdirSync(targetDir, { recursive: true });

        for (const cls of matchingClasses) {
          logger.log(`\nExporting ${campusLabel} | ${resolvedCourse.value} | ${cls.text} (${semesterCode})...`);
          await selectDropdownIfNeeded(page, '#ctl00_ContentHolder_ddlClass', cls.value, null, logger);

          await applyAttendanceReportOptions(page, config.attendanceReport || {}, semesterCode, logger);

          await waitUntilCondition(
            page,
            (sel) => {
              const el = document.querySelector(sel);
              return Boolean(el && !el.disabled);
            },
            '#ctl00_ContentHolder_btnExportTop',
            'Export to Excel button to be enabled'
          );

          logger.log('Clicking Export to Excel...');
          const [download] = await Promise.all([
            page.waitForEvent('download', { timeout: 60000 }),
            page.locator('#ctl00_ContentHolder_btnExportTop').click(),
          ]);

          const defaultName = download.suggestedFilename() || 'ModuleActivityReport.xlsx';
          const ext = path.extname(defaultName) || '.xlsx';
          const defaultPath = path.join(targetDir, defaultName);

          // Save with default filename first, then rename without ":"
          await download.saveAs(defaultPath);

          const safeClassName = sanitizeFilename(cls.text);
          const finalFileName = config.includeCourseInFilename
            ? `${safeCourse}_${safeClassName}${ext}`
            : `${safeClassName}${ext}`;
          const finalPath = path.join(targetDir, finalFileName);

          if (fs.existsSync(finalPath)) {
            fs.unlinkSync(finalPath);
          }
          fs.renameSync(defaultPath, finalPath);

          const stats = fs.statSync(finalPath);
          logger.log(`Downloaded "${defaultName}" -> "${path.relative(config.outputDir, finalPath)}" (${stats.size} bytes)`);
          exported.push({
            campus: campusLabel,
            course: resolvedCourse.value,
            semester: semesterCode,
            className: cls.text,
            filePath: finalPath,
            size: stats.size,
          });

          await waitForPageReady(page, 1200);
        }
      }
    }
  }

  return matchedCount;
}

async function main() {
  const cliArgs = parseCommonCliArgs(process.argv.slice(2));
  if (cliArgs.help) {
    printHelp();
    return;
  }

  const baseCfg = loadSharedConfig({ ...cliArgs, listOptions: true });
  const reportCfg = baseCfg.attendanceReport || {};
  const config = loadSharedConfig(cliArgs, {
    reportSubdir: reportCfg.outputSubdir || 'attendance-report',
    logFileName: 'attendance-report.log',
    errorScreenshotName: 'error-attendance-report.png',
  });
  const logger = createLogger(config.logFile, 'CAS Attendance Report Export');
  fs.mkdirSync(config.outputDir, { recursive: true });

  logger.log(`Academic Year: ${config.academicYear}`);
  logger.log(
    `Targets: ${config.targets
      .map((t) => `[campus=${t.campus}, courses=${t.courses.join(',')}, years=${t.years.join(',')}]`)
      .join(' | ')}`
  );
  logger.log(`Semesters: ${config.semesters.join(', ')}`);
  logger.log(`Output Dir: ${config.outputDir}`);

  const session = await openCasSession(config, logger);
  const { page } = session;

  try {
    await ensureCasLoggedIn(page, config, logger);
    await openCasReportFromMenu(
      page,
      reportCfg.reportMenuText || 'Report on Class',
      reportCfg.roleColumnIndex ?? 0,
      '#ctl00_ContentHolder_ddlAY',
      logger
    );

    if (cliArgs.listOptions) {
      await listAvailableOptions(page, config, logger);
      return;
    }

    await selectDropdownIfNeeded(
      page,
      '#ctl00_ContentHolder_ddlAY',
      config.academicYear,
      '#ctl00_ContentHolder_ddlCampus',
      logger
    );
    const allCampusOptions = (await getDropdownOptions(page, '#ctl00_ContentHolder_ddlCampus')).filter(
      (o) => !isPlaceholderOption(o)
    );

    const exported = [];
    const skipped = [];

    for (const target of config.targets) {
      const campusUpper = String(target.campus).toUpperCase();
      const isAuto = campusUpper === 'AUTO';
      const isAll = campusUpper === 'ALL';

      const targetCampuses = isAuto || isAll ? allCampusOptions.map((o) => o.value) : [target.campus];
      let totalMatchedForTarget = 0;

      for (const campusSpec of targetCampuses) {
        logger.log(`\n============================================================`);
        logger.log(`Campus: ${campusSpec}${isAuto ? ' (AUTO scan)' : ''}`);
        logger.log(`============================================================`);

        const resolvedCampus = await selectDropdownIfNeeded(
          page,
          '#ctl00_ContentHolder_ddlCampus',
          campusSpec,
          '#ctl00_ContentHolder_ddlCourse',
          logger
        );

        const matched = await exportForCampus(
          page,
          config,
          resolvedCampus,
          target.courses,
          target.years,
          exported,
          skipped,
          logger,
          isAuto
        );
        totalMatchedForTarget += matched;
      }

      if (isAuto && totalMatchedForTarget === 0) {
        throw new Error(
          `AUTO campus scan could not find any of courses [${target.courses.join(', ')}] across available campuses.`
        );
      }
    }

    logger.log('\n============================================================');
    logger.log(`DONE! Exported ${exported.length} attendance report(s) into: ${config.outputDir}`);
    for (const item of exported) {
      logger.log(
        `  - [${item.campus} / ${item.course} / ${item.semester}] ${item.className} -> ${path.relative(
          config.outputDir,
          item.filePath
        )} (${item.size} bytes)`
      );
    }
    if (skipped.length > 0) {
      logger.log(`Skipped ${skipped.length} group(s):`);
      for (const s of skipped) {
        logger.log(`  - [${s.campus} / ${s.course} Year ${s.year} / ${s.semester}] ${s.reason}`);
      }
    }
    logger.log('============================================================');
  } catch (err) {
    logger.error('Attendance report export failed!', err);
    try {
      await page.screenshot({ path: config.errorScreenshot, fullPage: true });
      logger.log(`Saved error screenshot to: ${config.errorScreenshot}`);
    } catch (_) {}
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
