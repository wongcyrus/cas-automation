const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');
const {
  resolveWorkDir,
  sanitizeFilename,
  getCampusFolderName,
  parseSemesterList,
  loadSharedConfig,
  createLogger,
} = require('../lib/cas-browser');
const { parseCasAttendanceWorkbook } = require('../lib/cas-excel-parser');

function parseCliArgs(argv) {
  const args = {
    workDir: null,
    inputDir: null,
    outputDir: null,
    campuses: null,
    courses: null,
    semesters: null,
    thresholdPct: null,
    upperBandPct: null,
    json: false,
    help: false,
  };

  for (let i = 0; i < argv.length; i++) {
    const token = argv[i];
    const next = argv[i + 1];

    if (token === '--help' || token === '-h') {
      args.help = true;
    } else if (token === '--json') {
      args.json = true;
    } else if (token === '--work-dir' && next) {
      i++;
      args.workDir = next.trim();
    } else if ((token === '--input' || token === '-i') && next) {
      i++;
      args.inputDir = next.trim();
    } else if ((token === '--out' || token === '--output' || token === '-o') && next) {
      i++;
      args.outputDir = next.trim();
    } else if ((token === '--campus' || token === '--campuses') && next) {
      i++;
      args.campuses = next
        .split(',')
        .map((s) => s.trim().toLowerCase())
        .filter(Boolean);
    } else if ((token === '--course' || token === '--courses' || token === '-c') && next) {
      i++;
      args.courses = next
        .split(',')
        .map((s) => s.trim().toUpperCase())
        .filter(Boolean);
    } else if ((token === '--semester' || token === '--semesters' || token === '-s') && next) {
      i++;
      args.semesters = parseSemesterList(next);
    } else if ((token === '--threshold' || token === '-t') && next) {
      i++;
      const parsed = parseFloat(next);
      if (!Number.isFinite(parsed) || parsed <= 0 || parsed > 100) {
        throw new Error(`Invalid --threshold "${next}". Must be a number between 1 and 100 (e.g. 70 or 80).`);
      }
      args.thresholdPct = parsed;
    }
  }

  return args;
}

function printHelp() {
  console.log(`
VTC CAS Attendance Report Analyzer (Post-Export Year 1, Year 2, Year 3+ Excel)

Reads exported CAS class Excel files from exports/attendance-report/ and builds
consolidated Year 1 / Year 2 / Year 3+ analysis workbooks under exports/attendance-analysis/.

Usage:
  node scripts/analyze-attendance-report.js [options]

Options:
  -i, --input <dir>         Input folder of exported CAS Excel files (default: ./exports/attendance-report)
  -o, --out <dir>           Output folder for analysis workbooks (default: ./exports/attendance-analysis)
      --campus <list>       Filter by campus folder/name substring (comma-separated)
  -c, --course <list>       Filter by course code (comma-separated, e.g. IT114115,IT314115)
  -s, --semester <list>     Filter by semester (S1, S2, S3, or ALL)
  -t, --threshold <pct>     Low-attendance warning threshold % (default: 70)
      --json                Print machine-readable JSON summary to stdout
  -h, --help                Show this help message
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

// Styling palette
const STYLES = {
  navyFill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E78' } },
  subHeaderFill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9E1F2' } },
  totalFill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEDEDED' } },
  redFill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFC7CE' } },
  amberFill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFEB9C' } },
  greenFill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFC6EFCE' } },
  mutedFill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F2F2' } },
  headerFont: { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } },
  sectionFont: { name: 'Calibri', size: 12, bold: true, color: { argb: 'FF1F4E78' } },
  titleFont: { name: 'Calibri', size: 15, bold: true, color: { argb: 'FF1F4E78' } },
  boldFont: { name: 'Calibri', size: 10, bold: true },
  redFont: { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF9C0006' } },
  amberFont: { name: 'Calibri', size: 10, color: { argb: 'FF9C6500' } },
  greenFont: { name: 'Calibri', size: 10, color: { argb: 'FF006100' } },
  mutedFont: { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF7F7F7F' } },
  normalFont: { name: 'Calibri', size: 10 },
  thinBorder: {
    top: { style: 'thin', color: { argb: 'FFD9D9D9' } },
    left: { style: 'thin', color: { argb: 'FFD9D9D9' } },
    bottom: { style: 'thin', color: { argb: 'FFD9D9D9' } },
    right: { style: 'thin', color: { argb: 'FFD9D9D9' } },
  },
};

function styleHeaderRow(row) {
  row.height = 24;
  row.eachCell((cell) => {
    cell.fill = STYLES.navyFill;
    cell.font = STYLES.headerFont;
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    cell.border = STYLES.thinBorder;
  });
}

function styleDataCell(cell, align = 'left') {
  cell.font = STYLES.normalFont;
  cell.alignment = { vertical: 'middle', horizontal: align };
  cell.border = STYLES.thinBorder;
}

function applyAttendanceColor(cell, ratio, thresholdRatio, isActive = true) {
  if (ratio === null || ratio === undefined) {
    cell.value = '-';
    cell.font = STYLES.mutedFont;
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
    return;
  }

  cell.value = ratio;
  cell.numFmt = '0.0%';
  cell.alignment = { vertical: 'middle', horizontal: 'right' };

  if (!isActive) {
    cell.font = STYLES.mutedFont;
    cell.fill = STYLES.mutedFill;
    return;
  }

  if (ratio < thresholdRatio) {
    cell.fill = STYLES.redFill;
    cell.font = STYLES.redFont;
  } else if (ratio < Math.max(thresholdRatio + 0.1, 0.8)) {
    cell.fill = STYLES.amberFill;
    cell.font = STYLES.amberFont;
  } else {
    cell.fill = STYLES.greenFill;
    cell.font = STYLES.greenFont;
  }
}

function autoFitColumns(ws, minWidth = 10, maxWidth = 42) {
  ws.columns.forEach((col) => {
    let longest = minWidth;
    col.eachCell({ includeEmpty: false }, (cell) => {
      const val = cell.value;
      if (val === null || val === undefined) return;
      let str;
      if (typeof val === 'number' && cell.numFmt && cell.numFmt.includes('%')) {
        str = '100.0%';
      } else if (typeof val === 'object' && val.richText) {
        str = val.richText.map((t) => t.text).join('');
      } else {
        str = String(val);
      }
      const maxLine = str.split('\n').reduce((m, l) => Math.max(m, l.length), 0);
      if (maxLine + 3 > longest) longest = maxLine + 3;
    });
    col.width = Math.min(Math.max(longest, minWidth), maxWidth);
  });
}

function computeGroupStats(students, thresholdRatio) {
  const total = students.length;
  const active = students.filter((s) => s.isActive);
  const inactive = total - active.length;

  let attendedHoursSum = 0;
  let contactHoursSum = 0;
  const activeWithAvg = active.filter((s) => s.weightedAvg !== null);
  for (const s of activeWithAvg) {
    attendedHoursSum += s.totalAttendedHours;
    contactHoursSum += s.totalContactHours;
  }

  const weightedAvg =
    contactHoursSum > 0
      ? attendedHoursSum / contactHoursSum
      : activeWithAvg.length > 0
        ? activeWithAvg.reduce((sum, s) => sum + s.weightedAvg, 0) / activeWithAvg.length
        : null;

  const avgs = activeWithAvg.map((s) => s.weightedAvg);
  const minAvg = avgs.length > 0 ? Math.min(...avgs) : null;
  const maxAvg = avgs.length > 0 ? Math.max(...avgs) : null;

  const upperBand = Math.max(thresholdRatio + 0.1, 0.8);
  const belowThresholdOverall = activeWithAvg.filter((s) => s.weightedAvg < thresholdRatio).length;
  const anyModuleBelow = active.filter((s) => s.lowModules.length > 0).length;
  const midBand = activeWithAvg.filter((s) => s.weightedAvg >= thresholdRatio && s.weightedAvg < upperBand).length;
  const highBand = activeWithAvg.filter((s) => s.weightedAvg >= upperBand).length;
  const r16Issued = students.filter((s) => s.r16Status && s.r16Status !== '-').length;
  const r21Issued = students.filter((s) => s.r21Status && s.r21Status !== '-').length;

  return {
    total,
    activeCount: active.length,
    inactiveCount: inactive,
    weightedAvg,
    minAvg,
    maxAvg,
    belowThresholdOverall,
    anyModuleBelow,
    midBand,
    highBand,
    r16Issued,
    r21Issued,
  };
}

function computeModuleStatsForReports(reports, thresholdRatio) {
  const modMap = new Map();

  for (const rep of reports) {
    for (const mod of rep.modules) {
      if (!modMap.has(mod.code)) {
        modMap.set(mod.code, {
          code: mod.code,
          contactHours: mod.contactHours,
          header: mod.header,
          enrolledActive: 0,
          exemptActive: 0,
          ratioSum: 0,
          belowThreshold: 0,
        });
      }
      const entry = modMap.get(mod.code);
      if (entry.contactHours === null && mod.contactHours !== null) {
        entry.contactHours = mod.contactHours;
      }

      for (const s of rep.students) {
        if (!s.isActive) continue;
        const cell = s.modules[mod.code];
        if (!cell) continue;
        if (cell.kind === 'attendance') {
          entry.enrolledActive++;
          entry.ratioSum += cell.ratio;
          if (cell.ratio < thresholdRatio) {
            entry.belowThreshold++;
          }
        } else if (cell.kind === 'exempt') {
          entry.exemptActive++;
        }
      }
    }
  }

  return Array.from(modMap.values()).sort((a, b) => a.code.localeCompare(b.code));
}

async function buildAnalysisWorkbook({ title, subtitle, reports, thresholdPct, upperBandPct, includeCourseCol, outputPath }) {
  const thresholdRatio = thresholdPct / 100;
  const resolvedUpperBandPct = Math.round(Math.max(thresholdPct + 10, upperBandPct || 80));
  const wb = new ExcelJS.Workbook();
  wb.creator = 'VTC CAS Automation';
  wb.created = new Date();

  // Sort reports by Study Year -> Course -> Class
  const sortedReports = [...reports].sort((a, b) => {
    if (a.meta.studyYear !== b.meta.studyYear) return a.meta.studyYear - b.meta.studyYear;
    if (a.meta.courseCode !== b.meta.courseCode) return a.meta.courseCode.localeCompare(b.meta.courseCode);
    return a.meta.className.localeCompare(b.meta.className);
  });

  const allStudents = sortedReports.flatMap((r) => r.students);
  const years = [...new Set(sortedReports.map((r) => r.meta.studyYear))].sort((a, b) => a - b);
  const updatedAsAt = sortedReports.find((r) => r.meta.updatedAsAt)?.meta.updatedAsAt || 'N/A';

  // =========================================================================
  // Sheet 1: Overview
  // =========================================================================
  const overview = wb.addWorksheet('Overview', { views: [{ state: 'frozen', ySplit: 0 }] });

  overview.addRow([title]).font = STYLES.titleFont;
  overview.addRow([subtitle]).font = STYLES.boldFont;
  overview.addRow([
    `Attendance Data As At: ${updatedAsAt}   |   Low-Attendance Threshold: <${thresholdPct}%   |   Generated: ${new Date().toLocaleString()}`,
  ]).font = STYLES.mutedFont;
  overview.addRow([]);

  // --- Table 1: Summary by Study Year (Year 1, Year 2, Year 3, ... + Whole Total) ---
  overview.addRow(['1. Whole-Year Attendance Summary (Active Students)']).font = STYLES.sectionFont;
  const yearHeaders = [
    'Study Year',
    'Classes Included',
    'Total Students',
    'Active Students',
    'Dereg / Susp',
    'Weighted Avg Att%',
    'Min Avg %',
    'Max Avg %',
    `Overall <${thresholdPct}%`,
    `0–${thresholdPct}%`,
    `Est. Failure Rate (<${thresholdPct}%)`,
    `${thresholdPct}%–${resolvedUpperBandPct}%`,
    `>=${resolvedUpperBandPct}%`,
    'R16 Issued',
    'R21 Issued',
  ];
  styleHeaderRow(overview.addRow(yearHeaders));

  for (const yr of years) {
    const yrReports = sortedReports.filter((r) => r.meta.studyYear === yr);
    const yrStudents = yrReports.flatMap((r) => r.students);
    const classList = yrReports
      .map((r) => (includeCourseCol ? `${r.meta.courseCode} ${r.meta.className}` : r.meta.className))
      .join(', ');
    const st = computeGroupStats(yrStudents, thresholdRatio);
    const failRate = st.activeCount > 0 ? st.anyModuleBelow / st.activeCount : null;

    const row = overview.addRow([
      `Year ${yr}`,
      classList,
      st.total,
      st.activeCount,
      st.inactiveCount,
      st.weightedAvg,
      st.minAvg,
      st.maxAvg,
      st.belowThresholdOverall,
      st.anyModuleBelow,
      failRate !== null ? failRate : '-',
      st.midBand,
      st.highBand,
      st.r16Issued,
      st.r21Issued,
    ]);
    row.eachCell((cell, colNumber) => {
      styleDataCell(cell, colNumber <= 2 ? 'left' : 'right');
      if (colNumber === 1) cell.font = STYLES.boldFont;
    });
    applyAttendanceColor(row.getCell(6), st.weightedAvg, thresholdRatio, true);
    applyAttendanceColor(row.getCell(7), st.minAvg, thresholdRatio, true);
    applyAttendanceColor(row.getCell(8), st.maxAvg, thresholdRatio, true);
    if (st.belowThresholdOverall > 0) {
      row.getCell(9).fill = STYLES.redFill;
      row.getCell(9).font = STYLES.redFont;
    }
    if (st.anyModuleBelow > 0) {
      row.getCell(10).fill = STYLES.amberFill;
      row.getCell(10).font = STYLES.amberFont;
    }
    if (failRate !== null) {
      row.getCell(11).numFmt = '0.0%';
      if (failRate > 0) {
        row.getCell(11).fill = STYLES.redFill;
        row.getCell(11).font = STYLES.redFont;
      }
    }
  }

  // Whole Total row
  const allStats = computeGroupStats(allStudents, thresholdRatio);
  const allFailRate = allStats.activeCount > 0 ? allStats.anyModuleBelow / allStats.activeCount : null;
  const totalRow = overview.addRow([
    'ALL YEARS TOTAL',
    `${sortedReports.length} class(es)`,
    allStats.total,
    allStats.activeCount,
    allStats.inactiveCount,
    allStats.weightedAvg,
    allStats.minAvg,
    allStats.maxAvg,
    allStats.belowThresholdOverall,
    allStats.anyModuleBelow,
    allFailRate !== null ? allFailRate : '-',
    allStats.midBand,
    allStats.highBand,
    allStats.r16Issued,
    allStats.r21Issued,
  ]);
  totalRow.eachCell((cell, colNumber) => {
    styleDataCell(cell, colNumber <= 2 ? 'left' : 'right');
    cell.fill = STYLES.totalFill;
    cell.font = STYLES.boldFont;
  });
  for (const cIdx of [6, 7, 8, 11]) {
    if (typeof totalRow.getCell(cIdx).value === 'number') {
      totalRow.getCell(cIdx).numFmt = '0.0%';
    } else {
      totalRow.getCell(cIdx).value = '-';
    }
  }

  // --- Table 2: Breakdown by Class ---
  overview.addRow([]);
  overview.addRow(['2. Breakdown by Class']).font = STYLES.sectionFont;
  const classHeaders = includeCourseCol
    ? [
        'Study Year',
        'Course',
        'Class',
        'Total Students',
        'Active',
        'Dereg / Susp',
        'Weighted Avg Att%',
        `Overall <${thresholdPct}%`,
        `Any Module <${thresholdPct}%`,
        `Est. Failure Rate (<${thresholdPct}%)`,
        `>=${resolvedUpperBandPct}%`,
        'R16 Issued',
        'R21 Issued',
      ]
    : [
        'Study Year',
        'Class',
        'Total Students',
        'Active',
        'Dereg / Susp',
        'Weighted Avg Att%',
        `Overall <${thresholdPct}%`,
        `Any Module <${thresholdPct}%`,
        `Est. Failure Rate (<${thresholdPct}%)`,
        `>=${resolvedUpperBandPct}%`,
        'R16 Issued',
        'R21 Issued',
      ];
  styleHeaderRow(overview.addRow(classHeaders));

  for (const rep of sortedReports) {
    const st = computeGroupStats(rep.students, thresholdRatio);
    const classFailRate = st.activeCount > 0 ? st.anyModuleBelow / st.activeCount : null;
    const vals = includeCourseCol
      ? [
          `Year ${rep.meta.studyYear}`,
          rep.meta.courseCode,
          rep.meta.className,
          st.total,
          st.activeCount,
          st.inactiveCount,
          st.weightedAvg,
          st.belowThresholdOverall,
          st.anyModuleBelow,
          classFailRate !== null ? classFailRate : '-',
          st.highBand,
          st.r16Issued,
          st.r21Issued,
        ]
      : [
          `Year ${rep.meta.studyYear}`,
          rep.meta.className,
          st.total,
          st.activeCount,
          st.inactiveCount,
          st.weightedAvg,
          st.belowThresholdOverall,
          st.anyModuleBelow,
          classFailRate !== null ? classFailRate : '-',
          st.highBand,
          st.r16Issued,
          st.r21Issued,
        ];
    const row = overview.addRow(vals);
    const avgCol = includeCourseCol ? 7 : 6;
    const failCol = includeCourseCol ? 10 : 9;
    const textCols = includeCourseCol ? 3 : 2;
    row.eachCell((cell, colNumber) => {
      styleDataCell(cell, colNumber <= textCols ? 'left' : 'right');
    });
    applyAttendanceColor(row.getCell(avgCol), st.weightedAvg, thresholdRatio, true);
    if (classFailRate !== null) {
      row.getCell(failCol).numFmt = '0.0%';
      if (classFailRate > 0) {
        row.getCell(failCol).fill = STYLES.redFill;
        row.getCell(failCol).font = STYLES.redFont;
      }
    }
  }

  // --- Table 3: Module Performance by Year ---
  overview.addRow([]);
  overview.addRow(['3. Module Performance by Study Year (Active Students)']).font = STYLES.sectionFont;
  const modHeaders = [
    'Study Year',
    'Module Code',
    'Contact Hours',
    'Active Enrolled',
    'Exempt (EX)',
    'Module Avg Att%',
    `Students <${thresholdPct}%`,
    `Meeting >=${thresholdPct}% Rate`,
    `Est. Failure Rate (<${thresholdPct}%)`,
  ];
  styleHeaderRow(overview.addRow(modHeaders));

  for (const yr of years) {
    const yrReports = sortedReports.filter((r) => r.meta.studyYear === yr);
    const modStats = computeModuleStatsForReports(yrReports, thresholdRatio);
    for (const ms of modStats) {
      const avg = ms.enrolledActive > 0 ? ms.ratioSum / ms.enrolledActive : null;
      const passRate = ms.enrolledActive > 0 ? (ms.enrolledActive - ms.belowThreshold) / ms.enrolledActive : null;
      const failRate = ms.enrolledActive > 0 ? ms.belowThreshold / ms.enrolledActive : null;
      const row = overview.addRow([
        `Year ${yr}`,
        ms.code,
        ms.contactHours ?? '-',
        ms.enrolledActive,
        ms.exemptActive,
        avg,
        ms.belowThreshold,
        passRate,
        failRate,
      ]);
      row.eachCell((cell, colNumber) => {
        styleDataCell(cell, colNumber <= 2 ? 'left' : 'right');
      });
      applyAttendanceColor(row.getCell(6), avg, thresholdRatio, true);
      if (passRate !== null) {
        row.getCell(8).value = passRate;
        row.getCell(8).numFmt = '0.0%';
      } else {
        row.getCell(8).value = '-';
      }
      if (failRate !== null) {
        row.getCell(9).value = failRate;
        row.getCell(9).numFmt = '0.0%';
        if (failRate > 0) {
          row.getCell(9).fill = STYLES.redFill;
          row.getCell(9).font = STYLES.redFont;
        }
      } else {
        row.getCell(9).value = '-';
      }
      if (ms.belowThreshold > 0) {
        row.getCell(7).fill = STYLES.redFill;
        row.getCell(7).font = STYLES.redFont;
      }
    }
  }

  autoFitColumns(overview, 11, 44);

  // =========================================================================
  // Sheet 2: At-Risk Students
  // =========================================================================
  const riskSheet = wb.addWorksheet(`At-Risk (<${thresholdPct}%)`, {
    views: [{ state: 'frozen', ySplit: 1 }],
  });

  const riskHeaders = includeCourseCol
    ? [
        'Study Year',
        'Course',
        'Class',
        'Student No',
        'Student Name',
        'Chinese Name',
        'Type',
        'Weighted Overall %',
        'Lowest Module %',
        `Modules <${thresholdPct}%`,
        `Low Modules Detail (<${thresholdPct}%)`,
        'R16 Status',
        'R16 Date',
        'R21 Status',
        'R21 Date',
      ]
    : [
        'Study Year',
        'Class',
        'Student No',
        'Student Name',
        'Chinese Name',
        'Type',
        'Weighted Overall %',
        'Lowest Module %',
        `Modules <${thresholdPct}%`,
        `Low Modules Detail (<${thresholdPct}%)`,
        'R16 Status',
        'R16 Date',
        'R21 Status',
        'R21 Date',
      ];

  styleHeaderRow(riskSheet.addRow(riskHeaders));

  const atRiskStudents = allStudents
    .filter((s) => s.isActive && ((s.weightedAvg !== null && s.weightedAvg < thresholdRatio) || s.lowModules.length > 0))
    .sort((a, b) => {
      if (a.studyYear !== b.studyYear) return a.studyYear - b.studyYear;
      const aMin = a.minModuleRatio ?? 1;
      const bMin = b.minModuleRatio ?? 1;
      if (aMin !== bMin) return aMin - bMin;
      return (a.weightedAvg ?? 1) - (b.weightedAvg ?? 1);
    });

  for (const s of atRiskStudents) {
    const lowDetail = [...s.lowModules]
      .sort((a, b) => a.ratio - b.ratio)
      .map((m) => `${m.code} (${(m.ratio * 100).toFixed(1)}%)`)
      .join(', ');

    const rowVals = includeCourseCol
      ? [
          `Year ${s.studyYear}`,
          s.courseCode,
          s.className,
          s.studentNo,
          s.name,
          s.chineseName,
          s.studentType,
          s.weightedAvg,
          s.minModuleRatio,
          s.lowModules.length,
          lowDetail,
          s.r16Status,
          s.r16Date,
          s.r21Status,
          s.r21Date,
        ]
      : [
          `Year ${s.studyYear}`,
          s.className,
          s.studentNo,
          s.name,
          s.chineseName,
          s.studentType,
          s.weightedAvg,
          s.minModuleRatio,
          s.lowModules.length,
          lowDetail,
          s.r16Status,
          s.r16Date,
          s.r21Status,
          s.r21Date,
        ];

    const row = riskSheet.addRow(rowVals);
    const overallCol = includeCourseCol ? 8 : 7;
    const minCol = includeCourseCol ? 9 : 8;
    row.eachCell((cell, colNumber) => {
      styleDataCell(cell, colNumber === overallCol || colNumber === minCol || colNumber === minCol + 1 ? 'right' : 'left');
    });
    applyAttendanceColor(row.getCell(overallCol), s.weightedAvg, thresholdRatio, true);
    applyAttendanceColor(row.getCell(minCol), s.minModuleRatio, thresholdRatio, true);
  }

  riskSheet.autoFilter = {
    from: { row: 1, column: 1 },
    to: { row: 1, column: riskHeaders.length },
  };
  autoFitColumns(riskSheet, 10, 48);

  // =========================================================================
  // Per-Year Sheets: Year 1, Year 2, Year 3, ...
  // =========================================================================
  for (const yr of years) {
    const yrReports = sortedReports.filter((r) => r.meta.studyYear === yr);
    const yrStudents = yrReports.flatMap((r) => r.students);

    // Union of all modules across all classes in this year
    const modInfoMap = new Map();
    for (const rep of yrReports) {
      for (const m of rep.modules) {
        if (!modInfoMap.has(m.code)) {
          modInfoMap.set(m.code, m);
        }
      }
    }
    const yrModules = Array.from(modInfoMap.values()).sort((a, b) => a.code.localeCompare(b.code));

    const ws = wb.addWorksheet(`Year ${yr}`, {
      views: [{ state: 'frozen', xSplit: includeCourseCol ? 6 : 5, ySplit: 1 }],
    });

    const baseHeaders = includeCourseCol
      ? ['Course', 'Class', 'Status', 'Student No', 'Student Name', 'Chinese Name', 'Type', 'Weighted Avg %', 'Simple Avg %', `Low Modules (<${thresholdPct}%)`]
      : ['Class', 'Status', 'Student No', 'Student Name', 'Chinese Name', 'Type', 'Weighted Avg %', 'Simple Avg %', `Low Modules (<${thresholdPct}%)`];
    const modHeadersRow = yrModules.map((m) => (m.contactHours ? `${m.code}\n(${m.contactHours}h)` : m.code));
    const tailHeaders = ['R16 Status', 'R16 Date', 'R21 Status', 'R21 Date'];
    const allHeaders = [...baseHeaders, ...modHeadersRow, ...tailHeaders];

    styleHeaderRow(ws.addRow(allHeaders));

    const overallColIdx = includeCourseCol ? 8 : 7;
    const simpleColIdx = overallColIdx + 1;
    const lowCountColIdx = overallColIdx + 2;
    const firstModColIdx = overallColIdx + 3;

    // Sort students by Course -> Class -> Student Name
    const sortedYrStudents = [...yrStudents].sort((a, b) => {
      if (a.courseCode !== b.courseCode) return a.courseCode.localeCompare(b.courseCode);
      if (a.className !== b.className) return a.className.localeCompare(b.className);
      return a.name.localeCompare(b.name);
    });

    for (const s of sortedYrStudents) {
      const baseVals = includeCourseCol
        ? [s.courseCode, s.className, s.status, s.studentNo, s.name, s.chineseName, s.studentType, s.weightedAvg, s.simpleAvg, s.lowModules.length]
        : [s.className, s.status, s.studentNo, s.name, s.chineseName, s.studentType, s.weightedAvg, s.simpleAvg, s.lowModules.length];
      const modVals = yrModules.map((m) => {
        const c = s.modules[m.code];
        if (!c || c.kind === 'na') return '-';
        if (c.kind === 'exempt') return 'EX';
        if (c.kind === 'attendance') return c.ratio;
        return c.raw;
      });
      const tailVals = [s.r16Status, s.r16Date, s.r21Status, s.r21Date];
      const row = ws.addRow([...baseVals, ...modVals, ...tailVals]);

      row.eachCell((cell, colNumber) => {
        styleDataCell(cell, colNumber >= overallColIdx && colNumber < firstModColIdx + yrModules.length ? 'right' : 'left');
        if (!s.isActive) {
          cell.font = STYLES.mutedFont;
          cell.fill = STYLES.mutedFill;
        }
      });

      applyAttendanceColor(row.getCell(overallColIdx), s.weightedAvg, thresholdRatio, s.isActive);
      applyAttendanceColor(row.getCell(simpleColIdx), s.simpleAvg, thresholdRatio, s.isActive);
      if (s.isActive && s.lowModules.length > 0) {
        row.getCell(lowCountColIdx).fill = STYLES.redFill;
        row.getCell(lowCountColIdx).font = STYLES.redFont;
      }

      yrModules.forEach((m, idx) => {
        const cell = row.getCell(firstModColIdx + idx);
        const modCell = s.modules[m.code];
        if (!modCell || modCell.kind === 'na') {
          cell.value = '-';
          cell.font = STYLES.mutedFont;
          cell.alignment = { vertical: 'middle', horizontal: 'center' };
        } else if (modCell.kind === 'exempt') {
          cell.value = 'EX';
          cell.font = STYLES.mutedFont;
          cell.alignment = { vertical: 'middle', horizontal: 'center' };
        } else if (modCell.kind === 'attendance') {
          applyAttendanceColor(cell, modCell.ratio, thresholdRatio, s.isActive);
        }
      });
    }

    // Bottom Summary Row for this Year (Active Students Average)
    const yrStats = computeGroupStats(yrStudents, thresholdRatio);
    const modAvgs = yrModules.map((m) => {
      let sum = 0;
      let cnt = 0;
      for (const s of yrStudents) {
        if (!s.isActive) continue;
        const c = s.modules[m.code];
        if (c && c.kind === 'attendance') {
          sum += c.ratio;
          cnt++;
        }
      }
      return cnt > 0 ? sum / cnt : '-';
    });

    const summaryBase = includeCourseCol
      ? ['YEAR SUMMARY', `${yrReports.length} class(es)`, `Active: ${yrStats.activeCount}/${yrStats.total}`, '', '', '', '', yrStats.weightedAvg, '', yrStats.anyModuleBelow]
      : ['YEAR SUMMARY', `Active: ${yrStats.activeCount}/${yrStats.total}`, '', '', '', '', yrStats.weightedAvg, '', yrStats.anyModuleBelow];
    const summaryRow = ws.addRow([...summaryBase, ...modAvgs, yrStats.r16Issued, '', yrStats.r21Issued, '']);
    summaryRow.eachCell((cell, colNumber) => {
      styleDataCell(cell, colNumber >= overallColIdx ? 'right' : 'left');
      cell.fill = STYLES.totalFill;
      cell.font = STYLES.boldFont;
      if (typeof cell.value === 'number' && (colNumber === overallColIdx || (colNumber >= firstModColIdx && colNumber < firstModColIdx + yrModules.length))) {
        cell.numFmt = '0.0%';
      }
    });

    ws.autoFilter = {
      from: { row: 1, column: 1 },
      to: { row: 1, column: allHeaders.length },
    };
    autoFitColumns(ws, 10, 32);
  }

  // =========================================================================
  // Sheet: Module Lecturers (Course, Class, Module, Teacher, CNA, Email)
  // =========================================================================
  const lecturerRows = [];
  for (const r of sortedReports) {
    const courseLabel = r.meta.courseFull || r.meta.courseCode || '';
    const classLabel = r.meta.className || '';
    const lecMap = r.moduleLecturers || {};
    for (const modCode of Object.keys(lecMap).sort()) {
      const modLec = lecMap[modCode];
      for (const roleObj of modLec.roles || []) {
        for (const lec of roleObj.lecturers || []) {
          lecturerRows.push([
            courseLabel,
            classLabel,
            modCode,
            roleObj.role || '',
            lec.name || '',
            lec.cna || '',
            lec.email || '',
          ]);
        }
      }
    }
  }

  if (lecturerRows.length > 0) {
    const lecSheet = wb.addWorksheet('Module Lecturers', {
      views: [{ state: 'frozen', ySplit: 1 }],
    });
    const lecHeaders = ['Course', 'Class', 'Module', 'Teaching Type', 'Lecturer Name', 'CNA Username', 'Email'];
    styleHeaderRow(lecSheet.addRow(lecHeaders));
    for (const vals of lecturerRows) {
      const row = lecSheet.addRow(vals);
      row.eachCell((cell) => styleDataCell(cell, 'left'));
    }
    lecSheet.autoFilter = {
      from: { row: 1, column: 1 },
      to: { row: 1, column: lecHeaders.length },
    };
    autoFitColumns(lecSheet, 12, 48);
  }

  fs.mkdirSync(path.dirname(outputPath), { recursive: true });
  await wb.xlsx.writeFile(outputPath);

  return {
    outputPath,
    years,
    classesCount: sortedReports.length,
    totalStudents: allStudents.length,
    activeStudents: allStats.activeCount,
    weightedAvg: allStats.weightedAvg,
    atRiskCount: atRiskStudents.length,
    anyModuleBelowCount: allStats.anyModuleBelow,
    estFailureRate: allFailRate,
  };
}

async function main() {
  const args = parseCliArgs(process.argv.slice(2));
  if (args.help) {
    printHelp();
    return;
  }

  const shared = loadSharedConfig({ workDir: args.workDir, listOptions: true });
  const workDir = shared.workDir || resolveWorkDir(args.workDir);
  const analysisCfg = shared.analysis || {};
  const inputDir = args.inputDir
    ? path.resolve(workDir, args.inputDir)
    : path.join(shared.baseOutputDir, analysisCfg.inputSubdir || 'attendance-report');
  const outputDir = args.outputDir
    ? path.resolve(workDir, args.outputDir)
    : path.join(shared.baseOutputDir, analysisCfg.outputSubdir || 'attendance-analysis');
  const thresholdPct = args.thresholdPct ?? analysisCfg.thresholdPct ?? 70;
  const upperBandPct = args.upperBandPct ?? analysisCfg.upperBandPct ?? 80;

  const logFile = path.join(workDir, 'attendance-analysis.log');
  const logger = createLogger(logFile, 'CAS Attendance Analysis');
  const thresholdRatio = thresholdPct / 100;

  const files = walkXlsxFiles(inputDir);
  if (files.length === 0) {
    throw new Error(`No exported .xlsx files found under: ${inputDir}`);
  }

  logger.log(`Scanning ${files.length} Excel file(s) from: ${inputDir}`);
  logger.log(`Low-attendance threshold: <${thresholdPct}%`);

  const parsedReports = [];
  for (const filePath of files) {
    const parsed = await parseCasAttendanceWorkbook(filePath, thresholdRatio);
    const campusLabel = getCampusFolderName({ text: parsed.meta.campus, value: parsed.meta.campus });
    parsed.meta.campusLabel = campusLabel;

    // Apply optional CLI filters
    if (args.campuses) {
      const hay = `${campusLabel} ${parsed.meta.campus}`.toLowerCase();
      if (!args.campuses.some((c) => hay.includes(c))) continue;
    }
    if (args.courses) {
      if (!args.courses.includes(parsed.meta.courseCode.toUpperCase())) continue;
    }
    if (args.semesters) {
      if (!args.semesters.includes(parsed.meta.semesterCode.toUpperCase())) continue;
    }

    parsedReports.push(parsed);
  }

  if (parsedReports.length === 0) {
    throw new Error('No exported Excel files matched the specified filters.');
  }

  // Group 1: Per Campus + Course + Semester
  const byCourseGroup = new Map();
  // Group 2: Per Campus + Semester (Combined across all courses)
  const byCampusSemGroup = new Map();

  for (const rep of parsedReports) {
    const cKey = `${rep.meta.campusLabel}||${rep.meta.courseCode}||${rep.meta.semesterCode}`;
    if (!byCourseGroup.has(cKey)) byCourseGroup.set(cKey, []);
    byCourseGroup.get(cKey).push(rep);

    const csKey = `${rep.meta.campusLabel}||${rep.meta.semesterCode}`;
    if (!byCampusSemGroup.has(csKey)) byCampusSemGroup.set(csKey, []);
    byCampusSemGroup.get(csKey).push(rep);
  }

  const generated = [];

  for (const [key, reps] of byCourseGroup.entries()) {
    const [campusLabel, courseCode, semCode] = key.split('||');
    const safeCampus = sanitizeFilename(campusLabel);
    const safeCourse = sanitizeFilename(courseCode);
    const safeSem = sanitizeFilename(semCode);

    const outPath = path.join(
      outputDir,
      safeCampus,
      safeCourse,
      safeSem,
      `${safeCourse}_${safeSem}_Attendance_Analysis.xlsx`
    );

    const result = await buildAnalysisWorkbook({
      title: `${reps[0].meta.courseFull} — Whole-Year Attendance Analysis`,
      subtitle: `Campus: ${reps[0].meta.campus}   |   Semester: ${reps[0].meta.semesterText}`,
      reports: reps,
      thresholdPct,
      upperBandPct,
      includeCourseCol: false,
      outputPath: outPath,
    });

    const avgStr = result.weightedAvg !== null ? `${(result.weightedAvg * 100).toFixed(1)}%` : 'N/A';
    logger.log(
      `Generated [${safeCampus} / ${safeCourse} / ${safeSem}] -> ${path.relative(outputDir, outPath)} ` +
        `(Years: ${result.years.map((y) => `Y${y}`).join(', ')}, Active: ${result.activeStudents}/${result.totalStudents}, Avg: ${avgStr}, At-Risk: ${result.atRiskCount})`
    );
    generated.push({ scope: 'course', campus: safeCampus, course: safeCourse, semester: safeSem, ...result });
  }

  // Also generate a combined Whole-Campus workbook whenever a Campus+Semester has 2+ courses
  for (const [key, reps] of byCampusSemGroup.entries()) {
    const uniqueCourses = [...new Set(reps.map((r) => r.meta.courseCode))];
    if (uniqueCourses.length < 2) continue;

    const [campusLabel, semCode] = key.split('||');
    const safeCampus = sanitizeFilename(campusLabel);
    const safeSem = sanitizeFilename(semCode);

    const outPath = path.join(
      outputDir,
      safeCampus,
      safeSem,
      `${safeCampus}_${safeSem}_All_Courses_Analysis.xlsx`
    );

    const result = await buildAnalysisWorkbook({
      title: `${reps[0].meta.campus} — Combined Whole-Year Attendance Analysis`,
      subtitle: `Courses: ${uniqueCourses.join(', ')}   |   Semester: ${reps[0].meta.semesterText}`,
      reports: reps,
      thresholdPct,
      upperBandPct,
      includeCourseCol: true,
      outputPath: outPath,
    });

    const avgStr = result.weightedAvg !== null ? `${(result.weightedAvg * 100).toFixed(1)}%` : 'N/A';
    logger.log(
      `Generated COMBINED [${safeCampus} / ${safeSem}] -> ${path.relative(outputDir, outPath)} ` +
        `(Courses: ${uniqueCourses.join(', ')}, Years: ${result.years.map((y) => `Y${y}`).join(', ')}, Active: ${result.activeStudents}/${result.totalStudents}, Avg: ${avgStr}, At-Risk: ${result.atRiskCount})`
    );
    generated.push({ scope: 'combined', campus: safeCampus, courses: uniqueCourses, semester: safeSem, ...result });
  }

  logger.log('============================================================');
  logger.log(`DONE! Created ${generated.length} analysis workbook(s) in: ${outputDir}`);
  logger.log('============================================================');

  if (args.json) {
    console.log(
      JSON.stringify(
        {
          ok: true,
          inputDir,
          outputDir,
          thresholdPct,
          generated,
        },
        null,
        2
      )
    );
  }
}

if (require.main === module) {
  main().catch((err) => {
    console.error('Analysis failed:', err);
    process.exit(1);
  });
}
