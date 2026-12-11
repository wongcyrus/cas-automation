const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');

function decodeXmlEntities(str) {
  if (!str) return '';
  return str
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#([0-9]+);/g, (_, dec) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&');
}

function colLettersToIndex(letters) {
  let idx = 0;
  for (let i = 0; i < letters.length; i++) {
    idx = idx * 26 + (letters.charCodeAt(i) - 64);
  }
  return idx - 1; // 0-based
}

function parseSharedStrings(xml) {
  const strings = [];
  if (!xml) return strings;
  const siRegex = /<(?:[A-Za-z0-9_]+:)?si\b[^>]*>([\s\S]*?)<\/(?:[A-Za-z0-9_]+:)?si>/g;
  let m;
  while ((m = siRegex.exec(xml)) !== null) {
    const inner = m[1];
    let text = '';
    const tRegex = /<(?:[A-Za-z0-9_]+:)?t\b[^>]*>([\s\S]*?)<\/(?:[A-Za-z0-9_]+:)?t>/g;
    let tm;
    while ((tm = tRegex.exec(inner)) !== null) {
      text += decodeXmlEntities(tm[1]);
    }
    strings.push(text);
  }
  return strings;
}

function parseSheetRows(sheetXml, sharedStrings = []) {
  const rows = [];
  const rowRegex = /<(?:[A-Za-z0-9_]+:)?row\b[^>]*>([\s\S]*?)<\/(?:[A-Za-z0-9_]+:)?row>/g;
  let rm;

  while ((rm = rowRegex.exec(sheetXml)) !== null) {
    const rowInner = rm[1];
    const rowCells = [];
    const cellRegex = /<(?:[A-Za-z0-9_]+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:[A-Za-z0-9_]+:)?c>)/g;
    let cm;

    while ((cm = cellRegex.exec(rowInner)) !== null) {
      const attrs = cm[1];
      const inner = cm[2] || '';

      const refMatch = attrs.match(/\br="([A-Z]+)(\d+)"/);
      const typeMatch = attrs.match(/\bt="([^"]+)"/);
      const colIdx = refMatch ? colLettersToIndex(refMatch[1]) : rowCells.length;
      const cellType = typeMatch ? typeMatch[1] : '';

      const fMatch = inner.match(/<(?:[A-Za-z0-9_]+:)?f\b[^>]*>([\s\S]*?)<\/(?:[A-Za-z0-9_]+:)?f>/);
      const vMatch = inner.match(/<(?:[A-Za-z0-9_]+:)?v\b[^>]*>([\s\S]*?)<\/(?:[A-Za-z0-9_]+:)?v>/);
      const formula = fMatch ? decodeXmlEntities(fMatch[1]).trim() : null;

      let value = null;
      if (cellType === 's' && vMatch) {
        const sIdx = parseInt(vMatch[1], 10);
        value = Number.isFinite(sIdx) && sharedStrings[sIdx] !== undefined ? sharedStrings[sIdx] : '';
      } else if (cellType === 'inlineStr') {
        let txt = '';
        const tRegex = /<(?:[A-Za-z0-9_]+:)?t\b[^>]*>([\s\S]*?)<\/(?:[A-Za-z0-9_]+:)?t>/g;
        let tm;
        while ((tm = tRegex.exec(inner)) !== null) {
          txt += decodeXmlEntities(tm[1]);
        }
        value = txt;
      } else if (vMatch) {
        const rawV = decodeXmlEntities(vMatch[1]);
        value = cellType === 'str' || cellType === 'b' ? rawV : rawV;
      }

      rowCells[colIdx] = {
        ref: refMatch ? `${refMatch[1]}${refMatch[2]}` : '',
        type: cellType,
        formula,
        value,
      };
    }

    rows.push(rowCells);
  }

  return rows;
}

function evaluateAttendanceCell(cell, headerContactHours = null) {
  if (!cell) return { kind: 'na', raw: '-' };

  if (cell.formula) {
    const f = cell.formula.trim().replace(/^=/, '');
    // CAS format: =<minutes>/60/<contactHours>
    const div3 = f.match(/^([0-9.]+)\s*\/\s*([0-9.]+)\s*\/\s*([0-9.]+)$/);
    if (div3) {
      const minutes = parseFloat(div3[1]);
      const denom1 = parseFloat(div3[2]);
      const contactHours = parseFloat(div3[3]);
      if (denom1 > 0 && contactHours > 0) {
        const attendedHours = minutes / denom1;
        return {
          kind: 'attendance',
          ratio: attendedHours / contactHours,
          attendedHours,
          contactHours,
          minutes,
          raw: cell.formula,
        };
      }
    }

    // CAS format: =0 or numeric literal formula
    const numOnly = f.match(/^([0-9.]+)$/);
    if (numOnly) {
      const ratio = parseFloat(numOnly[1]);
      const hours = headerContactHours || 0;
      return {
        kind: 'attendance',
        ratio,
        attendedHours: ratio * hours,
        contactHours: hours,
        minutes: ratio * hours * 60,
        raw: cell.formula,
      };
    }

    // Fallback safe numeric ratio a/b
    const div2 = f.match(/^([0-9.]+)\s*\/\s*([0-9.]+)$/);
    if (div2) {
      const a = parseFloat(div2[1]);
      const b = parseFloat(div2[2]);
      if (b > 0) {
        const ratio = a / b;
        const hours = headerContactHours || b;
        return {
          kind: 'attendance',
          ratio,
          attendedHours: ratio * hours,
          contactHours: hours,
          minutes: ratio * hours * 60,
          raw: cell.formula,
        };
      }
    }
  }

  const rawText = cell.value === null || cell.value === undefined ? '' : String(cell.value).trim();
  if (!rawText || rawText === '-') {
    return { kind: 'na', raw: '-' };
  }
  if (rawText.toUpperCase() === 'EX') {
    return { kind: 'exempt', raw: 'EX' };
  }

  // Handle plain percentage or numeric value if ever exported as cached value
  const pctMatch = rawText.match(/^([0-9.]+)%$/);
  if (pctMatch) {
    const ratio = parseFloat(pctMatch[1]) / 100;
    const hours = headerContactHours || 0;
    return {
      kind: 'attendance',
      ratio,
      attendedHours: ratio * hours,
      contactHours: hours,
      minutes: ratio * hours * 60,
      raw: rawText,
    };
  }

  if (/^[0-9.]+$/.test(rawText)) {
    const num = parseFloat(rawText);
    const ratio = num > 1.5 ? num / 100 : num;
    const hours = headerContactHours || 0;
    return {
      kind: 'attendance',
      ratio,
      attendedHours: ratio * hours,
      contactHours: hours,
      minutes: ratio * hours * 60,
      raw: rawText,
    };
  }

  return { kind: 'other', raw: rawText };
}

function parseModuleHeader(headerText) {
  const clean = String(headerText || '').trim();
  const m = clean.match(/^([A-Z0-9]+)\s*\(([0-9.]+)\s*hours?\)$/i);
  if (m) {
    return {
      code: m[1].trim(),
      contactHours: parseFloat(m[2]),
      header: clean,
    };
  }
  return {
    code: clean,
    contactHours: null,
    header: clean,
  };
}

function parseModuleLecturersLine(line) {
  const clean = String(line || '').trim();
  const dashIdx = clean.indexOf(' - ');
  if (dashIdx === -1) return null;

  const moduleCode = clean.slice(0, dashIdx).trim();
  const rest = clean.slice(dashIdx + 3).trim();
  if (!moduleCode || !rest) return null;

  const roles = [];
  const lecturerMap = new Map();
  const segments = rest.split(';').map((s) => s.trim()).filter(Boolean);

  for (const seg of segments) {
    const colonIdx = seg.indexOf(':');
    if (colonIdx === -1) continue;
    const role = seg.slice(0, colonIdx).trim();
    const peopleText = seg.slice(colonIdx + 1).trim();
    const lecturers = [];

    for (const part of peopleText.split(',')) {
      const item = part.trim();
      if (!item) continue;
      const m = item.match(/^(.*?)\s*\(([^()]+)\)\s*$/);
      const name = m ? m[1].trim() : item;
      const cna = m ? m[2].trim() : '';
      const email = cna ? `${cna}@vtc.edu.hk` : '';
      lecturers.push({ name, cna, email });

      const key = `${name}|${cna}`;
      if (!lecturerMap.has(key)) {
        lecturerMap.set(key, { name, cna, email, roles: [] });
      }
      const existing = lecturerMap.get(key);
      if (role && !existing.roles.includes(role)) {
        existing.roles.push(role);
      }
    }

    if (role || lecturers.length > 0) {
      roles.push({ role, lecturers });
    }
  }

  return {
    moduleCode,
    raw: clean,
    roles,
    lecturers: Array.from(lecturerMap.values()),
  };
}

function extractStudyYear(className) {
  const clean = String(className || '').trim();
  // e.g. S1:1A -> 1, S1:2B -> 2, S1:3R -> 3, S2:1C -> 1
  const m = clean.match(/^S[123]:(\d+)/i);
  if (m) return parseInt(m[1], 10);
  const fallback = clean.match(/(\d+)/);
  return fallback ? parseInt(fallback[1], 10) : 0;
}

function classifyStudentStatus(rawStatus) {
  const text = String(rawStatus || '').trim();
  if (!text) {
    return { label: 'Active', isActive: true, raw: '' };
  }
  const lower = text.toLowerCase();
  if (lower.includes('dereg') || lower.includes('[d]')) {
    return { label: text, isActive: false, category: 'Deregistered', raw: text };
  }
  if (lower.includes('suspend') || lower.includes('defer') || lower.includes('[s]')) {
    return { label: text, isActive: false, category: 'Suspended/Deferred', raw: text };
  }
  return { label: text, isActive: true, category: 'Other', raw: text };
}

function getCellText(row, colIdx) {
  const c = row && row[colIdx];
  if (!c || c.value === null || c.value === undefined) return '';
  return String(c.value).trim();
}

async function parseCasAttendanceWorkbook(filePath, thresholdRatio = 0.7) {
  const buf = fs.readFileSync(filePath);
  const zip = await JSZip.loadAsync(buf);

  const sheetEntry =
    zip.file('xl/worksheets/sheet.xml') ||
    zip.file('xl/worksheets/sheet1.xml') ||
    Object.values(zip.files).find((f) => /^xl\/worksheets\/.*\.xml$/i.test(f.name));

  if (!sheetEntry) {
    throw new Error(`No worksheet XML found inside ${filePath}`);
  }

  const sheetXml = await sheetEntry.async('string');
  const ssEntry = zip.file('xl/sharedStrings.xml');
  const sharedStrings = ssEntry ? parseSharedStrings(await ssEntry.async('string')) : [];
  const rows = parseSheetRows(sheetXml, sharedStrings);

  // Extract metadata from top rows & footer rows
  const meta = {
    filePath,
    fileName: path.basename(filePath),
    campus: '',
    courseFull: '',
    courseCode: '',
    yearField: '',
    className: '',
    studyYear: 0,
    semesterText: '',
    semesterCode: '',
    showAttendanceIn: '',
    generatedOn: '',
    updatedAsAt: '',
  };

  let headerRowIdx = -1;
  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    const colA = getCellText(row, 0);
    const colB = getCellText(row, 1);
    const colC = getCellText(row, 2);

    if (colA === 'Campus') meta.campus = colC;
    else if (colA === 'Course') {
      meta.courseFull = colC;
      meta.courseCode = colC.split('-')[0].trim();
    } else if (colA === 'Year') meta.yearField = colC;
    else if (colA === 'Class') {
      meta.className = colC;
      meta.studyYear = extractStudyYear(colC);
    } else if (colA === 'Show attendance in') meta.showAttendanceIn = colC;
    else if (colA === 'Semester') {
      meta.semesterText = colC;
      const sm = colC.match(/Semester\s*(\d+)/i);
      meta.semesterCode = sm ? `S${sm[1]}` : colC;
    } else if (colA.startsWith('Generated on:')) {
      meta.generatedOn = colA.replace(/^Generated on:\s*/i, '').trim();
    } else if (colA.startsWith('The student attendance record is updated as at')) {
      meta.updatedAsAt = colA
        .replace(/^The student attendance record is updated as at\s*/i, '')
        .replace(/\s*\.\s*$/, '')
        .trim();
    }

    if (colB === 'Student Name' && headerRowIdx === -1) {
      headerRowIdx = i;
    }
  }

  if (headerRowIdx === -1) {
    throw new Error(`Could not find "Student Name" header row in ${filePath}`);
  }

  const headerRow = rows[headerRowIdx];
  const r16ColIdx = headerRow.findIndex((c) => c && String(c.value || '').trim() === 'R16 Issue Status');
  const modEndIdx = r16ColIdx !== -1 ? r16ColIdx : headerRow.length;

  const moduleLecturers = {};
  let inLecturersSection = false;
  for (let i = headerRowIdx + 1; i < rows.length; i++) {
    const row = rows[i];
    const colA = getCellText(row, 0);
    if (!colA) continue;
    if (/^Module Lecturer\(s\):?$/i.test(colA)) {
      inLecturersSection = true;
      continue;
    }
    if (colA.startsWith('Generated on:') || colA.startsWith('The student attendance record')) {
      break;
    }
    if (inLecturersSection) {
      const parsedLec = parseModuleLecturersLine(colA);
      if (parsedLec) {
        moduleLecturers[parsedLec.moduleCode] = parsedLec;
      }
    }
  }

  const modules = [];
  for (let col = 5; col < modEndIdx; col++) {
    const hText = getCellText(headerRow, col);
    if (!hText) continue;
    const modHeader = parseModuleHeader(hText);
    const lecInfo = moduleLecturers[modHeader.code];
    modules.push({
      colIdx: col,
      ...modHeader,
      lecturers: lecInfo ? lecInfo.lecturers : [],
      lecturerRoles: lecInfo ? lecInfo.roles : [],
    });
  }

  const students = [];
  for (let i = headerRowIdx + 1; i < rows.length; i++) {
    const row = rows[i];
    const colA = getCellText(row, 0);
    const name = getCellText(row, 1);
    const chineseName = getCellText(row, 2);
    const studentNo = getCellText(row, 3);
    const studentType = getCellText(row, 4);

    if (/^Module Lecturer\(s\):?$/i.test(colA) || colA.startsWith('Generated on:') || colA.startsWith('The student attendance record')) {
      break;
    }
    if (!name && !studentNo) {
      continue;
    }

    const statusInfo = classifyStudentStatus(colA);
    const moduleData = {};
    let totalAttendedHours = 0;
    let totalContactHours = 0;
    let ratioSum = 0;
    let enrolledCount = 0;
    let exemptCount = 0;
    let minRatio = null;
    const lowModules = [];

    for (const mod of modules) {
      const parsed = evaluateAttendanceCell(row[mod.colIdx], mod.contactHours);
      moduleData[mod.code] = parsed;

      if (parsed.kind === 'attendance') {
        enrolledCount++;
        ratioSum += parsed.ratio;
        if (parsed.contactHours > 0) {
          totalAttendedHours += parsed.attendedHours;
          totalContactHours += parsed.contactHours;
        }
        if (minRatio === null || parsed.ratio < minRatio) {
          minRatio = parsed.ratio;
        }
        if (parsed.ratio < thresholdRatio) {
          lowModules.push({ code: mod.code, ratio: parsed.ratio });
        }
      } else if (parsed.kind === 'exempt') {
        exemptCount++;
      }
    }

    const weightedAvg = totalContactHours > 0 ? totalAttendedHours / totalContactHours : enrolledCount > 0 ? ratioSum / enrolledCount : null;
    const simpleAvg = enrolledCount > 0 ? ratioSum / enrolledCount : null;

    const r16Status = r16ColIdx !== -1 ? getCellText(row, r16ColIdx) : '-';
    const r16Date = r16ColIdx !== -1 ? getCellText(row, r16ColIdx + 1) : '-';
    const r21Status = r16ColIdx !== -1 ? getCellText(row, r16ColIdx + 2) : '-';
    const r21Date = r16ColIdx !== -1 ? getCellText(row, r16ColIdx + 3) : '-';

    students.push({
      courseCode: meta.courseCode,
      campus: meta.campus,
      semesterCode: meta.semesterCode,
      studyYear: meta.studyYear,
      className: meta.className,
      status: statusInfo.label,
      isActive: statusInfo.isActive,
      statusCategory: statusInfo.category || 'Active',
      name,
      chineseName,
      studentNo,
      studentType,
      modules: moduleData,
      enrolledModules: enrolledCount,
      exemptModules: exemptCount,
      totalAttendedHours,
      totalContactHours,
      weightedAvg,
      simpleAvg,
      minModuleRatio: minRatio,
      lowModules,
      r16Status,
      r16Date,
      r21Status,
      r21Date,
    });
  }

  return {
    meta,
    modules,
    moduleLecturers,
    students,
  };
}

module.exports = {
  parseCasAttendanceWorkbook,
  extractStudyYear,
  evaluateAttendanceCell,
  parseModuleLecturersLine,
};
