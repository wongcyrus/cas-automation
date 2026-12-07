const crypto = require('crypto');
const fs = require('fs');
const path = require('path');
const readline = require('readline');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');
const { resolveWorkDir, createLogger } = require('../lib/cas-browser');
const { SALT_LEN, isEncryptedValue, encryptText, decryptText } = require('../lib/pii-crypto');

const DEFAULT_PII_HEADERS = ['student name', 'chinese name', 'student no'];

function parseCliArgs(argv) {
  const args = {
    action: null, // 'encrypt' | 'decrypt'
    targetPath: null,
    outPath: null,
    inPlace: false,
    password: null,
    columns: null,
    workDir: null,
    help: false,
  };

  for (let i = 0; i < argv.length; i++) {
    const token = argv[i];
    const next = argv[i + 1];

    if (token === '--help' || token === '-h') {
      args.help = true;
    } else if ((token === 'encrypt' || token === 'decrypt') && !args.action) {
      args.action = token;
    } else if ((token === '--input' || token === '-i' || token === '--file') && next) {
      i++;
      args.targetPath = next.trim();
    } else if ((token === '--out' || token === '-o') && next) {
      i++;
      args.outPath = next.trim();
    } else if (token === '--in-place') {
      args.inPlace = true;
    } else if ((token === '--password' || token === '-p') && next) {
      i++;
      args.password = next;
    } else if ((token === '--columns' || token === '--cols') && next) {
      i++;
      args.columns = next
        .split(',')
        .map((s) => s.trim().toLowerCase())
        .filter(Boolean);
    } else if (token === '--work-dir' && next) {
      i++;
      args.workDir = next.trim();
    } else if (!token.startsWith('-') && !args.targetPath) {
      args.targetPath = token.trim();
    }
  }

  return args;
}

function printHelp() {
  console.log(`
VTC CAS Excel PII Encrypt / Decrypt Tool (AES-256-GCM)

Encrypts or decrypts student PII columns (Student Name, Chinese Name, Student No)
in exported CAS reports and analysis Excel workbooks using a user password.

Usage:
  node scripts/pii-excel.js <encrypt|decrypt> --input <file-or-dir> [options]

Options:
  -i, --input <path>        .xlsx file or folder to process recursively (default: ./exports)
  -o, --out <path>          Output .xlsx file or folder (default: adds _encrypted / _decrypted suffix)
      --in-place            Overwrite the input .xlsx file(s) directly
  -p, --password <pw>       Password (or set CAS_PII_PASSWORD env var; otherwise prompts interactively)
      --columns <list>      Comma-separated header names (default: "Student Name,Chinese Name,Student No")
      --work-dir <path>     Working directory for relative paths & logs
  -h, --help                Show this help message

Examples:
  node scripts/pii-excel.js encrypt --input "./exports/attendance-analysis"
  node scripts/pii-excel.js decrypt --input "./exports/attendance-analysis" --in-place
`);
}

function promptMaskedPassword(promptText) {
  return new Promise((resolve) => {
    const rl = readline.createInterface({
      input: process.stdin,
      output: process.stdout,
      terminal: true,
    });

    const onData = (char) => {
      const s = char.toString();
      if (s === '\r' || s === '\n' || s === '\u0004') {
        process.stdin.removeListener('data', onData);
      } else if (s === '\u0003') {
        process.exit(1);
      } else {
        readline.clearLine(process.stdout, 0);
        readline.cursorTo(process.stdout, 0);
        process.stdout.write(promptText + '*'.repeat(rl.line.length));
      }
    };

    if (process.stdin.isTTY) {
      process.stdin.on('data', onData);
    }

    rl.question(promptText, (answer) => {
      if (process.stdin.isTTY) {
        process.stdin.removeListener('data', onData);
      }
      rl.close();
      resolve(answer);
    });
  });
}

async function resolvePassword(args) {
  if (args.password) return args.password;
  if (process.env.CAS_PII_PASSWORD) return process.env.CAS_PII_PASSWORD;

  if (!process.stdin.isTTY) {
    throw new Error('Password required. Pass --password or set CAS_PII_PASSWORD environment variable.');
  }

  const pw = await promptMaskedPassword(`Enter password to ${args.action} PII: `);
  if (!pw) {
    throw new Error('Password cannot be empty.');
  }
  if (args.action === 'encrypt') {
    const confirm = await promptMaskedPassword('Confirm password: ');
    if (pw !== confirm) {
      throw new Error('Passwords do not match.');
    }
  }
  return pw;
}

function walkXlsxFiles(targetPath) {
  const stat = fs.statSync(targetPath);
  if (stat.isFile()) return [targetPath];
  const results = [];
  for (const entry of fs.readdirSync(targetPath, { withFileTypes: true })) {
    const full = path.join(targetPath, entry.name);
    if (entry.isDirectory()) {
      results.push(...walkXlsxFiles(full));
    } else if (entry.isFile() && /\.xlsx$/i.test(entry.name) && !entry.name.startsWith('~$')) {
      results.push(full);
    }
  }
  return results.sort();
}

function getCellPlainString(val) {
  if (val === null || val === undefined) return '';
  if (typeof val === 'object') {
    if (Array.isArray(val.richText)) return val.richText.map((t) => t.text).join('');
    if (val.result !== undefined) return String(val.result);
    if (val.text !== undefined) return String(val.text);
  }
  return String(val);
}

function findHeaderColumnsInRows(rows, targetHeaders) {
  for (let r = 0; r < rows.length; r++) {
    const row = rows[r];
    const matchedCols = [];
    for (let c = 0; c < row.length; c++) {
      const txt = String(row[c] || '').trim().toLowerCase();
      if (txt && targetHeaders.includes(txt)) {
        matchedCols.push(c);
      }
    }
    if (matchedCols.length > 0) {
      return { headerRowIdx: r, cols: matchedCols };
    }
  }
  return null;
}

async function processWithExcelJS(inputFile, outputFile, action, password, targetHeaders, cryptoOpts) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(inputFile);

  let touchedCells = 0;

  for (const ws of wb.worksheets) {
    const rowsMatrix = [];
    for (let r = 1; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      const arr = [];
      for (let c = 1; c <= row.cellCount; c++) {
        arr[c - 1] = getCellPlainString(row.getCell(c).value);
      }
      rowsMatrix.push(arr);
    }

    const found = findHeaderColumnsInRows(rowsMatrix, targetHeaders);
    if (!found) continue;

    for (let r = found.headerRowIdx + 2; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      for (const colZero of found.cols) {
        const cell = row.getCell(colZero + 1);
        const raw = getCellPlainString(cell.value).trim();
        if (!raw || raw === '-') continue;

        if (action === 'encrypt') {
          if (isEncryptedValue(raw)) continue;
          cell.value = encryptText(raw, password, cryptoOpts);
          touchedCells++;
        } else {
          if (!isEncryptedValue(raw)) continue;
          cell.value = decryptText(raw, password, cryptoOpts);
          touchedCells++;
        }
      }
    }
  }

  fs.mkdirSync(path.dirname(outputFile), { recursive: true });
  await wb.xlsx.writeFile(outputFile);
  return touchedCells;
}

function escapeXml(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function decodeXml(str) {
  return String(str || '')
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
  return idx - 1;
}

// Fallback processor for CAS raw exported .xlsx (non-standard xl/worksheets/sheet.xml with x: prefix)
async function processCasRawXmlWorkbook(inputFile, outputFile, action, password, targetHeaders, cryptoOpts) {
  const buf = fs.readFileSync(inputFile);
  const zip = await JSZip.loadAsync(buf);

  const sheetPath = zip.file('xl/worksheets/sheet.xml') ? 'xl/worksheets/sheet.xml' : null;
  if (!sheetPath) {
    throw new Error(`Unsupported workbook layout in ${inputFile}`);
  }

  let sheetXml = await zip.file(sheetPath).async('string');

  // Identify header row & target columns first
  const rowMatches = [...sheetXml.matchAll(/<((?:[A-Za-z0-9_]+:)?row)\b[^>]*>([\s\S]*?)<\/\1>/g)];
  const rowsText = rowMatches.map((rm) => {
    const arr = [];
    for (const cm of rm[2].matchAll(/<(?:[A-Za-z0-9_]+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:[A-Za-z0-9_]+:)?c>)/g)) {
      const refM = cm[1].match(/\br="([A-Z]+)(\d+)"/);
      const vM = (cm[2] || '').match(/<(?:[A-Za-z0-9_]+:)?v\b[^>]*>([\s\S]*?)<\/(?:[A-Za-z0-9_]+:)?v>/);
      if (refM && vM) {
        arr[colLettersToIndex(refM[1])] = decodeXml(vM[1]).trim();
      }
    }
    return arr;
  });

  const found = findHeaderColumnsInRows(rowsText, targetHeaders);
  if (!found) {
    fs.mkdirSync(path.dirname(outputFile), { recursive: true });
    fs.writeFileSync(outputFile, buf);
    return 0;
  }

  const targetColSet = new Set(found.cols);
  let rowIdx = -1;
  let touchedCells = 0;

  sheetXml = sheetXml.replace(/<((?:[A-Za-z0-9_]+:)?row)\b([^>]*)>([\s\S]*?)<\/\1>/g, (fullRow, rowTag, rowAttrs, rowInner) => {
    rowIdx++;
    if (rowIdx <= found.headerRowIdx) return fullRow;

    const updatedInner = rowInner.replace(
      /<((?:[A-Za-z0-9_]+:)?c)\b([^>]*)>([\s\S]*?)<\/\1>/g,
      (fullCell, cTag, cAttrs, cInner) => {
        const refM = cAttrs.match(/\br="([A-Z]+)(\d+)"/);
        if (!refM) return fullCell;
        const colIdx = colLettersToIndex(refM[1]);
        if (!targetColSet.has(colIdx)) return fullCell;

        const vMatch = cInner.match(/<((?:[A-Za-z0-9_]+:)?v)\b([^>]*)>([\s\S]*?)<\/\1>/);
        if (!vMatch) return fullCell;

        const raw = decodeXml(vMatch[3]).trim();
        if (!raw || raw === '-') return fullCell;

        let nextVal = raw;
        if (action === 'encrypt') {
          if (isEncryptedValue(raw)) return fullCell;
          nextVal = encryptText(raw, password, cryptoOpts);
        } else {
          if (!isEncryptedValue(raw)) return fullCell;
          nextVal = decryptText(raw, password, cryptoOpts);
        }
        touchedCells++;

        const updatedCInner = cInner.replace(
          /<((?:[A-Za-z0-9_]+:)?v)\b([^>]*)>[\s\S]*?<\/\1>/,
          `<${vMatch[1]}${vMatch[2]}>${escapeXml(nextVal)}</${vMatch[1]}>`
        );
        return `<${cTag}${cAttrs}>${updatedCInner}</${cTag}>`;
      }
    );

    return `<${rowTag}${rowAttrs}>${updatedInner}</${rowTag}>`;
  });

  zip.file(sheetPath, sheetXml);
  const outBuf = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  fs.mkdirSync(path.dirname(outputFile), { recursive: true });
  fs.writeFileSync(outputFile, outBuf);
  return touchedCells;
}

async function processWorkbook(inputFile, outputFile, action, password, targetHeaders, cryptoOpts) {
  try {
    return await processWithExcelJS(inputFile, outputFile, action, password, targetHeaders, cryptoOpts);
  } catch (err) {
    if (err && /Decryption failed|Password is required/i.test(err.message || '')) {
      throw err;
    }
    // Fallback for CAS raw exported sheets (xl/worksheets/sheet.xml)
    return await processCasRawXmlWorkbook(inputFile, outputFile, action, password, targetHeaders, cryptoOpts);
  }
}

function computeOutputPath(filePath, inputRoot, args) {
  if (args.inPlace) return filePath;

  const isSingleFile = fs.statSync(inputRoot).isFile();
  const suffix = args.action === 'encrypt' ? '_encrypted' : '_decrypted';

  if (args.outPath) {
    const resolvedOut = path.resolve(path.dirname(inputRoot), args.outPath);
    if (isSingleFile && /\.xlsx$/i.test(resolvedOut)) {
      return resolvedOut;
    }
    const rel = isSingleFile ? path.basename(filePath) : path.relative(inputRoot, filePath);
    return path.join(resolvedOut, rel);
  }

  const parsed = path.parse(filePath);
  return path.join(parsed.dir, `${parsed.name}${suffix}${parsed.ext}`);
}

async function main() {
  const args = parseCliArgs(process.argv.slice(2));
  if (args.help || !args.action) {
    printHelp();
    if (!args.help && !args.action) process.exit(1);
    return;
  }

  const workDir = resolveWorkDir(args.workDir);
  const logger = createLogger(path.join(workDir, 'pii-excel.log'), `CAS PII ${args.action.toUpperCase()}`);
  const inputRoot = args.targetPath ? path.resolve(workDir, args.targetPath) : path.join(workDir, 'exports');

  if (!fs.existsSync(inputRoot)) {
    throw new Error(`Input path not found: ${inputRoot}`);
  }

  const files = walkXlsxFiles(inputRoot);
  if (files.length === 0) {
    throw new Error(`No .xlsx files found under: ${inputRoot}`);
  }

  const password = await resolvePassword(args);
  const targetHeaders = args.columns || DEFAULT_PII_HEADERS;
  const cryptoOpts = {
    salt: crypto.randomBytes(SALT_LEN),
    keyCache: new Map(),
  };

  logger.log(`Action: ${args.action} | Files: ${files.length} | Columns: ${targetHeaders.join(', ')} | In-Place: ${args.inPlace}`);

  let totalCells = 0;
  for (const file of files) {
    const outFile = computeOutputPath(file, inputRoot, args);
    const count = await processWorkbook(file, outFile, args.action, password, targetHeaders, cryptoOpts);
    totalCells += count;
    logger.log(`${args.action === 'encrypt' ? 'Encrypted' : 'Decrypted'} ${count} cell(s): ${path.relative(workDir, outFile)}`);
  }

  logger.log(`DONE! Processed ${files.length} workbook(s), ${totalCells} PII cell(s) updated.`);
}

if (require.main === module) {
  main().catch((err) => {
    console.error(`PII ${err.message || err}`);
    process.exit(1);
  });
}

module.exports = { processWorkbook };
