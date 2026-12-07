const fs = require('fs');
const http = require('http');
const path = require('path');
const yaml = require('js-yaml');
const { chromium } = require('playwright-core');

const SKILL_DIR = path.resolve(__dirname, '..');

function resolveWorkDir(explicitWorkDir = null) {
  if (explicitWorkDir) {
    return path.resolve(explicitWorkDir);
  }
  if (process.env.CAS_WORK_DIR) {
    return path.resolve(process.env.CAS_WORK_DIR);
  }
  return process.cwd();
}

function parseStructuredConfigFile(filePath) {
  const raw = fs.readFileSync(filePath, 'utf8');
  if (/\.ya?ml$/i.test(filePath)) {
    return yaml.load(raw) || {};
  }
  return JSON.parse(raw);
}

function resolveConfigFile(basePathNoExt) {
  for (const ext of ['.yaml', '.yml', '.json']) {
    const candidate = `${basePathNoExt}${ext}`;
    if (fs.existsSync(candidate)) return candidate;
  }
  return null;
}

const DEFAULT_CONFIG = {
  casUrl: 'https://cas.vtc.edu.hk/',
  academicYear: '',
  campus: 'AUTO',
  years: ['ALL'],
  semesters: ['S1'],
  targets: [],
  outputDir: './exports',
  groupBySubfolders: true,
  includeCampusInFolder: true,
  includeCourseInFilename: true,
  cdpPort: 19222,
  loginTimeoutMs: 5 * 60 * 1000,
};

// Friendly aliases for common VTC campuses so configs stay readable
const CAMPUS_ALIASES = [
  {
    aliases: ['hkiit', 'hkiit (lwl)', 'hkiit-lwl', 'hkiit lwl'],
    match: (text) => text.toLowerCase().includes('hong kong institute of information technology'),
  },
  {
    aliases: ['ive (lwl)', 'ive-lwl', 'ive lwl', 'lwl'],
    match: (text) => text.toLowerCase().startsWith('institute of vocational education (lee wai lee)'),
  },
  {
    aliases: ['ive (ty)', 'ive-ty', 'ive ty', 'ty'],
    match: (text) => text.toLowerCase().startsWith('institute of vocational education (tsing yi)'),
  },
  {
    aliases: ['ive (st)', 'ive-st', 'ive st', 'st'],
    match: (text) => text.toLowerCase().startsWith('institute of vocational education (sha tin)'),
  },
  {
    aliases: ['ive (tm)', 'ive-tm', 'ive tm', 'tm'],
    match: (text) => text.toLowerCase().startsWith('institute of vocational education (tuen mun)'),
  },
  {
    aliases: ['ive (cw)', 'ive-cw', 'ive cw', 'cw'],
    match: (text) => text.toLowerCase().startsWith('institute of vocational education (chai wan)'),
  },
  {
    aliases: ['ive (mh)', 'ive-mh', 'ive mh', 'mh'],
    match: (text) => text.toLowerCase().startsWith('institute of vocational education (morrison hill)'),
  },
  {
    aliases: ['ive (kt)', 'ive-kt', 'ive kt', 'kt'],
    match: (text) => text.toLowerCase().startsWith('institute of vocational education (kwai chung)'),
  },
  {
    aliases: ['ive (hw)', 'ive-hw', 'ive hw', 'hw'],
    match: (text) =>
      text.toLowerCase().startsWith('institute of vocational education (hapei') ||
      text.toLowerCase().startsWith('institute of vocational education (haking wong)'),
  },
];

function sanitizeFilename(name) {
  return String(name).trim().replace(/[<>:"/\\|?*]+/g, '_');
}

function isPlaceholderOption(opt) {
  if (!opt) return true;
  const val = String(opt.value || '').trim();
  const text = String(opt.text || '').trim().toLowerCase();
  return !val || val === '*' || val === '-' || text.startsWith('select a ');
}

function getCampusFolderName(resolvedCampus) {
  const text = String(resolvedCampus.text || '').trim();
  const lower = text.toLowerCase();

  if (lower.includes('hong kong institute of information technology')) {
    const paren = text.match(/\(([^)]+)\)/);
    return paren ? sanitizeFilename(`HKIIT_${paren[1].replace(/\s+/g, '_')}`) : 'HKIIT';
  }

  const iveMatch = text.match(/Institute of Vocational Education\s*\(([^)]+)\)/i);
  if (iveMatch) {
    return sanitizeFilename(`IVE_${iveMatch[1].replace(/\s+/g, '_')}`);
  }

  if (text) {
    return sanitizeFilename(text.replace(/\s+/g, '_')).slice(0, 40);
  }

  return sanitizeFilename(resolvedCampus.value);
}

function parseSemesterList(raw) {
  const normalized = String(raw).trim().toUpperCase();
  if (normalized === 'ALL' || normalized === 'S1-S3') {
    return ['S1', 'S2', 'S3'];
  }
  const list = normalized
    .split(',')
    .map((s) => s.trim())
    .filter(Boolean)
    .map((s) => (/^[123]$/.test(s) ? `S${s}` : s));

  const valid = list.filter((s) => /^S[123]$/.test(s));
  if (valid.length === 0) {
    throw new Error(`Invalid semester "${raw}". Use S1, S2, S3, ALL, or a comma-separated list like S1,S2.`);
  }
  return [...new Set(valid)];
}

function parseCommonCliArgs(argv) {
  const args = {
    workDir: null,
    semesters: null,
    courses: null,
    academicYear: null,
    campuses: null,
    years: null,
    outputDir: null,
    listOptions: false,
    help: false,
  };

  for (let i = 0; i < argv.length; i++) {
    const token = argv[i];
    const next = argv[i + 1];

    if (token === '--help' || token === '-h') {
      args.help = true;
    } else if (token === '--list') {
      args.listOptions = true;
    } else if (token === '--work-dir' && next) {
      i++;
      args.workDir = next.trim();
    } else if ((token === '--semester' || token === '--semesters' || token === '-s') && next) {
      i++;
      args.semesters = parseSemesterList(next);
    } else if (token === '--all-semesters') {
      args.semesters = ['S1', 'S2', 'S3'];
    } else if ((token === '--course' || token === '--courses' || token === '-c') && next) {
      i++;
      args.courses = next
        .split(',')
        .map((s) => s.trim())
        .filter(Boolean);
    } else if ((token === '--ay' || token === '--academic-year') && next) {
      i++;
      args.academicYear = next.trim();
    } else if ((token === '--campus' || token === '--campuses') && next) {
      i++;
      args.campuses = next
        .split(',')
        .map((s) => s.trim())
        .filter(Boolean);
    } else if ((token === '--year' || token === '--years') && next) {
      i++;
      args.years = next
        .split(',')
        .map((s) => s.trim())
        .filter(Boolean);
    } else if ((token === '--out' || token === '--output') && next) {
      i++;
      args.outputDir = next.trim();
    }
  }

  return args;
}

function normalizeTargets(merged, cliArgs) {
  const defaultCampus = merged.campus || 'AUTO';
  const defaultYears = Array.isArray(merged.years) ? merged.years.map(String) : ['0'];

  if (cliArgs.campuses || cliArgs.courses) {
    const campuses = cliArgs.campuses || [defaultCampus];
    const courses = cliArgs.courses || ['ALL'];
    const years = cliArgs.years || defaultYears;
    return campuses.map((campus) => ({
      campus: String(campus).trim(),
      courses: courses.map((c) => String(c).trim()),
      years: years.map((y) => String(y).trim()),
    }));
  }

  if (Array.isArray(merged.targets) && merged.targets.length > 0) {
    return merged.targets.map((t) => {
      const courseList = Array.isArray(t.courses) ? t.courses : t.course ? [t.course] : ['ALL'];
      const yearList = Array.isArray(t.years)
        ? t.years
        : t.year !== undefined
          ? [t.year]
          : cliArgs.years || defaultYears;
      return {
        campus: String(t.campus || defaultCampus).trim(),
        courses: courseList.map((c) => String(c).trim()).filter(Boolean),
        years: yearList.map((y) => String(y).trim()).filter(Boolean),
      };
    });
  }

  if (Array.isArray(merged.courses) && merged.courses.length > 0) {
    return [
      {
        campus: defaultCampus,
        courses: merged.courses.map((c) => String(typeof c === 'string' ? c : c.code || c.course).trim()),
        years: cliArgs.years || defaultYears,
      },
    ];
  }

  return [];
}

function loadSharedConfig(cliArgs = {}, options = {}) {
  const { reportSubdir = '', logFileName = 'export.log', errorScreenshotName = 'error.png' } = options;
  const workDir = resolveWorkDir(cliArgs.workDir);

  let fileConfig = {};
  const resolvedConfigPath = resolveConfigFile(path.join(workDir, 'config'));
  if (resolvedConfigPath) {
    fileConfig = parseStructuredConfigFile(resolvedConfigPath);
  }

  const merged = {
    ...DEFAULT_CONFIG,
    ...fileConfig,
  };

  if (cliArgs.academicYear) merged.academicYear = cliArgs.academicYear;
  if (cliArgs.years) merged.years = cliArgs.years;
  if (cliArgs.semesters) merged.semesters = cliArgs.semesters;
  if (process.env.OUTPUT_DIR) merged.outputDir = process.env.OUTPUT_DIR;
  if (cliArgs.outputDir) merged.outputDir = cliArgs.outputDir;

  if (typeof merged.semesters === 'string') {
    merged.semesters = parseSemesterList(merged.semesters);
  } else if (Array.isArray(merged.semesters)) {
    merged.semesters = parseSemesterList(merged.semesters.join(','));
  }

  merged.targets = normalizeTargets(merged, cliArgs);

  if (!cliArgs.listOptions && merged.targets.length === 0) {
    throw new Error('No targets configured. Add campus/courses to config.json or pass --campus / --course.');
  }

  const baseOutputDir = path.resolve(workDir, merged.outputDir);
  merged.workDir = workDir;
  merged.skillDir = SKILL_DIR;
  merged.baseOutputDir = baseOutputDir;
  merged.outputDir = reportSubdir && !cliArgs.outputDir ? path.join(baseOutputDir, reportSubdir) : baseOutputDir;
  merged.profileDir = path.join(workDir, '.chrome-profile');
  merged.logFile = path.join(workDir, logFileName);
  merged.errorScreenshot = path.join(workDir, errorScreenshotName);

  return merged;
}

function createLogger(logFilePath, title = 'CAS Automation') {
  fs.writeFileSync(logFilePath, `=== ${title} Started: ${new Date().toISOString()} ===\n`, 'utf8');

  return {
    log(msg) {
      const line = `[${new Date().toLocaleTimeString()}] ${msg}`;
      console.log(line);
      fs.appendFileSync(logFilePath, line + '\n', 'utf8');
    },
    error(msg, err) {
      const detail = err ? `${msg}\n${err.stack || err.message || err}` : msg;
      console.error(detail);
      fs.appendFileSync(logFilePath, `[ERROR ${new Date().toLocaleTimeString()}] ${detail}\n`, 'utf8');
    },
  };
}

async function waitUntilCondition(page, fn, arg, label, timeoutMs = 25000) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    try {
      const ok = await page.evaluate(fn, arg);
      if (ok) return;
    } catch (_) {
      // Ignore transient "Execution context was destroyed" during ASP.NET postbacks
    }
    await page.waitForTimeout(300);
  }
  throw new Error(`Timed out waiting for: ${label}`);
}

async function waitForPageReady(page, extraDelayMs = 800) {
  try {
    await page.waitForLoadState('domcontentloaded', { timeout: 15000 });
  } catch (_) {}
  try {
    await page.waitForLoadState('networkidle', { timeout: 10000 });
  } catch (_) {}
  await page.waitForTimeout(extraDelayMs);
}

async function getDropdownOptions(page, selector) {
  await waitUntilCondition(
    page,
    (sel) => {
      const el = document.querySelector(sel);
      return Boolean(el && el.options && el.options.length > 0);
    },
    selector,
    `${selector} options to load`
  );

  return page.locator(`${selector} option`).evaluateAll((opts) =>
    opts.map((o) => ({
      text: (o.textContent || '').trim(),
      value: o.value,
    }))
  );
}

function resolveOptionValue(options, target, isCampus = false) {
  const want = String(target).trim();
  const wantLower = want.toLowerCase();

  const exactVal = options.find((o) => o.value === want);
  if (exactVal) return exactVal;

  const exactText = options.find((o) => o.text.toLowerCase() === wantLower);
  if (exactText) return exactText;

  if (isCampus) {
    const aliasRule = CAMPUS_ALIASES.find((r) => r.aliases.includes(wantLower));
    if (aliasRule) {
      const matched = options.find((o) => !isPlaceholderOption(o) && aliasRule.match(o.text));
      if (matched) return matched;
    }
  }

  const semMatch = want.match(/^S([123])$/i);
  if (semMatch) {
    const bySemText = options.find((o) => new RegExp(`Semester\\s*${semMatch[1]}\\b`, 'i').test(o.text));
    if (bySemText) return bySemText;
  }

  const byPrefix = options.find((o) => !isPlaceholderOption(o) && o.text.toLowerCase().startsWith(wantLower));
  if (byPrefix) return byPrefix;

  const bySubstring = options.find((o) => !isPlaceholderOption(o) && o.text.toLowerCase().includes(wantLower));
  if (bySubstring) return bySubstring;

  return null;
}

async function selectDropdownIfNeeded(page, selector, target, waitForNextSelector = null, logger = console) {
  await waitUntilCondition(
    page,
    (sel) => {
      const el = document.querySelector(sel);
      return Boolean(el && !el.disabled && el.options && el.options.length > 0);
    },
    selector,
    `${selector} to be enabled`
  );

  const isCampus = selector.includes('ddlCampus');
  const options = await getDropdownOptions(page, selector);
  const resolved = resolveOptionValue(options, target, isCampus);
  if (!resolved) {
    const available = options.map((o) => `${o.value} (${o.text})`).join(', ');
    throw new Error(`Option "${target}" not found in ${selector}. Available: ${available}`);
  }

  const current = await page.locator(selector).inputValue();
  if (current !== resolved.value) {
    logger.log(`Selecting ${selector} = "${resolved.value}" (${resolved.text}) [was "${current}"]`);
    await page.locator(selector).selectOption(resolved.value);
    await waitForPageReady(page, 1200);
  } else {
    logger.log(`${selector} already set to "${resolved.value}" (${resolved.text})`);
  }

  await waitUntilCondition(
    page,
    ({ sel, val }) => {
      const el = document.querySelector(sel);
      return Boolean(el && !el.disabled && el.value === val);
    },
    { sel: selector, val: resolved.value },
    `${selector} value to stay "${resolved.value}"`
  );

  if (waitForNextSelector) {
    await waitUntilCondition(
      page,
      (sel) => {
        const el = document.querySelector(sel);
        return Boolean(el && !el.disabled && el.options && el.options.length > 0);
      },
      waitForNextSelector,
      `${waitForNextSelector} to become enabled`
    );
  }

  return resolved;
}

async function ensureChecked(page, selector, desired, logger = console) {
  let state;
  try {
    state = await page.evaluate((sel) => {
      const el = document.querySelector(sel);
      if (!el) return { exists: false };
      return { exists: true, disabled: Boolean(el.disabled), checked: Boolean(el.checked) };
    }, selector);
  } catch (_) {
    await waitForPageReady(page, 800);
    state = await page.evaluate((sel) => {
      const el = document.querySelector(sel);
      if (!el) return { exists: false };
      return { exists: true, disabled: Boolean(el.disabled), checked: Boolean(el.checked) };
    }, selector);
  }

  if (!state.exists || state.disabled) return;
  if (state.checked === desired) return;

  logger.log(`Setting ${selector} checked=${desired}`);
  try {
    if (desired) {
      await page.locator(selector).check({ timeout: 10000 });
    } else {
      await page.locator(selector).uncheck({ timeout: 10000 });
    }
  } catch (_) {
    await page.locator(selector).click({ force: true }).catch(() => {});
  }

  await waitForPageReady(page, 900);

  await waitUntilCondition(
    page,
    ({ sel, want }) => {
      const el = document.querySelector(sel);
      return Boolean(el && Boolean(el.checked) === want);
    },
    { sel: selector, want: desired },
    `${selector} checked=${desired}`
  );
}

async function launchCasBrowser(profileDir, logger = console) {
  fs.mkdirSync(profileDir, { recursive: true });
  const options = {
    headless: false,
    acceptDownloads: true,
    viewport: null,
    // Allow Chrome's native Password Manager ("Save password" & autofill) inside .chrome-profile
    ignoreDefaultArgs: ['--enable-automation', '--password-store=basic', '--use-mock-keychain'],
    args: ['--start-maximized', '--new-window'],
  };

  try {
    return await chromium.launchPersistentContext(profileDir, {
      ...options,
      channel: 'chrome',
    });
  } catch (err) {
    logger.log(`Chrome launch failed (${err.message}), falling back to Edge...`);
    return await chromium.launchPersistentContext(profileDir, {
      ...options,
      channel: 'msedge',
    });
  }
}

function fetchJson(url, timeoutMs = 1500) {
  return new Promise((resolve, reject) => {
    const req = http.get(url, { timeout: timeoutMs }, (res) => {
      if (res.statusCode !== 200) {
        res.resume();
        return reject(new Error(`HTTP ${res.statusCode}`));
      }
      let data = '';
      res.setEncoding('utf8');
      res.on('data', (chunk) => {
        data += chunk;
      });
      res.on('end', () => {
        try {
          resolve(JSON.parse(data));
        } catch (err) {
          reject(err);
        }
      });
    });
    req.on('timeout', () => req.destroy(new Error('timeout')));
    req.on('error', reject);
  });
}

function getCasHost(casUrl) {
  try {
    return new URL(casUrl).hostname.toLowerCase();
  } catch (_) {
    return 'cas.vtc.edu.hk';
  }
}

async function findLiveCasCdpEndpoint(cdpPort, casHost) {
  const ports = cdpPort === 9222 ? [9222] : [cdpPort, 9222];
  const hosts = ['127.0.0.1', '[::1]'];

  for (const port of ports) {
    for (const host of hosts) {
      const base = `http://${host}:${port}`;
      try {
        const version = await fetchJson(`${base}/json/version`, 1500);
        if (!version || !version.webSocketDebuggerUrl) continue;

        // If probing legacy fallback port 9222, confirm it actually has a CAS tab (avoid attaching to unrelated Chrome/IDE)
        if (port !== cdpPort) {
          const targets = await fetchJson(`${base}/json/list`, 1500).catch(() => []);
          const hasCasTab = Array.isArray(targets) && targets.some((t) => String(t.url || '').toLowerCase().includes(casHost));
          if (!hasCasTab) continue;
        }

        return { base, wsUrl: version.webSocketDebuggerUrl };
      } catch (_) {
        // Try next candidate
      }
    }
  }
  return null;
}

async function openCasSession(config, logger = console) {
  const cdpPort = config.cdpPort || 19222;
  const casHost = getCasHost(config.casUrl);

  // Reuse an already-open Chrome session (e.g. started via Setup-Login.bat) if available
  const live = await findLiveCasCdpEndpoint(cdpPort, casHost);
  if (live) {
    try {
      const browser = await chromium.connectOverCDP(live.wsUrl, { timeout: 5000 });
      const context = browser.contexts()[0] || (await browser.newContext({ acceptDownloads: true }));
      const pages = context.pages();
      const casPage = pages.find((p) => p.url().toLowerCase().includes(casHost));
      const page = casPage || pages[0] || (await context.newPage());
      await page.bringToFront().catch(() => {});
      logger.log(`Attached to existing Chrome session at ${live.base} (will keep Chrome open when finished).`);
      return {
        context,
        page,
        reused: true,
        async close() {
          // Disconnect CDP without closing the user's open Chrome window
          await browser.close().catch(() => {});
        },
      };
    } catch (err) {
      logger.log(`Found Chrome CDP at ${live.base} but could not attach (${err.message}); launching fresh browser...`);
    }
  }

  const context = await launchCasBrowser(config.profileDir, logger);
  const page = context.pages()[0] || (await context.newPage());
  await page.bringToFront().catch(() => {});
  return {
    context,
    page,
    reused: false,
    async close() {
      await context.close().catch(() => {});
    },
  };
}

async function ensureCasLoggedIn(page, config, logger = console) {
  const casHost = getCasHost(config.casUrl);
  const currentUrl = (page.url() || '').toLowerCase();
  if (!currentUrl.includes(casHost)) {
    logger.log(`Opening ${config.casUrl}...`);
    await page.goto(config.casUrl, { waitUntil: 'domcontentloaded' });
    await waitForPageReady(page, 800);
  } else {
    logger.log(`Using open CAS tab: ${page.url()}`);
    await waitForPageReady(page, 500);
  }

  const isLoggedIn = async () => {
    try {
      return await page.evaluate(() => {
        const links = Array.from(document.querySelectorAll('a'));
        return links.some((a) => /Logout/i.test(a.textContent || '') || /^Reports$/i.test((a.textContent || '').trim()));
      });
    } catch (_) {
      return false;
    }
  };

  if (await isLoggedIn()) {
    logger.log('Already logged in.');
    return;
  }

  logger.log('============================================================');
  logger.log('Please log in to VTC CAS in the opened Chrome window.');
  logger.log('Waiting up to 5 minutes for login to complete...');
  logger.log('============================================================');

  const deadline = Date.now() + config.loginTimeoutMs;
  while (Date.now() < deadline) {
    if (await isLoggedIn()) {
      logger.log(`Login detected! Current URL: ${page.url()}`);
      await waitForPageReady(page, 800);
      return;
    }
    await page.waitForTimeout(1000);
  }

  throw new Error('Timed out waiting for manual login to VTC CAS.');
}

async function openCasReportFromMenu(page, reportRowText, roleColumnIndex = 0, readySelector = null, logger = console) {
  if (readySelector) {
    const alreadyThere = await page.evaluate((sel) => Boolean(document.querySelector(sel)), readySelector).catch(() => false);
    if (alreadyThere) {
      logger.log(`Already on "${reportRowText}" page.`);
      return;
    }
  }

  logger.log(`Navigating via Reports -> ${reportRowText}...`);
  const reportsLink = page.locator('a', { hasText: /^Reports$/i }).first();
  await reportsLink.waitFor({ state: 'visible', timeout: 20000 });
  await Promise.all([page.waitForLoadState('domcontentloaded'), reportsLink.click()]);
  await waitForPageReady(page, 800);

  const viewLinks = page.locator('tr', { hasText: reportRowText }).locator('a', { hasText: /^View$/i });
  const targetLink = viewLinks.nth(roleColumnIndex);
  await targetLink.waitFor({ state: 'visible', timeout: 20000 });
  await Promise.all([page.waitForLoadState('domcontentloaded'), targetLink.click()]);
  await waitForPageReady(page, 1000);

  if (readySelector) {
    await waitUntilCondition(
      page,
      (sel) => Boolean(document.querySelector(sel)),
      readySelector,
      `${reportRowText} page (${readySelector})`
    );
  }
  logger.log(`Opened "${reportRowText}": ${page.url()}`);
}

module.exports = {
  ROOT_DIR: SKILL_DIR,
  SKILL_DIR,
  resolveWorkDir,
  parseStructuredConfigFile,
  resolveConfigFile,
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
};
