const { spawn } = require('child_process');
const fs = require('fs');
const {
  loadSharedConfig,
  createLogger,
} = require('../lib/cas-browser');

const CHROME_CANDIDATES = [
  'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe',
  'C:\\Program Files (x86)\\Google\\Chrome\\Application\\chrome.exe',
  'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe',
  'C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe',
];

function findBrowserExecutable() {
  for (const exe of CHROME_CANDIDATES) {
    if (fs.existsSync(exe)) return exe;
  }
  throw new Error(`No Chrome or Edge executable found. Checked: ${CHROME_CANDIDATES.join(', ')}`);
}

async function main() {
  const config = loadSharedConfig(
    { listOptions: true },
    {
      logFileName: 'setup-login.log',
    }
  );
  const logger = createLogger(config.logFile, 'CAS Setup Login');
  fs.mkdirSync(config.profileDir, { recursive: true });

  const browserExe = findBrowserExecutable();
  const cdpPort = config.cdpPort || 19222;

  logger.log(`Launching browser: ${browserExe}`);
  logger.log(`Profile dir: ${config.profileDir}`);
  logger.log(`Remote debugging endpoint: http://127.0.0.1:${cdpPort}`);
  logger.log('');
  logger.log('============================================================');
  logger.log('1. Sign in to VTC CAS in the Chrome window that opens.');
  logger.log('2. Click "Save" when Chrome prompts to save your password.');
  logger.log('3. Keep Chrome open to reuse this live session across scripts,');
  logger.log('   or close Chrome once your password is saved.');
  logger.log('============================================================');

  const child = spawn(
    browserExe,
    [
      `--user-data-dir=${config.profileDir}`,
      '--remote-debugging-address=127.0.0.1',
      `--remote-debugging-port=${cdpPort}`,
      '--no-first-run',
      '--no-default-browser-check',
      '--start-maximized',
      config.casUrl,
    ],
    {
      stdio: 'ignore',
    }
  );

  await new Promise((resolve, reject) => {
    child.on('error', reject);
    child.on('exit', (code) => {
      logger.log(`Browser closed (exit code ${code}).`);
      resolve();
    });
  });
}

if (require.main === module) {
  main().catch((err) => {
    console.error('Setup login failed:', err);
    process.exit(1);
  });
}
