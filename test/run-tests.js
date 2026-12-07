const assert = require('assert');
const fs = require('fs');
const os = require('os');
const path = require('path');
const {
  parseCasLessonDate,
  isLessonInDateRange,
  filterRollbackManifestLessons,
  listBackupRuns,
  resolveRollbackDir,
} = require('../scripts/take-attendance');

function run() {
  // 1. parseCasLessonDate across academic year boundary (2026-2027)
  assert.strictEqual(parseCasLessonDate('10/Sep (Thu) 09:30', '2026-2027'), '2026-09-10');
  assert.strictEqual(parseCasLessonDate('03/Dec (Thu) 09:30', '2026-2027'), '2026-12-03');
  assert.strictEqual(parseCasLessonDate('15/Jan (Fri) 14:00', '2026-2027'), '2027-01-15');
  assert.strictEqual(parseCasLessonDate('invalid', '2026-2027'), null);

  // 2. isLessonInDateRange
  assert.strictEqual(isLessonInDateRange('2026-09-10', '2026-09-10', '2026-09-10', false), true);
  assert.strictEqual(isLessonInDateRange('2026-09-17', '2026-09-10', '2026-09-10', false), false);
  assert.strictEqual(isLessonInDateRange('2099-01-01', '', '', true), false);
  assert.strictEqual(isLessonInDateRange('2099-01-01', '', '', false), true);

  // 3. filterRollbackManifestLessons (date + module filter)
  const sampleManifest = [
    { moduleCode: 'ITE4116M', label: '03/Sep (Thu) 09:30', activity: 'WS-1/02' },
    { moduleCode: 'ITE4116M', label: '10/Sep (Thu) 09:30', activity: 'WS-1/02' },
    { moduleCode: 'ITE4116M', label: '10/Sep (Thu) 09:30', activity: 'WS-1/01' },
    { moduleCode: 'ITP4120', label: '10/Sep (Thu) 14:00', activity: 'L/01' },
  ];
  const filteredDateOnly = filterRollbackManifestLessons(
    sampleManifest,
    null,
    '2026-09-10',
    '2026-09-10',
    false,
    '2026-2027'
  );
  assert.strictEqual(filteredDateOnly.matchedCount, 3);
  assert.strictEqual(filteredDateOnly.lessonsByModule.get('ITE4116M').length, 2);
  assert.strictEqual(filteredDateOnly.lessonsByModule.get('ITP4120').length, 1);

  const filteredModuleAndDate = filterRollbackManifestLessons(
    sampleManifest,
    ['ITE4116M'],
    '2026-09-10',
    '2026-09-10',
    false,
    '2026-2027'
  );
  assert.strictEqual(filteredModuleAndDate.matchedCount, 2);
  assert.strictEqual(filteredModuleAndDate.lessonsByModule.has('ITP4120'), false);

  // 4. listBackupRuns + resolveRollbackDir("latest") using temp directory
  const tmpRoot = fs.mkdtempSync(path.join(os.tmpdir(), 'cas-backup-test-'));
  try {
    const older = path.join(tmpRoot, '2026-12-07T01-00-00_ITE4116M');
    const newer = path.join(tmpRoot, '2026-12-07T02-00-00_ITE3101');
    const invalid = path.join(tmpRoot, '2026-12-07T03-00-00_incomplete');
    fs.mkdirSync(older);
    fs.mkdirSync(newer);
    fs.mkdirSync(invalid);

    fs.writeFileSync(
      path.join(older, 'manifest.json'),
      JSON.stringify({
        createdAt: '2026-12-07T01:00:00.000Z',
        modules: ['ITE4116M'],
        lessons: [{ moduleCode: 'ITE4116M', label: '03/Sep (Thu) 09:30' }],
      })
    );
    fs.writeFileSync(
      path.join(newer, 'manifest.json'),
      JSON.stringify({
        createdAt: '2026-12-07T02:00:00.000Z',
        modules: ['ITE3101'],
        lessons: [{ moduleCode: 'ITE3101', label: '03/Sep (Thu) 15:00' }],
      })
    );

    const runs = listBackupRuns(tmpRoot);
    assert.strictEqual(runs.length, 2);
    assert.strictEqual(runs[0].name, '2026-12-07T02-00-00_ITE3101');

    assert.strictEqual(resolveRollbackDir(tmpRoot, tmpRoot, 'latest', null), newer);
    assert.strictEqual(resolveRollbackDir(tmpRoot, tmpRoot, 'latest', ['ITE4116M']), older);
  } finally {
    fs.rmSync(tmpRoot, { recursive: true, force: true });
  }

  console.log('All offline unit tests passed (4 suites).');
}

run();
