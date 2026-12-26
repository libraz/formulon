// A required string argument or record field reads `<path> is required` when absent or null and `<path> must be a
// string` when present but not a string; an optional string still takes null.
// FORMULON_NPM_ENTRY selects the staged subpath: "." (default) or "./threads".

import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import test from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';

const pkgRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const entry = process.env.FORMULON_NPM_ENTRY ?? '.';

async function loadPackage() {
  const pkg = JSON.parse(await readFile(path.join(pkgRoot, 'package.json'), 'utf8'));
  const target = pkg.exports?.[entry]?.import;
  if (!target) throw new Error(`package.json "exports" has no import target for ${entry}`);
  return import(pathToFileURL(path.resolve(pkgRoot, target)).href);
}

// Null and omission of a whole record's required field run from tools/api/required_field_cases.json
// (api_required_fields.test.mjs); a row here whose message the table holds runs only its other checks.
const GENERATED = new Set(
  JSON.parse(
    await readFile(path.resolve(pkgRoot, '..', '..', 'tools', 'api', 'required_field_cases.json'), 'utf8'),
  ).cases.map((c) => c.message),
);

let formulonPromise;
function getFormulon() {
  formulonPromise ??= loadPackage().then((mod) => mod.createFormulon());
  return formulonPromise;
}

async function withWorkbook(fn) {
  const f = await getFormulon();
  const wb = f.Workbook.createDefault();
  try {
    return await fn(wb, wb.sheet(0), f);
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

function refuses(fn, message) {
  assert.throws(
    fn,
    (e) => {
      assert.ok(e instanceof TypeError, `expected TypeError, got ${e?.name}: ${e?.message}`);
      assert.equal(e.message, message);
      return true;
    },
    message,
  );
}

// Each row places `value` in one required string slot of a call whose other arguments are valid; `path` is that
// slot's message path.
let tables = 0;
const ROWS = [
  ['evaluateFormula', 'Formulon.evaluateFormula formula', (_wb, _ws, f, v) => f.evaluateFormula(v)],
  ['Workbook.table', 'Workbook.table name', (wb, _ws, _f, v) => wb.table(v)],
  ['Sheet.rename', 'Sheet.rename newName', (_wb, ws, _f, v) => ws.rename(v)],
  [
    'Table.rename',
    'Table.rename name',
    (_wb, ws, _f, v) => {
      tables += 1;
      const range = { firstRow: 0, firstCol: 2 * tables, lastRow: 2, lastCol: 2 * tables + 1 };
      return ws.addTable({ range, name: `Sales${tables}` }).rename(v);
    },
  ],
  ['getHostFunction', 'Workbook.getHostFunction name', (wb, _ws, _f, v) => wb.getHostFunction(v)],
  ['removeHostFunction', 'Workbook.removeHostFunction name', (wb, _ws, _f, v) => wb.removeHostFunction(v)],
  ['setComment', 'Sheet.setComment comment.text', (_wb, ws, _f, v) => ws.setComment('A1', { text: v })],
  ['addTable name', 'Sheet.addTable input.name', (_wb, ws, _f, v) => ws.addTable({ range: 'A1:B3', name: v })],
  [
    'addProtectedRange name',
    'Sheet.addProtectedRange input.name',
    (_wb, ws, _f, v) => ws.addProtectedRange({ name: v, ranges: ['A1:B2'] }),
  ],
  ['addPerson', 'Workbook.addPerson person.displayName', (wb, _ws, _f, v) => wb.addPerson({ displayName: v })],
  [
    'addThreadedComment text',
    'Sheet.addThreadedComment comment.text',
    (wb, ws, _f, v) => ws.addThreadedComment({ cell: 'A1', personId: wb.addPerson({ displayName: 'Bob' }), text: v }),
  ],
  [
    'addThreadedComment personId',
    'Sheet.addThreadedComment comment.personId',
    (_wb, ws, _f, v) => ws.addThreadedComment({ cell: 'A1', personId: v, text: 'hi' }),
  ],
  [
    'addThreadedComment mention personId',
    'Sheet.addThreadedComment comment.mentions[0].personId',
    (wb, ws, _f, v) =>
      ws.addThreadedComment({
        cell: 'A1',
        personId: wb.addPerson({ displayName: 'Bob' }),
        text: 'hi @Bob',
        mentions: [{ personId: v, start: 3, end: 7 }],
      }),
  ],
  [
    'setThemeScriptFont script',
    'Workbook.setThemeScriptFont font.script',
    (wb, _ws, f, v) => wb.setThemeScriptFont({ scheme: f.FontScheme.Major, script: v, typeface: 'Arial' }),
  ],
  [
    'setThemeScriptFont typeface',
    'Workbook.setThemeScriptFont font.typeface',
    (wb, _ws, f, v) => wb.setThemeScriptFont({ scheme: f.FontScheme.Major, script: 'Jpan', typeface: v }),
  ],
  [
    'getThemeScriptFont',
    'Workbook.getThemeScriptFont key.script',
    (wb, _ws, f, v) => wb.getThemeScriptFont({ scheme: f.FontScheme.Major, script: v }),
  ],
  [
    'setCellPhoneticRuns',
    'Sheet.setCellPhoneticRuns runs[0].text',
    (_wb, ws, _f, v) => ws.setCellPhoneticRuns('A1', [{ start: 0, end: 1, text: v }]),
  ],
  ['setCellStyle', 'Workbook.setCellStyle record.name', (wb, _ws, _f, v) => wb.setCellStyle({ name: v })],
  ['setTableStyle', 'Workbook.setTableStyle style.name', (wb, _ws, _f, v) => wb.setTableStyle({ name: v })],
];

for (const [name, path, call] of ROWS) {
  if (!GENERATED.has(`${path} is required`)) {
    test(`${name}: an absent or null string is required`, async () => {
      await withWorkbook((wb, ws, f) => {
        refuses(() => call(wb, ws, f, undefined), `${path} is required`);
        refuses(() => call(wb, ws, f, null), `${path} is required`);
      });
    });
  }

  test(`${name}: a non-string is not a string`, async () => {
    await withWorkbook((wb, ws, f) => {
      refuses(() => call(wb, ws, f, 5), `${path} must be a string`);
    });
  });
}

test('a null numberFormat patch key must not be null', async () => {
  await withWorkbook((_wb, ws) => {
    refuses(
      () => ws.updateCellFormat('A1', { numberFormat: null }),
      'Sheet.updateCellFormat patch.numberFormat must not be null',
    );
  });
});

test('an optional string still takes null', async () => {
  await withWorkbook((wb, ws) => {
    ws.setComment('A1', { text: 'x', author: null });
    const withNull = ws.getComment('A1');
    assert.equal(withNull.text, 'x');
    assert.equal(withNull.author, null);
    ws.setComment('B1', { text: 'x' });
    const omitted = ws.getComment('B1');
    assert.equal(omitted.text, 'x');
    assert.equal(omitted.author, withNull.author);

    const rect = { firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 0 };
    assert.equal(wb.formatReference(rect, { sheetName: null }), 'A1');
    assert.equal(wb.formatReference(rect, { sheetName: null }), wb.formatReference(rect, {}));
    assert.equal(wb.formatReference(rect, { sheetName: null }), wb.formatReference(rect));
  });
});
