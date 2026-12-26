// A required `CellRect` argument or record field reads `<path> is required` when absent or null, and a missing
// coordinate reads `<path>.<coordinate> is required`, before the call touches the sheet.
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

async function withSheet(fn) {
  const f = await getFormulon();
  const wb = f.Workbook.createDefault();
  try {
    return await fn(wb.sheet(0), wb);
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

const RECT = { firstRow: 0, firstCol: 0, lastRow: 1, lastCol: 1 };
const FIELDS = ['firstRow', 'firstCol', 'lastRow', 'lastCol'];

// Each row places `range` in the one required `CellRect` slot of a call whose other arguments are valid; `path` is
// that slot's message path.
const ROWS = [
  ['insertCells', 'Sheet.insertCells range', (ws, range) => ws.insertCells(range, 0)],
  ['deleteCells', 'Sheet.deleteCells range', (ws, range) => ws.deleteCells(range, 2)],
  ['addDataTable', 'Sheet.addDataTable spec.range', (ws, range) => ws.addDataTable({ range, rowInput: 'Z1' })],
  [
    'setArrayFormula',
    'Sheet.setArrayFormula arrayFormula.range',
    (ws, range) => ws.setArrayFormula({ range, formula: '=1' }),
  ],
  ['addMerge', 'Sheet.addMerge range', (ws, range) => ws.addMerge(range)],
  ['removeMerge', 'Sheet.removeMerge range', (ws, range) => ws.removeMerge(range)],
  ['removeHyperlink', 'Sheet.removeHyperlink range', (ws, range) => ws.removeHyperlink(range)],
  [
    'setHyperlink',
    'Sheet.setHyperlink link.range',
    (ws, range) => ws.setHyperlink({ range, target: 'https://example.com/' }),
  ],
  ['getMergesInRange', 'Sheet.getMergesInRange range', (ws, range) => ws.getMergesInRange(range)],
  ['evaluateCfRange', 'Sheet.evaluateCfRange range', (ws, range) => ws.evaluateCfRange(range)],
  ['getCellRectPt', 'Sheet.getCellRectPt range', (ws, range) => ws.getCellRectPt(range)],
  ['updateCellFormat', 'Sheet.updateCellFormat range', (ws, range) => ws.updateCellFormat(range, {})],
  ['recalcViewport', 'Sheet.recalcViewport viewport', (ws, range) => ws.recalcViewport(range)],
  ['ooxml.getRangeXfBases', 'SheetOoxml.getRangeXfBases range', (ws, range) => ws.ooxml.getRangeXfBases(range)],
  [
    'ooxml.getRangeXfBasesExcluding',
    'SheetOoxml.getRangeXfBasesExcluding range',
    (ws, range) => ws.ooxml.getRangeXfBasesExcluding(range, []),
  ],
  [
    'ooxml.setRangeXfIndex',
    'SheetOoxml.setRangeXfIndex range',
    (ws, range) => ws.ooxml.setRangeXfIndex(range, ws.ooxml.getRangeXfBases('A1')[0]),
  ],
  ['ooxml.remapRangeXfs', 'SheetOoxml.remapRangeXfs range', (ws, range) => ws.ooxml.remapRangeXfs(range, new Map())],
  ['ooxml.snapshotRangeXfs', 'SheetOoxml.snapshotRangeXfs range', (ws, range) => ws.ooxml.snapshotRangeXfs(range)],
  ['addTable', 'Sheet.addTable input.range', (ws, range) => ws.addTable({ range, name: 'Sales' })],
  ['setAutoFilter', 'Sheet.setAutoFilter filter.range', (ws, range) => ws.setAutoFilter({ range })],
  [
    'setAutoFilter sort',
    'Sheet.setAutoFilter filter.sort.range',
    (ws, range) => ws.setAutoFilter({ range: 'A1:B3', sort: { range } }),
  ],
];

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

for (const [name, path, call] of ROWS) {
  test(`${name}: an absent or null range is required`, async () => {
    await withSheet((ws) => {
      refuses(() => call(ws, undefined), `${path} is required`);
      refuses(() => call(ws, null), `${path} is required`);
    });
  });

  if (!GENERATED.has(`${path}.firstRow is required`)) {
    test(`${name}: a range missing a coordinate names it`, async () => {
      await withSheet((ws) => {
        for (const field of FIELDS) {
          const { [field]: _omitted, ...partial } = RECT;
          refuses(() => call(ws, partial), `${path}.${field} is required`);
        }
      });
    });
  }
}

test('getCellsInRange: an absent or null range is the used range', async () => {
  await withSheet((ws) => {
    ws.setNumber('B2', 1);
    ws.setNumber('C4', 2);
    const used = ws.getUsedRange();
    assert.deepEqual(
      [used.firstRow, used.firstCol, used.lastRow, used.lastCol],
      [1, 1, 3, 2],
      'the used range spans both cells',
    );
    const project = (page) => ({
      cells: page.cells.map((c) => [c.row, c.col, c.formula, c.value, c.kind]),
      nextCursor: page.nextCursor,
    });
    const explicit = project(ws.getCellsInRange(used));
    assert.equal(explicit.cells.length, 2);
    assert.deepEqual(project(ws.getCellsInRange()), explicit);
    assert.deepEqual(project(ws.getCellsInRange(null)), explicit);
  });
});

test('Table.update: an omitted range keeps the table, a null one is refused', async () => {
  await withSheet((ws) => {
    const table = ws.addTable({ range: 'A1:B3', name: 'Sales' });
    assert.doesNotThrow(() => table.update({ range: undefined }));
    refuses(() => table.update({ range: null }), 'Table.update patch.range must not be null');
  });
});

test('Table.update: a range missing a coordinate names it', async () => {
  await withSheet((ws) => {
    const table = ws.addTable({ range: 'A1:B3', name: 'Sales' });
    for (const field of FIELDS) {
      const { [field]: _omitted, ...partial } = RECT;
      refuses(() => table.update({ range: partial }), `Table.update patch.range.${field} is required`);
    }
  });
});

test('formatReference: a rect missing a coordinate names it', async () => {
  await withSheet((_ws, wb) => {
    for (const field of FIELDS) {
      const { [field]: _omitted, ...partial } = RECT;
      refuses(() => wb.formatReference(partial), `Workbook.formatReference range.rect.${field} is required`);
    }
  });
});

test('addChart and Chart.setSource: an absent or null source range is required', async () => {
  await withSheet((ws) => {
    for (const range of [undefined, null]) {
      refuses(() => ws.addChart({ type: 0, range }), 'Sheet.addChart input.range is required');
    }
    ws.setNumber('A1', 1);
    ws.setNumber('A2', 2);
    const chart = ws.addChart({ type: 0, range: 'A1:A2' });
    for (const range of [undefined, null]) {
      refuses(() => chart.setSource({ range }), 'Chart.setSource source.range is required');
    }
  });
});

test('Chart.getPreview: an omitted range keeps the stored source and a null one is refused', async () => {
  await withSheet((ws) => {
    ws.setNumber('A1', 1);
    ws.setNumber('A2', 2);
    const chart = ws.addChart({ type: 0, range: 'A1:A2' });
    assert.deepEqual(chart.getPreview({}), chart.getPreview({ range: 'A1:A2' }));
    refuses(() => chart.getPreview({ range: null }), 'Chart.getPreview overrides.range must not be null');
  });
});
