// A required array argument or record field reads `<path> is required` when absent or null and `<path> must be an
// array` when present but not an array; a null element of an array of arrays reads `<path>[i] must not be null`; a
// patch's null on a non-clearable array key reads `must not be null`; an optional array given null is omitted.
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

/** What a call did: its return value, or the class and message of what it threw. */
function outcome(fn) {
  try {
    return { returned: fn() };
  } catch (e) {
    return { threw: e?.name, message: e?.message };
  }
}

const RECT = { firstRow: 0, firstCol: 0, lastRow: 1, lastCol: 1 };
const THRESHOLDS = (f) => ['33', '67'].map((value) => ({ type: f.CfValueObjectType.Percent, value }));

const pivots = new WeakMap();
/** The one pivot of `wb`, over a one-field cache with Region on rows; built on first use. */
function pivotOn(wb, ws, f) {
  if (!pivots.has(wb)) {
    ws.setText('A1', 'Region');
    ws.setText('A2', 'East');
    const cache = wb.addPivotCache();
    cache.setWorksheetSource({ range: 'A1:A2', sheet: 'Sheet1' });
    cache.addField('Region');
    cache.addFieldSharedItem(0, 'East');
    cache.setRecordValue(cache.addRecord(), 0, 0);
    const pivot = ws.addPivot({ name: 'Pivot1', cacheId: cache.cacheId, anchor: 'F1' });
    pivot.setFieldAxis('Region', f.PivotAxis.Row);
    pivots.set(wb, pivot);
  }
  return pivots.get(wb);
}

// Each row places `value` in one required array slot of a call whose other arguments are valid; `path` is that
// slot's message path.
const ROWS = [
  [
    'getCollationClasses',
    'Formulon.getCollationClasses values',
    (_wb, _ws, f, v) => f.getCollationClasses(v, f.CollationStrength.Dynamic, 'win-365-en_US'),
  ],
  ['Sheet.setValues', 'Sheet.setValues values', (_wb, ws, _f, v) => ws.setValues(0, 0, v)],
  [
    'Workbook.setThemeColors',
    'Workbook.setThemeColors colors.colors',
    (wb, _ws, _f, v) => wb.setThemeColors({ colors: v }),
  ],
  [
    'SheetOoxml.getRangeXfBasesExcluding',
    'SheetOoxml.getRangeXfBasesExcluding excluded',
    (_wb, ws, _f, v) => ws.ooxml.getRangeXfBasesExcluding(RECT, v),
  ],
  [
    'Sheet.addValidation',
    'Sheet.addValidation validation.ranges',
    (_wb, ws, _f, v) => ws.addValidation({ ranges: v }),
    'must be an array or one A1 string',
  ],
  [
    'Sheet.addCfRule ranges',
    'Sheet.addCfRule rule.ranges',
    (_wb, ws, f, v) => ws.addCfRule({ type: f.CfRuleType.Expression, ranges: v, formula1: 'A1>1' }),
    'must be an array or one A1 string',
  ],
  [
    'Sheet.addCfRule colorScale thresholds',
    'Sheet.addCfRule rule.colorScale.thresholds',
    (_wb, ws, f, v) =>
      ws.addCfRule({ type: f.CfRuleType.ColorScale, ranges: 'A1:A3', colorScale: { thresholds: v, colors: [] } }),
  ],
  [
    'Sheet.addCfRule colorScale colors',
    'Sheet.addCfRule rule.colorScale.colors',
    (_wb, ws, f, v) =>
      ws.addCfRule({
        type: f.CfRuleType.ColorScale,
        ranges: 'A1:A3',
        colorScale: { thresholds: THRESHOLDS(f), colors: v },
      }),
  ],
  [
    'Sheet.addCfRule iconSet thresholds',
    'Sheet.addCfRule rule.iconSet.thresholds',
    (_wb, ws, f, v) =>
      ws.addCfRule({
        type: f.CfRuleType.IconSet,
        ranges: 'A1:A3',
        iconSet: { name: f.IconSetName.ThreeArrows, thresholds: v },
      }),
  ],
  [
    'Sheet.addProtectedRange',
    'Sheet.addProtectedRange input.ranges',
    (_wb, ws, _f, v) => ws.addProtectedRange({ name: 'Totals', ranges: v }),
    'must be an array or one A1 string',
  ],
  [
    'Pivot.setFieldSubtotalFunctions',
    'Pivot.setFieldSubtotalFunctions aggregations',
    (wb, ws, f, v) => pivotOn(wb, ws, f).setFieldSubtotalFunctions(0, v),
  ],
  ['Pivot.setRowFieldOrder', 'Pivot.setRowFieldOrder fields', (wb, ws, f, v) => pivotOn(wb, ws, f).setRowFieldOrder(v)],
  [
    'Pivot.setColumnFieldOrder',
    'Pivot.setColumnFieldOrder fields',
    (wb, ws, f, v) => pivotOn(wb, ws, f).setColumnFieldOrder(v),
  ],
  [
    'Pivot.setPageFieldOrder',
    'Pivot.setPageFieldOrder fields',
    (wb, ws, f, v) => pivotOn(wb, ws, f).setPageFieldOrder(v),
  ],
];

for (const [name, label, call, notArray = 'must be an array'] of ROWS) {
  test(`${name}: an absent, null or non-array value names ${label}`, async () => {
    await withWorkbook((wb, ws, f) => {
      refuses(() => call(wb, ws, f, undefined), `${label} is required`);
      refuses(() => call(wb, ws, f, null), `${label} is required`);
      refuses(() => call(wb, ws, f, 7), `${label} ${notArray}`);
    });
  });
}

test('Sheet.setValues: a null row names its index', async () => {
  await withWorkbook((_wb, ws) => {
    refuses(() => ws.setValues(0, 0, [[1], null]), 'Sheet.setValues values[1] must not be null');
    refuses(() => ws.setValues(0, 0, [[1], 7]), 'Sheet.setValues values[1] must be an array');
  });
});

test('a null ranges key of a CF rule or validation patch is refused as a non-clearable key', async () => {
  await withWorkbook((_wb, ws, f) => {
    ws.addCfRule({ type: f.CfRuleType.Expression, ranges: 'A1', formula1: 'A1>1' });
    ws.addValidation({ ranges: 'B1', type: f.ValidationType.None });
    refuses(() => ws.updateCfRule(0, { ranges: null }), 'Sheet.updateCfRule patch.ranges must not be null');
    refuses(() => ws.updateValidation(0, { ranges: null }), 'Sheet.updateValidation patch.ranges must not be null');
    assert.equal(ws.listCfRules().length, 1);
    assert.equal(ws.listValidations().length, 1);
  });
});

test('a null key of a threaded-comment patch is refused as a non-clearable key', async () => {
  await withWorkbook((wb, ws) => {
    const personId = wb.addPerson({ displayName: 'Bob' });
    const id = ws.addThreadedComment({ cell: 'A1', personId, text: 'hi' });
    for (const key of ['text', 'mentions', 'done']) {
      refuses(
        () => ws.updateThreadedComment(id, { [key]: null }),
        `Sheet.updateThreadedComment patch.${key} must not be null`,
      );
    }
    assert.equal(ws.listThreadedComments()[0].text, 'hi');
  });
});

test('Workbook.addHostFunction: null params is the same as omitted params', async () => {
  await withWorkbook((wb) => {
    const callback = () => 0;
    wb.addHostFunction({ name: 'HOSTOMIT' }, callback);
    wb.addHostFunction({ name: 'HOSTNULLP', params: null }, callback);
    assert.deepEqual(wb.getHostFunction('HOSTNULLP').params, []);
    assert.deepEqual(wb.getHostFunction('HOSTNULLP').params, wb.getHostFunction('HOSTOMIT').params);
    refuses(
      () => wb.addHostFunction({ name: 'HOSTBADP', params: 7 }, callback),
      'Workbook.addHostFunction input.params must be an array',
    );
  });
});

test('Sheet.addTable: null columns is the same as omitted columns', async () => {
  await withWorkbook((_wb, ws) => {
    ws.setValues(0, 0, [
      ['Region', 'Units'],
      ['East', 1],
    ]);
    ws.setValues(0, 3, [
      ['Region', 'Units'],
      ['East', 1],
    ]);
    const omitted = ws.addTable({ range: 'A1:B2', name: 'Omitted' });
    const nulled = ws.addTable({ range: 'D1:E2', name: 'Nulled', columns: null });
    const names = (table) => table.getProperties().columns.map((column) => column.name);
    assert.deepEqual(names(nulled), ['Region', 'Units']);
    assert.deepEqual(names(nulled), names(omitted));
    refuses(
      () => ws.addTable({ range: 'G1:H2', name: 'Bad', columns: 7 }),
      'Sheet.addTable input.columns must be an array of column names',
    );
  });
});

test('Sheet.addSparklineGroup: a colour without kind or a sparkline without source adds no group', async () => {
  await withWorkbook((_wb, ws) => {
    const sparklines = [{ source: 'Sheet1!A1:C1', location: 'D1' }];
    refuses(
      () => ws.addSparklineGroup({ sparklines, colorHigh: { argb: 0xff112233 } }),
      'Sheet.addSparklineGroup spec.colorHigh.kind is required',
    );
    refuses(
      () => ws.addSparklineGroup({ sparklines: [{ location: 'D1' }] }),
      'Sheet.addSparklineGroup spec.sparklines[0].source is required',
    );
    assert.equal(ws.listSparklineGroups().length, 0);
  });
});

test('Sheet.updateSparklineGroup: a colour without kind changes nothing', async () => {
  await withWorkbook((_wb, ws) => {
    const id = ws.addSparklineGroup({ sparklines: [{ source: 'Sheet1!A1:C1', location: 'D1' }] });
    const before = ws.listSparklineGroups();
    refuses(
      () => ws.updateSparklineGroup(id, { colorHigh: { argb: 0xff112233 } }),
      'Sheet.updateSparklineGroup patch.colorHigh.kind is required',
    );
    assert.deepEqual(ws.listSparklineGroups(), before);
  });
});

test('Sheet.addSparklineGroup: null sparklines is the same as omitted sparklines', async () => {
  await withWorkbook((_wb, ws, f) => {
    const omitted = outcome(() => ws.addSparklineGroup({ type: f.SparklineType.Line }));
    const nulled = outcome(() => ws.addSparklineGroup({ type: f.SparklineType.Line, sparklines: null }));
    assert.deepEqual(nulled, omitted);
    assert.equal(ws.listSparklineGroups().length, 0);
    refuses(
      () => ws.addSparklineGroup({ type: f.SparklineType.Line, sparklines: 7 }),
      'Sheet.addSparklineGroup spec.sparklines must be an array',
    );
    refuses(
      () => ws.addSparklineGroup({ type: f.SparklineType.Line, sparklines: [null] }),
      'Sheet.addSparklineGroup spec.sparklines[0] must not be null',
    );
  });
});
