// Argument errors read `<Class>.<method> <path> <constraint>`: the class and status code of each refusal and its
// exact message, for facade, reader and engine errors alike.
// FORMULON_NPM_ENTRY selects the staged subpath: "." (default) or "./threads".

import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import test from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { packagePart } from './zip_part.mjs';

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

const PNG_1X1 = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
  'base64',
);

async function withWorkbook(fn) {
  const f = await getFormulon();
  const wb = f.Workbook.createDefault();
  try {
    return await fn(wb, f);
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

// Words no argument message may contain: positional labels, C spellings and patch-op words.
const BANNED = [
  /\bargument \d/,
  /`/,
  /\b(?:SET|KEEP|CLEAR|ABSENT)\b/,
  /\b(?:FM_|fm_)[A-Za-z_]+/,
  /\bNULL\b/,
  /struct_size/,
  /_op\b/,
  /spec->/,
  /\b(?:uint32|int32|2\^63)\b/,
  /4294967295/,
  /\ba (?:object|array)\b/,
];

function assertPublicWords(message) {
  for (const banned of BANNED) assert.doesNotMatch(message, banned, message);
  // Only the leading `Class.method` names the call; one inside the body is a relabelled word.
  assert.doesNotMatch(message.replace(/^[A-Z]\w*\.\w+ /, ''), /\b[A-Z]\w*\.[a-z]\w* /, message);
}

/** `fn` throws `ctor` (TypeError / RangeError) with exactly `message`. */
function refusesWith(fn, ctor, message) {
  assert.throws(
    fn,
    (e) => {
      assert.ok(e instanceof ctor, `expected ${ctor.name}, got ${e?.name}: ${e?.message}`);
      assert.notEqual(e.name, 'FormulonError', e.message);
      assert.equal(e.message, message);
      assertPublicWords(e.message);
      return true;
    },
    message,
  );
}

/** `fn` throws a FormulonError with `code` and exactly `message`. */
function failsWith(fn, code, message) {
  assert.throws(
    fn,
    (e) => {
      assert.equal(e.name, 'FormulonError', `expected a FormulonError, got ${e?.name}: ${e?.message}`);
      assert.equal(e.code, code, `code ${e.code} (${e.message})`);
      assert.equal(e.message, message);
      assertPublicWords(e.message);
      return true;
    },
    message,
  );
}

/** Error thrown by `fn`; fails when `fn` does not throw. */
function thrownBy(fn) {
  try {
    fn();
  } catch (e) {
    return e;
  }
  assert.fail('expected the call to throw');
}

/** One live handle of each kind the messages name, built in `wb`. */
function makeHandles(f, wb) {
  const ws = wb.sheet(0);
  ws.setText(0, 0, 'Product');
  ws.setText(0, 1, 'Amount');
  ws.setNumber(1, 1, 5);
  const table = ws.addTable({ range: 'A1:B2', name: 'Tbl' });
  const cache = wb.addPivotCache();
  const pivot = ws.addPivot({ name: 'P1', cacheId: cache.cacheId, anchor: { row: 10, col: 4 } });
  const chart = ws.addChart({
    type: f.ChartPlotType.Bar,
    range: 'Sheet1!$A$1:$B$2',
    legend: f.ChartLegendPosition.Right,
  });
  const shape = ws.addShape({
    presetGeometry: 'rect',
    anchor: { kind: f.AnchorKind.OneCell, fromRow: 2, widthEmu: 914400, heightEmu: 457200 },
  });
  const picture = ws.addPicture(PNG_1X1);
  return { ws, table, cache, pivot, chart, shape, picture };
}

test('argument errors read Class.method param constraint', async () => {
  await withWorkbook((wb, f) => {
    const { ws, pivot, chart, shape } = makeHandles(f, wb);
    const shape3 = /^[A-Za-z]+(?:\.[A-Za-z0-9]+)+ \S+ \S/;
    const battery = [
      // facade-checked
      [() => ws.updateView({ zoomPct: 1.5 }), RangeError, 'Sheet.updateView patch.zoomPct must be an integer'],
      [() => ws.updateView({ zoomPct: 'x' }), TypeError, 'Sheet.updateView patch.zoomPct must be a number'],
      [() => wb.addPerson({ displayName: 1 }), TypeError, 'Workbook.addPerson person.displayName must be a string'],
      [() => ws.addValidation({}), TypeError, 'Sheet.addValidation validation.ranges is required'],
      [() => wb.getCellPicture(1.5), RangeError, 'Workbook.getCellPicture pictureId must be an integer'],
      [() => wb.getCellPicture('x'), TypeError, 'Workbook.getCellPicture pictureId must be a number'],
      [
        () => wb.getCellPicture(-1),
        f.StatusCode.InvalidArgument,
        'Workbook.getCellPicture pictureId must not be negative',
      ],
      // reader-checked
      [() => wb.ooxml.addFont({ bogus: 1 }), TypeError, 'WorkbookOoxml.addFont record has no field bogus'],
      // engine-checked
      [
        () => pivot.getDataField(99),
        f.StatusCode.IndexOutOfRange,
        'Pivot.getDataField dataFieldIndex 99 is out of range (0 items)',
      ],
      [
        () => pivot.setFieldNumericGroup(0, { interval: 1, start: Number.NaN }),
        f.StatusCode.InvalidArgument,
        'Pivot.setFieldNumericGroup group.start must be finite',
      ],
      [
        () => wb.updateIterative({ maxIterations: -1 }),
        f.StatusCode.InvalidArgument,
        'Workbook.updateIterative patch.maxIterations must be in 1..32767',
      ],
      [
        () => chart.update({ anchor: { fromRow: -1, fromCol: 0, toRow: 5, toCol: 5 } }),
        f.StatusCode.InvalidArgument,
        'Chart.update patch.anchor.fromRow must not be negative',
      ],
      [() => shape.update({ name: '' }), f.StatusCode.InvalidArgument, 'Shape.update patch.name must not be empty'],
    ];
    for (const [fn, expected, message] of battery) {
      if (typeof expected === 'number') failsWith(fn, expected, message);
      else refusesWith(fn, expected, message);
      assert.match(message, shape3);
    }
  });
});

test('a required key that is missing or null is required', async () => {
  await withWorkbook((wb, f) => {
    const { ws, pivot, chart } = makeHandles(f, wb);
    const rect = { firstRow: 0, firstCol: 0, lastRow: 1, lastCol: 1 };
    const font = { scheme: f.FontScheme.Major, script: 'Zzzz', typeface: 'Face' };
    for (const absent of [undefined, null]) {
      const required = (fn, path) => refusesWith(fn, TypeError, `${path} is required`);
      for (const key of Object.keys(rect)) {
        const range = { ...rect, [key]: absent };
        required(() => ws.getValues(range), `Sheet.getValues range.${key}`);
        required(() => ws.getTypedValues(range), `Sheet.getTypedValues range.${key}`);
        required(() => ws.iterRows(range), `Sheet.iterRows range.${key}`);
      }
      required(() => wb.setThemeScriptFont({ ...font, scheme: absent }), 'Workbook.setThemeScriptFont font.scheme');
      required(
        () => wb.getThemeScriptFont({ scheme: absent, script: 'Zzzz' }),
        'Workbook.getThemeScriptFont key.scheme',
      );
      required(() => chart.updateAxis({ kind: absent }, { min: 0 }), 'Chart.updateAxis axis.kind');
      required(() => pivot.addFieldItem(0, { cacheIndex: absent }), 'Pivot.addFieldItem item.cacheIndex');
    }
    // A null or omitted bound follows the data, so it is required only under an explicit false auto flag.
    for (const key of ['start', 'end']) {
      const auto = key === 'start' ? 'autoStart' : 'autoEnd';
      for (const absent of [undefined, null]) {
        const group = { [key]: absent, [auto]: false };
        refusesWith(
          () => pivot.setFieldDateGroup(0, { periods: f.PivotDatePeriod.Months, ...group }),
          TypeError,
          `Pivot.setFieldDateGroup group.${key} is required`,
        );
        refusesWith(
          () => pivot.setFieldNumericGroup(0, { interval: 1, ...group }),
          TypeError,
          `Pivot.setFieldNumericGroup group.${key} is required`,
        );
      }
    }
  });
});

test('a null string or byte member is refused before it reaches the engine', async () => {
  await withWorkbook((wb, f) => {
    const { ws, cache } = makeHandles(f, wb);
    const nullText = { kind: f.ValueKind.Text, text: null };
    const refused = (fn, message) => refusesWith(fn, TypeError, message);
    refused(() => ws.addTable({ range: 'D1:E3', name: null }), 'Sheet.addTable input.name is required');
    refused(
      () => ws.addPivot({ name: null, cacheId: cache.cacheId, anchor: 'H1' }),
      'Sheet.addPivot input.name is required',
    );
    for (const method of ['setDefinedName', 'resolveDefinedNameKey']) {
      refused(() => wb[method]({ name: null, formula: '1' }), `Workbook.${method} definedName.name is required`);
      refused(() => wb[method]({ name: 'Rate', formula: null }), `Workbook.${method} definedName.formula is required`);
    }
    refused(() => ws.setCellPicture(0, 0, { bytes: null }), 'Sheet.setCellPicture picture.bytes is required');
    refused(() => ws.setValue(0, 0, nullText), 'Sheet.setValue value.text must be a string');
    refused(() => ws.setValues(0, 0, [[nullText]]), 'Sheet.setValues values[0][0] must be a cell value');
    refused(() => wb.formatValue(nullText, 'General'), 'Workbook.formatValue value must be a cell value');
  });
});

test('the A1 form of evaluateCfFormula names its anchor cell anchor', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    refusesWith(
      () => ws.evaluateCfFormula('B2', 0, '=TRUE'),
      TypeError,
      'Sheet.evaluateCfFormula anchor must be a string',
    );
    const call = () => ws.evaluateCfFormula('B2', 'A1:B2', '=TRUE');
    failsWith(call, f.StatusCode.InvalidArgument, 'Sheet.evaluateCfFormula anchor must name one cell');
    assert.equal(thrownBy(call).context, 'anchor="A1:B2"');
    failsWith(
      () => ws.evaluateCfFormula('A1:B2', 'A1', '=TRUE'),
      f.StatusCode.InvalidArgument,
      'Sheet.evaluateCfFormula a1 must name one cell',
    );
  });
});

test('each remapRangeXfs entry is checked as the setRangeXfIndex XF index is', async () => {
  await withWorkbook((wb, f) => {
    const ooxml = wb.sheet(0).ooxml;
    const where = 'SheetOoxml.remapRangeXfs';
    const remap = (entries) => () => ooxml.remapRangeXfs('A1:B2', new Map(entries));
    refusesWith(remap([['0', 1]]), TypeError, `${where} mapping[0][0] must be a number`);
    refusesWith(remap([[0, 1.5]]), RangeError, `${where} mapping[0][1] must be an integer`);
    refusesWith(remap([[0, 2 ** 32]]), RangeError, `${where} mapping[0][1] is too large`);
    const negative = remap([
      [0, 0],
      [-1, 0],
    ]);
    failsWith(negative, f.StatusCode.IndexOutOfRange, `${where} mapping[1][0] -1 is out of range`);
    assert.equal(thrownBy(negative).context, 'mapping[1][0]=-1');
    failsWith(
      () => ooxml.setRangeXfIndex('A1:B2', -1),
      f.StatusCode.IndexOutOfRange,
      'SheetOoxml.setRangeXfIndex xfIndex -1 is out of range',
    );
  });
});

test('the setValues origin is a grid coordinate as the setValue one is, also with no values', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    const outside = f.StatusCode.InvalidArgument;
    failsWith(() => ws.setValue(-1, 0, 1), outside, 'Sheet.setValue row -1 is outside the grid');
    failsWith(() => ws.setValues(-1, 0, [[1]]), outside, 'Sheet.setValues row -1 is outside the grid');
    failsWith(() => ws.setValues(0, -1, []), outside, 'Sheet.setValues col -1 is outside the grid');
    failsWith(() => ws.setValues(2 ** 31, 0, [[1]]), outside, 'Sheet.setValues row 2147483648 is outside the grid');
    assert.equal(thrownBy(() => ws.setValues(0, -1, [])).context, 'col=-1');
    refusesWith(() => ws.setValues(0.5, 0, []), RangeError, 'Sheet.setValues row must be an integer');
    failsWith(() => ws.setValues(1048576, 0, []), outside, 'Sheet.setValues row 1048576 is outside the grid');
    failsWith(() => ws.setValues(0, 16384, [[1]]), outside, 'Sheet.setValues col 16384 is outside the grid');
    failsWith(
      () => ws.setValues(1048575, 0, [[1], [2]]),
      outside,
      'Sheet.setValues values reaches past the last row or column',
    );
  });
});

test('a listThreadedComments cell past the grid is refused as other cell reads refuse it', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    const outside = f.StatusCode.InvalidArgument;
    failsWith(
      () => ws.ooxml.getRowXfIndex(1048576),
      outside,
      'SheetOoxml.getRowXfIndex row 1048576 is outside the grid',
    );
    const pastRow = () => ws.listThreadedComments(1048576, 0);
    failsWith(pastRow, outside, 'Sheet.listThreadedComments row 1048576 is outside the grid');
    assert.equal(thrownBy(pastRow).context, 'row=1048576');
    failsWith(
      () => ws.listThreadedComments(0, 16384),
      outside,
      'Sheet.listThreadedComments col 16384 is outside the grid',
    );
    assert.deepEqual(ws.listThreadedComments(1048575, 16383), []);
  });
});

test('formatReference checks a parsed reference sheetName and keeps null as no qualifier', async () => {
  await withWorkbook((wb) => {
    const rect = { firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 0 };
    refusesWith(
      () => wb.formatReference({ sheetName: 5, range: rect }),
      TypeError,
      'Workbook.formatReference range.sheetName must be a string',
    );
    assert.equal(wb.formatReference({ sheetName: null, range: rect }), 'A1');
    assert.equal(wb.formatReference({ range: rect }), 'A1');
    assert.equal(wb.formatReference(wb.parseReference('B2')), 'B2');
    assert.equal(wb.formatReference({ sheetName: 'Data', range: rect }), 'Data!A1');
  });
});

test('a setFieldSubtotalFunctions element refusal names aggregations', async () => {
  await withWorkbook((wb, f) => {
    const { pivot } = makeHandles(f, wb);
    refusesWith(
      () => pivot.setFieldSubtotalFunctions(0, [f.PivotAggregation.Sum, 1.5]),
      RangeError,
      'Pivot.setFieldSubtotalFunctions aggregations[1] must be an integer',
    );
  });
});

test('a field order element refusal names fields', async () => {
  await withWorkbook((wb, f) => {
    const { pivot } = makeHandles(f, wb);
    for (const method of ['setRowFieldOrder', 'setColumnFieldOrder', 'setPageFieldOrder']) {
      refusesWith(() => pivot[method]([0, 1.5]), RangeError, `Pivot.${method} fields[1] must be an integer`);
      refusesWith(() => pivot[method]([0, 2 ** 31]), RangeError, `Pivot.${method} fields[1] is too large`);
      refusesWith(() => pivot[method]([0, null]), TypeError, `Pivot.${method} fields[1] must not be null`);
    }
  });
});

test('a table style whose elements is no array names the record path', async () => {
  await withWorkbook((wb) => {
    refusesWith(
      () => wb.setTableStyle({ name: 'S', elements: 5 }),
      TypeError,
      'Workbook.setTableStyle style.elements must be an array',
    );
  });
});

test('an error code that is not an int32 integer is refused as the integer readers refuse it', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    const cases = [
      [1.5, 'must be an integer'],
      [Number.NaN, 'must be an integer'],
      [2 ** 31, 'is too large'],
      [-(2 ** 31) - 1, 'is too large'],
    ];
    for (const [errorCode, constraint] of cases) {
      const value = { kind: f.ValueKind.Error, errorCode };
      for (const fn of [() => ws.validateValue(0, 0, value), () => wb.formatValue(value, 'General')]) {
        const e = thrownBy(fn);
        assert.ok(e instanceof RangeError, `${errorCode}: ${e?.name}: ${e?.message}`);
        assert.ok(e.message.endsWith(` value.errorCode ${constraint}`), `${errorCode}: ${e.message}`);
      }
    }
  });
});

test('ooxml and drawing calls name their own class', async () => {
  await withWorkbook((wb, f) => {
    const { ws, table, chart, shape, picture } = makeHandles(f, wb);
    const cases = [
      [() => wb.ooxml.addFont({ bogus: 1 }), 'WorkbookOoxml.addFont '],
      [() => ws.ooxml.getCellXfIndex(99999999, 0), 'SheetOoxml.getCellXfIndex '],
      [() => chart.update({ bogus: 1 }), 'Chart.update '],
      [() => shape.update({ bogus: 1 }), 'Shape.update '],
      [() => picture.update({ bogus: 1 }), 'Picture.update '],
      [() => table.update({ bogus: 1 }), 'Table.update '],
    ];
    for (const [fn, prefix] of cases) {
      const e = thrownBy(fn);
      assert.ok(e.message.startsWith(prefix), `${prefix.trim()}: ${e.message}`);
      assert.doesNotMatch(e.message, /^Drawing\./, e.message);
      assertPublicWords(e.message);
    }
  });
});

test('PivotCache argument errors name PivotCache methods', async () => {
  await withWorkbook((wb, f) => {
    const { cache } = makeHandles(f, wb);
    const cases = [
      [() => cache.listFieldSharedItems(99), 'PivotCache.listFieldSharedItems '],
      [() => cache.getRecordValue(99, 0), 'PivotCache.getRecordValue '],
      [() => cache.addFieldSharedItem(99, 1), 'PivotCache.addFieldSharedItem '],
    ];
    for (const [fn, prefix] of cases) {
      const e = thrownBy(fn);
      assert.ok(e.message.startsWith(prefix), `${prefix.trim()}: ${e.message}`);
      assert.doesNotMatch(e.message, /Workbook\./, e.message);
      assertPublicWords(e.message);
    }
  });
});

test('engine refusals name the public field', async () => {
  await withWorkbook((wb, f) => {
    const { table, shape, pivot } = makeHandles(f, wb);
    const invalid = f.StatusCode.InvalidArgument;
    failsWith(
      () => table.updateStyleOptions({ styleName: '' }),
      invalid,
      'Table.updateStyleOptions patch.styleName must not be empty',
    );
    failsWith(() => shape.update({ name: '' }), invalid, 'Shape.update patch.name must not be empty');
    failsWith(
      () => pivot.getDataField(99),
      f.StatusCode.IndexOutOfRange,
      'Pivot.getDataField dataFieldIndex 99 is out of range (0 items)',
    );
    failsWith(
      () => wb.updateIterative({ maxIterations: 40000 }),
      invalid,
      'Workbook.updateIterative patch.maxIterations must be in 1..32767',
    );
  });
});

test('a parameter name inside a message body is not relabelled', async () => {
  await withWorkbook((wb, f) => {
    const { table } = makeHandles(f, wb);
    failsWith(() => table.insertRows(1, 0), f.StatusCode.InvalidArgument, 'Table.insertRows last 0 is before first 1');
    assert.throws(() => table.insertRows(undefined, 1), {
      name: 'TypeError',
      message: 'Table.insertRows last needs first',
    });
  });
});

test('updateIterative maxIterations 40000 and 0 are InvalidArgument', async () => {
  await withWorkbook((wb, f) => {
    const message = 'Workbook.updateIterative patch.maxIterations must be in 1..32767';
    failsWith(() => wb.updateIterative({ maxIterations: 40000 }), f.StatusCode.InvalidArgument, message);
    failsWith(() => wb.updateIterative({ maxIterations: 0 }), f.StatusCode.InvalidArgument, message);
    wb.updateIterative({ maxIterations: 32767 });
    assert.equal(wb.getIterative().maxIterations, 32767);
  });
});

test('updateIterative maxIterations -1 is InvalidArgument and 1.5 is RangeError', async () => {
  await withWorkbook((wb, f) => {
    failsWith(
      () => wb.updateIterative({ maxIterations: -1 }),
      f.StatusCode.InvalidArgument,
      'Workbook.updateIterative patch.maxIterations must be in 1..32767',
    );
    refusesWith(
      () => wb.updateIterative({ maxIterations: 1.5 }),
      RangeError,
      'Workbook.updateIterative patch.maxIterations must be an integer',
    );
  });
});

test('boolean arguments and fields refuse non-booleans', async () => {
  await withWorkbook((wb) => {
    const ws = wb.sheet(0);
    refusesWith(() => wb.setDate1904('yes'), TypeError, 'Workbook.setDate1904 date1904 must be a boolean');
    refusesWith(() => wb.setCalcOnSave(null), TypeError, 'Workbook.setCalcOnSave calcOnSave must be a boolean');
    refusesWith(() => wb.setFullPrecision(1), TypeError, 'Workbook.setFullPrecision fullPrecision must be a boolean');
    refusesWith(
      () => wb.parseReference('R1C1', { r1c1: 1 }),
      TypeError,
      'Workbook.parseReference options.r1c1 must be a boolean',
    );
    refusesWith(
      () => wb.formatReference({ range: 'A1' }, { absolute: 1 }),
      TypeError,
      'Workbook.formatReference options.absolute must be a boolean',
    );
    refusesWith(
      () => ws.updateView({ showGridLines: 1 }),
      TypeError,
      'Sheet.updateView patch.showGridLines must be a boolean',
    );
    wb.setDate1904(true);
    wb.setDate1904(false);
  });
});

test('the notation options are refused alike by parseReference, localizeFormula and canonicalizeFormula', async () => {
  await withWorkbook((wb, f) => {
    const together = 'options.baseRow and options.baseCol must be given together';
    const calls = [
      ['Workbook.parseReference', (options) => wb.parseReference('A1', options)],
      ['Formulon.localizeFormula', (options) => f.localizeFormula('=1', 'mac-365-de_DE', options)],
      ['Formulon.canonicalizeFormula', (options) => f.canonicalizeFormula('=1', 'mac-365-de_DE', options)],
    ];
    for (const [label, run] of calls) {
      refusesWith(() => run({ r1c1: true, baseRow: 1 }), TypeError, `${label} ${together}`);
      refusesWith(() => run({ r1c1: 1 }), TypeError, `${label} options.r1c1 must be a boolean`);
      // A1 does not use the base, but a base outside the grid is refused in either notation.
      for (const r1c1 of [true, undefined]) {
        const outside = thrownBy(() => run({ r1c1, baseRow: 1048576, baseCol: 0 }));
        assert.equal(outside.name, 'FormulonError', outside.message);
        assert.equal(outside.code, f.StatusCode.InvalidArgument, outside.message);
      }
    }
    for (const convert of [f.localizeFormula, f.canonicalizeFormula]) {
      const unknown = thrownBy(() => convert('=1', 'nope', { r1c1: true }));
      assert.equal(unknown.code, f.StatusCode.InvalidArgument, unknown.message);
    }
    const noBase = thrownBy(() => f.localizeFormula('=A1', 'mac-365-en_US', { r1c1: true }));
    assert.equal(noBase.code, f.StatusCode.ParserInvalidReference, noBase.message);
  });
});

test('an engine message that leads with no argument keeps its wording under the call label', async () => {
  await withWorkbook((wb, f) => {
    const invalid = f.StatusCode.InvalidArgument;
    failsWith(
      () => wb.setDefinedName({ name: 'A1', formula: '1' }),
      invalid,
      'Workbook.setDefinedName definedName.name is not a valid defined name',
    );
    failsWith(
      () => wb.sheet(0).addTable({ range: 'A1:B3', name: 'Has Space', columns: ['a', 'b'] }),
      invalid,
      'Sheet.addTable input.name is not a valid table name',
    );
  });
});

test('updateAxis with an unknown id is NotFound and names the kind form', async () => {
  await withWorkbook((wb, f) => {
    const { chart } = makeHandles(f, wb);
    failsWith(
      () => chart.updateAxis(99999, { visible: false }),
      f.StatusCode.NotFound,
      'Chart.updateAxis axis names no axis; address an axis by its kind',
    );
  });
});

test('a negative integer in a record is InvalidArgument', async () => {
  await withWorkbook((wb, f) => {
    const { ws, pivot, chart } = makeHandles(f, wb);
    const invalid = f.StatusCode.InvalidArgument;
    failsWith(() => ws.updateView({ zoomPct: -5 }), invalid, 'Sheet.updateView patch.zoomPct must be in 10..400');
    failsWith(
      () => ws.updatePageSetup({ scalePct: -5 }),
      invalid,
      'Sheet.updatePageSetup patch.scalePct must be in 10..400',
    );
    failsWith(
      () => ws.updateSheetProtection({ spinCount: -3 }),
      invalid,
      'Sheet.updateSheetProtection patch.spinCount must not be negative',
    );
    failsWith(() => pivot.updateOptions({ indent: -5 }), invalid, 'Pivot.updateOptions patch.indent must be in 0..126');
    failsWith(
      () => chart.update({ anchor: { fromRow: -1, fromCol: 0, toRow: 5, toCol: 5 } }),
      invalid,
      'Chart.update patch.anchor.fromRow must not be negative',
    );
  });
});

test('a relativeIndent outside int32 is RangeError', async () => {
  await withWorkbook((wb) => {
    const ws = wb.sheet(0);
    const path = 'Sheet.updateCellFormat patch.alignment.relativeIndent';
    const update = (relativeIndent) => () => ws.updateCellFormat('A1', { alignment: { relativeIndent } });
    refusesWith(update(2 ** 31), RangeError, `${path} is too large`);
    refusesWith(update(-(2 ** 31) - 1), RangeError, `${path} is too small`);
  });
});

test('a fractional integer in a record is RangeError', async () => {
  await withWorkbook((wb, f) => {
    const { ws, pivot, chart } = makeHandles(f, wb);
    refusesWith(() => ws.updateView({ zoomPct: 1.5 }), RangeError, 'Sheet.updateView patch.zoomPct must be an integer');
    refusesWith(
      () => ws.updatePageSetup({ scalePct: 1.5 }),
      RangeError,
      'Sheet.updatePageSetup patch.scalePct must be an integer',
    );
    refusesWith(
      () => ws.updateSheetProtection({ spinCount: 1.5 }),
      RangeError,
      'Sheet.updateSheetProtection patch.spinCount must be an integer',
    );
    refusesWith(
      () => pivot.updateOptions({ indent: 1.5 }),
      RangeError,
      'Pivot.updateOptions patch.indent must be an integer',
    );
    refusesWith(
      () => chart.update({ anchor: { fromRow: 1.5, fromCol: 0, toRow: 5, toCol: 5 } }),
      RangeError,
      'Chart.update patch.anchor.fromRow must be an integer',
    );
  });
});

test('static factories and module functions refuse extra arguments', async () => {
  const f = await getFormulon();
  refusesWith(() => f.Workbook.createDefault('x'), TypeError, 'Workbook.createDefault takes at most 0 arguments');
  refusesWith(() => f.Workbook.createEmpty('x'), TypeError, 'Workbook.createEmpty takes at most 0 arguments');
  refusesWith(
    () => f.Workbook.createForProfile('win-365-en_US', 'x'),
    TypeError,
    'Workbook.createForProfile takes at most 1 argument',
  );
  refusesWith(() => f.Workbook.load(new Uint8Array(0), {}, 'x'), TypeError, 'Workbook.load takes at most 2 arguments');
  refusesWith(() => f.getVersion(1), TypeError, 'Formulon.getVersion takes at most 0 arguments');
  refusesWith(() => f.evaluateFormula('=1', 2), TypeError, 'Formulon.evaluateFormula takes at most 1 argument');
});

test('a range argument that is not an A1 string or an object is a TypeError', async () => {
  await withWorkbook((wb) => {
    const ws = wb.sheet(0);
    refusesWith(
      () => ws.ooxml.listCellXfIndices(5),
      TypeError,
      'SheetOoxml.listCellXfIndices range must be a CellRect or an A1 string',
    );
    refusesWith(
      () => ws.listShowPhoneticCells(5),
      TypeError,
      'Sheet.listShowPhoneticCells range must be a CellRect or an A1 string',
    );
    for (const [range, field] of [
      [{}, 'firstRow'],
      [{ firstRow: 0, firstCol: 0 }, 'lastRow'],
    ]) {
      refusesWith(
        () => ws.ooxml.listCellXfIndices(range),
        TypeError,
        `SheetOoxml.listCellXfIndices range.${field} is required`,
      );
    }
  });
});

/** `fn` throws a TypeError led by `label` (the public `Class.method`) naming the sub-record at `path` and saying it "must be <constraint>". */
function refusesSubRecord(fn, label, path, constraint = 'an object') {
  const named = path.replaceAll('.', '\\.');
  const shape = new RegExp(`^${label.replace('.', '\\.')} (?:\\w+\\.)?${named} must be ${constraint}$`);
  assert.throws(
    fn,
    (e) => {
      assert.ok(e instanceof TypeError, `expected TypeError, got ${e?.name}: ${e?.message}`);
      assert.notEqual(e.name, 'FormulonError', e.message);
      assert.match(e.message, shape);
      assertPublicWords(e.message);
      return true;
    },
    path,
  );
}

test('an optional sub-record given as a non-record names its own path', async () => {
  await withWorkbook((wb, f) => {
    const { ws, chart, table } = makeHandles(f, wb);
    const { ooxml } = wb;
    const drawings = ws.listDrawings().length;
    refusesSubRecord(() => ws.addPicture(PNG_1X1, { anchor: 5 }), 'Sheet.addPicture', 'anchor');
    assert.equal(ws.listDrawings().length, drawings);
    refusesSubRecord(() => ooxml.addDxf({ font: 5 }), 'WorkbookOoxml.addDxf', 'font');
    refusesSubRecord(() => ooxml.addDxf({ fill: 5 }), 'WorkbookOoxml.addDxf', 'fill');
    refusesSubRecord(() => ooxml.addDxf({ border: 5 }), 'WorkbookOoxml.addDxf', 'border');
    refusesSubRecord(() => ooxml.addDxf({ border: { left: 5 } }), 'WorkbookOoxml.addDxf', 'border.left');
    refusesSubRecord(() => ooxml.addDxf({ fill: { gradient: 5 } }), 'WorkbookOoxml.addDxf', 'fill.gradient');
    refusesSubRecord(() => ws.setAutoFilter({ range: 'A1:B3', sort: 5 }), 'Sheet.setAutoFilter', 'sort');
    // A partial rect passes the public range check, so the binding's own path is what names it.
    const refusesSortRange = (fn, message) =>
      assert.throws(fn, (e) => e instanceof TypeError && e.message === message, message);
    refusesSortRange(
      () => ws.setAutoFilter({ range: 'A1:B3', sort: { range: {}, conditions: [] } }),
      'Sheet.setAutoFilter filter.sort.range.firstRow is required',
    );
    refusesSortRange(
      () => ws.setAutoFilter({ range: 'A1:B3', sort: { range: 'A1:B3', conditions: [{ range: {} }] } }),
      'Sheet.setAutoFilter filter.sort.conditions[0].range.firstRow is required',
    );
    assert.equal(ws.getAutoFilter(), null);
    refusesSortRange(
      () => table.setAutoFilter({ range: 'A1:B2', sort: { range: 'A1:B2', conditions: [{ range: {} }] } }),
      'Table.setAutoFilter filter.sort.conditions[0].range.firstRow is required',
    );
    const rule = { type: f.CfRuleType.ColorScale, ranges: 'A1:A5' };
    refusesSubRecord(() => ws.addCfRule({ ...rule, colorScale: 5 }), 'Sheet.addCfRule', 'colorScale');
    refusesSubRecord(
      () => ws.addCfRule({ ...rule, type: f.CfRuleType.DataBar, dataBar: 5 }),
      'Sheet.addCfRule',
      'dataBar',
    );
    refusesSubRecord(
      () => ws.addCfRule({ ...rule, type: f.CfRuleType.IconSet, iconSet: 5 }),
      'Sheet.addCfRule',
      'iconSet',
    );
    assert.equal(ws.listCfRules().length, 0);
    refusesSubRecord(() => chart.addSeries(0, { values: 42 }), 'Chart.addSeries', 'values', 'a string or an object');
  });
});

test('a null optional sub-record is the same as leaving it out', async () => {
  await withWorkbook((wb) => {
    const ws = wb.sheet(0);
    const index = wb.ooxml.addDxf({ font: null, border: null, fill: { pattern: 1 } });
    const read = wb.ooxml.getDxf(index);
    assert.equal(read.font, null);
    assert.equal(read.border, null);
    assert.notEqual(read.fill, null);
    ws.setAutoFilter({ range: 'A1:B3', sort: null });
    assert.equal(ws.getAutoFilter().sort, null);
    const picture = ws.addPicture(PNG_1X1, { anchor: null });
    assert.equal(ws.listPictures().length, 1);
    assert.ok(picture);
  });
});

test('a function given as a record names its own path, and a class instance is a record', async () => {
  await withWorkbook((wb, f) => {
    const { ws, chart } = makeHandles(f, wb);
    const { ooxml } = wb;
    const fn = () => {};
    refusesSubRecord(() => ooxml.addDxf({ font: fn }), 'WorkbookOoxml.addDxf', 'font');
    refusesSubRecord(() => ws.addPicture(PNG_1X1, { anchor: fn }), 'Sheet.addPicture', 'anchor');
    refusesSubRecord(() => ws.setAutoFilter({ range: 'A1:B3', sort: fn }), 'Sheet.setAutoFilter', 'sort');
    const rule = { type: f.CfRuleType.ColorScale, ranges: 'A1:A5' };
    refusesSubRecord(() => ws.addCfRule({ ...rule, colorScale: fn }), 'Sheet.addCfRule', 'colorScale');
    refusesSubRecord(() => chart.addSeries(0, { values: fn }), 'Chart.addSeries', 'values', 'a string or an object');
    assert.throws(
      () => wb.resolveColor(fn, 0),
      (e) => e instanceof TypeError && e.message === 'Workbook.resolveColor spec must be an object',
    );
    class Font {
      constructor() {
        this.bold = true;
      }
    }
    const index = ooxml.addDxf({ font: new Font() });
    assert.equal(ooxml.getDxf(index).font.bold, true);
  });
});

test('a colour spec to resolve without a kind, or with a null one, is refused at its own path', async () => {
  await withWorkbook((wb) => {
    for (const spec of [{ argb: 0xffff0000 }, { kind: null, argb: 0xffff0000 }, { theme: 4 }]) {
      assert.throws(() => wb.resolveColor(spec, 0), {
        name: 'TypeError',
        message: 'Workbook.resolveColor spec.kind is required',
      });
    }
    assert.equal(wb.resolveColor({ kind: 1, argb: 0xffff0000 }, 0).argb >>> 0, 0xffff0000);
  });
});

test('a missing required record is required, a null element must not be null, and a null format is omitted', async () => {
  await withWorkbook((wb, f) => {
    const { ws, pivot } = makeHandles(f, wb);
    const exact = (fn, message) => assert.throws(fn, (e) => e instanceof TypeError && e.message === message);
    const callback = () => 0;
    for (const absent of [null, undefined]) {
      exact(() => pivot.setRowFieldOrder(absent), 'Pivot.setRowFieldOrder fields is required');
      exact(() => wb.addHostFunction(absent, callback), 'Workbook.addHostFunction input is required');
      exact(() => ws.setHyperlink(absent), 'Sheet.setHyperlink link is required');
      exact(() => wb.resolveColor(absent, 0), 'Workbook.resolveColor spec is required');
    }
    exact(() => wb.addHostFunction(5, callback), 'Workbook.addHostFunction input must be an object');
    exact(
      () => wb.addHostFunction({ name: 'HOSTNULL', params: [null] }, callback),
      'Workbook.addHostFunction input.params[0] must not be null',
    );
    exact(() => ws.setCellPhoneticRuns(0, 0, [null]), 'Sheet.setCellPhoneticRuns runs[0] must not be null');
    exact(
      () => ws.addSparklineGroup({ type: f.SparklineType.Column, sparklines: [null] }),
      'Sheet.addSparklineGroup spec.sparklines[0] must not be null',
    );
    exact(() => ws.setCellPhoneticRuns(0, 0, [5]), 'Sheet.setCellPhoneticRuns runs[0] must be an object');
    // The facade passes a field order to the raw call as given, so the raw array guard words the refusal.
    exact(() => pivot.setRowFieldOrder(5), 'Pivot.setRowFieldOrder fields must be an array');
    exact(() => pivot.setRowFieldOrder(new Uint8Array(1)), 'Pivot.setRowFieldOrder fields must be an array');
    // A missing element is no field, not field 0.
    for (const fields of [[null], [undefined], new Array(1)]) {
      exact(() => pivot.setRowFieldOrder(fields), 'Pivot.setRowFieldOrder fields[0] must not be null');
    }
    // A byte input is required, and the facade words a wrong type itself before the raw call does.
    for (const absent of [null, undefined]) {
      exact(() => f.Workbook.load(absent), 'Workbook.load bytes is required');
      exact(() => wb.applyTheme(absent), 'Workbook.applyTheme bytes is required');
      exact(() => f.getImageInfo(absent), 'Formulon.getImageInfo bytes is required');
    }
    exact(() => f.Workbook.load(5), 'Workbook.load bytes must be a Uint8Array');
    exact(() => wb.applyTheme({}), 'Workbook.applyTheme bytes must be a Uint8Array');
    exact(() => f.getImageInfo('x'), 'Formulon.getImageInfo bytes must be a Uint8Array');
    // A null cell value is a blank value at the public entry points, before any argument guard.
    assert.doesNotThrow(() => wb.formatValue(null, 'General'));
    assert.equal(ws.validateValue(0, 0, null).valid, true);
    ws.addCfRule({ type: f.CfRuleType.Expression, ranges: 'A1', formula1: 'A1>1', format: null });
    assert.equal(ws.listCfRules().length, 1);
  });
});

test('passing a read marker and labels back clears only what is present', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    ws.setNumber(0, 0, 1);
    ws.setNumber(1, 0, 2);
    const chart = ws.addChart({ type: f.ChartPlotType.Line, range: 'Sheet1!$A$1:$A$2' });
    const series = () => chart.getProperties().plots[0].series[0];
    const part = () => packagePart(wb.save(), 'xl/charts/chart1.xml');
    const { seriesId } = series();
    chart.updateSeries(0, seriesId, { marker: { symbol: f.ChartMarkerSymbol.Circle }, labels: { showValue: true } });
    chart.updateSeries(0, seriesId, { labels: { deleted: true } });
    chart.updateSeries(0, seriesId, { labels: { deleted: false } });
    const before = series();
    const saved = part();
    chart.updateSeries(0, seriesId, { marker: before.marker, labels: before.labels });
    assert.equal(part(), saved);
    assert.deepEqual(series(), before);

    chart.updateSeries(0, seriesId, { labels: { fontSizePt: 14 } });
    assert.equal(series().labels.fontSizePt, 14);
    chart.updateSeries(0, seriesId, { labels: { ...series().labels, fontSizePt: null } });
    assert.equal(series().labels.fontSizePt ?? null, null);
  });
});

test('a picture marker symbol is refused on a series without a picture marker', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    ws.setNumber(0, 0, 1);
    ws.setNumber(1, 0, 2);
    const chart = ws.addChart({ type: f.ChartPlotType.Line, range: 'Sheet1!$A$1:$A$2' });
    const { seriesId } = chart.getProperties().plots[0].series[0];
    chart.updateSeries(0, seriesId, { marker: { symbol: f.ChartMarkerSymbol.Circle } });
    const { marker } = chart.getProperties().plots[0].series[0];
    assert.throws(
      () => chart.updateSeries(0, seriesId, { marker: { ...marker, symbol: f.ChartMarkerSymbol.Picture } }),
      (e) => e.name === 'FormulonError' && e.code === f.StatusCode.InvalidArgument,
    );
  });
});

test('a read marker passes back to updatePoint, and a non-object marker or labels is refused', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    ws.setNumber(0, 0, 1);
    ws.setNumber(1, 0, 2);
    const chart = ws.addChart({ type: f.ChartPlotType.Line, range: 'Sheet1!$A$1:$A$2' });
    const series = () => chart.getProperties().plots[0].series[0];
    const { seriesId } = series();
    chart.updateSeries(0, seriesId, { marker: { symbol: f.ChartMarkerSymbol.Circle } });
    chart.updatePoint(0, seriesId, 0, { marker: { symbol: f.ChartMarkerSymbol.Diamond, sizePt: 9 } });
    const { marker } = series().points[0];
    chart.updatePoint(0, seriesId, 0, { marker });
    assert.deepEqual(series().points[0].marker, marker);

    for (const key of ['marker', 'labels']) {
      for (const bad of [5, 'x']) {
        assert.throws(
          () => chart.updateSeries(0, seriesId, { [key]: bad }),
          (e) => e instanceof TypeError && e.message === `Chart.updateSeries patch.${key} must be an object`,
        );
      }
    }
  });
});

test('read marker and labels records carry over to an added series', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    for (const [row, value] of [1, 2, 3].entries()) {
      ws.setNumber(row, 0, value);
      ws.setNumber(row, 1, value * 2);
    }
    const chart = ws.addChart({ type: f.ChartPlotType.Scatter, range: 'Sheet1!$A$1:$B$3' });
    const all = () => chart.getProperties().plots[0].series;
    const { seriesId } = all()[0];
    chart.updateSeries(0, seriesId, {
      marker: { fill: null, line: null },
      labels: { showValue: true, separator: ';' },
    });
    const source = all()[0];
    assert.equal(source.marker.fill, null);

    const added = (members) => {
      const id = chart.addSeries(0, { y: 'Sheet1!$B$1:$B$3', ...members });
      return all().find((s) => s.seriesId === id);
    };
    // The template fills a scatter marker, so a record without a fill has to clear it.
    assert.notEqual(added({}).marker.fill.color ?? null, null);
    const copy = added({ marker: source.marker, labels: source.labels });
    assert.deepEqual(copy.marker, source.marker);
    assert.deepEqual(copy.labels, source.labels);
  });
});

test('addTable with columns that are not an array is refused', async () => {
  await withWorkbook((wb) => {
    const ws = wb.sheet(0);
    assert.throws(
      () => ws.addTable({ range: 'A1:B2', name: 'T', columns: 'abc' }),
      (e) => e instanceof TypeError && e.message === 'Sheet.addTable input.columns must be an array',
    );
  });
});

test('a plain integer positional refuses a fraction, NaN, an over-range value and a non-number', async () => {
  await withWorkbook((wb, f) => {
    const { ws, pivot } = makeHandles(f, wb);
    const calls = [
      ['Workbook.setCalcMode mode', (value) => wb.setCalcMode(value)],
      ['Sheet.setColumnOutline level', (value) => ws.setColumnOutline(0, 0, value)],
      ['Pivot.setReportLayout layout', (value) => pivot.setReportLayout(value)],
    ];
    for (const [path, call] of calls) {
      refusesWith(() => call(1.5), RangeError, `${path} must be an integer`);
      refusesWith(() => call(Number.NaN), RangeError, `${path} must be an integer`);
      refusesWith(() => call(2 ** 32), RangeError, `${path} is too large`);
      refusesWith(() => call('1'), TypeError, `${path} must be a number`);
    }
    const periods = 'Pivot.setFieldDateGroup group.periods';
    refusesWith(() => pivot.setFieldDateGroup(0, { periods: 1.5 }), RangeError, `${periods} must be an integer`);
  });
});
