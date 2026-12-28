// The argument error model: the class and status code of a refused argument by what the argument is.

import assert from 'node:assert/strict';
import test from 'node:test';

import { getModule } from './smoke_support.mjs';

async function withWorkbook(fn) {
  const f = await getModule();
  const wb = f.Workbook.createDefault();
  try {
    return await fn(wb, f);
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

// Asserts that `fn` fails with a FormulonError carrying `code`.
function rejectsWith(fn, code, label) {
  assert.throws(
    fn,
    (e) => {
      assert.equal(e.name, 'FormulonError', `${label}: expected a FormulonError, got ${e}`);
      assert.equal(e.code, code, `${label}: code ${e.code}`);
      return true;
    },
    label,
  );
}

function withTable(wb, fn) {
  const ws = wb.sheet(0);
  ws.setValues('A1', [
    ['Item', 'Qty'],
    ['a', 1],
    ['b', 2],
  ]);
  return fn(ws, ws.addTable({ name: 'Sales', range: 'A1:B3' }));
}

test('a sheet key: negative is SheetIndexOutOfRange, fractional or beyond 32 bits is RangeError, a name is NotFound', async () => {
  await withWorkbook((wb, { StatusCode }) => {
    rejectsWith(() => wb.sheet(-1), StatusCode.SheetIndexOutOfRange, 'negative index');
    rejectsWith(() => wb.sheet(5), StatusCode.SheetIndexOutOfRange, 'past the end');
    rejectsWith(() => wb.sheet('x'), StatusCode.NotFound, 'unknown name');
    assert.throws(() => wb.sheet(1.5), RangeError);
    assert.throws(() => wb.sheet(Number.NaN), RangeError);
    assert.throws(() => wb.sheet(Number.POSITIVE_INFINITY), RangeError);
    assert.throws(() => wb.sheet(2 ** 32), RangeError);
    assert.throws(() => wb.sheet(true), TypeError);
    assert.throws(() => wb.sheet(null), TypeError);
    assert.equal(wb.sheet(0).index, 0);
  });
});

test('a cell coordinate: negative or beyond the grid is InvalidArgument, fractional or beyond 32 bits is RangeError', async () => {
  await withWorkbook((wb, { StatusCode }) => {
    const ws = wb.sheet(0);
    rejectsWith(() => ws.getValue(-1, 0), StatusCode.InvalidArgument, 'negative row');
    rejectsWith(() => ws.getValue(0, -1), StatusCode.InvalidArgument, 'negative column');
    rejectsWith(() => ws.getValue(0, 16384), StatusCode.InvalidArgument, 'column past the grid');
    rejectsWith(() => ws.getValue(2 ** 31, 0), StatusCode.InvalidArgument, 'row at 2^31');
    rejectsWith(() => ws.setNumber(-1, 0, 1), StatusCode.InvalidArgument, 'negative row on a write');
    assert.throws(() => ws.getValue(1.5, 0), RangeError);
    assert.throws(() => ws.getValue(0, Number.NaN), RangeError);
    assert.throws(() => ws.getValue(2 ** 32, 0), RangeError);
    assert.throws(() => ws.getValue('1', 0), TypeError);
  });
});

test('the fields of a rectangle follow the coordinate rule', async () => {
  await withWorkbook((wb, { StatusCode }) => {
    const ws = wb.sheet(0);
    for (const key of ['firstRow', 'firstCol', 'lastRow', 'lastCol']) {
      const rect = { firstRow: 0, firstCol: 0, lastRow: 1, lastCol: 1 };
      rejectsWith(() => ws.addMerge({ ...rect, [key]: -1 }), StatusCode.InvalidArgument, `${key} negative`);
      assert.throws(() => ws.addMerge({ ...rect, [key]: 1.5 }), RangeError, `${key} fractional`);
    }
    rejectsWith(
      () => ws.getCellRectPt({ firstRow: -1, firstCol: 0, lastRow: 1, lastCol: 1 }),
      StatusCode.InvalidArgument,
      'negative rectangle field on a read',
    );
  });
});

test('an element position: negative or past the end is IndexOutOfRange, fractional is RangeError', async () => {
  await withWorkbook((wb, { StatusCode }) => {
    withTable(wb, (ws, table) => {
      rejectsWith(() => ws.table(-1), StatusCode.IndexOutOfRange, 'negative table index');
      rejectsWith(() => ws.table(5), StatusCode.IndexOutOfRange, 'table index past the end');
      rejectsWith(() => table.renameColumn(-1, 'x'), StatusCode.IndexOutOfRange, 'negative column index');
      rejectsWith(() => table.renameColumn(99, 'x'), StatusCode.IndexOutOfRange, 'column index past the end');
      rejectsWith(() => ws.removeValidation(-1), StatusCode.IndexOutOfRange, 'negative validation index');
      assert.throws(() => ws.table(1.5), RangeError);
      assert.throws(() => table.renameColumn(1.5, 'x'), RangeError);
      assert.throws(() => table.renameColumn(2 ** 32, 'x'), RangeError);
      assert.throws(() => table.renameColumn('a', 'x'), TypeError);
    });
  });
});

test('a font index follows the position rule', async () => {
  await withWorkbook((wb, { StatusCode }) => {
    rejectsWith(() => wb.ooxml.getFont(-1), StatusCode.IndexOutOfRange, 'negative font index');
    rejectsWith(() => wb.ooxml.getFont(999), StatusCode.IndexOutOfRange, 'font index past the end');
    assert.throws(() => wb.ooxml.getFont(1.5), RangeError);
  });
});

test('a quantity: negative is InvalidArgument, fractional is RangeError', async () => {
  await withWorkbook((wb, { StatusCode }) => {
    const ws = wb.sheet(0);
    rejectsWith(() => ws.insertRows(0, -1), StatusCode.InvalidArgument, 'negative row count');
    assert.throws(() => ws.insertRows(0, 1.5), RangeError);
  });
});

test('an integer that is not a GeometryMode is InvalidArgument, a non-number is TypeError', async () => {
  await withWorkbook((wb, { StatusCode, GeometryMode }) => {
    const ws = wb.sheet(0);
    rejectsWith(() => ws.getColumnWidthPt(0, 5), StatusCode.InvalidArgument, 'getColumnWidthPt');
    rejectsWith(() => ws.getCellRectPt('A1', 5), StatusCode.InvalidArgument, 'getCellRectPt');
    rejectsWith(() => ws.getWidthModel(5), StatusCode.InvalidArgument, 'getWidthModel');
    assert.throws(() => ws.getColumnWidthPt(0, '1'), TypeError);
    assert.equal(typeof ws.getColumnWidthPt(0, GeometryMode.Print), 'number');
  });
});

test('a table column total function that is not a member is InvalidArgument, a wrong type is TypeError', async () => {
  await withWorkbook((wb, { StatusCode, TableTotalsRowFunction }) => {
    withTable(wb, (_ws, table) => {
      rejectsWith(
        () => table.update({ columns: [{}, { totalsRowFunction: 42 }] }),
        StatusCode.InvalidArgument,
        'ordinal 42',
      );
      assert.throws(() => table.update({ columns: [{}, { totalsRowFunction: 'sum' }] }), TypeError);
      table.update({ columns: [{}, { totalsRowFunction: TableTotalsRowFunction.Sum }] });
    });
  });
});

test('byte inputs accept Uint8Array, ArrayBuffer and views, and refuse anything else with TypeError', async () => {
  await withWorkbook((wb, f) => {
    wb.sheet(0).setValue('A1', 'kept');
    const bytes = wb.save();
    const buffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
    for (const [label, input] of [
      ['Uint8Array', bytes],
      ['ArrayBuffer', buffer],
      ['DataView', new DataView(buffer)],
    ]) {
      const loaded = f.Workbook.load(input);
      try {
        assert.equal(loaded.sheet(0).getValue('A1'), 'kept', label);
      } finally {
        loaded.dispose();
      }
    }
    assert.throws(() => f.Workbook.load('in.xlsx'), TypeError);
    assert.throws(() => f.Workbook.load(null), TypeError);
    assert.throws(() => f.Workbook.load(undefined), TypeError);
    assert.throws(() => f.Workbook.load({}), TypeError);
    assert.throws(() => f.Workbook.load([1, 2, 3]), TypeError);
    rejectsWith(() => f.Workbook.load(new ArrayBuffer(0)), f.StatusCode.InvalidArgument, 'empty input');
    rejectsWith(() => f.Workbook.load(new Uint8Array([1, 2, 3])), f.StatusCode.IoZipCorrupt, 'not a ZIP');
    assert.throws(() => wb.formatValue(undefined, '0.0'), TypeError);
  });
});

test('a non-finite page margin names the member of the patch', async () => {
  await withWorkbook((wb, { StatusCode }) => {
    assert.throws(
      () => wb.sheet(0).updatePageMargins({ leftIn: Number.NaN }),
      (e) => {
        assert.equal(e.name, 'FormulonError');
        assert.equal(e.code, StatusCode.InvalidArgument);
        assert.equal(e.message, 'Sheet.updatePageMargins patch.leftIn must be finite and not negative');
        assert.equal(e.context, 'patch.leftIn=NaN');
        return true;
      },
    );
  });
});

test('formatValue and validateValue refuse a NaN number value as InvalidArgument', async () => {
  await withWorkbook((wb, { StatusCode, ValueKind }) => {
    const value = { kind: ValueKind.Number, number: Number.NaN };
    for (const run of [() => wb.formatValue(value, '0'), () => wb.sheet(0).validateValue(0, 0, value)]) {
      assert.throws(run, (e) => {
        assert.equal(e.name, 'FormulonError');
        assert.equal(e.code, StatusCode.InvalidArgument);
        assert.equal(e.context, 'value=NaN');
        return true;
      });
    }
  });
});

test('recalcParallel and recalcFullParallel: threadCount is optional, a non-number is TypeError, a fraction or non-finite RangeError, a negative InvalidArgument, above 8 SecurityResourceLimit', async () => {
  await withWorkbook((wb, { StatusCode }) => {
    for (const method of ['recalcParallel', 'recalcFullParallel']) {
      const run = (...args) => wb[method](...args);
      assert.equal(typeof run(), 'object');
      assert.equal(typeof run(undefined), 'object');
      assert.equal(typeof run(0), 'object');
      assert.equal(typeof run(8), 'object');
      for (const bad of [1.5, Number.NaN, Number.POSITIVE_INFINITY, Number.NEGATIVE_INFINITY]) {
        assert.throws(() => run(bad), RangeError, `${method} ${String(bad)}`);
      }
      for (const bad of ['2', null, true, {}]) {
        assert.throws(() => run(bad), TypeError, `${method} ${String(bad)}`);
      }
      rejectsWith(() => run(-1), StatusCode.InvalidArgument, `${method} negative`);
      rejectsWith(() => run(9), StatusCode.SecurityResourceLimit, `${method} above the cap`);
    }
  });
});

test('an engine ceiling fails with SecurityResourceLimit and a part, requested and limit context', async () => {
  await withWorkbook((wb, { StatusCode }) => {
    const ceiling = (fn, part, requested, limit) =>
      assert.throws(fn, (e) => {
        assert.equal(e.code, StatusCode.SecurityResourceLimit);
        assert.equal(e.context.split(' ').slice(0, 3).join(' '), `part=${part} requested=${requested} limit=${limit}`);
        return true;
      });
    const wide = { firstRow: 0, firstCol: 0, lastRow: 2048, lastCol: 2047 };
    ceiling(() => wb.sheet(0).getValues(wide), 'values_range', 2049 * 2048, 4194304);
    ceiling(() => wb.sheet(0).getTypedValues(wide), 'values_range', 2049 * 2048, 4194304);
    ceiling(() => wb.recalcParallel(9), 'threads', 9, 8);
    ceiling(() => wb.recalcFullParallel(9), 'threads', 9, 8);
    const sheetPr = `<sheetPr>${'x'.repeat(9000)}</sheetPr>`;
    ceiling(() => wb.sheet(0).ooxml.setSheetPrXml(sheetPr), 'sheet_pr_xml', sheetPr.length, 8192);
  });
});

test('an error context names a member as the message does', async () => {
  await withWorkbook((wb, { ValidationType }) => {
    const rule = { type: ValidationType.Custom, ranges: 'A1', formula1: '=(' };
    assert.throws(
      () => wb.sheet(0).addValidation(rule),
      (e) => /^field=validation\.formula1(?: |$)/.test(e.context),
    );
    assert.throws(
      () => wb.ooxml.addFont({ name: 'Arial', sizePt: 500 }),
      (e) => {
        assert.equal(e.message, 'WorkbookOoxml.addFont record.sizePt must be in 1..409');
        assert.match(e.context, /^record\.sizePt=500(\.0+)?$/);
        return true;
      },
    );
    const ws = wb.sheet(0);
    assert.throws(
      () => ws.table(3),
      (e) => e.context === 'table=3 count=0',
    );
    assert.throws(
      () => ws.pivot(3),
      (e) => e.context === 'pivot=3 count=0',
    );
    assert.throws(
      () => ws.updateCellFormat('A1', { numberFormat: '' }),
      (e) => e.context === 'patch.numberFormat=',
    );
    assert.throws(
      () => ws.pivot(-1),
      (e) => e.context === 'pivot=-1',
    );
    assert.throws(
      () => wb.sheet(-1),
      (e) => e.context === 'key=-1',
    );
    assert.throws(
      () => wb.sheet(5),
      (e) => e.context === 'key=5 sheet_count=1',
    );
    assert.throws(
      () => wb.removeSheet(5),
      (e) => e.context === 'sheet=5 sheet_count=1',
    );
    assert.throws(
      () => wb.pivotCache(99),
      (e) => e.context === 'cacheId=99',
    );
    assert.throws(
      () => ws.drawing(99),
      (e) => e.context === 'objectId=99',
    );
  });
});

test('an error context quotes what was passed at the member it names', async () => {
  await withWorkbook((wb, formulon) => {
    const ws = wb.sheet(0);
    ws.setValues('A1', [
      ['Item', 'Qty'],
      ['a', 1],
    ]);
    const table = ws.addTable({ name: 'Sales', range: 'A1:B2' });
    wb.addSheet('Other');
    const gone = wb.addSheet('x');
    wb.removeSheet(gone);
    const cache = wb.addPivotCache();
    cache.addField('Region');
    const pivot = ws.addPivot({ name: 'P', cacheId: cache.cacheId, anchor: 'E1' });
    const chart = ws.addChart({ type: formulon.ChartPlotType.Bar, range: 'Sheet1!$A$1:$B$2' });
    ws.addCfRule({ type: formulon.CfRuleType.Expression, ranges: 'A1:B2', formula1: 'TRUE' });
    const other = wb.sheet('Other');
    const sparklineGroup = other.addSparklineGroup({ sparklines: [{ source: 'Sheet1!A1:B1', location: 'D1' }] });
    const custom = formulon.ValidationType.Custom;
    const { Category, Series } = formulon.ChartAxisKind;
    const cases = [
      // lookups by name
      [() => wb.sheet('Nope'), 'key="Nope"'],
      [() => wb.sheet(''), 'key='],
      [() => wb.removeSheet('Nope'), 'sheet="Nope"'],
      [() => wb.copySheet('Nope'), 'source="Nope"'],
      [() => wb.addSheet('y', { insertBefore: 'Nope' }), 'options.insertBefore="Nope"'],
      [() => wb.removeDefinedName('N', 'Nope'), 'scope="Nope"'],
      [() => wb.table('Nope'), 'name="Nope"'],
      [() => ws.table('Nope'), 'table="Nope"'],
      [() => ws.pivot('Nope'), 'pivot="Nope"'],
      [() => ws.addSlicer('Nope', 0, {}), 'table="Nope"'],
      [() => ws.addSlicer('Sales', 'Nope', {}), 'column="Nope"'],
      [() => cache.listFieldSharedItems('Nope'), 'field="Nope"'],
      [() => pivot.getField('Nope'), 'fieldIndex="Nope"'],
      [() => pivot.setRowFieldOrder(['Nope']), 'fields[0]="Nope"'],
      [() => ws.updateCfRule('nope', { priority: 1 }), 'cfRule="nope"'],
      [() => ws.addChart({ type: formulon.ChartPlotType.Bar, range: 'Nope!A1:B3' }), 'input.range="Nope!A1:B3"'],
      [() => table.update({ range: 'Nope!A1' }), 'patch.range="Nope!A1"'],
      [() => ws.removeCfRule('nope'), 'cfRule="nope"'],
      [() => ws.setCfRulePriority('nope', 1), 'cfRule="nope"'],
      [() => ws.removeValidation('nope'), 'validation="nope"'],
      [() => ws.updateValidation('nope', { allowBlank: true }), 'validation="nope"'],
      [() => ws.removeSparklineGroup('nope'), 'sparklineGroup="nope"'],
      [
        () => ws.addThreadedComment({ cell: 'A1', parentId: 'nope', personId: 'nope', text: 'x' }),
        'comment.parentId="nope"',
      ],
      // non-finite numbers, empty lists and unknown picture ids
      [() => ws.setNumber('A1', Number.NaN), 'value=NaN'],
      [() => ws.addSparklineGroup({ sparklines: [] }), 'spec.sparklines=[] count=0'],
      [() => other.updateSparklineGroup(sparklineGroup, { sparklines: [] }), 'patch.sparklines=[] count=0'],
      [() => ws.setValue('G20', new formulon.ExcelPicture(999)), 'value.pictureId=999'],
      // positions past the count
      [() => ws.removeValidation(3), 'validation=3 count=0'],
      [() => ws.removeProtectedRange(3), 'protectedRange=3 count=0'],
      [() => ws.removeSparklineGroup(3), 'sparklineGroup=3 count=0'],
      // address and span text
      [() => ws.getValue('A1:B2'), 'a1="A1:B2"'],
      [() => ws.getValue('S!A1'), 'a1="S!A1"'],
      [() => ws.getValues('Sheet1!A1:B2'), 'range="Sheet1!A1:B2"'],
      [
        () => ws.addValidation({ type: custom, ranges: 'Sheet1!A1', formula1: '=1' }),
        'validation.ranges[0]="Sheet1!A1"',
      ],
      [() => ws.addPivot({ name: 'Q', cacheId: cache.cacheId, anchor: 'A1:B2' }), 'input.anchor="A1:B2"'],
      [() => ws.insertRows('B'), 'span="B"'],
      [() => ws.insertRows('Sheet1!3:3'), 'span="Sheet1!3:3"'],
      [() => ws.getColumnWidthPt('B:D'), 'a1="B:D"'],
      [() => ws.getColumnWidthPt('3'), 'a1="3"'],
      [() => ws.setPrintTitles({ rows: 'B' }), 'titles.rows="B"'],
      [() => ws.setPrintTitles({ columns: '3' }), 'titles.columns="3"'],
      [() => cache.setWorksheetSource({ range: 'A1:B3' }), 'source.range="A1:B3"'],
      // nested members
      [() => chart.updateAxis(99, {}), 'axis=99'],
      [() => chart.updateAxis({ kind: Category, plot: 5 }, {}), 'axis.plot=5 count=1'],
      [() => chart.updateAxis({ kind: Category, plot: -1 }, {}), 'axis.plot=-1'],
      [() => chart.updateAxis({ kind: Series }, {}), 'axis.plot=0 kind=3'],
      [() => ws.getCellsInRange('A1', { cursor: -1 }), 'options.cursor=-1'],
      [() => pivot.setFieldNumericGroup(0, { interval: Infinity }), 'group.interval=Infinity'],
      [() => cache.setWorksheetSource({ range: 'Sheet1!A1:B3', sheet: 'Other' }), 'source.sheet="Other"'],
      [() => ws.updateCfRule(0, { type: formulon.CfRuleType.CellIs }), `patch.type=${formulon.CfRuleType.CellIs}`],
      [() => ws.addChart({ type: formulon.ChartPlotType.Bar, range: 'A1:B3', title: '' }), 'input.title='],
      [() => wb.addPivotCache(0), 'requestedId=0'],
      // a cache a pivot still references
      [() => wb.removePivotCache(cache), `cacheId=${cache.cacheId} sheet_index=0`],
      // value union members
      [
        () =>
          formulon.getCollationClasses([{ kind: formulon.ValueKind.Number, number: Number.NaN }], 1, 'mac-365-en_US'),
        'values[0].number=NaN',
      ],
      // values and rectangles
      [
        () => ws.getValues({ firstRow: 1, firstCol: 0, lastRow: 0, lastCol: 0 }),
        'range.firstRow=1 last_row=0 first_col=0 last_col=0',
      ],
      [() => ws.setValues(0, 0, [[1, 2], [3]]), 'values[1]=[] count=1'],
      [() => ws.setValues(1048575, 0, [[1], [2]]), 'values=[] row=1048575 col=0 rows=2 cols=1'],
      [() => ws.setValues('A1', [[1, -Infinity]]), 'values[0][1]=-Infinity'],
      // receiver keys
      [() => table.update({ range: 'Other!A1:B2' }), 'sheet_index=0'],
      [() => gone.getValue('A1'), 'sheet_name="x"'],
    ];
    for (const [call, context] of cases) {
      assert.throws(call, (e) => {
        assert.equal(e.context, context, String(call));
        return true;
      });
    }
  });
});

test('ragged rows of setValues are InvalidArgument, a non-sequence grid or row is TypeError', async () => {
  await withWorkbook((wb, { StatusCode }) => {
    const ws = wb.sheet(0);
    rejectsWith(() => ws.setValues('A1', [[1, 2], [3]]), StatusCode.InvalidArgument, 'ragged rows');
    rejectsWith(
      () =>
        ws.setValues(1048575, 16383, [
          [1, 2],
          [3, 4],
        ]),
      StatusCode.InvalidArgument,
      'past the grid',
    );
    assert.throws(() => ws.setValues('A1', 'x'), TypeError);
    assert.throws(() => ws.setValues('A1', [1]), TypeError);
  });
});

test('localizeFormula and canonicalizeFormula report a syntax error with offsets into the text passed', async () => {
  const f = await getModule();
  assert.equal(f.canonicalizeFormula('=SUMME(1;2)', 'mac-365-de_DE'), '=SUM(1,2)');
  assert.equal(f.localizeFormula('=SUM(1,2)', 'mac-365-de_DE'), '=SUMME(1;2)');

  const syntaxError = (fn) => {
    try {
      fn();
    } catch (e) {
      assert.equal(e.name, 'FormulonError');
      assert.ok(e.code >= 1000 && e.code < 2000, `parser status expected, got ${e.code}`);
      assert.ok(e.parseError, 'parseError is attached');
      return e;
    }
    assert.fail('a syntax error is expected');
  };

  const unclosed = syntaxError(() => f.canonicalizeFormula('=SUMME(1;', 'mac-365-de_DE'));
  assert.equal(unclosed.parseError.end, 9);
  assert.equal(unclosed.parseError.line, 1);
  assert.equal(unclosed.parseError.column, 10);

  const text = '=WENN(A1>0;SUMME(B1:B3;"x);0)';
  const unterminated = syntaxError(() => f.canonicalizeFormula(text, 'mac-365-de_DE'));
  assert.equal(unterminated.parseError.start, 23);
  assert.equal(text[unterminated.parseError.start], '"');

  const canonical = syntaxError(() => f.localizeFormula('=SUM(1,', 'mac-365-de_DE'));
  assert.equal(canonical.parseError.start, 7);
});

test('an enumeration ordinal outside its range is InvalidArgument whatever the runtime', async () => {
  await withWorkbook((wb, f) => {
    const { StatusCode } = f;
    const ws = wb.sheet(0);
    const range = 'A1:A3';
    const dataBar = (extra) => ({
      type: 3,
      ranges: range,
      dataBar: { min: { type: 3 }, max: { type: 4 }, fill: '#0000FF', ...extra },
    });
    rejectsWith(() => ws.addCfRule(dataBar({ direction: 300 })), StatusCode.InvalidArgument, 'dataBar.direction');
    assert.equal(ws.listCfRules().length, 0);

    const thresholds = ['33', '67'].map((value) => ({ type: f.CfValueObjectType.Percent, value }));
    ws.addCfRule({
      type: f.CfRuleType.IconSet,
      ranges: range,
      iconSet: { name: f.IconSetName.ThreeArrows, thresholds },
    });
    rejectsWith(() => ws.updateCfRule(0, { iconSet: { name: 300 } }), StatusCode.InvalidArgument, 'iconSet.name');

    const validation = { type: 300, ranges: 'D1:D3', formula1: '1', formula2: '5' };
    rejectsWith(() => ws.addValidation(validation), StatusCode.InvalidArgument, 'validation.type');
    assert.equal(ws.listValidations().length, 0);

    rejectsWith(
      () => ws.updateCellFormat('B2', { font: { underline: 300 } }),
      StatusCode.InvalidArgument,
      'font.underline',
    );

    const filter = {
      range: 'A1:B3',
      columns: [
        {
          columnOffset: 0,
          kind: f.FilterKind.Values,
          values: ['a'],
          dateGroups: [{ year: 2026, month: 3, grouping: 300 }],
        },
      ],
    };
    rejectsWith(() => ws.setAutoFilter(filter), StatusCode.InvalidArgument, 'dateGroups.grouping');
    assert.equal(ws.getAutoFilter(), null);
  });
});

test('an error code outside the table is InvalidArgument and a fractional one is a RangeError', async () => {
  await withWorkbook((wb, { StatusCode }) => {
    const ws = wb.sheet(0);
    rejectsWith(() => ws.setError('A1', 300), StatusCode.InvalidArgument, 'error code 300');
    assert.throws(() => ws.setError('A1', 1.5), RangeError);
    assert.throws(() => ws.setError('A1', 'x'), TypeError);
  });
});

test('a bounded setting is a signed 32-bit integer: negative is InvalidArgument, 2^31 is RangeError', async () => {
  await withWorkbook((wb, { StatusCode }) => {
    const ws = wb.sheet(0);
    const cache = wb.addPivotCache();
    const pivot = ws.addPivot({ name: 'P1', cacheId: cache.cacheId, anchor: { row: 10, col: 4 } });
    const xf = (alignment) => ({ fontIndex: 0, fillIndex: 0, borderIndex: 0, numFmtId: 0, alignment });
    const calls = {
      'alignment indent': (v) => wb.ooxml.addCellXf(xf({ indent: v })),
      'alignment textRotation': (v) => wb.ooxml.addCellXf(xf({ textRotation: v })),
      'alignment patch indent': (v) => ws.updateCellFormat('B2', { alignment: { indent: v } }),
      'alignment patch textRotation': (v) => ws.updateCellFormat('B2', { alignment: { textRotation: v } }),
      'pivot indent': (v) => pivot.updateOptions({ indent: v }),
      'pivot pageWrap': (v) => pivot.updateOptions({ pageWrap: v }),
      'pivot cache missingItemsLimit': (v) => cache.updateOptions({ missingItemsLimit: v }),
      'iteration cap': (v) => wb.updateIterative({ maxIterations: v }),
      'sheet zoom': (v) => ws.updateView({ zoomPct: v }),
      'print scale': (v) => ws.updatePageSetup({ scalePct: v }),
      'cell style builtinId': (v) => wb.setCellStyle({ name: 'S', builtinId: v }),
      'cell style outlineLevel': (v) => wb.setCellStyle({ name: 'S', builtinId: 2, outlineLevel: v }),
      'column outline level': (v) => ws.setColumnOutline(0, 0, v),
      'row outline level': (v) => ws.setRowOutline(0, 0, v),
    };
    for (const [label, call] of Object.entries(calls)) {
      for (const value of [-1, -(2 ** 31)]) {
        rejectsWith(() => call(value), StatusCode.InvalidArgument, `${label} ${value}`);
      }
      for (const value of [2 ** 31, 2 ** 32]) {
        assert.throws(() => call(value), RangeError, `${label} ${value}`);
      }
    }
  });
});
