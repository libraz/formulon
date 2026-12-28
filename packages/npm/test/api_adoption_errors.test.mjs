// Errors and names of the facade: FormulonError with parseError and its string form, formula syntax errors
// at every formula entry, formula text through setValue / setValues, ExcelError, enumName, the ordinal tables
// and the members of the Formulon object. FORMULON_PACKAGE=native runs it against the staged
// @libraz/formulon-native; otherwise FORMULON_NPM_ENTRY selects the staged @libraz/formulon subpath.

import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import test from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';

const testDir = path.dirname(fileURLToPath(import.meta.url));
const repoRoot = path.resolve(testDir, '..', '..', '..');

async function loadPackage() {
  if (process.env.FORMULON_PACKAGE === 'native') {
    return import(pathToFileURL(path.join(repoRoot, 'packages', 'npm-native', 'dist', 'index.mjs')).href);
  }
  const pkgRoot = path.resolve(testDir, '..');
  const pkg = JSON.parse(await readFile(path.join(pkgRoot, 'package.json'), 'utf8'));
  const target = pkg.exports?.[process.env.FORMULON_NPM_ENTRY ?? '.']?.import;
  if (!target) throw new Error('package.json "exports" has no import target for the selected entry');
  return import(pathToFileURL(path.resolve(pkgRoot, target)).href);
}

const mod = await loadPackage();
const formulon = await mod.createFormulon();
const { ErrorCode, ExcelError, FormulonError, ParseErrorCode, StatusCode, ValueKind, Workbook } = formulon;

const ORDINAL_TABLES = [
  'ParseErrorCode',
  'CfRuleType',
  'ComparisonOperator',
  'DatePeriod',
  'CfValueObjectType',
  'IconSetName',
  'ValidationType',
];

function withSheet(body) {
  const wb = Workbook.createDefault();
  try {
    return body(wb.sheet(0), wb);
  } finally {
    wb.dispose();
  }
}

function thrown(call) {
  try {
    call();
  } catch (error) {
    return error;
  }
  assert.fail('expected the call to throw');
}

/** The table's cases of `entries` whose formula is given inline. */
async function parseCases(...entries) {
  const table = JSON.parse(await readFile(path.join(repoRoot, 'tools', 'api', 'parse_error_cases.json'), 'utf8'));
  return table.cases.filter((c) => entries.includes(c.entry) && c.formula !== undefined);
}

function assertSyntaxError(error, c) {
  assert.equal(error.name, 'FormulonError', `${c.id}: ${error}`);
  assert.ok(error instanceof FormulonError, c.id);
  assert.equal(error.code, c.status, c.id);
  assert.ok(error.parseError, c.id);
  assert.ok(
    c.codes.map((name) => ParseErrorCode[name]).includes(error.parseError.code),
    `${c.id}: code ${error.parseError.code}`,
  );
  if (c.start !== null) {
    const { start, end, line, column } = error.parseError;
    assert.deepEqual(
      { start, end, line, column },
      { start: c.start, end: c.end, line: c.line, column: c.column },
      c.id,
    );
  }
}

test('FormulonError carries its parse error and spells its status in toString', () => {
  const plain = new FormulonError(StatusCode.NotFound, 'no such sheet');
  assert.equal(plain.name, 'FormulonError');
  assert.equal(plain.context, '');
  assert.equal(plain.parseError, undefined);
  assert.equal(String(plain), 'FormulonError [NotFound]: no such sheet');
  const where = { code: ParseErrorCode.UnexpectedEof, start: 2, end: 2, line: 1, column: 3 };
  const parsed = new FormulonError(StatusCode.ParserUnexpectedToken, 'unexpected end of input', 'row=0 col=0', where);
  assert.deepEqual(parsed.parseError, where);
  assert.equal(String(parsed), 'FormulonError [ParserUnexpectedToken]: unexpected end of input');
  assert.equal(String(new FormulonError(123456, 'x')), 'FormulonError [123456]: x');
});

test('a formula syntax error fails with its status and position at every cell and evaluation entry', async () => {
  const cases = await parseCases('set_formula', 'evaluate_formula', 'evaluate_formula_array');
  assert.ok(cases.length > 0);
  withSheet((ws) => {
    for (const c of cases) {
      if (c.entry === 'set_formula') {
        assertSyntaxError(
          thrown(() => ws.setFormula('A1', c.formula)),
          c,
        );
        if (c.formula.startsWith('='))
          assertSyntaxError(
            thrown(() => ws.setValue('A1', c.formula)),
            c,
          );
      } else if (c.entry === 'evaluate_formula') {
        assertSyntaxError(
          thrown(() => ws.evaluateFormula('A1', c.formula)),
          c,
        );
        assertSyntaxError(
          thrown(() => formulon.evaluateFormula(c.formula)),
          c,
        );
        assertSyntaxError(
          thrown(() => formulon.evaluateTypedFormula(c.formula)),
          c,
        );
      } else {
        assertSyntaxError(
          thrown(() => ws.evaluateFormulaArray('A1', c.formula)),
          c,
        );
        assertSyntaxError(
          thrown(() => ws.evaluateTypedFormulaArray('A1', c.formula)),
          c,
        );
      }
    }
    assert.equal(ws.getFormula('A1'), null);
  });
});

test('a reference that does not parse fails with 1004 over the whole text', async () => {
  const cases = await parseCases('parse_reference');
  assert.ok(cases.length > 0);
  withSheet((ws, wb) => {
    for (const c of cases)
      assertSyntaxError(
        thrown(() => wb.parseReference(c.formula)),
        c,
      );
    const error = thrown(() => ws.getValue('XFE1'));
    assert.equal(error.code, StatusCode.ParserInvalidReference);
    assert.equal(error.parseError.end, 4);
  });
});

test('a record formula that does not parse names its field', () => {
  withSheet((ws) => {
    const error = thrown(() =>
      ws.addCfRule({
        type: formulon.CfRuleType.Expression,
        ranges: [{ firstRow: 0, firstCol: 0, lastRow: 1, lastCol: 1 }],
        formula1: '=1+　2',
      }),
    );
    assert.ok(error.parseError);
    assert.match(error.context, /field=rule\.formula1/);
  });
});

test('an error context names a member as the message does', () => {
  withSheet((ws, wb) => {
    const rule = { type: formulon.ValidationType.Custom, ranges: 'A1', formula1: '=(' };
    assert.match(thrown(() => ws.addValidation(rule)).context, /^field=validation\.formula1(?: |$)/);
    const font = thrown(() => wb.ooxml.addFont({ name: 'Arial', sizePt: 500 }));
    assert.equal(font.message, 'WorkbookOoxml.addFont record.sizePt must be in 1..409');
    assert.match(font.context, /^record\.sizePt=500(\.0+)?$/);
    assert.equal(thrown(() => ws.table(3)).context, 'table=3 count=0');
    assert.equal(thrown(() => ws.pivot(3)).context, 'pivot=3 count=0');
    assert.equal(thrown(() => ws.updateCellFormat('A1', { numberFormat: '' })).context, 'patch.numberFormat=');
    assert.equal(thrown(() => ws.pivot(-1)).context, 'pivot=-1');
    assert.equal(thrown(() => wb.sheet(-1)).context, 'key=-1');
    assert.equal(thrown(() => wb.sheet(5)).context, 'key=5 sheet_count=1');
    assert.equal(thrown(() => wb.removeSheet(5)).context, 'sheet=5 sheet_count=1');
    assert.equal(thrown(() => wb.pivotCache(99)).context, 'cacheId=99');
    assert.equal(thrown(() => ws.drawing(99)).context, 'objectId=99');
  });
});

test('an error context quotes what was passed at the member it names', () => {
  withSheet((ws, wb) => {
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
        () => formulon.getCollationClasses([{ kind: ValueKind.Number, number: Number.NaN }], 1, 'mac-365-en_US'),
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
      assert.equal(thrown(call).context, context, String(call));
    }
  });
});

test('a failure that is not a syntax error carries no parseError', () => {
  withSheet((ws, wb) => {
    const error = thrown(() => wb.sheet(9));
    assert.equal(error.code, StatusCode.SheetIndexOutOfRange);
    assert.equal(error.parseError, undefined);
    assert.equal(ws.getValue('A1'), null);
  });
});

test('a sheet-qualified address is refused with the call that reads it', () => {
  withSheet((ws) => {
    const error = thrown(() => ws.getValue('Sheet1!A1'));
    assert.equal(error.code, StatusCode.InvalidArgument);
    assert.equal(error.message, 'Sheet.getValue a1 must not name a sheet; call the method on that sheet instead');
  });
});

test('setValue reads a string starting with = as a formula and every other string as text', () => {
  withSheet((ws) => {
    ws.setValue('A1', 2);
    ws.setValue('A2', '=A1*3');
    assert.equal(ws.getFormula('A2'), '=A1*3');
    assert.equal(ws.getValue('A2'), 6);
    for (const text of ['+1', '-1', '@A1', '＝1', ' =1', '']) {
      ws.setValue('B1', text);
      assert.equal(ws.getFormula('B1'), null, JSON.stringify(text));
      assert.equal(ws.getValue('B1'), text === '' ? '' : text, JSON.stringify(text));
    }
    const lone = thrown(() => ws.setValue('B2', '='));
    assert.ok(lone.code >= 1000 && lone.code <= 1014, String(lone.code));
    assert.ok(lone.parseError);
    ws.setValue('C1', { kind: ValueKind.Text, text: '=A1' });
    ws.setText('C2', '=A1');
    assert.equal(ws.getFormula('C1'), null);
    assert.equal(ws.getValue('C1'), '=A1');
    assert.equal(ws.getValue('C2'), '=A1');
    ws.setValue('C3', new ExcelError(ErrorCode.NA));
    assert.deepEqual(ws.getTypedValue('C3'), { kind: ValueKind.Error, errorCode: ErrorCode.NA });
    for (const bad of [undefined, 1n, Symbol('x'), [1], {}, { kind: ValueKind.Array, rows: 0, cols: 0, cells: [] }]) {
      assert.throws(() => ws.setValue('D1', bad), TypeError);
    }
  });
});

test('setValues refuses a formula that does not parse, writes nothing and names its cell', () => {
  withSheet((ws) => {
    const error = thrown(() =>
      ws.setValues('B2', [
        [1, '=1+1'],
        ['=(', 4],
      ]),
    );
    assert.ok(error.parseError);
    assert.match(error.context, /(?:^| )row=2(?: |$)/);
    assert.match(error.context, /(?:^| )col=1(?: |$)/);
    assert.deepEqual(ws.getValues('B2:C3'), [
      [null, null],
      [null, null],
    ]);
  });
});

test('ExcelError holds an ErrorCode and spells it as Excel displays it', () => {
  const error = new ExcelError(ErrorCode.Div0);
  assert.equal(error.code, ErrorCode.Div0);
  assert.equal(error.toString(), '#DIV/0!');
  assert.equal(`${new ExcelError(ErrorCode.NA)}`, '#N/A');
  assert.ok(Object.isFrozen(error));
  assert.throws(() => new ExcelError(99), RangeError);
  assert.throws(() => new ExcelError('#N/A'), TypeError);
  assert.equal(mod.ExcelError, ExcelError);
});

test('enumName names an ordinal of any table and is the same function as the named export', () => {
  assert.equal(formulon.enumName(formulon.CfRuleType, 3), 'DataBar');
  assert.equal(formulon.enumName(ParseErrorCode, ParseErrorCode.EntryDoubleEquals), 'EntryDoubleEquals');
  assert.equal(formulon.enumName(formulon.IconSetName, 16), 'FiveQuarters');
  assert.equal(formulon.enumName(formulon.ComparisonOperator, 99), null);
  assert.equal(mod.enumName, formulon.enumName);
  assert.throws(() => formulon.enumName(null, 0), TypeError);
});

test('the ordinal tables are frozen members and named exports', () => {
  for (const name of ORDINAL_TABLES) {
    const values = formulon[name];
    assert.ok(Object.isFrozen(values), name);
    assert.equal(mod[name], values, name);
    assert.deepEqual(
      Object.values(values),
      Object.keys(values).map((_, i) => i),
      `${name} ordinals are dense from 0`,
    );
  }
  assert.equal(Object.keys(ParseErrorCode).length, 40);
  assert.equal(formulon.CfRuleType.UniqueValues, 17);
  assert.equal(formulon.ValidationType.Custom, 7);
});

test('the Formulon object has the typed evaluation and the new helpers', () => {
  assert.ok(Object.isFrozen(formulon));
  for (const name of ['ExcelError', 'enumName', 'evaluateTypedFormula', ...ORDINAL_TABLES]) {
    assert.ok(Object.hasOwn(formulon, name), name);
  }
  assert.equal(formulon.FormulonError, mod.FormulonError);
  assert.deepEqual(formulon.convertCivilToSerial({ year: 2024, month: 3, day: 1 }), 45352);
  assert.equal(formulon.convertCivilToSerial({ year: 2024, month: 3, day: 1, hour: 12 }), 45352.5);
});
