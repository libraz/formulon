import test from 'node:test';
import { assert, expectFailure, getModule, path, pkgRoot, readFile } from './smoke_support.mjs';

// ---- Failure paths and payload shapes ----------------------------------
//
// Every failing call throws a FormulonError, and no declared type carries a
// `status` member. The probe table below has one call per payload shape.

function interfaceBody(dts, name) {
  const m = dts.match(new RegExp(`^export interface ${name}\\b[^{]*\\{`, 'm'));
  if (!m) return null;
  let depth = 0;
  const open = dts.indexOf('{', m.index);
  for (let i = open; i < dts.length; i += 1) {
    if (dts[i] === '{') depth += 1;
    else if (dts[i] === '}') {
      depth -= 1;
      if (depth === 0) return dts.slice(open + 1, i);
    }
  }
  return null;
}

// The interfaces a declaration extends; a generic base such as `Omit<X, 'a' | 'b'>` names `X`, its first type argument.
function interfaceBases(dts, name) {
  const m = dts.match(new RegExp(`^export interface ${name}\\b([^{]*)\\{`, 'm'));
  if (!m) return [];
  const clause = m[1].trim();
  if (!clause.startsWith('extends')) return [];
  const bases = [];
  let depth = 0;
  let start = 'extends'.length;
  for (let i = start; i <= clause.length; i += 1) {
    const c = clause[i];
    if (c === '<') depth += 1;
    else if (c === '>') depth -= 1;
    else if (i === clause.length || (c === ',' && depth === 0)) {
      bases.push(clause.slice(start, i).trim());
      start = i + 1;
    }
  }
  return bases.filter(Boolean).map((base) => base.match(/^\w+<\s*(\w+)/)?.[1] ?? base);
}

// [name, required] for every member, following `extends`.
function interfaceMembers(dts, name, seen = new Set()) {
  if (seen.has(name)) return [];
  seen.add(name);
  const body = interfaceBody(dts, name);
  if (body === null) return [];
  const out = [];
  for (const base of interfaceBases(dts, name)) out.push(...interfaceMembers(dts, base, seen));
  for (const m of body.matchAll(/^ {2}(?:readonly\s+)?([A-Za-z_$][\w$]*)(\??)\s*:/gm)) {
    out.push([m[1], m[2] === '']);
  }
  return out;
}

// Every declared interface with a `status` member.
function typesWithStatus(dts) {
  const out = [];
  for (const m of dts.matchAll(/^export interface ([A-Za-z0-9_]+)/gm)) {
    if (interfaceMembers(dts, m[1]).some(([key]) => key === 'status')) out.push(m[1]);
  }
  return out;
}

// A workbook whose sheet 0 holds data, a pivot over it, a shape, a picture and a chart, so that a probe reaches the
// method under test through a valid handle and fails (or succeeds) on its own arguments.
const PNG_1X1 = Uint8Array.from(
  atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='),
  (c) => c.charCodeAt(0),
);

function buildFixture(wb, Module) {
  const ws = wb.sheet(0);
  ws.setText('A1', 'Region');
  ws.setText('B1', 'Amount');
  ws.setText('A2', 'East');
  ws.setNumber('B2', 10);
  ws.setText('A3', 'West');
  ws.setNumber('B3', 30);
  const cache = wb.addPivotCache();
  cache.addField('Region');
  cache.addField('Amount');
  for (const [region, amount] of [
    ['East', 10],
    ['West', 30],
  ]) {
    const record = cache.addRecord();
    cache.setRecordValue(record, 0, region);
    cache.setRecordValue(record, 1, amount);
  }
  const pivot = ws.addPivot({ name: 'P', cacheId: cache.cacheId, anchor: 'E1' });
  pivot.setFieldAxis('Region', Module.PivotAxis.Row);
  pivot.setFieldAxis('Amount', Module.PivotAxis.Value);
  pivot.addDataField({ name: 'Sum of Amount', fieldIndex: 1, aggregation: Module.PivotAggregation.Sum });
  const shape = ws.addShape({
    presetGeometry: 'rect',
    anchor: { kind: Module.AnchorKind.OneCell, fromRow: 10, widthEmu: 914400, heightEmu: 457200 },
  });
  const picture = ws.addPicture(PNG_1X1);
  const chart = ws.addChart({ type: 0, range: 'A1:B3' });
  return { ws, cache, pivot, shape, picture, chart };
}

// One probe per payload shape: [fails, call, method]. A failing probe passes a bad argument of its own to a valid
// handle and names the method its message must carry. `fails: false` marks a call with no argument that can fail (its
// only failure path is a released handle, which a probe cannot use): it must return a payload without `status`.
function failureProbes(wb, Module, { ws, cache, pivot, shape, picture, chart }) {
  const rect = { firstRow: -1, firstCol: 0, lastRow: 1, lastCol: 1 };
  return [
    [true, () => wb.recalcParallel(9), 'Workbook.recalcParallel'],
    [true, () => ws.getTypedValue(-1, 0), 'Sheet.getTypedValue'],
    [true, () => cache.listFieldSharedItems(99), 'PivotCache.listFieldSharedItems'],
    [true, () => ws.evaluateTypedFormula(0, 0, '=SUM('), 'Sheet.evaluateTypedFormula'],
    [true, () => ws.evaluateTypedFormulaArray(0, 0, '=SUM('), 'Sheet.evaluateTypedFormulaArray'],
    [false, () => shape.getProperties()],
    [true, () => wb.save(99), 'Workbook.save'],
    [true, () => wb.saveWithDiagnostics(99), 'Workbook.saveWithDiagnostics'],
    [false, () => wb.getDiagnostics()],
    [false, () => pivot.getLayout()],
    [false, () => cache.getWorksheetSource()],
    [false, () => cache.getWorksheetSourceRange()],
    [false, () => pivot.getReportLayout()],
    [false, () => pivot.listFilters()],
    [false, () => pivot.getGrandTotals()],
    [false, () => pivot.getOptions()],
    [false, () => cache.getOptions()],
    [false, () => cache.listCalculatedItems()],
    [false, () => pivot.isProjectionPending()],
    [false, () => cache.listFields()],
    [false, () => pivot.getStyleOptions()],
    [false, () => pivot.getRowFieldOrder()],
    [false, () => pivot.listFields()],
    [true, () => pivot.getFieldItem(99, 0), 'Pivot.getFieldItem'],
    [false, () => pivot.listDataFields()],
    [true, () => ws.evaluateCfRange(rect), 'Sheet.evaluateCfRange'],
    [false, () => ws.getPagination()],
    [false, () => ws.getView()],
    [false, () => ws.getSheetProtection()],
    // A released handle is the only failure path of the workbook-level getter.
    [false, () => wb.getWorkbookProtection()],
    [false, () => ws.listColumnOverrides()],
    [false, () => ws.listRowOverrides()],
    [true, () => ws.getComment(-1, 0), 'Sheet.getComment'],
    [true, () => ws.ooxml.getCellXfIndex(-1, 0), 'SheetOoxml.getCellXfIndex'],
    [true, () => wb.ooxml.getCellXf(9999), 'WorkbookOoxml.getCellXf'],
    [true, () => wb.ooxml.getFont(9999), 'WorkbookOoxml.getFont'],
    [true, () => wb.ooxml.getFill(9999), 'WorkbookOoxml.getFill'],
    [true, () => wb.ooxml.getBorder(9999), 'WorkbookOoxml.getBorder'],
    [false, () => wb.ooxml.getNumberFormat(59999)],
    [true, () => ws.getLambdaText(-1, 0), 'Sheet.getLambdaText'],
    [true, () => ws.getCellPhoneticRuns(-1, 0), 'Sheet.getCellPhoneticRuns'],
    [false, () => ws.listCfRules()],
    [false, () => ws.listValidations()],
    [false, () => ws.listProtectedRanges()],
    [false, () => ws.listSparklineGroups()],
    [false, () => wb.listExternalLinks()],
    [true, () => ws.getCellPhoneticProperties(-1, 0), 'Sheet.getCellPhoneticProperties'],
    [true, () => ws.getCellShowPhonetic(-1, 0), 'Sheet.getCellShowPhonetic'],
    [false, () => ws.getSelection()],
    // A released handle is the only failure path, which is not usable here.
    [false, () => wb.getTableStyleDefaults()],
    [
      true,
      () => wb.ooxml.addCellXf({ fontIndex: 9999, fillIndex: 0, borderIndex: 0, numFmtId: 0 }),
      'WorkbookOoxml.addCellXf',
    ],
    [false, () => wb.ooxml.addNumberFormat('0.00')],
    [false, () => wb.getIterative()],
    [true, () => ws.recalcViewport(rect), 'Sheet.recalcViewport'],
    [false, () => ws.ooxml.getAutoFilterXml()],
    [false, () => ws.ooxml.getPageSetupXml()],
    [false, () => ws.getPrintArea()],
    [false, () => ws.getPrintTitles()],
    [false, () => ws.listRowBreaks()],
    [false, () => ws.getPageSetup()],
    [false, () => ws.getPageMargins()],
    [false, () => ws.listCells()],
    // A released handle is the only failure path, which is not usable here.
    [false, () => wb.getPinnedNow()],
    [true, () => Module.getLocaleFacts('nope'), 'Formulon.getLocaleFacts'],
    [true, () => Module.compareText('a', 'b', 0, 'nope'), 'Formulon.compareText'],
    [true, () => Module.getCollationClasses([{ kind: 1, number: 1 }], 0, 'nope'), 'Formulon.getCollationClasses'],
    [true, () => ws.getSpill(-1, 0), 'Sheet.getSpill'],
    [true, () => ws.getArrayFormula(-1, 0), 'Sheet.getArrayFormula'],
    [false, () => ws.getFormatDefaults()],
    [true, () => ws.getCellRectPt(rect, 0), 'Sheet.getCellRectPt'],
    [true, () => ws.getWidthModel(-1), 'Sheet.getWidthModel'],
    [true, () => ws.getFormula(-1, 0), 'Sheet.getFormula'],
    [true, () => ws.getCellsInRange(rect), 'Sheet.getCellsInRange'],
    [false, () => ws.getAutoFilter()],
    [true, () => ws.getDataTable(-1, 0), 'Sheet.getDataTable'],
    [true, () => ws.evaluateAutoFilter(), 'Sheet.evaluateAutoFilter'],
    [true, () => ws.validateValue(-1, 0, { kind: 1, number: 1 }), 'Sheet.validateValue'],
    [false, () => ws.listThreadedComments()],
    // A released handle is the only failure path, which is not usable here.
    [false, () => wb.listPeople()],
    [true, () => Module.getImageInfo(new Uint8Array(4)), 'Formulon.getImageInfo'],
    [false, () => picture.getProperties()],
    [true, () => ws.addPicture(new Uint8Array(4)), 'Sheet.addPicture'],
    [false, () => chart.snapshot()],
    [false, () => chart.getProperties()],
    [false, () => chart.getData()],
    [true, () => ws.addChart({ type: 0, range: 'Nope!A1:B2' }), 'Sheet.addChart'],
    [true, () => chart.addSeries(0, { values: 'Nope!A1:A2' }), 'Chart.addSeries'],
    [true, () => ws.ooxml.getRangeXfBases(rect), 'SheetOoxml.getRangeXfBases'],
    [true, () => ws.ooxml.snapshotRangeXfs(rect), 'SheetOoxml.snapshotRangeXfs'],
    [true, () => ws.getDisplayText(-1, 0), 'Sheet.getDisplayText'],
    // A released handle is the only failure path, which is not usable here.
    [false, () => wb.getThemeFonts()],
    [false, () => wb.getThemeColors()],
    [true, () => wb.resolveColor({ kind: 2, theme: 0, tint: Number.NaN }, 0), 'Workbook.resolveColor'],
    [true, () => ws.ooxml.getEffectiveStyle(-1, 0), 'SheetOoxml.getEffectiveStyle'],
  ];
}

test('the status scan follows a generic base to its first type argument', () => {
  const dts = [
    'export interface A {',
    '  status: number;',
    '}',
    "export interface B extends Omit<A, 'x' | 'y'>, C {",
    '  z: number;',
    '}',
    'export interface C {',
    '  w: number;',
    '}',
    '',
  ].join('\n');
  assert.deepEqual(interfaceBases(dts, 'B'), ['A', 'C']);
  assert.deepEqual(typesWithStatus(dts), ['A', 'B']);
});

test('no declared type carries a status member', async () => {
  const dts = await readFile(path.join(pkgRoot, 'dist', 'formulon.d.ts'), 'utf8');
  assert.deepEqual(typesWithStatus(dts), []);
});

test('failing calls throw a FormulonError naming the method and succeeding ones return a payload without status', async () => {
  const Module = await getModule();
  const wb = Module.Workbook.createDefault();
  try {
    const fixture = buildFixture(wb, Module);
    for (const [fails, call, method] of failureProbes(wb, Module, fixture)) {
      if (fails) {
        let thrown;
        expectFailure(() => {
          try {
            call();
          } catch (e) {
            thrown = e;
            throw e;
          }
        });
        assert.ok(
          thrown.message.includes(method),
          `${String(call)}: ${JSON.stringify(thrown.message)} lacks ${method}`,
        );
      } else {
        const r = call();
        assert.equal(r !== null && typeof r === 'object' && 'status' in r, false, String(call));
      }
    }
  } finally {
    wb.dispose();
  }
});

test('iterative caps accept 1..32767 and refuse the rest by class', async () => {
  const Module = await getModule();
  const wb = Module.Workbook.createDefault();
  try {
    wb.updateIterative({ enabled: true, maxIterations: 32767, maxChange: 0.1 });
    const accepted = wb.getIterative();
    assert.throws(
      () => wb.updateIterative({ enabled: false, maxIterations: 0 }),
      (e) => e.name === 'FormulonError' && e.code === Module.StatusCode.InvalidArgument,
      'a zero cap is rejected, not clamped',
    );
    assert.deepEqual({ ...wb.getIterative() }, { ...accepted }, 'a rejected patch changes no key');
    for (const value of [32768, 2 ** 31 - 1, -1]) {
      assert.throws(
        () => wb.updateIterative({ maxIterations: value }),
        (e) => e.name === 'FormulonError' && e.code === Module.StatusCode.InvalidArgument,
        `maxIterations=${String(value)}`,
      );
    }
    for (const value of [2 ** 31, 2 ** 32 - 1, 2 ** 32, 1.5, Number.NaN, Number.POSITIVE_INFINITY]) {
      assert.throws(() => wb.updateIterative({ maxIterations: value }), RangeError, `maxIterations=${String(value)}`);
    }
    for (const value of ['5', null]) {
      assert.throws(() => wb.updateIterative({ maxIterations: value }), TypeError, `maxIterations=${String(value)}`);
    }
    assert.equal(wb.getIterative().maxIterations, accepted.maxIterations);
  } finally {
    wb.dispose();
  }
});
