import test from 'node:test';
import { assert, getModule, isFormulonError, path, pkgRoot, readFile } from './smoke_support.mjs';

// ---- Failure paths --------------------------------------------------------
//
// The declaration file declares no result envelope: a failed call throws
// `FormulonError` and every other call returns its payload directly. The
// probe table below is the list of calls that fail for a reachable reason,
// so each one is checked to throw with a string message and context.

// A workbook whose sheet 0 holds data, a pivot over it, and a chart, so that a probe reaches the
// method under test through a valid handle and fails (or succeeds) on its own arguments.
function buildFixture(wb, mod) {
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
  pivot.setFieldAxis('Region', mod.PivotAxis.Row);
  pivot.setFieldAxis('Amount', mod.PivotAxis.Value);
  pivot.addDataField({ name: 'Sum of Amount', fieldIndex: 1, aggregation: mod.PivotAggregation.Sum });
  const chart = ws.addChart({ type: 0, range: 'A1:B3' });
  return { ws, cache, pivot, chart };
}

// One probe per payload shape: [fails, call, method]. A failing probe passes a bad argument of its own to a valid
// handle and names the method its message must carry. `fails: false` marks a call with no argument that can fail (its
// only failure path is a released handle, which a probe cannot use): it is not run.
function failureProbes(wb, mod, { ws, cache, pivot, chart }) {
  const rect = { firstRow: -1, firstCol: 0, lastRow: 1, lastCol: 1 };
  return [
    [true, () => wb.recalcParallel(9), 'Workbook.recalcParallel'],
    [false, () => ws.name],
    [true, () => ws.getTypedValue(-1, 0), 'Sheet.getTypedValue'],
    [true, () => cache.listFieldSharedItems(99), 'PivotCache.listFieldSharedItems'],
    [true, () => ws.evaluateTypedFormula(0, 0, '=SUM('), 'Sheet.evaluateTypedFormula'],
    [true, () => ws.evaluateTypedFormulaArray(0, 0, '=SUM('), 'Sheet.evaluateTypedFormulaArray'],
    [true, () => wb.save(99), 'Workbook.save'],
    [true, () => wb.saveWithDiagnostics(99), 'Workbook.saveWithDiagnostics'],
    [false, () => wb.getDiagnostics()],
    [false, () => pivot.getLayout()],
    [false, () => cache.getWorksheetSource()],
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
    [false, () => ws.ooxml.getPageSetupXml()],
    [false, () => ws.getPrintArea()],
    [false, () => ws.getPrintTitles()],
    [false, () => ws.listRowBreaks()],
    [false, () => ws.getPageSetup()],
    [false, () => ws.getPageMargins()],
    [false, () => ws.listCells()],
    // A released handle is the only failure path, which is not usable here.
    [false, () => wb.getPinnedNow()],
    [true, () => mod.getLocaleFacts('nope'), 'Formulon.getLocaleFacts'],
    [true, () => mod.compareText('a', 'b', 0, 'nope'), 'Formulon.compareText'],
    [true, () => mod.getCollationClasses([{ kind: 1, number: 1 }], 0, 'nope'), 'Formulon.getCollationClasses'],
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
    [true, () => mod.getImageInfo(new Uint8Array(0)), 'Formulon.getImageInfo'],
    [true, () => ws.addPicture(new Uint8Array(0), {}), 'Sheet.addPicture'],
    [false, () => chart.snapshot()],
    [false, () => chart.getProperties()],
    [false, () => chart.getData()],
    [true, () => ws.addChart({ type: 0, range: 'Nope!A1:B2' }), 'Sheet.addChart'],
    [true, () => chart.addSeries(0, { values: 'Nope!A1:A2' }), 'Chart.addSeries'],
    [true, () => ws.ooxml.getRangeXfBases(rect), 'SheetOoxml.getRangeXfBases'],
    [true, () => ws.ooxml.snapshotRangeXfs(rect), 'SheetOoxml.snapshotRangeXfs'],
    [true, () => ws.ooxml.getRangeXfBasesExcluding(rect, []), 'SheetOoxml.getRangeXfBasesExcluding'],
    [true, () => ws.getDisplayText(-1, 0), 'Sheet.getDisplayText'],
    // A released handle is the only failure path, which is not usable here.
    [false, () => wb.getThemeFonts()],
    [false, () => wb.getThemeColors()],
    [true, () => wb.resolveColor({ kind: 0 }, 99), 'Workbook.resolveColor'],
    [true, () => ws.ooxml.getEffectiveStyle(-1, 0), 'SheetOoxml.getEffectiveStyle'],
  ];
}

test('the declaration file declares no result envelope', async () => {
  const dts = await readFile(path.join(pkgRoot, 'dist', 'index.d.ts'), 'utf8');
  const envelopes = [...dts.matchAll(/^export interface (\w+) [^{]*\{([\s\S]*?)\n\}/gm)]
    .filter(([, , body]) => /^ {2}(?:readonly )?status\??:/m.test(body))
    .map(([, name]) => name);
  assert.deepEqual(envelopes, [], 'interfaces that still carry a status member');
  assert.doesNotMatch(dts, /^export (?:interface|type) \w*Result\b/m);
});

test('failure paths throw FormulonError naming the method, with a message and a context', async () => {
  const mod = await getModule();
  const wb = mod.Workbook.createDefault();
  try {
    const fixture = buildFixture(wb, mod);
    for (const [expectFailure, call, method] of failureProbes(wb, mod, fixture)) {
      if (!expectFailure) continue;
      assert.throws(
        () => call(),
        (e) => {
          assert.ok(isFormulonError(e), `${call}: expected a FormulonError, got ${e}`);
          assert.equal(typeof e.message, 'string');
          assert.ok(e.message.includes(method), `${call}: ${JSON.stringify(e.message)} lacks ${method}`);
          assert.equal(typeof e.context, 'string');
          return true;
        },
        `${call}: probe was expected to fail`,
      );
    }
  } finally {
    wb.dispose();
  }
});
