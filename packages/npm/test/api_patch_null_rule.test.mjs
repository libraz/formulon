// The null rule of a patch, for every record of tools/api/patch_clear_cases.json: `null` on a non-clearable key is
// a TypeError worded `<Call> patch.<key> must not be null` (a nested record carries its path), and a clearable key
// is seeded, read back set, patched to `null` and read back absent or at the value its read derives.
// A record of the table without a row fails the suite.
// FORMULON_NPM_ENTRY selects the staged subpath of the WASM package: "." (default) or "./threads".

import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import { describe, it } from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';

const pkgRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const repoRoot = path.resolve(pkgRoot, '../..');
const entry = process.env.FORMULON_NPM_ENTRY ?? '.';

async function loadPackage() {
  const pkg = JSON.parse(await readFile(path.join(pkgRoot, 'package.json'), 'utf8'));
  const target = pkg.exports?.[entry]?.import ?? pkg.main;
  if (!target) throw new Error('package.json has neither an "exports" import target nor "main"');
  return import(pathToFileURL(path.resolve(pkgRoot, target)).href);
}

const f = await (await loadPackage()).createFormulon();
const CASES = JSON.parse(await readFile(path.join(repoRoot, 'tools/api/patch_clear_cases.json'), 'utf8'));

const camel = (s) => s.replace(/_([a-z0-9])/g, (_, c) => c.toUpperCase());
// The d.ts spellings whose snake_case does not camelCase back to them.
const JS_NAMES = { split_xtwips: 'splitXTwips', split_ytwips: 'splitYTwips', display_xaxis: 'displayXAxis' };
const jsKey = (snake) => JS_NAMES[snake] ?? camel(snake);

/** Runs `body(ws, wb)` on a fresh default workbook and disposes it. */
function withSheet(body) {
  const wb = f.Workbook.createDefault();
  try {
    return body(wb.sheet(0), wb);
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

const plain = (value) => JSON.parse(JSON.stringify(value) ?? 'null');
const rect = (firstRow, firstCol, lastRow, lastCol) => ({ firstRow, firstCol, lastRow, lastCol });
const argb = (c) => (c == null ? null : c.argb >>> 0);
/** The base colour of a chart or shape paint colour, as an unsigned ARGB. */
const paintArgb = (c) => (c == null ? null : c.base.argb >>> 0);

/** Seed the opposite of what the getter reads before the patch. */
const FLIP = Symbol('flip');
/** Expect the value the getter read before the seed. */
const BEFORE = Symbol('before');
/**
 * A clearable key: seed `v` (or flip the pre-read bool) through `patch(v)`, expect `want`, then send `clearPatch`
 * (default `{ [key]: null }`) and expect `cleared` (default null). `make` replaces the row's setup.
 */
const k = (v, extra = {}) => ({ v, ...extra });

const RED = { kind: 1, argb: 0xffff0000, theme: 0, tint: 0, indexed: 0 };
const BLUE = { kind: 1, argb: 0xff0000ff, theme: 0, tint: 0, indexed: 0 };
const PERSON = '{00000000-0000-4000-8000-0000000000A1}';
const COMMENT = '{00000000-0000-4000-8000-000000000001}';
const PNG_1X1 = Uint8Array.from(
  atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='),
  (c) => c.charCodeAt(0),
);

/** Sheet1: B1:D1 series names, A2:A5 categories, B2:D5 numbers. */
function fillGrid(ws) {
  ['S1', 'S2', 'S3'].forEach((name, c) => {
    ws.setText(0, c + 1, name);
  });
  ['a', 'b', 'c', 'd'].forEach((category, r) => {
    ws.setText(r + 1, 0, category);
    for (let c = 0; c < 3; c += 1) ws.setNumber(r + 1, c + 1, (r + 1) * (c + 2));
  });
}

function fillTable(ws) {
  ws.setText('A1', 'Region');
  ws.setText('B1', 'Amount');
  ws.setText('A2', 'East');
  ws.setNumber('B2', 10);
  ws.setText('A3', 'West');
  ws.setNumber('B3', 30);
}

function addTable(ws) {
  fillTable(ws);
  return ws.addTable({ range: 'A1:B3', name: 'Tbl', styleName: 'TableStyleMedium2' });
}

/** A pivot over A1:B3: Region on rows (items East, West), a Sum of Amount. */
function addPivot(ws, wb) {
  fillTable(ws);
  const cache = wb.addPivotCache();
  cache.addField('Region');
  cache.addField('Amount');
  cache.addFieldSharedItem(0, 'East');
  cache.addFieldSharedItem(0, 'West');
  for (const [region, amount] of [
    ['East', 10],
    ['West', 30],
  ]) {
    const record = cache.addRecord();
    cache.setRecordValue(record, 0, region);
    cache.setRecordValue(record, 1, amount);
  }
  const pivot = ws.addPivot({ name: 'P', cacheId: cache.cacheId, anchor: 'E1' });
  pivot.setFieldAxis('Region', f.PivotAxis.Row);
  pivot.setFieldAxis('Amount', f.PivotAxis.Value);
  pivot.addDataField({ name: 'Sum of Amount', fieldIndex: 1, aggregation: f.PivotAggregation.Sum });
  return { cache, pivot };
}

function addChart(ws, type = f.ChartPlotType.Bar) {
  fillGrid(ws);
  return ws.addChart({ type, range: 'Sheet1!A1:D5', legend: f.ChartLegendPosition.Right });
}

const barChart = (ws) => addChart(ws);
const lineChart = (ws) => addChart(ws, f.ChartPlotType.Line);
const literal = (...values) => ({ kind: f.ChartSourceKind.Literal, formula: '', literal: values });
const lit = (src) => plain(src?.literal ?? []);
const firstSeries = (chart) => chart.getProperties().plots[0].series[0];
const valueAxis = (chart) => chart.getProperties().axes.find((a) => a.kind === f.ChartAxisKind.Value);

/** A cell-format group row: the group's keys are patched and read on B2. */
const formatRow = (group) => ({
  call: 'Sheet.updateCellFormat',
  path: `patch.${group}`,
  make: (ws) => ws,
  update: (ws, patch) => ws.updateCellFormat('B2', { [group]: patch }),
  read: (ws) => ws.getCellFormat('B2')[group],
});

/** A row whose patch is the single argument of a sheet method. */
const sheetRow = (call, update, read) => ({
  call,
  make: (ws) => ws,
  update: (ws, patch) => ws[update](patch),
  read: (ws) => ws[read](),
});

const pivotRow = (call, update, read) => ({
  call,
  make: addPivot,
  update: ({ pivot }, patch) => pivot[update](patch),
  read: ({ pivot }) => pivot[read](),
});

/** A sheet with a filler rule (so a second dxf exists) and the format rule under test on A1:A2. */
const cfMaker = (rule) => (ws) => {
  ws.setNumber('A1', 1);
  ws.setNumber('A2', 5);
  ws.addCfRule({
    type: f.CfRuleType.Expression,
    ranges: 'E1:E2',
    formula1: 'TRUE',
    format: { font: { italic: true } },
  });
  const id = ws.addCfRule({ ranges: 'A1:A2', format: { font: { bold: true } }, ...rule });
  return { ws, id };
};
/** A sheet whose only rule is the payload rule `rule` on A1:A3. */
const cfPayloadMaker = (rule) => (ws) => ({ ws, id: ws.addCfRule({ ranges: 'A1:A3', ...rule }) });
const cfvo = (type, value = null, gte = true) => ({ type, value, gte });
const MIN_MAX = [{ type: f.CfValueObjectType.Min }, { type: f.CfValueObjectType.Max }];
const PERCENTS = ['33', '67'].map((value) => ({ type: f.CfValueObjectType.Percent, value }));
const CELL_IS = cfMaker({ type: f.CfRuleType.CellIs, operator: f.ComparisonOperator.GreaterThan, formula1: '3' });
const TOP10 = cfMaker({ type: f.CfRuleType.Top10, rank: 1, percent: true, bottom: true });
const AVERAGE = cfMaker({ type: f.CfRuleType.AboveAverage, aboveAverage: false, equalAverage: true, stdDev: 1 });
const COLOR_SCALE = cfPayloadMaker({
  type: f.CfRuleType.ColorScale,
  colorScale: { thresholds: MIN_MAX, colors: ['#FF0000', '#00FF00'] },
});
const DATA_BAR = cfPayloadMaker({
  type: f.CfRuleType.DataBar,
  dataBar: { min: cfvo(3), max: cfvo(4), fill: '#0000FF' },
});
const ICON_SET = cfPayloadMaker({
  type: f.CfRuleType.IconSet,
  iconSet: { name: f.IconSetName.ThreeArrows, thresholds: PERCENTS },
});
const argbOf = (key) => (r) => argb(r[key]);

const TWO_CELL = { kind: f.AnchorKind.TwoCell, fromRow: 1, fromCol: 1, toRow: 5, toCol: 4 };
const SPARKLINE_COLORS = ['Series', 'Negative', 'Axis', 'Markers', 'First', 'Last', 'High', 'Low'];
const SHEET_PROTECTION_SEEDS = {
  algorithmName: k('SHA-512'),
  hashValue: k('aGFzaA=='),
  saltValue: k('c2FsdA=='),
  legacyPasswordHash: k('CC1A'),
};

/**
 * One row per record: `call` and `path` (default `patch`) build the refusal label; `make(ws, wb)` builds the target
 * `update(target, patch)` and `read(target)` work on; `refuse[key]` replaces `make` for a refused key whose rule
 * type must use it; `clear[key]` is the seed of a clearable key, or `{ refused }` when every buildable target
 * refuses its clear.
 */
const ROWS = {
  AlignmentPatch: {
    ...formatRow('alignment'),
    clear: {
      horizontal: k(f.HorizontalAlign.Center),
      vertical: k(f.VerticalAlign.Top),
      wrapText: k(FLIP),
      shrinkToFit: k(FLIP),
      indent: k(3, { patch: (v) => ({ horizontal: f.HorizontalAlign.Left, indent: v }) }),
      textRotation: k(45),
      readingOrder: k(f.ReadingOrder.RightToLeft),
      justifyLastLine: k(FLIP, { patch: (v) => ({ horizontal: f.HorizontalAlign.Justify, justifyLastLine: v }) }),
      relativeIndent: k(2),
    },
  },
  CellProtectionPatch: { ...formatRow('protection'), clear: { locked: k(FLIP), hidden: k(FLIP) } },
  FontPatch: {
    ...formatRow('font'),
    clear: {
      // A cleared name or size reads the Normal font's.
      name: k('Courier New', { cleared: BEFORE }),
      sizePt: k(17, { cleared: 11 }),
      bold: k(FLIP),
      italic: k(FLIP),
      strike: k(FLIP),
      outline: k(FLIP),
      shadow: k(FLIP),
      condense: k(FLIP),
      extend: k(FLIP),
      family: k(f.FontFamily.Modern),
      charset: k(128),
      // A cleared colour reads as the absent colour, kind 0.
      color: k('#123456', { get: (r) => r.color?.kind ?? null, want: 1, cleared: 0 }),
    },
  },
  FillPatch: {
    ...formatRow('fill'),
    clear: {
      gradient: k(
        {
          angleDeg: 45,
          stops: [
            { position: 0, color: RED },
            { position: 1, color: BLUE },
          ],
        },
        { get: (r) => r.gradient?.angleDeg, want: 45 },
      ),
    },
  },

  ChartFillPatch: {
    call: 'Chart.updateSeries',
    path: 'patch.fill',
    make: barChart,
    update: (chart, patch) => chart.updateSeries(0, 0, { fill: patch }),
    read: (chart) => firstSeries(chart).fill,
    clear: {
      color: k('#FF0000', { get: (r) => paintArgb(r?.color), want: 0xffff0000 }),
      transparencyPct: k(40, {
        get: (r) => r?.transparencyPct,
        patch: (v) => ({ color: '#FF0000', transparencyPct: v }),
      }),
    },
  },
  ChartLinePatch: {
    call: 'Chart.updateSeries',
    path: 'patch.line',
    make: lineChart,
    update: (chart, patch) => chart.updateSeries(0, 0, { line: patch }),
    read: (chart) => firstSeries(chart).line,
    clear: {
      color: k('#00FF00', { get: (r) => paintArgb(r?.color), want: 0xff00ff00 }),
      transparencyPct: k(25, {
        get: (r) => r?.transparencyPct,
        patch: (v) => ({ color: '#00FF00', transparencyPct: v }),
      }),
      widthPt: k(3.5, { get: (r) => r?.widthPt }),
      dash: k(f.ChartLineDash.Dot, { get: (r) => r?.dash }),
      headEnd: k(
        { type: f.ChartLineEndType.Triangle, width: f.ChartLineEndSize.Large },
        {
          get: (r) => r?.headEnd,
          want: { type: f.ChartLineEndType.Triangle, width: f.ChartLineEndSize.Large, length: null },
        },
      ),
      tailEnd: k(
        { type: f.ChartLineEndType.Oval },
        { get: (r) => r?.tailEnd, want: { type: f.ChartLineEndType.Oval, width: null, length: null } },
      ),
    },
  },
  ChartMarkerPatch: {
    call: 'Chart.updateSeries',
    path: 'patch.marker',
    make: lineChart,
    update: (chart, patch) => chart.updateSeries(0, 0, { marker: patch }),
    read: (chart) => firstSeries(chart).marker,
    clear: {
      // A cleared marker size reads Excel's default, 5 pt.
      sizePt: k(11, {
        get: (r) => r?.sizePt,
        cleared: 5,
        patch: (v) => ({ symbol: f.ChartMarkerSymbol.Circle, sizePt: v }),
      }),
      fill: k(
        { color: '#FF0000' },
        {
          get: (r) => paintArgb(r?.fill?.color),
          want: 0xffff0000,
          patch: (v) => ({ symbol: f.ChartMarkerSymbol.Circle, fill: v }),
        },
      ),
      line: k(
        { color: '#00FF00' },
        {
          get: (r) => paintArgb(r?.line?.color),
          want: 0xff00ff00,
          patch: (v) => ({ symbol: f.ChartMarkerSymbol.Circle, line: v }),
        },
      ),
    },
  },
  ChartLabelsPatch: {
    call: 'Chart.updateSeries',
    path: 'patch.labels',
    make: (ws) => {
      const chart = lineChart(ws);
      chart.updateSeries(0, 0, { labels: { showValue: true } });
      return chart;
    },
    update: (chart, patch) => chart.updateSeries(0, 0, { labels: patch }),
    read: (chart) => firstSeries(chart).labels,
    clear: {
      separator: k('; '),
      position: k(f.ChartLabelPosition.Above),
      numberFormat: k('0.00'),
      fontColor: k('#0000FF', { get: (r) => argb(r?.fontColor), want: 0xff0000ff }),
      fontSizePt: k(14),
    },
  },
  ChartSeriesPatch: {
    call: 'Chart.updateSeries',
    make: lineChart,
    update: (chart, patch) => chart.updateSeries(0, 0, patch),
    read: firstSeries,
    clear: {
      // A cleared name, category or x source reads as an empty literal.
      name: k(literal('Fixed'), { get: (r) => lit(r.name), want: ['Fixed'], cleared: [] }),
      categories: k(literal('p', 'q', 'r', 's'), {
        get: (r) => lit(r.categories),
        want: ['p', 'q', 'r', 's'],
        cleared: [],
      }),
      x: k(literal(5, 6, 7, 8), {
        make: (ws) => addChart(ws, f.ChartPlotType.Scatter),
        get: (r) => lit(r.x),
        want: [5, 6, 7, 8],
        cleared: [],
      }),
      marker: k(
        { symbol: f.ChartMarkerSymbol.Diamond },
        { get: (r) => r.marker?.symbol, want: f.ChartMarkerSymbol.Diamond },
      ),
      fill: k({ color: '#FF0000' }, { make: barChart, get: (r) => paintArgb(r.fill?.color), want: 0xffff0000 }),
      line: k({ color: '#00FF00' }, { get: (r) => paintArgb(r.line?.color), want: 0xff00ff00 }),
      // Cleared labels read as no label shown.
      labels: k({ showValue: true }, { get: (r) => r.labels?.showValue ?? false, want: true, cleared: false }),
    },
  },
  ChartPointPatch: {
    call: 'Chart.updatePoint',
    make: lineChart,
    update: (chart, patch) => chart.updatePoint(0, 0, 1, patch),
    read: (chart) => firstSeries(chart).points.find((p) => p.index === 1),
    clear: {
      marker: k(
        { symbol: f.ChartMarkerSymbol.Star },
        { get: (r) => r?.marker?.symbol, want: f.ChartMarkerSymbol.Star },
      ),
      fill: k({ color: '#FF0000' }, { make: barChart, get: (r) => paintArgb(r?.fill?.color), want: 0xffff0000 }),
      line: k({ color: '#00FF00' }, { get: (r) => paintArgb(r?.line?.color), want: 0xff00ff00 }),
    },
  },
  ChartPlotPatch: {
    call: 'Chart.updatePlot',
    make: barChart,
    update: (chart, patch) => chart.updatePlot(0, patch),
    read: (chart) => chart.getProperties().plots[0],
    clear: {},
  },
  ChartAxisPatch: {
    call: 'Chart.updateAxis',
    make: barChart,
    update: (chart, patch) => chart.updateAxis(valueAxis(chart).id, patch),
    read: valueAxis,
    clear: {
      title: k('Amount', { get: (r) => r.title?.text }),
      min: k(1),
      max: k(100),
      majorUnit: k(5),
      minorUnit: k(0.5),
      numberFormat: k('0.00'),
      logBase: k(10),
      // A cleared tick-label position reads Excel's default, next to the axis.
      tickLabelPosition: k(f.ChartTickLabelPosition.Low, { cleared: f.ChartTickLabelPosition.NextTo }),
    },
  },
  ChartLegendPatch: {
    call: 'Chart.updateLegend',
    make: barChart,
    update: (chart, patch) => chart.updateLegend(patch),
    read: (chart) => chart.getProperties().legend,
    clear: {},
  },
  ChartDisplayPatch: {
    call: 'Chart.updateDisplay',
    make: barChart,
    update: (chart, patch) => chart.updateDisplay(patch),
    read: (chart) => chart.getProperties(),
    clear: {
      blanksAs: k(f.BlanksAs.Span),
      // A cleared flag reads Excel's default: plot visible cells only.
      plotVisibleOnly: k(FLIP, { get: (r) => r.plotVisibleOnly ?? true, cleared: true }),
      // Only true is stored; false and null both remove the setting, which reads back null.
      naAsBlank: k(true),
      style: k(26),
    },
  },
  ChartAreaPaintPatch: {
    call: 'Chart.updateDisplay',
    path: 'patch.chartArea',
    make: barChart,
    update: (chart, patch) => chart.updateDisplay({ chartArea: patch }),
    read: (chart) => chart.getProperties().chartArea,
    clear: {
      fill: k({ color: '#FF0000' }, { get: (r) => paintArgb(r.fill?.color), want: 0xffff0000 }),
      line: k({ color: '#00FF00' }, { get: (r) => paintArgb(r.line?.color), want: 0xff00ff00 }),
    },
  },

  IterativeSettingsPatch: {
    call: 'Workbook.updateIterative',
    make: (ws, wb) => wb,
    update: (wb, patch) => wb.updateIterative(patch),
    read: (wb) => wb.getIterative(),
    clear: {},
  },
  TableStyleDefaultsPatch: {
    call: 'Workbook.updateTableStyleDefaults',
    make: (ws, wb) => wb,
    update: (wb, patch) => wb.updateTableStyleDefaults(patch),
    read: (wb) => wb.getTableStyleDefaults(),
    clear: { tableStyleName: k('TableStyleLight3'), pivotStyleName: k('PivotStyleLight12') },
  },
  PageSetupPatch: {
    ...sheetRow('Sheet.updatePageSetup', 'updatePageSetup', 'getPageSetup'),
    clear: { orientation: k(f.PageOrientation.Landscape) },
  },
  PageMarginsPatch: { ...sheetRow('Sheet.updatePageMargins', 'updatePageMargins', 'getPageMargins'), clear: {} },
  PrintOptionsPatch: { ...sheetRow('Sheet.updatePrintOptions', 'updatePrintOptions', 'getPrintOptions'), clear: {} },
  HeaderFooterPatch: {
    ...sheetRow('Sheet.updateHeaderFooter', 'updateHeaderFooter', 'getHeaderFooter'),
    clear: {
      oddHeader: k('&CHead'),
      oddFooter: k('&CFoot'),
      evenHeader: k('&CEvenHead', { patch: (v) => ({ differentOddEven: true, evenHeader: v }) }),
      evenFooter: k('&CEvenFoot', { patch: (v) => ({ differentOddEven: true, evenFooter: v }) }),
      firstHeader: k('&CFirstHead', { patch: (v) => ({ differentFirst: true, firstHeader: v }) }),
      firstFooter: k('&CFirstFoot', { patch: (v) => ({ differentFirst: true, firstFooter: v }) }),
    },
  },
  SheetViewPatch: { ...sheetRow('Sheet.updateView', 'updateView', 'getView'), clear: {} },
  SheetFormatDefaultsPatch: {
    ...sheetRow('Sheet.updateFormatDefaults', 'updateFormatDefaults', 'getFormatDefaults'),
    clear: { defaultColumnWidthChars: k(12.5), defaultRowHeightPt: k(21) },
  },
  SheetProtectionPatch: {
    ...sheetRow('Sheet.updateSheetProtection', 'updateSheetProtection', 'getSheetProtection'),
    make: (ws) => {
      ws.setSheetProtection({});
      return ws;
    },
    clear: {
      ...SHEET_PROTECTION_SEEDS,
      // A cleared spin count reads as its absent value 0.
      spinCount: k(100000, { cleared: 0 }),
    },
  },
  ProtectedRangePatch: {
    call: 'Sheet.updateProtectedRange',
    make: (ws) => {
      ws.addProtectedRange({ name: 'Totals', ranges: [rect(1, 1, 2, 2)] });
      return ws;
    },
    update: (ws, patch) => ws.updateProtectedRange(0, patch),
    read: (ws) => ws.listProtectedRanges()[0],
    clear: { ...SHEET_PROTECTION_SEEDS, securityDescriptor: k('O:BAG:BA') },
  },
  DataValidationPatch: {
    call: 'Sheet.updateValidation',
    make: (ws) => {
      const id = ws.addValidation({
        ranges: 'A1:A3',
        type: f.ValidationType.Whole,
        operator: f.ComparisonOperator.Between,
        formula1: '1',
        formula2: '10',
      });
      return { ws, id };
    },
    update: ({ ws, id }, patch) => ws.updateValidation(id, patch),
    read: ({ ws, id }) => ws.getValidation(id),
    clear: {
      formula1: k('2', { want: '=2' }),
      formula2: k('20', { want: '=20' }),
      errorTitle: k('Bad'),
      errorMessage: k('Not allowed'),
      promptTitle: k('Hint'),
      promptMessage: k('Enter 1 to 10'),
    },
  },
  ConditionalFormatPatch: {
    call: 'Sheet.updateCfRule',
    make: CELL_IS,
    update: ({ ws, id }, patch) => ws.updateCfRule(id, patch),
    read: ({ ws, id }) => ws.getCfRule(id),
    // A key the rule's type does not use takes `null` as "not given", so each key is refused on a type using it.
    refuse: {
      rank: TOP10,
      percent: TOP10,
      bottom: TOP10,
      aboveAverage: AVERAGE,
      equalAverage: AVERAGE,
      stdDev: AVERAGE,
      text: cfMaker({ type: f.CfRuleType.ContainsText, text: 'ab' }),
      timePeriod: cfMaker({ type: f.CfRuleType.TimePeriod, timePeriod: f.DatePeriod.Today }),
      colorScale: COLOR_SCALE,
      dataBar: DATA_BAR,
      iconSet: ICON_SET,
    },
    clear: {
      dxfIndex: k(0),
      // formula2 is optional on a cell-is rule outside between / not-between.
      formula2: k('9', { want: '=9' }),
      // A cell-is rule requires formula1, so its clear is refused.
      formula1: { refused: 'formula1 is required by the rule type' },
    },
  },
  CfDataBarPatch: {
    call: 'Sheet.updateCfRule',
    path: 'patch.dataBar',
    make: DATA_BAR,
    update: ({ ws, id }, patch) => ws.updateCfRule(id, { dataBar: patch }),
    read: ({ ws, id }) => ws.getCfRule(id).dataBar,
    // A cleared key reads Excel's default; an unstated negative fill reads as the bar's own fill.
    clear: {
      showValue: k(FLIP, { cleared: true }),
      minLengthPct: k(20, { cleared: 10 }),
      maxLengthPct: k(80, { cleared: 90 }),
      gradient: k(FLIP, { cleared: true }),
      axisPosition: k(f.CfDataBarAxisPosition.Middle, { cleared: f.CfDataBarAxisPosition.Automatic }),
      negativeFill: k('#FF0000', { get: argbOf('negativeFill'), want: 0xffff0000, cleared: 0xff0000ff }),
      border: k('#00FF00', { get: argbOf('border'), want: 0xff00ff00 }),
      negativeBorder: k('#010101', { get: argbOf('negativeBorder'), want: 0xff010101 }),
      axisColor: k('#090909', { get: argbOf('axisColor'), want: 0xff090909, cleared: 0xff000000 }),
      direction: k(f.CfDataBarDirection.RightToLeft, { cleared: f.CfDataBarDirection.Context }),
    },
  },
  CfIconSetPatch: {
    call: 'Sheet.updateCfRule',
    path: 'patch.iconSet',
    make: ICON_SET,
    update: ({ ws, id }, patch) => ws.updateCfRule(id, { iconSet: patch }),
    read: ({ ws, id }) => ws.getCfRule(id).iconSet,
    // A cleared key reads Excel's default; an unstated floor is a percent threshold of 0.
    clear: {
      showValue: k(FLIP, { cleared: true }),
      percent: k(FLIP, { cleared: true }),
      floor: k(cfvo(0, '5', false), { cleared: cfvo(1, '0') }),
      icons: k([0, 1, 2].map((iconIndex) => ({ iconSet: f.IconSetName.ThreeFlags, iconIndex }))),
    },
  },
  SparklineGroupPatch: {
    call: 'Sheet.updateSparklineGroup',
    make: (ws) => {
      fillGrid(ws);
      ws.addSparklineGroup({ type: f.SparklineType.Line, sparklines: [{ source: 'Sheet1!A1:D1', location: 'F1' }] });
      return ws;
    },
    update: (ws, patch) => ws.updateSparklineGroup(0, patch),
    read: (ws) => ws.listSparklineGroups()[0],
    clear: {
      ...Object.fromEntries(
        SPARKLINE_COLORS.map((name) => [
          `color${name}`,
          k('#CC3300', { get: (r) => argb(r[`color${name}`]), want: 0xffcc3300 }),
        ]),
      ),
      manualMin: k(-2.5, { patch: (v) => ({ minAxisType: f.SparklineAxisType.Custom, manualMin: v }) }),
      manualMax: k(7.5, { patch: (v) => ({ maxAxisType: f.SparklineAxisType.Custom, manualMax: v }) }),
      // A date axis range is stored with the date axis switched on.
      dateAxisRange: k('Sheet1!A3:D3', {
        get: (r) => r.dateAxisRange?.rect,
        want: rect(2, 0, 2, 3),
        patch: (v) => ({ dateAxis: true, dateAxisRange: v }),
      }),
    },
  },
  ThreadedCommentPatch: {
    call: 'Sheet.updateThreadedComment',
    make: (ws, wb) => {
      wb.addPerson({ id: PERSON, displayName: 'Alice', userId: 'alice', providerId: 'None' });
      ws.addThreadedComment({
        id: COMMENT,
        text: 'hello world',
        cell: { row: 4, col: 2 },
        personId: PERSON,
        created: { year: 2026, month: 1, day: 2, hour: 3, minute: 4, second: 5 },
      });
      return ws;
    },
    update: (ws, patch) => ws.updateThreadedComment(COMMENT, patch),
    read: (ws) => ws.getThreadedComment(COMMENT),
    clear: {},
  },

  TablePatch: {
    call: 'Table.update',
    make: addTable,
    update: (table, patch) => table.update(patch),
    read: (table) => table.getProperties(),
    clear: {},
  },
  TableColumnPatch: {
    call: 'Table.update',
    path: 'patch.columns[1]',
    // Table Tbl over A1:B4 with a totals row; element 1 patches the Qty column.
    make: (ws) => {
      ws.setText('A1', 'Item');
      ws.setText('B1', 'Qty');
      ws.setText('A2', 'r2');
      ws.setNumber('B2', 1);
      ws.setText('A3', 'r3');
      ws.setNumber('B3', 2);
      return ws.addTable({ range: 'A1:B4', name: 'Tbl', totalsRow: true });
    },
    update: (table, patch) => table.update({ columns: [{}, patch] }),
    read: (table) => table.getProperties().columns[1],
    clear: {
      // A cleared totals function reads as None.
      totalsRowFunction: k(f.TableTotalsRowFunction.Max, { cleared: f.TableTotalsRowFunction.None }),
      totalsRowLabel: k('Total'),
      // A totals formula is stored only under a custom function, so its clear also leaves custom.
      totalsRowFormula: k('=5', {
        patch: (v) => ({ totalsRowFunction: f.TableTotalsRowFunction.Custom, totalsRowFormula: v }),
        clearPatch: { totalsRowFunction: f.TableTotalsRowFunction.Max, totalsRowFormula: null },
      }),
      calculatedFormula: k('=[@Qty]*10'),
    },
  },
  TableStyleOptionsPatch: {
    call: 'Table.updateStyleOptions',
    make: addTable,
    update: (table, patch) => table.updateStyleOptions(patch),
    read: (table) => table.getStyleOptions(),
    clear: { styleName: k('TableStyleLight9') },
  },

  PivotStyleOptionsPatch: {
    ...pivotRow('Pivot.updateStyleOptions', 'updateStyleOptions', 'getStyleOptions'),
    clear: { styleName: k('PivotStyleMedium5') },
  },
  PivotGrandTotalsPatch: { ...pivotRow('Pivot.updateGrandTotals', 'updateGrandTotals', 'getGrandTotals'), clear: {} },
  PivotOptionsPatch: {
    ...pivotRow('Pivot.updateOptions', 'updateOptions', 'getOptions'),
    clear: {
      errorCaption: k('Oops', { patch: (v) => ({ showError: true, errorCaption: v }) }),
      missingCaption: k('none', { patch: (v) => ({ showMissing: true, missingCaption: v }) }),
      altText: k('Alt'),
      altTextSummary: k('Summary'),
      grandTotalCaption: k('Everything'),
    },
  },
  PivotCacheOptionsPatch: {
    call: 'PivotCache.updateOptions',
    make: addPivot,
    update: ({ cache }, patch) => cache.updateOptions(patch),
    read: ({ cache }) => cache.getOptions(),
    clear: { missingItemsLimit: k(5) },
  },
  PivotFieldPatch: {
    call: 'Pivot.updateField',
    make: addPivot,
    update: ({ pivot }, patch) => pivot.updateField(0, patch),
    read: ({ pivot }) => pivot.getField(0),
    clear: {
      customName: k('Territory'),
      numberFormat: k('0.00'),
      sortByField: k('Sum of Amount', { patch: (v) => ({ sortOrder: f.PivotSortOrder.Ascending, sortByField: v }) }),
    },
  },
  PivotItemPatch: {
    call: 'Pivot.updateFieldItem',
    make: addPivot,
    update: ({ pivot }, patch) => pivot.updateFieldItem(0, 0, patch),
    read: ({ pivot }) => pivot.getFieldItem(0, 0),
    clear: { caption: k('Eastern') },
  },

  // The common drawing keys, reached through a picture.
  DrawingPatch: {
    call: 'Picture.update',
    make: (ws) => ws.addPicture(PNG_1X1),
    update: (picture, patch) => picture.update(patch),
    read: (picture) => picture.getDrawingProperties(),
    clear: { description: k('Alt text') },
  },
  PicturePatch: {
    call: 'Picture.update',
    make: (ws) => ws.addPicture(PNG_1X1),
    update: (picture, patch) => picture.update(patch),
    read: (picture) => picture.getProperties(),
    clear: {},
  },
  ShapePatch: {
    call: 'Shape.update',
    // The text gives the character keys a run to be written to.
    make: (ws) => ws.addShape({ name: 'Box', presetGeometry: 'rect', text: 'Hello', anchor: TWO_CELL }),
    update: (shape, patch) => shape.update(patch),
    read: (shape) => shape.getProperties(),
    clear: {
      textVert: k(f.ShapeTextVert.Vert270),
      textAnchor: k(f.ShapeTextAnchor.Center),
      textAlign: k(f.ShapeTextAlign.Right),
      textInsetLeftPt: k(10),
      textInsetTopPt: k(11),
      textInsetRightPt: k(12),
      textInsetBottomPt: k(13),
      fontSizePt: k(14),
      fontColor: k({ base: RED }, { get: (r) => paintArgb(r.fontColor), want: 0xffff0000 }),
      fill: k({ color: '#FF0000' }, { get: (r) => paintArgb(r.fill?.color), want: 0xffff0000 }),
      line: k({ color: '#00FF00' }, { get: (r) => paintArgb(r.line?.color), want: 0xff00ff00 }),
    },
  },
  SlicerPatch: {
    call: 'Slicer.update',
    make: (ws) => ws.addSlicer(addTable(ws), 0, { anchor: { fromRow: 20, fromCol: 3, toRow: 30, toCol: 5 } }),
    update: (slicer, patch) => slicer.update(patch),
    read: (slicer) => slicer.getProperties(),
    clear: { styleName: k('SlicerStyleLight3') },
  },
};

/** Records no public call reaches, each with the reason. */
const SKIPS = {};

const label = (row, key) => `${row.call} ${row.path ?? 'patch'}.${key}`;

// ---- Coverage of the table ---------------------------------------------------------------------------------------

describe('every record of patch_clear_cases.json has a row', () => {
  it('no record is missing', () => {
    const missing = Object.keys(CASES).filter((record) => !(record in ROWS) && !(record in SKIPS));
    assert.deepEqual(missing, [], `records without a row: ${missing.join(', ')}`);
  });

  it('no row or skip names a record the table lacks', () => {
    const stray = [...Object.keys(ROWS), ...Object.keys(SKIPS)].filter((record) => !(record in CASES));
    assert.deepEqual(stray, []);
  });

  for (const [record, row] of Object.entries(ROWS)) {
    if (!(record in CASES)) continue;
    it(`${record} seeds exactly its clearable keys`, () => {
      assert.deepEqual(Object.keys(row.clear).sort(), CASES[record].clearable.map(jsKey).sort());
    });
  }
});

// ---- The rule, per record ----------------------------------------------------------------------------------------

for (const [record, { clearable, non_clearable: nonClearable }] of Object.entries(CASES)) {
  const row = ROWS[record];
  if (row === undefined) continue;
  describe(`${record}: null through ${row.call}`, () => {
    for (const key of nonClearable.map(jsKey)) {
      it(`${key} refuses null`, () => {
        withSheet((ws, wb) => {
          const target = (row.refuse?.[key] ?? row.make)(ws, wb);
          const message = `${label(row, key)} must not be null`;
          assert.throws(() => row.update(target, { [key]: null }), { name: 'TypeError', message });
        });
      });
    }

    for (const key of clearable.map(jsKey)) {
      const spec = row.clear[key];
      if (spec === undefined) continue;
      if ('refused' in spec) {
        it(`${key}: null is refused by every rule type that takes it`, () => {
          withSheet((ws, wb) => {
            const target = (spec.make ?? row.make)(ws, wb);
            const before = plain(row.read(target)?.[key]);
            assert.throws(
              () => row.update(target, { [key]: null }),
              (e) => {
                assert.equal(e.name, 'FormulonError', `expected a FormulonError, got ${e}`);
                assert.equal(e.code, f.StatusCode.InvalidArgument, `code ${e.code}`);
                assert.ok(e.message.includes(spec.refused), e.message);
                return true;
              },
            );
            assert.deepEqual(plain(row.read(target)?.[key]), before, `${key} changed on a refused clear`);
          });
        });
        continue;
      }
      it(`${key}: null clears`, () => {
        withSheet((ws, wb) => {
          const target = (spec.make ?? row.make)(ws, wb);
          const get = spec.get ?? ((r) => r?.[key]);
          const before = plain(get(row.read(target)));
          const value = spec.v === FLIP ? !before : spec.v;
          const want = plain('want' in spec ? spec.want : value);
          const cleared = spec.cleared === BEFORE ? before : plain(spec.cleared ?? null);
          assert.notDeepEqual(want, cleared, `${key}: the seed must differ from the cleared value`);
          row.update(target, spec.patch ? spec.patch(value) : { [key]: value });
          assert.deepEqual(plain(get(row.read(target))), want, `${key} was not stored`);
          row.update(target, spec.clearPatch ?? { [key]: null });
          assert.deepEqual(plain(get(row.read(target))), cleared, `null did not clear ${key}`);
        });
      });
    }
  });
}
