// A write that takes a colour refuses a non-finite tint, naming the colour by its public path.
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
    return await fn(wb, f);
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

/** A theme colour whose tint is NaN. */
const nanColor = (f) => ({ kind: f.ColorKind.Theme, argb: 0, theme: 4, tint: Number.NaN, indexed: 0 });

/** Every `[call, where]` throws an InvalidArgument FormulonError saying `<where>.tint must be finite`. */
function refused(f, cases) {
  for (const [call, where] of cases) {
    const message = `${where}.tint must be finite`;
    assert.throws(
      call,
      (e) => {
        assert.equal(e.name, 'FormulonError', `expected a FormulonError, got ${e?.name}: ${e?.message}`);
        assert.equal(e.code, f.StatusCode.InvalidArgument, `code ${e.code} (${e.message})`);
        assert.equal(e.message, message);
        return true;
      },
      message,
    );
  }
}

test('style table writes name the colour with the non-finite tint', async () => {
  await withWorkbook((wb, f) => {
    const color = nanColor(f);
    refused(f, [
      [() => wb.ooxml.addFont({ color }), 'WorkbookOoxml.addFont record.color'],
      [() => wb.setDefaultFont({ color }), 'Workbook.setDefaultFont record.color'],
      [() => wb.ooxml.addFill({ foreground: color }), 'WorkbookOoxml.addFill record.foreground'],
      [
        () => wb.ooxml.addFill({ gradient: { stops: [{ position: 0, color }] } }),
        'WorkbookOoxml.addFill record.gradient.stops[0].color',
      ],
      [() => wb.ooxml.addBorder({ left: { color } }), 'WorkbookOoxml.addBorder record.left.color'],
      [() => wb.ooxml.addDxf({ font: { color } }), 'WorkbookOoxml.addDxf input.font.color'],
    ]);
  });
});

test('cell format, tab colour and colour resolution name the colour', async () => {
  await withWorkbook((wb, f) => {
    const color = nanColor(f);
    const ws = wb.sheet(0);
    refused(f, [
      [() => ws.updateCellFormat('B2', { font: { color } }), 'Sheet.updateCellFormat patch.font.color'],
      [
        () => ws.updateCellFormat('B2', { fill: { foreground: color } }),
        'Sheet.updateCellFormat patch.fill.foreground',
      ],
      [
        () => ws.updateCellFormat('B2', { border: { right: { color } } }),
        'Sheet.updateCellFormat patch.border.right.color',
      ],
      [() => ws.setTabColor(color), 'Sheet.setTabColor color'],
      [() => wb.resolveColor(color, 0), 'Workbook.resolveColor spec'],
    ]);
  });
});

test('conditional format writes name the colour', async () => {
  await withWorkbook((wb, f) => {
    const color = nanColor(f);
    const ws = wb.sheet(0);
    const thresholds = [{ type: f.CfValueObjectType.Min }, { type: f.CfValueObjectType.Max }];
    const scale = ws.addCfRule({
      type: f.CfRuleType.ColorScale,
      ranges: 'A1:A4',
      colorScale: { thresholds, colors: ['#FF0000', '#00FF00'] },
    });
    const bar = ws.addCfRule({
      type: f.CfRuleType.DataBar,
      ranges: 'B1:B4',
      dataBar: { min: thresholds[0], max: thresholds[1], fill: '#638EC6' },
    });
    refused(f, [
      [
        () =>
          ws.addCfRule({
            type: f.CfRuleType.Expression,
            ranges: 'C1',
            formula1: 'TRUE',
            format: { font: { color } },
          }),
        'Sheet.addCfRule rule.format.font.color',
      ],
      [
        () =>
          ws.addCfRule({
            type: f.CfRuleType.ColorScale,
            ranges: 'D1:D4',
            colorScale: { thresholds, colors: [color, '#00FF00'] },
          }),
        'Sheet.addCfRule rule.colorScale.colors[0]',
      ],
      [
        () => ws.updateCfRule(scale, { colorScale: { colors: [color, '#00FF00'] } }),
        'Sheet.updateCfRule patch.colorScale.colors[0]',
      ],
      [() => ws.updateCfRule(bar, { dataBar: { fill: color } }), 'Sheet.updateCfRule patch.dataBar.fill'],
    ]);
  });
});

test('sparkline writes name the colour', async () => {
  await withWorkbook((wb, f) => {
    const color = nanColor(f);
    const ws = wb.sheet(0);
    const sparklines = [{ source: 'Sheet1!A1:D1', location: 'F1' }];
    refused(f, [
      [() => ws.addSparklineGroup({ sparklines, colorSeries: color }), 'Sheet.addSparklineGroup spec.colorSeries'],
    ]);
    const id = ws.addSparklineGroup({ sparklines });
    refused(f, [
      [() => ws.updateSparklineGroup(id, { colorHigh: color }), 'Sheet.updateSparklineGroup patch.colorHigh'],
    ]);
  });
});

test('shape writes name the colour', async () => {
  await withWorkbook((wb, f) => {
    const color = nanColor(f);
    const ws = wb.sheet(0);
    const anchor = { kind: f.AnchorKind.TwoCell, fromRow: 1, fromCol: 1, toRow: 5, toCol: 4 };
    refused(f, [
      [() => ws.addShape({ anchor, fill: { color } }), 'Sheet.addShape spec.fill.color.base'],
      [() => ws.addShape({ anchor, line: { color } }), 'Sheet.addShape spec.line.color.base'],
      [() => ws.addShape({ anchor, fontColor: color }), 'Sheet.addShape spec.fontColor.base'],
    ]);
    const shape = ws.addShape({ anchor });
    refused(f, [
      [() => shape.update({ fill: { color } }), 'Shape.update patch.fill.color.base'],
      [() => shape.update({ fontColor: color }), 'Shape.update patch.fontColor.base'],
    ]);
  });
});

test('chart writes name the colour', async () => {
  await withWorkbook((wb, f) => {
    const color = nanColor(f);
    const ws = wb.sheet(0);
    ws.setText(0, 1, 'S1');
    for (let row = 1; row < 4; row += 1) {
      ws.setText(row, 0, `c${row}`);
      ws.setNumber(row, 1, row);
    }
    const chart = ws.addChart({ type: f.ChartPlotType.Bar, range: 'Sheet1!$A$1:$B$4' });
    const fill = { color };
    refused(f, [
      [() => chart.updateSeries(0, 0, { fill }), 'Chart.updateSeries patch.fill.color.base'],
      [() => chart.updateSeries(0, 0, { labels: { fontColor: color } }), 'Chart.updateSeries patch.labels.fontColor'],
      [() => chart.updatePoint(0, 0, 0, { line: { color } }), 'Chart.updatePoint patch.line.color.base'],
      [() => chart.addSeries(0, { values: 'Sheet1!$B$2:$B$4', fill }), 'Chart.addSeries input.fill.color.base'],
      [() => chart.updateDisplay({ chartArea: { fill } }), 'Chart.updateDisplay patch.chartArea.fill.color.base'],
      [
        () => chart.updateDisplay({ plotArea: { line: { color } } }),
        'Chart.updateDisplay patch.plotArea.line.color.base',
      ],
    ]);
  });
});
