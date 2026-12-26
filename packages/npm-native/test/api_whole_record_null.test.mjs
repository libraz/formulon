// A whole-record setter (`Chart.setLegend`, `Sheet.setSheetProtection`) is not a patch: `null` on an optional flag,
// number or list reads as omitted and takes the default, `null` on a required field is `is required`, and an unknown
// key and a wrongly typed value are still refused.
// FORMULON_NPM_ENTRY selects the staged subpath of the WASM package: "." (default) or "./threads".

import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import { it } from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';

const pkgRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const entry = process.env.FORMULON_NPM_ENTRY ?? '.';

async function loadPackage() {
  const pkg = JSON.parse(await readFile(path.join(pkgRoot, 'package.json'), 'utf8'));
  const target = pkg.exports?.[entry]?.import ?? pkg.main;
  if (!target) throw new Error('package.json has neither an "exports" import target nor "main"');
  return import(pathToFileURL(path.resolve(pkgRoot, target)).href);
}

const f = await (await loadPackage()).createFormulon();

const plain = (value) => JSON.parse(JSON.stringify(value));

function withSheet(body) {
  const wb = f.Workbook.createDefault();
  try {
    return body(wb.sheet(0));
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

it('Chart.setLegend reads a null hiddenEntries as omitted and refuses a null or omitted position or overlay', () => {
  withSheet((ws) => {
    for (let r = 0; r < 4; r += 1) ws.setNumber(r, 1, r + 1);
    const id = ws.addChart({ type: f.ChartPlotType.Bar, range: 'Sheet1!$B$1:$B$4' });
    const chart = ws.chart(id);
    chart.setLegend({ position: f.ChartLegendPosition.Top, overlay: true, hiddenEntries: [0] });
    chart.setLegend({ position: f.ChartLegendPosition.Top, overlay: true, hiddenEntries: null });
    const set = plain(chart.getProperties().legend);
    assert.deepEqual(set.hiddenEntries, []);
    const right = f.ChartLegendPosition.Right;
    for (const [legend, key] of [
      [{}, 'position'],
      [{ position: null, overlay: false }, 'position'],
      [{ overlay: false }, 'position'],
      [{ position: right, overlay: null }, 'overlay'],
      [{ position: right }, 'overlay'],
    ]) {
      assert.throws(() => chart.setLegend(legend), {
        name: 'TypeError',
        message: `Chart.setLegend legend.${key} is required`,
      });
    }
    assert.deepEqual(plain(chart.getProperties().legend), set);
    assert.throws(() => chart.setLegend({ overlay: false, hiddenEntries: [0, 'x'] }), {
      name: 'TypeError',
      message: 'Chart.setLegend legend.position is required',
    });
    assert.throws(() => chart.setLegend({ bogus: 1 }), TypeError);
    assert.throws(() => chart.setLegend({ position: 'top' }), TypeError);
  });
});

it('Sheet.setSheetProtection reads a null flag and spinCount as omitted', () => {
  withSheet((ws) => {
    ws.setSheetProtection({});
    const defaults = plain(ws.getSheetProtection());
    ws.setSheetProtection({ allowSort: true, spinCount: 5 });
    ws.setSheetProtection({ allowSort: null, allowAutoFilter: null, spinCount: null });
    assert.deepEqual(plain(ws.getSheetProtection()), defaults);
    assert.throws(() => ws.setSheetProtection({ bogus: 1 }), TypeError);
    assert.throws(() => ws.setSheetProtection({ allowSort: 1 }), TypeError);
  });
});
