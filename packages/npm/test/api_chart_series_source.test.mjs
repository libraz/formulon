// Chart series sources in the read-back shape { kind, formula, literal }: the formula is a string on every kind,
// given or not, and a literal source reads its points only. FORMULON_NPM_ENTRY selects the staged
// subpath: "." (default) or "./threads".

import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import { describe, it } from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';

const pkgRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const entry = process.env.FORMULON_NPM_ENTRY ?? '.';

async function loadPackage() {
  const pkg = JSON.parse(await readFile(path.join(pkgRoot, 'package.json'), 'utf8'));
  const target = pkg.exports?.[entry]?.import;
  if (!target) throw new Error(`package.json "exports" has no import target for ${entry}`);
  return import(pathToFileURL(path.resolve(pkgRoot, target)).href);
}

const f = await (await loadPackage()).createFormulon();

/** A bar chart over Sheet1!A1:D5 on a fresh workbook; `body(chart)` runs before the workbook is disposed. */
function withChart(body) {
  const wb = f.Workbook.createDefault();
  try {
    const sheet = wb.sheet(0);
    for (let r = 0; r < 5; r += 1) for (let c = 0; c < 4; c += 1) sheet.setNumber(r, c, r + c + 1);
    return body(sheet.addChart({ type: f.ChartPlotType.Bar, range: 'Sheet1!$A$1:$D$5' }));
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

const firstSeries = (chart) => chart.getProperties().plots[0].series[0];

describe('a series source given in the read-back shape', () => {
  it('refuses a formula that is not a string on every kind and leaves the series as it was', () => {
    for (const kind of [f.ChartSourceKind.Ref, f.ChartSourceKind.Literal]) {
      withChart((chart) => {
        const before = firstSeries(chart);
        assert.throws(
          () => chart.updateSeries(0, before.seriesId, { values: { kind, formula: 42, literal: [1, 2] } }),
          {
            name: 'TypeError',
            message: 'Chart.updateSeries patch.values.formula must be a string',
          },
        );
        assert.deepEqual(firstSeries(chart), before);
      });
    }
  });

  it('refuses a source record without a formula on every kind and leaves the series as it was', () => {
    for (const kind of [f.ChartSourceKind.Ref, f.ChartSourceKind.Literal]) {
      withChart((chart) => {
        const before = firstSeries(chart);
        assert.throws(() => chart.updateSeries(0, before.seriesId, { values: { kind, literal: [1, 2] } }), {
          name: 'TypeError',
          message: 'Chart.updateSeries patch.values.formula must be a string',
        });
        assert.deepEqual(firstSeries(chart), before);
      });
    }
  });

  it('takes a literal source with a string formula as its points alone', () => {
    withChart((chart) => {
      const { seriesId } = firstSeries(chart);
      chart.updateSeries(0, seriesId, {
        values: { kind: f.ChartSourceKind.Literal, formula: 'Sheet1!$A$1:$A$3', literal: [1, 2] },
      });
      const { values } = firstSeries(chart);
      assert.equal(values.kind, f.ChartSourceKind.Literal);
      assert.equal(values.formula, '');
      assert.deepEqual([...values.literal], [1, 2]);
    });
  });
});
