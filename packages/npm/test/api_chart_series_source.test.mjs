// Chart series sources given as a record { kind, formula, literal }: kind is required, a reference source needs its
// formula and a literal source its points, and a field the kind does not use is not read. addSeries reads null on a
// key its patch does not clear as omitted. FORMULON_NPM_ENTRY selects the staged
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
const seriesCount = (chart) => chart.getProperties().plots[0].series.length;

describe('a series source given as a record', () => {
  it('refuses a reference source whose formula is not a string and leaves the series as it was', () => {
    withChart((chart) => {
      const before = firstSeries(chart);
      assert.throws(
        () => chart.updateSeries(0, before.seriesId, { values: { kind: f.ChartSourceKind.Ref, formula: 42 } }),
        { name: 'TypeError', message: 'Chart.updateSeries patch.values.formula must be a string' },
      );
      assert.deepEqual(firstSeries(chart), before);
    });
  });

  it('refuses a reference source without a formula and leaves the series as it was', () => {
    for (const formula of [undefined, null]) {
      withChart((chart) => {
        const before = firstSeries(chart);
        assert.throws(
          () => chart.updateSeries(0, before.seriesId, { values: { kind: f.ChartSourceKind.Ref, formula } }),
          { name: 'TypeError', message: 'Chart.updateSeries patch.values.formula is required' },
        );
        assert.deepEqual(firstSeries(chart), before);
      });
    }
  });

  it('refuses a literal source without its points and leaves the series as it was', () => {
    for (const literal of [undefined, null]) {
      withChart((chart) => {
        const before = firstSeries(chart);
        assert.throws(
          () => chart.updateSeries(0, before.seriesId, { values: { kind: f.ChartSourceKind.Literal, literal } }),
          { name: 'TypeError', message: 'Chart.updateSeries patch.values.literal is required' },
        );
        assert.deepEqual(firstSeries(chart), before);
      });
    }
  });

  it('refuses a source record without a kind on updateSeries and on addSeries', () => {
    for (const kind of [undefined, null]) {
      withChart((chart) => {
        const before = firstSeries(chart);
        assert.throws(() => chart.updateSeries(0, before.seriesId, { values: { kind, formula: 'Sheet1!$B$2:$B$5' } }), {
          name: 'TypeError',
          message: 'Chart.updateSeries patch.values.kind is required',
        });
        assert.deepEqual(firstSeries(chart), before);
        const count = seriesCount(chart);
        assert.throws(
          () => chart.addSeries(0, { values: 'Sheet1!$B$2:$B$5', name: { kind, formula: 'Sheet1!$B$1' } }),
          {
            name: 'TypeError',
            message: 'Chart.addSeries input.name.kind is required',
          },
        );
        assert.equal(seriesCount(chart), count);
      });
    }
  });

  it('refuses a None values source on updateSeries as InvalidArgument', () => {
    withChart((chart) => {
      const before = firstSeries(chart);
      assert.throws(() => chart.updateSeries(0, before.seriesId, { values: { kind: f.ChartSourceKind.None } }), {
        name: 'FormulonError',
        code: f.StatusCode.InvalidArgument,
        message: 'Chart.updateSeries patch.values must be set for a series (y for a scatter plot)',
      });
      assert.deepEqual(firstSeries(chart), before);
    });
  });

  it('reads a None source as omitted on addSeries, so a read record adds a series', () => {
    withChart((chart) => {
      const count = seriesCount(chart);
      chart.addSeries(0, firstSeries(chart));
      assert.equal(seriesCount(chart), count + 1);
    });
  });

  it('does not read a field the kind does not use', () => {
    withChart((chart) => {
      const { seriesId } = firstSeries(chart);
      chart.updateSeries(0, seriesId, {
        values: { kind: f.ChartSourceKind.Literal, formula: 42, literal: [1, 2] },
        name: { kind: f.ChartSourceKind.Ref, formula: 'Sheet1!$A$1', literal: 'points' },
      });
      const { values, name } = firstSeries(chart);
      assert.equal(values.kind, f.ChartSourceKind.Literal);
      assert.equal(values.formula, '');
      assert.deepEqual([...values.literal], [1, 2]);
      assert.equal(name.kind, f.ChartSourceKind.Ref);
    });
  });
});

describe('addSeries reads null on a key that does not clear as omitted', () => {
  it('adds the series when size or smooth is null', () => {
    withChart((chart) => {
      const count = seriesCount(chart);
      chart.addSeries(0, { values: 'Sheet1!$B$2:$B$5', size: null, smooth: null });
      assert.equal(seriesCount(chart), count + 1);
    });
  });

  it('reports a null values as the missing values', () => {
    withChart((chart) => {
      const count = seriesCount(chart);
      assert.throws(() => chart.addSeries(0, { values: null }), {
        name: 'FormulonError',
        message: 'Chart.addSeries input.values must be set for a series (y for a scatter plot)',
      });
      assert.equal(seriesCount(chart), count);
    });
  });

  it('still refuses a null size on updateSeries, whose patch does not clear it', () => {
    withChart((chart) => {
      const before = firstSeries(chart);
      assert.throws(() => chart.updateSeries(0, before.seriesId, { size: null }), {
        name: 'TypeError',
        message: 'Chart.updateSeries patch.size must not be null',
      });
      assert.deepEqual(firstSeries(chart), before);
    });
  });
});
