// A conditional format's stdDev and an AutoFilter column's numbers must be finite, and a top 10 amount within
// Excel's entry bounds; the refusal names the field.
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

/** Every `[call, message]` throws an InvalidArgument FormulonError with exactly `message`. */
function refused(f, cases) {
  for (const [call, message] of cases) {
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

test('an above-average rule refuses a non-finite stdDev', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    const rule = (stdDev) => ({ type: f.CfRuleType.AboveAverage, ranges: 'A1:A4', stdDev });
    refused(f, [
      [() => ws.addCfRule(rule(Number.NaN)), 'Sheet.addCfRule rule.stdDev must be finite'],
      [() => ws.addCfRule(rule(Number.POSITIVE_INFINITY)), 'Sheet.addCfRule rule.stdDev must be finite'],
    ]);
    const id = ws.addCfRule(rule(1));
    refused(f, [
      [
        () => ws.updateCfRule(id, { stdDev: Number.NEGATIVE_INFINITY }),
        'Sheet.updateCfRule patch.stdDev must be finite',
      ],
    ]);
  });
});

test('an AutoFilter column refuses a non-finite number', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    const top10 = { columnOffset: 0, kind: f.FilterKind.Top10 };
    const dynamic = { columnOffset: 0, kind: f.FilterKind.Dynamic, dynamicType: f.DynamicFilterType.AboveAverage };
    const cases = [
      [{ ...top10, topValue: Number.NaN }, 'topValue'],
      [{ ...top10, topValue: 10, filterValue: Number.POSITIVE_INFINITY }, 'filterValue'],
      [{ ...dynamic, dynamicValue: Number.NaN }, 'dynamicValue'],
      [{ ...dynamic, dynamicMaxValue: Number.NEGATIVE_INFINITY }, 'dynamicMaxValue'],
    ];
    refused(
      f,
      cases.map(([column, name]) => [
        () => ws.setAutoFilter({ range: 'A1:B3', columns: [column] }),
        `Sheet.setAutoFilter filter.columns[0].${name} must be finite`,
      ]),
    );
    assert.equal(ws.getAutoFilter(), null);
  });
});

test('an AutoFilter top 10 amount is stored truncated and refused outside the entry bounds', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    const top10 = (topValue, percent = false) => ({
      range: 'A1:B3',
      columns: [{ columnOffset: 0, kind: f.FilterKind.Top10, percent, topValue }],
    });
    const items = 'Sheet.setAutoFilter filter.columns[0].topValue must be in 1..500 for this filter type';
    const percent = 'Sheet.setAutoFilter filter.columns[0].topValue must be at least 1 for this filter type';
    refused(f, [
      [() => ws.setAutoFilter(top10(0)), items],
      [() => ws.setAutoFilter(top10(0.5)), items],
      [() => ws.setAutoFilter(top10(501)), items],
      [() => ws.setAutoFilter(top10(0, true)), percent],
    ]);
    assert.equal(ws.getAutoFilter(), null);
    ws.setAutoFilter(top10(2.5));
    assert.equal(ws.getAutoFilter().columns[0].topValue, 2);
    ws.setAutoFilter(top10(12.5, true));
    assert.equal(ws.getAutoFilter().columns[0].topValue, 12);
    ws.setAutoFilter(top10(101, true));
    assert.equal(ws.getAutoFilter().columns[0].topValue, 101);
  });
});
