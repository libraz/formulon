// A Top 10 amount read from a file outside the entry bounds passes back to its setter unchanged; a different
// out-of-range amount is still refused.
// FORMULON_NPM_ENTRY selects the staged subpath: "." (default) or "./threads".

import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import test from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';

import { rewritePackage } from './zip_rewrite.mjs';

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

/** `xml` with the `val` of its one `<top10>` element set to `amount` (and `filterVal` when present). */
function setTop10(xml, amount) {
  assert.equal((xml.match(/<top10\b[^>]*>/g) ?? []).length, 1, 'one <top10> element');
  return xml.replace(/<top10\b[^>]*>/, (tag) => {
    const next = tag
      .replace(/\bval="[^"]*"/, `val="${amount}"`)
      .replace(/\bfilterVal="[^"]*"/, `filterVal="${amount}"`);
    assert.notEqual(next, tag, 'the <top10> amount was rewritten');
    return next;
  });
}

/** Saves `build(wb)`'s workbook, rewrites the one `<top10>` of `part` to `amount`, and loads the result. */
function loadRewritten(f, build, part, amount) {
  const source = f.Workbook.createDefault();
  let bytes;
  try {
    build(source);
    bytes = source.save(f.WorkbookFormat.Xlsx);
  } finally {
    source.dispose();
  }
  return f.Workbook.load(rewritePackage(bytes, { [part]: (xml) => setTop10(xml, amount) }));
}

function expectInvalidArgument(f, call) {
  assert.throws(call, (e) => {
    assert.equal(e.name, 'FormulonError', `expected a FormulonError, got ${e?.name}: ${e?.message}`);
    assert.equal(e.code, f.StatusCode.InvalidArgument, `code ${e.code} (${e.message})`);
    return true;
  });
}

const withColumn = (filter, patch) => ({ ...filter, columns: [{ ...filter.columns[0], ...patch }] });

// [stored amount, percent, a different amount the setter still refuses]
const AUTO_FILTER_CASES = [
  [0.3, false, 0.4],
  [0, false, 0.5],
  [-2, false, -3],
  [1000, false, 1001],
  [0.5, true, 0.25],
  [2.5, false, 0.5],
];

for (const [amount, percent, other] of AUTO_FILTER_CASES) {
  test(`a loaded AutoFilter top 10 of ${amount}${percent ? ' percent' : ' items'} passes back unchanged`, async () => {
    const f = await getFormulon();
    const build = (wb) => {
      const ws = wb.sheet(0);
      for (let row = 0; row < 6; row += 1) ws.setNumber(row, 0, row + 1);
      ws.setAutoFilter({
        range: 'A1:A6',
        columns: [{ columnOffset: 0, kind: f.FilterKind.Top10, percent, topValue: 5 }],
      });
    };
    const wb = loadRewritten(f, build, 'xl/worksheets/sheet1.xml', amount);
    try {
      const ws = wb.sheet(0);
      const read = ws.getAutoFilter();
      assert.equal(read.columns[0].topValue, amount);
      assert.equal(read.columns[0].percent, percent);
      ws.setAutoFilter(read);
      assert.deepEqual(ws.getAutoFilter(), read);
      expectInvalidArgument(f, () => ws.setAutoFilter(withColumn(read, { topValue: other })));
      if (amount < 1) {
        expectInvalidArgument(f, () => ws.setAutoFilter(withColumn(read, { percent: !percent })));
        expectInvalidArgument(f, () => ws.setAutoFilter(withColumn(read, { top: !read.columns[0].top })));
      }
      assert.deepEqual(ws.getAutoFilter(), read);
    } finally {
      if (!wb.disposed) wb.dispose();
    }
  });
}

test('a loaded pivot top sum of -1 is taken back while a filter holds it', async () => {
  const f = await getFormulon();
  const build = (wb) => {
    const ws = wb.sheet(0);
    ws.setText('A1', 'Region');
    ws.setText('B1', 'Amount');
    const rows = [
      ['East', 10],
      ['West', 30],
    ];
    rows.forEach(([region, amount], i) => {
      ws.setText(i + 1, 0, region);
      ws.setNumber(i + 1, 1, amount);
    });
    const cache = wb.addPivotCache();
    cache.setWorksheetSource({ range: 'A1:B3', sheet: 'Sheet1' });
    cache.addField('Region');
    cache.addField('Amount');
    for (const [region] of rows) cache.addFieldSharedItem(0, region);
    rows.forEach(([, amount], i) => {
      const record = cache.addRecord();
      cache.setRecordValue(record, 0, i);
      cache.setRecordValue(record, 1, amount);
    });
    const pivot = ws.addPivot({ name: 'Pivot1', cacheId: cache.cacheId, anchor: 'E1' });
    pivot.setFieldAxis('Region', f.PivotAxis.Row);
    pivot.addDataField({ name: 'Sum of Amount', fieldIndex: 'Amount', aggregation: f.PivotAggregation.Sum });
    pivot.addFilter({ fieldIndex: 'Region', kind: f.PivotFilterKind.ValueTopSum, dataFieldIndex: 0, value: 5 });
  };
  const wb = loadRewritten(f, build, 'xl/pivotTables/pivotTable1.xml', -1);
  try {
    const pivot = wb.sheet(0).pivot(0);
    const read = { ...pivot.getFilter(0) };
    assert.equal(read.kind, f.PivotFilterKind.ValueTopSum);
    assert.equal(read.value, -1);
    assert.equal(pivot.addFilter(read), 1);
    assert.deepEqual({ ...pivot.getFilter(1) }, read);
    expectInvalidArgument(f, () => pivot.addFilter({ ...read, value: -2 }));
    assert.equal(pivot.listFilters().length, 2);
    pivot.clearFilters();
    expectInvalidArgument(f, () => pivot.addFilter(read));
    assert.equal(pivot.listFilters().length, 0);
  } finally {
    if (!wb.disposed) wb.dispose();
  }
});
