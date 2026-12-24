// Records with getters and records without a prototype: a patch or input record is read once per key, in key order,
// and a null-prototype record means what the same literal means.
// FORMULON_NPM_ENTRY selects the staged subpath: "." (default) or "./threads".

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

/** Runs `body(ws, wb)` on a fresh default workbook and disposes it. */
function withSheet(body) {
  const wb = f.Workbook.createDefault();
  try {
    return body(wb.sheet(0), wb);
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

/** A record whose keys are getters returning `values`, logging each read to `reads`. */
function counted(values, reads) {
  const record = {};
  for (const [key, value] of Object.entries(values)) {
    Object.defineProperty(record, key, {
      enumerable: true,
      get() {
        reads.push(key);
        return value;
      },
    });
  }
  return record;
}

/** A pivot over Sheet1!A1:B3 with Region on rows. */
function addPivot(wb) {
  const ws = wb.sheet(0);
  ws.setText(0, 0, 'Region');
  ws.setText(0, 1, 'Amount');
  ws.setText(1, 0, 'East');
  ws.setNumber(1, 1, 10);
  ws.setText(2, 0, 'West');
  ws.setNumber(2, 1, 30);
  const cache = wb.addPivotCache();
  cache.setWorksheetSource({ range: 'A1:B3', sheet: 'Sheet1' });
  cache.addField('Region');
  cache.addField('Amount');
  cache.addFieldSharedItem(0, 'East');
  cache.addFieldSharedItem(0, 'West');
  const pivot = ws.addPivot({ name: 'P1', cacheId: cache.cacheId, anchor: { row: 0, col: 4 } });
  pivot.setFieldAxis('Region', f.PivotAxis.Row);
  return pivot;
}

describe('a record with getters', () => {
  it('is read once per key in key order by a hand-written patch setter', () => {
    withSheet((ws, wb) => {
      const reads = [];
      wb.updateIterative(counted({ enabled: true, maxIterations: 7 }, reads));
      assert.deepEqual(reads, ['enabled', 'maxIterations']);
      assert.deepEqual([wb.getIterative().enabled, wb.getIterative().maxIterations], [true, 7]);

      reads.length = 0;
      ws.updatePageSetup(counted({ scalePct: 150, orientation: 1 }, reads));
      assert.deepEqual(reads, ['scalePct', 'orientation']);
      assert.deepEqual([ws.getPageSetup().scalePct, ws.getPageSetup().orientation], [150, 1]);
    });
  });

  it('is read once per key by a forwarded patch setter', () => {
    withSheet((ws) => {
      const reads = [];
      ws.updateView(counted({ zoomPct: 150 }, reads));
      assert.deepEqual(reads, ['zoomPct']);
      assert.equal(ws.getView().zoomPct, 150);
    });
  });

  it('is read once per key by the pivot item and grand-total setters', () => {
    withSheet((_ws, wb) => {
      const pivot = addPivot(wb);
      const reads = [];
      pivot.updateGrandTotals(counted({ rows: false, columns: true }, reads));
      assert.deepEqual(reads, ['rows', 'columns']);

      reads.length = 0;
      pivot.clearFieldItems(0);
      pivot.addFieldItem(0, counted({ cacheIndex: 1 }, reads), counted({ visible: false }, reads));
      assert.deepEqual(reads, ['cacheIndex', 'visible']);
      const [item] = pivot.listFieldItems(0);
      assert.deepEqual([item.cacheIndex, item.visible], [1, false]);
    });
  });
});

describe('a record without a prototype', () => {
  it('sets what the same literal sets, colour strings included', () => {
    const font = (record) =>
      withSheet((ws) => {
        ws.updateCellFormat('A1', record);
        return ws.getCellFormat('A1').font;
      });
    const bare = Object.assign(Object.create(null), {
      font: Object.assign(Object.create(null), { bold: true, color: '#FF0000' }),
    });
    assert.deepEqual(font(bare), font({ font: { bold: true, color: '#FF0000' } }));
  });
});
