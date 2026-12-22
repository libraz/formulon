// The order a reloaded book lists its conditional-format rules and its defined names in.

import assert from 'node:assert/strict';
import test from 'node:test';

import { getModule } from './smoke_support.mjs';

async function withWorkbook(fn) {
  const f = await getModule();
  const wb = f.Workbook.createDefault();
  try {
    return await fn(wb, f);
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

function reloaded(f, bytes, fn) {
  const wb = f.Workbook.load(bytes);
  try {
    return fn(wb);
  } finally {
    wb.dispose();
  }
}

const rects = (ws) => ws.listCfRules().map((r) => r.ranges.map((a) => [a.firstRow, a.firstCol, a.lastRow, a.lastCol]));

test('conditional-format rules list in the order added, and by position after a reload', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    // Distinct formulas, so the load merge of equal rules leaves each rule on its own.
    for (const [i, ranges] of ['B1', 'A2', 'A1:A3', 'A1'].entries()) {
      ws.addCfRule({ type: f.CfRuleType.Expression, ranges, formula1: `${i}=${i}` });
    }
    assert.deepEqual(rects(ws), [[[0, 1, 0, 1]], [[1, 0, 1, 0]], [[0, 0, 2, 0]], [[0, 0, 0, 0]]]);
    // First column, then first row, last column, last row.
    reloaded(f, wb.save(f.WorkbookFormat.Xlsx), (back) => {
      assert.deepEqual(rects(back.sheet(0)), [[[0, 0, 0, 0]], [[0, 0, 2, 0]], [[1, 0, 1, 0]], [[0, 1, 0, 1]]]);
    });
  });
});

test('defined names list in xlsb record order after an xlsb reload', async () => {
  await withWorkbook((wb, f) => {
    wb.addSheet('Sheet2');
    wb.setDefinedName({ name: 'zeta', formula: '=1' });
    wb.setDefinedName({ name: 'beta', formula: '=2', scope: 1 });
    wb.setDefinedName({ name: 'beta', formula: '=3' });
    wb.setDefinedName({ name: 'Alpha', formula: '=4' });
    wb.setDefinedName({ name: 'beta', formula: '=5', scope: 0 });
    // By text under the profile's collation; equal text puts sheet-local names first, by sheet, then the workbook's.
    reloaded(f, wb.save(f.WorkbookFormat.Xlsb), (back) => {
      assert.deepEqual(
        back.listDefinedNames().map((n) => [n.name, n.scope]),
        [
          ['Alpha', null],
          ['beta', 0],
          ['beta', 1],
          ['beta', null],
          ['zeta', null],
        ],
      );
    });
  });
});
