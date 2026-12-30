// A loaded sheet can hold protected ranges that share one name: a position addresses that range, and a name the
// first of them.

import assert from 'node:assert/strict';
import test from 'node:test';

import { getModule } from './smoke_support.mjs';
import { rewritePackage } from './zip_rewrite.mjs';

const PART = 'xl/worksheets/sheet1.xml';

const cell = (row, col) => ({ firstRow: row, firstCol: col, lastRow: row, lastCol: col });
const A1 = cell(0, 0);
const C3 = cell(2, 2);
const E5 = cell(4, 4);

/** Runs `fn` on the first sheet of a loaded book holding two ranges named `A`, over A1 and C3. */
async function withDuplicatedName(fn) {
  const f = await getModule();
  const wb = f.Workbook.createDefault();
  let bytes;
  try {
    wb.sheet(0).addProtectedRange({ name: 'A', ranges: 'A1' });
    wb.sheet(0).addProtectedRange({ name: 'B', ranges: 'C3' });
    let renamed = 0;
    bytes = rewritePackage(wb.save(), {
      [PART]: (xml) =>
        xml.replace('name="B"', () => {
          renamed += 1;
          return 'name="A"';
        }),
    });
    assert.equal(renamed, 1);
  } finally {
    wb.dispose();
  }
  const loaded = f.Workbook.load(bytes);
  try {
    const ws = loaded.sheet(0);
    assert.equal(ws.listProtectedRanges().length, 2);
    fn(ws, f);
  } finally {
    loaded.dispose();
  }
}

const rangesOf = (ws) => ws.listProtectedRanges().map((r) => r.ranges);

test('a position reads its own protected range and a name the first one', async () => {
  await withDuplicatedName((ws) => {
    assert.deepEqual(ws.getProtectedRange(1).ranges, [C3]);
    assert.deepEqual(ws.getProtectedRange('A').ranges, [A1]);
  });
});

test('an update by position changes that range and accepts its own shared name', async () => {
  await withDuplicatedName((ws) => {
    ws.updateProtectedRange(1, { ranges: 'E5' });
    assert.deepEqual(rangesOf(ws), [[A1], [E5]]);
    ws.updateProtectedRange(1, { name: 'A' });
    ws.updateProtectedRange(1, { name: 'Z' });
    assert.deepEqual(ws.getProtectedRange('Z').ranges, [E5]);
  });
});

test('a removal by position removes that range', async () => {
  await withDuplicatedName((ws) => {
    ws.removeProtectedRange(1);
    assert.deepEqual(rangesOf(ws), [[A1]]);
  });
});

test('a position past the last protected range is IndexOutOfRange', async () => {
  await withDuplicatedName((ws, f) => {
    const pastEnd = (e) => e.code === f.StatusCode.IndexOutOfRange;
    assert.throws(() => ws.updateProtectedRange(2, { name: 'Z' }), pastEnd);
    assert.throws(() => ws.removeProtectedRange(2), pastEnd);
    assert.equal(ws.listProtectedRanges().length, 2);
  });
});
