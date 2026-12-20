// A text rotation a file stores past the settable range goes back through its own setters.

import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';

import { getModule, isFormulonError } from './smoke_support.mjs';

const repoRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..', '..', '..');
// Excel-saved: B6 holds rotation 200, D10 holds 254, and row 10 carries a 181 row style.
const fixturePath = path.join(repoRoot, 'tests', 'fixtures', 'excel', 'text_rotation_stored.xlsx');

async function withStored(fn) {
  const f = await getModule();
  const wb = f.Workbook.load(new Uint8Array(readFileSync(fixturePath)));
  try {
    return await fn(wb.sheet(0), f, wb);
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

const rotationOf = (wb, ws, a1) => wb.ooxml.getCellXf(ws.ooxml.getCellXfIndex(a1)).alignment.textRotation;

test('the cell xf read goes back through setCellXf', async () => {
  await withStored((ws, _f, wb) => {
    const index = ws.ooxml.getCellXfIndex('B6');
    const read = wb.ooxml.getCellXf(index);
    assert.equal(read.alignment.textRotation, 200);
    wb.ooxml.setCellXf(index, read);
    assert.equal(rotationOf(wb, ws, 'B6'), 200);
  });
});

test('a patch restating the rotation every cell holds changes nothing', async () => {
  await withStored((ws, _f, wb) => {
    const before = ws.ooxml.getCellXfIndex('B6');
    ws.updateCellFormat('B6', { alignment: { textRotation: 200 } });
    assert.equal(ws.ooxml.getCellXfIndex('B6'), before);
    assert.equal(rotationOf(wb, ws, 'B6'), 200);
  });
});

test('a patch over a cell holding another rotation is refused', async () => {
  await withStored((ws, f, wb) => {
    assert.throws(
      () => ws.updateCellFormat('B6:B7', { alignment: { textRotation: 200 } }),
      (e) => isFormulonError(e, f.StatusCode.InvalidArgument),
    );
    assert.equal(rotationOf(wb, ws, 'B6'), 200);
  });
});
