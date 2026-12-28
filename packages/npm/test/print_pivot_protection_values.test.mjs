// Page-setup paper size and date-time pivot item labels through the public API.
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
const { PageOrientation, PivotAggregation, PivotAxis, PivotCellKind } = f;

describe('page setup paper size', () => {
  for (const [profile, afterSetter] of [
    ['mac-365-ja_JP', 9],
    ['mac-365-en_US', 1],
  ]) {
    it(`reads ${afterSetter} after a setter creates the setup under ${profile}, and 1 when unstated`, () => {
      const wb = f.Workbook.createForProfile(profile);
      try {
        const ws = wb.sheet(0);
        ws.updatePageSetup({ orientation: PageOrientation.Landscape });
        assert.equal(ws.getPageSetup().paperSize, afterSetter);
        ws.ooxml.setPageSetupXml('<pageSetup orientation="portrait"/>');
        assert.equal(ws.getPageSetup().paperSizeStated, false);
        assert.equal(ws.getPageSetup().paperSize, 1);
      } finally {
        wb.dispose();
      }
    });
  }
});

describe('pivot date item labels', () => {
  it('read date-time (22) for an item with a time of day and short date (14) for a whole day', () => {
    const withTime = 45366.375;
    const wholeDay = 45367;
    const wb = f.Workbook.createDefault();
    try {
      const ws = wb.sheet(0);
      const shortDate = wb.ooxml.addCellXf({
        fontIndex: 0,
        fillIndex: 0,
        borderIndex: 0,
        numFmtId: 14,
        applyNumberFormat: true,
      });
      ws.setText('A1', 'Date');
      ws.setText('B1', 'Amount');
      [withTime, wholeDay].forEach((date, i) => {
        ws.setNumber(i + 1, 0, date);
        ws.ooxml.setCellXfIndex(i + 1, 0, shortDate);
        ws.setNumber(i + 1, 1, 10);
      });
      const cache = wb.addPivotCache();
      cache.setWorksheetSource({ range: 'A1:B3', sheet: 'Sheet1' });
      for (const name of ['Date', 'Amount']) cache.addField(name);
      cache.refresh();
      const pivot = ws.addPivot({ name: 'Pivot1', cacheId: cache.cacheId, anchor: 'E1' });
      pivot.setFieldAxis('Date', PivotAxis.Row);
      pivot.addDataField({ fieldIndex: 'Amount', aggregation: PivotAggregation.Sum });

      const dateTime = wb.ooxml.getNumberFormat(22);
      const dateOnly = wb.ooxml.getNumberFormat(14);
      assert.notEqual(dateTime, dateOnly);
      // Item labels are text drawn with their code; the items sort ascending, so the timed one comes first.
      const codes = pivot
        .getLayout()
        .cells.filter((c) => c.kind === PivotCellKind.RowLabel && c.numberFormat)
        .map((c) => c.numberFormat);
      assert.deepEqual(codes, [dateTime, dateOnly]);
    } finally {
      wb.dispose();
    }
  });
});
