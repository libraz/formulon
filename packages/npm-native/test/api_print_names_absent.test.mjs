// A print name whose body yields no areas on its sheet reads as no print area and no titles, as in Excel.

import assert from 'node:assert/strict';
import test from 'node:test';

import { getModule } from './smoke_support.mjs';

test('print names on another sheet, or titles over three areas, read null and do not throw', async () => {
  const f = await getModule();
  const wb = f.Workbook.createDefault();
  try {
    wb.addSheet('Other');
    wb.setDefinedName({ name: '_xlnm.Print_Area', formula: '=Other!$A$1:$B$2', scope: 0 });
    wb.setDefinedName({ name: '_xlnm.Print_Titles', formula: '=Other!$1:$1', scope: 0 });
    assert.equal(wb.sheet(0).getPrintArea(), null);
    assert.equal(wb.sheet(0).getPrintTitles(), null);
    wb.setDefinedName({ name: '_xlnm.Print_Titles', formula: '=Sheet1!$1:$1,Sheet1!$2:$2,Sheet1!$3:$3', scope: 0 });
    assert.equal(wb.sheet(0).getPrintTitles(), null);
  } finally {
    wb.dispose();
  }
});
