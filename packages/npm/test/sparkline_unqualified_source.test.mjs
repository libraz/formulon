// A loaded sparkline source or date range stored without a sheet name reads as a range on the group's own sheet,
// as unqualified input text resolves there, and a save writes it back qualified.

import assert from 'node:assert/strict';
import test from 'node:test';

import { getModule } from './smoke_support.mjs';
import { rewritePackage } from './zip_rewrite.mjs';

const PART = 'xl/worksheets/sheet2.xml';

test('an unqualified loaded sparkline source and date range read on the group sheet', async () => {
  const f = await getModule();
  const wb = f.Workbook.createDefault();
  try {
    const ws = wb.addSheet('Data');
    ws.addSparklineGroup({
      dateAxisRange: 'Data!A1:D1',
      sparklines: [{ source: 'Data!A2:D2', location: 'F2' }],
    });
    const before = ws.listSparklineGroups()[0];
    let stripped = 0;
    const bytes = rewritePackage(wb.save(), {
      [PART]: (xml) =>
        xml.replace(/<xm:f>Data!/g, () => {
          stripped += 1;
          return '<xm:f>';
        }),
    });
    assert.equal(stripped, 2);
    const loaded = f.Workbook.load(bytes);
    try {
      const group = loaded.sheet(1).listSparklineGroups()[0];
      assert.deepEqual(group.sparklines[0].source, before.sparklines[0].source);
      assert.deepEqual(group.dateAxisRange, before.dateAxisRange);
      assert.deepEqual(loaded.sheet(1).getSparklineGroup(0).sparklines[0].source, before.sparklines[0].source);
      const again = f.Workbook.load(loaded.save());
      try {
        const back = again.sheet(1).listSparklineGroups()[0];
        assert.deepEqual(back.sparklines[0].source, before.sparklines[0].source);
        assert.deepEqual(back.dateAxisRange, before.dateAxisRange);
      } finally {
        again.dispose();
      }
    } finally {
      loaded.dispose();
    }
  } finally {
    wb.dispose();
  }
});
