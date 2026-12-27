// A loaded shared string's phonetic properties read back through the public entry, with or without guide runs.

import assert from 'node:assert/strict';
import test from 'node:test';

import { getModule } from './smoke_support.mjs';
import { rewritePackage } from './zip_rewrite.mjs';

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

// A saved book whose A1 is the shared string `<si>` body `si`.
async function bookWithString(f, si) {
  const wb = f.Workbook.createDefault();
  try {
    wb.sheet(0).setValue('A1', 'x');
    return rewritePackage(wb.save(), {
      'xl/sharedStrings.xml': () => `<sst xmlns="${NS}" count="1" uniqueCount="1"><si>${si}</si></sst>`,
    });
  } finally {
    wb.dispose();
  }
}

test('a shared string without guide runs keeps its stated phonetic properties', async () => {
  const f = await getModule();
  const wb = f.Workbook.load(await bookWithString(f, '<t>東京</t><phoneticPr fontId="1" type="noConversion"/>'));
  try {
    const ws = wb.sheet(0);
    assert.deepEqual(ws.getCellPhoneticRuns('A1'), []);
    const props = ws.getCellPhoneticProperties('A1');
    assert.equal(props.fontIndex, 1);
    assert.equal(props.type, f.PhoneticType.NoConversion);
    assert.equal(props.alignment, f.PhoneticAlignment.Left);
    assert.equal(props.stated, true);
  } finally {
    wb.dispose();
  }
});
