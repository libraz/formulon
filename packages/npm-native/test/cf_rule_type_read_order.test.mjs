// `addCfRule` reads `type` before the fields it governs, so a bad `type` is the first refusal.
import test from 'node:test';
import { assert, getModule } from './smoke_support.mjs';

test('Sheet.addCfRule refuses a bad type before a bad formula1', async () => {
  const mod = await getModule();
  const wb = mod.Workbook.createDefault();
  try {
    assert.throws(() => wb.sheet(0).addCfRule({ ranges: 'A1', type: 1.5, formula1: 5 }), {
      name: 'RangeError',
      message: 'Sheet.addCfRule rule.type must be an integer',
    });
  } finally {
    wb.dispose();
  }
});
