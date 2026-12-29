// `setCfRulePriority` of an unknown id names the argument.
import test from 'node:test';
import { assert, getModule } from './smoke_support.mjs';

test('Sheet.setCfRulePriority refuses an unknown id by its argument name', async () => {
  const mod = await getModule();
  const wb = mod.Workbook.createDefault();
  try {
    assert.throws(
      () => wb.sheet(0).setCfRulePriority('DEAD', 1),
      (e) => {
        assert.equal(e.name, 'FormulonError', e.message);
        assert.equal(e.code, mod.StatusCode.NotFound);
        assert.equal(e.message, 'Sheet.setCfRulePriority cfRule names no conditional-format rule');
        assert.equal(e.context, 'cfRule="DEAD"');
        return true;
      },
    );
  } finally {
    wb.dispose();
  }
});
