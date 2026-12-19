import test from 'node:test';
import { assert, getModule } from './smoke_support.mjs';

test('setIterativeProgress accepts a function and accepts null to clear', async () => {
  const mod = await getModule();
  const wb = mod.Workbook.createDefault();
  // Registration roundtrip; we don't assert the callback fires because
  // a non-iterative recalc never invokes the trampoline. The smoke
  // signal we want is "the addon does not crash on register / clear".
  const cb = () => true;
  wb.setIterativeProgress(cb);
  wb.setIterativeProgress(null);
});

test('setIterativeProgress keeps callbacks isolated per Workbook', async () => {
  const mod = await getModule();
  const first = mod.Workbook.createDefault();
  const second = mod.Workbook.createDefault();
  let firstCalls = 0;
  let secondCalls = 0;

  for (const wb of [first, second]) {
    wb.updateIterative({ enabled: true, maxIterations: 10, maxChange: 0.001 });
    wb.sheet(0).setFormula(0, 0, '=(A1+10)/2');
  }
  first.setIterativeProgress(() => {
    firstCalls += 1;
    return true;
  });
  second.setIterativeProgress(() => {
    secondCalls += 1;
    return true;
  });

  first.recalc();
  assert.ok(firstCalls > 0);
  assert.equal(secondCalls, 0);
});

test('dispose is rejected while this workbook is executing its progress callback', async () => {
  const mod = await getModule();
  const wb = mod.Workbook.createDefault();
  wb.updateIterative({ enabled: true, maxIterations: 10, maxChange: 0.001 });
  wb.sheet(0).setFormula(0, 0, '=(A1+10)/2');
  let calls = 0;
  wb.setIterativeProgress(() => {
    calls += 1;
    assert.throws(() => wb.dispose(), /cannot dispose Workbook during an active method call/);
    return true;
  });
  wb.recalc();
  assert.ok(calls > 0);
  assert.equal(wb.disposed, false);
  wb.dispose();
});

test('an iterative progress callback returning a non-boolean is read by truthiness', async () => {
  const mod = await getModule();
  for (const [returned, expectedSweeps] of [
    ['keep going', 0],
    [0, 1],
    [undefined, 0],
  ]) {
    const wb = mod.Workbook.createDefault();
    try {
      wb.updateIterative({ enabled: true, maxIterations: 100, maxChange: 0.0001 });
      let calls = 0;
      wb.setIterativeProgress(() => {
        calls += 1;
        return returned;
      });
      // Entering the cycle solves it from 0, which takes several sweeps; a
      // Calculate on the converged cycle afterwards would run only one.
      wb.sheet(0).setFormula(0, 0, '=(A1+10)/2');
      // A falsy return aborts after the first sweep; anything else lets
      // the solve run to convergence.
      if (expectedSweeps === 1) {
        assert.equal(calls, 1, `returned=${String(returned)}`);
      } else {
        assert.ok(calls > 1, `returned=${String(returned)}, calls=${calls}`);
      }
    } finally {
      wb.setIterativeProgress(null);
      wb.dispose();
    }
  }
});

test('evaluateCfRange returns an empty list for a CF-less workbook', async () => {
  const mod = await getModule();
  const wb = mod.Workbook.createDefault();
  // The default workbook has no CF rules, so the call should succeed
  // and return an empty cell list.
  const r = wb.sheet(0).evaluateCfRange({ firstRow: 0, firstCol: 0, lastRow: 4, lastCol: 4 });
  assert.ok(Array.isArray(r));
  assert.equal(r.length, 0);
});

test('evaluateCfRange dates timePeriod rules by today, an omitted today is the host date, an Invalid Date is a RangeError', async () => {
  const mod = await getModule();
  const wb = mod.Workbook.createDefault();
  // timePeriod rule (type 15) for "today" (period 0) over A1. The cell
  // holds the serial for 1900-01-01.
  wb.sheet(0).setNumber(0, 0, 1);
  const dxf = wb.ooxml.addDxf({ font: { bold: true } });
  wb.sheet(0).addCfRule({
    ranges: [{ firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 0 }],
    type: 15,
    timePeriod: 0,
    dxfIndex: dxf,
  });
  wb.recalc();

  // An omitted today is the host's date, not the date the cell holds (1900-01-01, which would make the rule match).
  const omitted = wb.sheet(0).evaluateCfRange({ firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 0 });
  assert.equal(omitted.filter((c) => c.matches).length, 0);
  const invalid = { today: new Date(Number.NaN) };
  assert.throws(
    () => wb.sheet(0).evaluateCfRange({ firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 0 }, invalid),
    RangeError,
  );

  // A concrete basis of 1900-01-01 does engage the rule, proving the default is
  // not merely a no-op for this workbook.
  const zeroBasis = wb
    .sheet(0)
    .evaluateCfRange({ firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 0 }, { today: new Date(1900, 0, 1) });
  assert.equal(zeroBasis.length, 1);
});
