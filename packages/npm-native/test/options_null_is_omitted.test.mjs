// `null` for an options argument, or for an optional key of one or of an input record, is the same as omitting it.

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

test('convertCivilToSerial and convertSerialToCivil take null options as omitted', async () => {
  const f = await getModule();
  const civil = { year: 2020, month: 1, day: 15, hour: 0, minute: 0, second: 0 };
  assert.equal(f.convertCivilToSerial(civil, null), f.convertCivilToSerial(civil));
  assert.deepEqual(f.convertSerialToCivil(43845, null), f.convertSerialToCivil(43845));
});

test('Sheet.evaluateCfRange takes null options as omitted', async () => {
  await withWorkbook((wb) => {
    const ws = wb.sheet(0);
    assert.deepEqual(ws.evaluateCfRange('A1', null), ws.evaluateCfRange('A1'));
  });
});

test('Workbook.addSheet and Workbook.copySheet take null options as omitted', async () => {
  await withWorkbook((wb) => {
    const added = wb.addSheet('Added', null);
    assert.equal(added.index, 1);
    const copy = wb.copySheet(0, null);
    assert.equal(copy.index, 2);
  });
});

test('Workbook.formatReference takes null options as omitted', async () => {
  await withWorkbook((wb) => {
    assert.equal(wb.formatReference('A1:B2', null), wb.formatReference('A1:B2'));
  });
});

test('Sheet.evaluateCfRange takes null today and timePeriodRules as omitted', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    ws.setNumber('A1', 43845);
    ws.addCfRule({ type: f.CfRuleType.TimePeriod, ranges: 'A1', timePeriod: f.DatePeriod.Today });
    const today = { year: 2020, month: 1, day: 15, hour: 0, minute: 0, second: 0 };
    assert.equal(ws.evaluateCfRange('A1', { today, timePeriodRules: null }).length, 1);
    assert.deepEqual(ws.evaluateCfRange('A1', { today: null, timePeriodRules: null }), ws.evaluateCfRange('A1'));
  });
});

test('the date system and formatReference absolute take null as omitted', async () => {
  const civil = { year: 2020, month: 1, day: 15, hour: 0, minute: 0, second: 0 };
  await withWorkbook((wb, f) => {
    assert.equal(f.convertCivilToSerial(civil, { date1904: null }), f.convertCivilToSerial(civil));
    assert.deepEqual(f.convertSerialToCivil(43845, { date1904: null }), f.convertSerialToCivil(43845));
    assert.equal(wb.formatReference('A1:B2', { absolute: null }), wb.formatReference('A1:B2'));
  });
});

/** A pivot over two records of Region, Amount and Date. */
function groupablePivot(wb, f) {
  const cache = wb.addPivotCache();
  for (const name of ['Region', 'Amount', 'Date']) cache.addField(name);
  for (const [region, amount, date] of [
    ['East', 10, new Date(2024, 0, 1)],
    ['West', 30, new Date(2024, 1, 1)],
  ]) {
    const record = cache.addRecord();
    cache.setRecordValue(record, 0, region);
    cache.setRecordValue(record, 1, amount);
    cache.setRecordValue(record, 2, date);
  }
  const pivot = wb.sheet(0).addPivot({ name: 'P', cacheId: cache.cacheId, anchor: 'E1' });
  pivot.setFieldAxis('Region', f.PivotAxis.Row);
  return pivot;
}

test('the pivot group setters take null options as omitted', async () => {
  await withWorkbook((wb, f) => {
    const pivot = groupablePivot(wb, f);
    const periods = f.PivotDatePeriod.Months;
    pivot.setFieldDateGroup(2, { periods });
    const dates = pivot.getFieldDateGroup(2);
    pivot.setFieldDateGroup(2, null);
    const nulls = { start: null, end: null, autoStart: null, autoEnd: null };
    pivot.setFieldDateGroup(2, { periods, calendar: null, intervalDays: null, ...nulls });
    assert.deepEqual(pivot.getFieldDateGroup(2), dates);

    pivot.setFieldNumericGroup(1, { interval: 5 });
    const numbers = pivot.getFieldNumericGroup(1);
    pivot.setFieldNumericGroup(1, null);
    pivot.setFieldNumericGroup(1, { interval: 5, ...nulls });
    assert.deepEqual(pivot.getFieldNumericGroup(1), numbers);
  });
});

test('Pivot.addFieldItem takes a null visible as omitted', async () => {
  await withWorkbook((wb, f) => {
    const pivot = groupablePivot(wb, f);
    pivot.clearFieldItems(0);
    pivot.addFieldItem(0, 'Extra', { visible: null });
    assert.equal(pivot.listFieldItems(0)[0].visible, true);
  });
});

test('Workbook.addHostFunction takes null kind, repeatingCount and mode as omitted', async () => {
  await withWorkbook((wb) => {
    const callback = () => 0;
    wb.addHostFunction({ name: 'HOSTTEST', params: [{ name: 'x' }] }, callback);
    const omitted = wb.getHostFunction('HOSTTEST');
    wb.removeHostFunction('HOSTTEST');
    const input = { name: 'HOSTTEST', params: [{ name: 'x', kind: null }], repeatingCount: null, mode: null };
    wb.addHostFunction(input, callback);
    assert.deepEqual(wb.getHostFunction('HOSTTEST'), omitted);
  });
});

test('Chart.setSource takes a null direction and Chart.updateAxis a null plot as omitted', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    ws.setText(0, 0, 'Product');
    ws.setText(0, 1, 'Amount');
    ws.setNumber(1, 1, 5);
    const range = 'Sheet1!$A$1:$B$2';
    const chart = ws.addChart({ type: f.ChartPlotType.Bar, range });
    chart.setSource({ range });
    const source = chart.getProperties().source;
    chart.setSource({ range, direction: null });
    assert.deepEqual(chart.getProperties().source, source);

    chart.updateAxis({ kind: f.ChartAxisKind.Value, plot: null }, { max: 80 });
    const axis = chart.getProperties().axes.find((a) => a.kind === f.ChartAxisKind.Value);
    assert.equal(axis.max, 80);
  });
});
