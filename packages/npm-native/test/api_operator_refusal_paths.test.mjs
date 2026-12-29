// An engine refusal of a member published under another name (`op` is `operator`, `date_axis_ref` is
// `dateAxisRange`) names the public path in both the message and the context.

import assert from 'node:assert/strict';
import test from 'node:test';

import { getModule } from './smoke_support.mjs';

async function withSheet(fn) {
  const f = await getModule();
  const wb = f.Workbook.createDefault();
  try {
    return await fn(wb.sheet(0), f);
  } finally {
    wb.dispose();
  }
}

function assertRefused(f, call, message, context) {
  assert.throws(call, (e) => {
    assert.equal(e.name, 'FormulonError', e.message);
    assert.equal(e.code, f.StatusCode.InvalidArgument, e.message);
    assert.equal(e.message, message);
    assert.equal(e.context, context);
    return true;
  });
}

const snapshot = (value) => JSON.stringify(value);
const validation = (f) => ({ type: f.ValidationType.Whole, ranges: 'B1:B3', formula1: '1', formula2: '9' });
const cellIs = (f) => ({
  type: f.CfRuleType.CellIs,
  ranges: 'A1:A3',
  operator: f.ComparisonOperator.Equal,
  formula1: '1',
});
const customFilter = (f, operator) => ({
  range: 'A1:B3',
  columns: [{ columnOffset: 0, kind: f.FilterKind.Custom, conditions: [{ operator, value: '2' }] }],
});

test('Sheet.addValidation names an out-of-range operator validation.operator', async () => {
  await withSheet((ws, f) => {
    assertRefused(
      f,
      () => ws.addValidation({ ...validation(f), operator: 99 }),
      'Sheet.addValidation validation.operator 99 is out of range',
      'validation.operator=99 min=0 max=7',
    );
    assert.equal(ws.listValidations().length, 0);
  });
});

test('Sheet.updateValidation names an out-of-range operator patch.operator', async () => {
  await withSheet((ws, f) => {
    const id = ws.addValidation(validation(f));
    const before = snapshot(ws.listValidations());
    assertRefused(
      f,
      () => ws.updateValidation(id, { operator: 99 }),
      'Sheet.updateValidation patch.operator 99 is out of range',
      'patch.operator=99 min=0 max=7',
    );
    assert.equal(snapshot(ws.listValidations()), before);
  });
});

test('Sheet.addCfRule names an out-of-range operator rule.operator', async () => {
  await withSheet((ws, f) => {
    assertRefused(
      f,
      () => ws.addCfRule({ ...cellIs(f), operator: 99 }),
      'Sheet.addCfRule rule.operator 99 is out of range',
      'rule.operator=99 min=0 max=7',
    );
    assert.equal(ws.listCfRules().length, 0);
  });
});

test('Sheet.updateCfRule names an out-of-range operator patch.operator', async () => {
  await withSheet((ws, f) => {
    const id = ws.addCfRule(cellIs(f));
    const before = snapshot(ws.listCfRules());
    assertRefused(
      f,
      () => ws.updateCfRule(id, { operator: 99 }),
      'Sheet.updateCfRule patch.operator 99 is out of range',
      'patch.operator=99 min=0 max=7',
    );
    assert.equal(snapshot(ws.listCfRules()), before);
  });
});

test('Sheet.setAutoFilter names an out-of-range condition operator', async () => {
  await withSheet((ws, f) => {
    const before = snapshot(ws.getAutoFilter());
    assertRefused(
      f,
      () => ws.setAutoFilter(customFilter(f, 99)),
      'Sheet.setAutoFilter filter.columns[0].conditions[0].operator 99 is out of range',
      'filter.columns[0].conditions[0].operator=99 min=2 max=7',
    );
    assert.equal(snapshot(ws.getAutoFilter()), before);
  });
});

test('Table.setAutoFilter names an out-of-range condition operator', async () => {
  await withSheet((ws, f) => {
    const table = ws.addTable({ range: 'A1:B3', name: 'Sales' });
    const before = snapshot(table.getAutoFilter());
    assertRefused(
      f,
      () => table.setAutoFilter(customFilter(f, 99)),
      'Table.setAutoFilter filter.columns[0].conditions[0].operator 99 is out of range',
      'filter.columns[0].conditions[0].operator=99 min=2 max=7',
    );
    assert.equal(snapshot(table.getAutoFilter()), before);
  });
});

test('Sheet.addSparklineGroup names an empty date axis range spec.dateAxisRange', async () => {
  await withSheet((ws, f) => {
    const sparklines = [{ source: 'Sheet1!A1:D1', location: 'F1' }];
    assertRefused(
      f,
      () => ws.addSparklineGroup({ sparklines, dateAxisRange: '' }),
      'Sheet.addSparklineGroup spec.dateAxisRange must not be empty',
      'spec.dateAxisRange=',
    );
    assert.equal(ws.listSparklineGroups().length, 0);
  });
});
