// Synchronous host functions through the staged package and shared case table.
// FORMULON_NPM_ENTRY selects the default or threads entry.

import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import test from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';
import v8 from 'node:v8';
import vm from 'node:vm';

const testDir = path.dirname(fileURLToPath(import.meta.url));
const repoRoot = path.resolve(testDir, '..', '..', '..');

async function loadPackage() {
  const pkgRoot = path.resolve(testDir, '..');
  const pkg = JSON.parse(await readFile(path.join(pkgRoot, 'package.json'), 'utf8'));
  const target = pkg.exports?.[process.env.FORMULON_NPM_ENTRY ?? '.']?.import;
  if (!target) throw new Error('package.json "exports" has no import target for the selected entry');
  return import(pathToFileURL(path.resolve(pkgRoot, target)).href);
}

const mod = await loadPackage();
const formulon = await mod.createFormulon();

async function table(name) {
  return JSON.parse(await readFile(path.join(repoRoot, 'tools', 'api', name), 'utf8'));
}

const CASES = await table('host_function_cases.json');
const { CalcMode, ErrorCode, ExcelError, ExcelPicture, HostParamKind, StatusCode, ValidationType, Workbook } = formulon;

function withSheet(body) {
  const wb = Workbook.createDefault();
  try {
    return body(wb.sheet(0), wb);
  } finally {
    wb.dispose();
  }
}

const camel = (key) => key.replace(/_([a-z])/g, (_, letter) => letter.toUpperCase());

function expected(value) {
  if (Array.isArray(value)) return value.map(expected);
  if (value !== null && typeof value === 'object') {
    if ('error' in value) return new ExcelError(ErrorCode[value.error]);
    if ('omitted' in value) return undefined;
    return Object.fromEntries(Object.entries(value).map(([key, item]) => [camel(key), expected(item)]));
  }
  return value;
}

function callbackResult(value) {
  if (value?.utf16) return String.fromCharCode(...value.utf16);
  if (value?.text_repeat) return value.text_repeat[0].repeat(value.text_repeat[1]);
  if (value?.array_shape) {
    const { rows, cols } = value.array_shape;
    return Array(rows).fill(Array(cols).fill(1));
  }
  return expected(value);
}

function tableValue(ws, wb, row, invocations) {
  wb.setCalcMode(CalcMode.AutoNoTable);
  ws.setFormula('D5', `=IF(ISBLANK($Z$1),${row.formula.slice(1)},${row.formula.slice(1)})`);
  ws.setValue('C6', 1);
  ws.addDataTable({ range: 'D6:D6', columnInput: 'Z1' });
  wb.recalc();
  invocations.length = 0;
  wb.recalcDataTables();
  return ws.getValue('D6');
}

function evaluate(ws, wb, row, invocations) {
  switch (row.context) {
    case 'cell': {
      ws.setFormula('D5', row.formula);
      if (!Array.isArray(row.expected)) return ws.getValue('D5');
      if (row.expected.length === 1 && row.expected[0].length === 1) return [[ws.getValue('D5')]];
      const spill = ws.getSpill('D5');
      assert.ok(spill && !spill.blocked, 'the cell has a committed spill');
      assert.deepEqual(spill.range, {
        firstRow: 4,
        firstCol: 3,
        lastRow: 3 + row.expected.length,
        lastCol: 2 + row.expected[0].length,
      });
      return ws.getValues(spill.range);
    }
    case 'adhoc':
      return ws.evaluateFormula('D5', row.formula);
    case 'cf':
      return ws.evaluateCfFormula('D5', 'D5', row.formula);
    case 'dv':
      ws.addValidation({ type: ValidationType.Custom, ranges: 'D5', formula1: row.formula, allowBlank: false });
      return ws.validateValue('D5', 1).valid;
    case 'data_table':
      return tableValue(ws, wb, row, invocations);
    default:
      assert.fail(`unknown evaluation context: ${row.context}`);
  }
}

function assertFailure(run, name) {
  switch (name) {
    case 'TypeError':
      assert.throws(run, TypeError);
      break;
    case 'RangeError':
      assert.throws(run, RangeError);
      break;
    default:
      assert.ok(Object.hasOwn(StatusCode, name), name);
      assert.throws(run, { name: 'FormulonError', code: StatusCode[name] });
  }
}

const calls = CASES.calls.filter((row) => !row.only || row.only.includes('js'));
const registrations = CASES.registrations.filter(({ spec }) => !spec.only || spec.only.includes('js'));
let callsPassed = 0;
let registrationsPassed = 0;

function assertPlainRecords(value) {
  if (Array.isArray(value)) {
    for (const item of value) assertPlainRecords(item);
  } else if (value && typeof value === 'object' && !(value instanceof ExcelError) && !(value instanceof ExcelPicture)) {
    assert.equal(Object.getPrototypeOf(value), Object.prototype);
    assert.equal(Object.isFrozen(value), false);
    for (const field of Object.values(value)) assertPlainRecords(field);
  }
}

for (const row of calls) {
  test(`host function call: ${row.id}`, () => {
    withSheet((ws, wb) => {
      wb.addSheet('Sheet2');
      for (const [cell, value] of Object.entries(row.sheet)) ws.setValue(cell, expected(value));
      const invocations = [];
      const input = {
        name: 'HOSTTEST',
        params: row.params.map((param, index) => ({ name: `arg${index + 1}`, ...param })),
        repeatingCount: row.repeating_count,
        recalcAlways: row.recalc_always,
      };
      const name = wb.addHostFunction(input, (call, ...args) => {
        invocations.push({ args, caller: call.caller });
        return callbackResult(row.result);
      });
      assert.equal(name, input.name);
      const value = evaluate(ws, wb, row, invocations);
      assert.deepEqual(value, expected(row.expected));
      assert.equal(invocations.length, row.calls_expected);
      assert.deepEqual(
        invocations.map(({ args }) => args),
        expected(row.args_expected),
      );
      assert.deepEqual(
        invocations.map(({ caller }) => caller),
        expected(row.caller),
      );
      assertPlainRecords(invocations);
    });
    callsPassed++;
  });
}

function operation(ws, wb, spec) {
  const {
    before: _before,
    during_callback: _during,
    only: _only,
    expected_name: _expected,
    operation: action = 'add',
    params_count: count,
    callback = () => 7,
    ...fields
  } = spec;
  const input = { name: 'HOSTTEST', ...expected(fields) };
  if (count !== undefined) {
    input.params = Array.from({ length: count }, (_, i) => ({ name: `arg${i + 1}` }));
  }
  if (fields.name?.utf16) input.name = String.fromCharCode(...fields.name.utf16);
  if (fields.repeating_count === 'NaN' || fields.repeating_count === 'Infinity') {
    input.repeatingCount = Number(fields.repeating_count);
  }
  switch (action) {
    case 'add':
      return () => wb.addHostFunction(input, callback);
    case 'remove':
      return () => wb.removeHostFunction(input.name);
    case 'clear':
      return () => wb.clearHostFunctions();
    case 'get':
      return () => {
        const record = wb.getHostFunction(input.name);
        return record === null ? null : record.name;
      };
    case 'set_value':
      return () => ws.setValue('A1', 9);
    case 'destroy':
      return () => wb.dispose();
    default:
      assert.fail(`unknown registration operation: ${action}`);
  }
}

for (const row of registrations) {
  test(`host function registration: ${row.id}`, () => {
    withSheet((ws, wb) => {
      wb.addSheet('Sheet2');
      const { spec } = row;
      if (spec.before?.register) {
        assert.equal(
          wb.addHostFunction({ name: spec.before.register }, () => 7),
          spec.before.register,
        );
      }
      if (spec.before?.defined_name) wb.setDefinedName({ name: spec.before.defined_name, formula: '=LAMBDA(19)' });
      const run = operation(ws, wb, spec);
      if (spec.during_callback) {
        let error;
        wb.addHostFunction({ name: 'HOSTTRIGGER' }, () => {
          try {
            run();
          } catch (caught) {
            error = caught;
          }
          return 7;
        });
        ws.setFormula('D5', '=HOSTTRIGGER()');
        assert.equal(ws.getValue('D5'), 7);
        assertFailure(() => {
          if (error) throw error;
        }, row.js_error);
      } else if (row.js_error) {
        assertFailure(run, row.js_error);
      } else {
        const got = run();
        if (Object.hasOwn(spec, 'expected_name')) assert.equal(got, spec.expected_name);
        else if ((spec.operation ?? 'add') === 'add') assert.equal(got, spec.name ?? 'HOSTTEST');
      }
    });
    registrationsPassed++;
  });
}

test('a callback exception gives a cell error and the workbook remains usable', () => {
  withSheet((ws, wb) => {
    wb.addHostFunction({ name: 'HOSTTEST' }, () => {
      throw new Error('callback failed');
    });
    ws.setFormula('D5', '=HOSTTEST()');
    assert.deepEqual(ws.getValue('D5'), new ExcelError(ErrorCode.Value));
    wb.removeHostFunction('HOSTTEST');
    wb.addHostFunction({ name: 'HOSTTEST' }, () => 8);
    assert.equal(ws.getValue('D5'), 8);
  });
});

test('non-finite callback results become numeric errors', () => {
  for (const result of [NaN, Infinity, -Infinity]) {
    withSheet((ws, wb) => {
      wb.addHostFunction({ name: 'HOSTTEST' }, () => result);
      ws.setFormula('D5', '=HOSTTEST()');
      assert.deepEqual(ws.getValue('D5'), new ExcelError(ErrorCode.Num));
    });
  }
});

test('an undefined callback result reads as 0 from a cell and from ad-hoc evaluation', () => {
  withSheet((ws, wb) => {
    wb.addHostFunction({ name: 'HOSTTEST' }, () => undefined);
    ws.setFormula('D5', '=HOSTTEST()');
    assert.equal(ws.getValue('D5'), 0);
    assert.equal(ws.evaluateFormula('E5', '=HOSTTEST()'), 0);
  });
});

test('an undefined element in a callback result array spills as 0', () => {
  withSheet((ws, wb) => {
    wb.addHostFunction({ name: 'HOSTTEST' }, () => [[undefined, 7]]);
    ws.setFormula('D5', '=HOSTTEST()');
    assert.deepEqual(ws.getValues('D5:E5'), [[0, 7]]);
  });
});

test('a Promise returned by a synchronous callback gives a cell error', () => {
  withSheet((ws, wb) => {
    wb.addHostFunction({ name: 'HOSTTEST' }, () => Promise.resolve(7));
    ws.setFormula('D5', '=HOSTTEST()');
    assert.deepEqual(ws.getValue('D5'), new ExcelError(ErrorCode.Value));
  });
});

test('an async callback that throws is refused without an unhandled rejection', async () => {
  const unhandled = [];
  const onUnhandled = (reason) => unhandled.push(reason);
  process.on('unhandledRejection', onUnhandled);
  try {
    withSheet((ws, wb) => {
      wb.addHostFunction({ name: 'HOSTTEST' }, async () => {
        throw new Error('callback failed');
      });
      ws.setFormula('D5', '=HOSTTEST()');
      assert.deepEqual(ws.getValue('D5'), new ExcelError(ErrorCode.Value));
    });
    await new Promise((resolve) => setImmediate(resolve));
    assert.deepEqual(unhandled, []);
  } finally {
    process.off('unhandledRejection', onUnhandled);
  }
});

test('unconvertible callback results give a cell error', () => {
  for (const result of [{}, () => 7, { error: ErrorCode.NA }]) {
    withSheet((ws, wb) => {
      wb.addHostFunction({ name: 'HOSTTEST' }, () => result);
      ws.setFormula('D5', '=HOSTTEST()');
      assert.deepEqual(ws.getValue('D5'), new ExcelError(ErrorCode.Value));
    });
  }
});

test('a callback can read its caller but workbook members reject reentry', () => {
  withSheet((ws, wb) => {
    let caller;
    const errors = [];
    // A raw-backed method, a facade-only method and a getter.
    const reentries = [() => wb.listHostFunctions(), () => wb.listSheets(), () => ws.name];
    wb.addHostFunction({ name: 'HOSTTEST' }, (call) => {
      caller = call.caller;
      for (const [i, reenter] of reentries.entries()) {
        try {
          reenter();
        } catch (caught) {
          errors[i] = caught;
        }
      }
      return 7;
    });
    ws.setFormula('D5', '=HOSTTEST()');
    assert.equal(ws.getValue('D5'), 7);
    assert.deepEqual(caller, { sheetIndex: 0, cell: { row: 4, col: 3 } });
    assert.equal(errors.length, reentries.length);
    for (const error of errors) {
      assertFailure(() => {
        throw error;
      }, 'GraphRecalcReentrant');
      // A method's message carries the facade's `Workbook.<name>` label; a getter's does not.
      assert.ok(
        error.message.endsWith(
          'cannot call a Workbook method from a host function callback (kGraphRecalcReentrant, 4005)',
        ),
        error.message,
      );
    }
  });
});

test('registration rejects an unknown option and wrong-typed input fields', () => {
  withSheet((_ws, wb) => {
    const input = { name: 'HOSTTEST' };
    const callback = () => 7;
    for (const fields of [
      { unknownOption: true },
      { callback: () => 7 },
      { name: 1 },
      { description: 1 },
      { params: 'x' },
      { repeatingCount: '1' },
      { recalcAlways: 1 },
      { params: [{ name: 'arg', optional: 1 }] },
      { params: [{ name: 'arg', kind: 'Value' }] },
    ]) {
      assert.throws(() => wb.addHostFunction({ ...input, ...fields }, callback), TypeError);
    }
    assert.throws(() => wb.addHostFunction(input), TypeError);
    for (const invalid of [null, 1]) assert.throws(() => wb.addHostFunction(input, invalid), TypeError);
    assert.deepEqual(wb.listHostFunctions(), []);
  });
});

test('function metadata reads back and can be registered again with a callback', () => {
  withSheet((ws, wb) => {
    const input = {
      name: 'HOSTTEST',
      description: 'Returns the first array element',
      params: [
        { name: 'values', kind: HostParamKind.Array, optional: false, description: 'Input values' },
        { name: 'source', kind: HostParamKind.Reference, optional: true },
      ],
      repeatingCount: 1,
      recalcAlways: true,
    };
    const want = {
      name: 'HOSTTEST',
      description: 'Returns the first array element',
      params: [
        { name: 'values', kind: HostParamKind.Array, optional: false, description: 'Input values' },
        { name: 'source', kind: HostParamKind.Reference, optional: true, description: null },
      ],
      repeatingCount: 1,
      minArity: 1,
      maxArity: 255,
      recalcAlways: true,
    };
    assert.equal(
      wb.addHostFunction(input, () => 7),
      'HOSTTEST',
    );
    const record = wb.getHostFunction('HOSTTEST');
    assert.deepEqual(record, want);
    assertPlainRecords(record);
    const listed = wb.listHostFunctions();
    assert.deepEqual(listed, [want]);
    assertPlainRecords(listed);
    wb.clearHostFunctions();
    assert.equal(wb.getHostFunction('HOSTTEST'), null);
    assert.equal(
      wb.addHostFunction(record, (_call, values) => values[0][0]),
      'HOSTTEST',
    );
    assert.deepEqual(wb.getHostFunction('HOSTTEST'), want);
    ws.setFormula('D5', '=HOSTTEST(12)');
    assert.equal(ws.getValue('D5'), 12);
  });
});

test('removing and re-adding a function is visible on the next automatic read', () => {
  withSheet((ws, wb) => {
    wb.setCalcMode(CalcMode.Auto);
    wb.addHostFunction({ name: 'HOSTTEST' }, () => 7);
    ws.setFormula('D5', '=HOSTTEST()');
    assert.equal(ws.getValue('D5'), 7);
    wb.removeHostFunction('HOSTTEST');
    assert.deepEqual(ws.getValue('D5'), new ExcelError(ErrorCode.Name));
    wb.addHostFunction({ name: 'HOSTTEST' }, () => 8);
    assert.equal(ws.getValue('D5'), 8);
  });
});

test('a sheet-scoped defined name shadows a host function on that sheet', () => {
  withSheet((ws, wb) => {
    const other = wb.addSheet('Other');
    wb.setDefinedName({ name: 'HOSTTEST', formula: '=LAMBDA(19)', scope: ws });
    wb.addHostFunction({ name: 'HOSTTEST' }, () => 7);
    ws.setFormula('D5', '=HOSTTEST()');
    other.setFormula('D5', '=HOSTTEST()');
    assert.equal(ws.getValue('D5'), 19);
    assert.equal(other.getValue('D5'), 7);
  });
});

test('parallel recalculation completes with the same host calls and values as serial recalculation', () => {
  const run = (recalculate) =>
    withSheet((ws, wb) => {
      wb.setCalcMode(CalcMode.Manual);
      let count = 0;
      wb.addHostFunction(
        { name: 'HOSTTEST', params: [{ name: 'value', kind: HostParamKind.Value }] },
        (_call, value) => {
          count++;
          return value * 2;
        },
      );
      for (let row = 1; row <= 16; row++) {
        ws.setValue(`A${row}`, row);
        ws.setFormula(`B${row}`, `=HOSTTEST(A${row})`);
      }
      recalculate(wb);
      assert.equal(count, 16);
      return ws.getValues('B1:B16');
    });
  const serial = run((wb) => wb.recalc());
  assert.deepEqual(
    serial,
    Array.from({ length: 16 }, (_, i) => [(i + 1) * 2]),
  );
  assert.deepEqual(
    run((wb) => wb.recalcParallel(4)),
    serial,
  );
});

test('a dropped workbook with a registered function is collected without calling the callback again', async () => {
  v8.setFlagsFromString('--expose-gc');
  const gc = vm.runInNewContext('gc');
  const count = 4;
  let invoked = 0;
  let collected = 0;
  const uncaught = [];
  const onUncaught = (err) => uncaught.push(err);
  const registry = new FinalizationRegistry(() => {
    collected += 1;
  });
  process.on('uncaughtException', onUncaught);
  try {
    (() => {
      for (let i = 0; i < count; i += 1) {
        const wb = Workbook.createDefault();
        wb.addHostFunction({ name: 'HOSTTEST' }, () => {
          void wb;
          invoked += 1;
          return 7;
        });
        wb.sheet(0).setFormula('D5', '=HOSTTEST()');
        assert.equal(wb.sheet(0).getValue('D5'), 7);
        registry.register(wb, i);
      }
    })();
    for (let round = 0; round < 100 && collected < count; round += 1) {
      gc();
      await new Promise((resolve) => setImmediate(resolve));
    }
    assert.equal(collected, count, 'every unreachable workbook must be finalized');
    assert.equal(invoked, count, 'finalization must not call the callback');
    assert.deepEqual(uncaught, []);
  } finally {
    process.off('uncaughtException', onUncaught);
  }
});

test.after(() => {
  assert.ok(calls.length > 0 && registrations.length > 0);
  assert.equal(callsPassed, calls.length, 'all admitted call rows passed');
  assert.equal(registrationsPassed, registrations.length, 'all admitted registration rows passed');
});
