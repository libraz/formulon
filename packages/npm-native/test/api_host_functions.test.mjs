// Host functions through the staged package and shared case table.

import { existsSync, readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import path from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import v8 from 'node:v8';
import vm from 'node:vm';
import { assert, getModule, isFormulonError, pkgRoot } from './smoke_support.mjs';

const repoRoot = path.resolve(pkgRoot, '..', '..');
const readTable = (name) => JSON.parse(readFileSync(path.join(repoRoot, 'tools', 'api', name), 'utf8'));

const formulon = await getModule();
const CASES = readTable('host_function_cases.json');
const {
  CalcMode,
  ErrorCode,
  ExcelError,
  ExcelPicture,
  HostFunctionMode,
  HostParamKind,
  LogLevel,
  StatusCode,
  ValidationType,
  ValueKind,
  Workbook,
} = formulon;

const testDir = path.dirname(fileURLToPath(import.meta.url));
const nativeRoot = process.env.FORMULON_NATIVE_ROOT || path.resolve(testDir, '..', 'dist');
const addonPath =
  process.env.FORMULON_NODE_ADDON ??
  [
    path.resolve(nativeRoot, 'prebuilds', `${process.platform}-${process.arch}`, 'formulon.node'),
    path.resolve(nativeRoot, 'formulon.node'),
  ].find((candidate) => existsSync(candidate));
assert.ok(addonPath, 'native addon not found; set FORMULON_NODE_ADDON or run `make node-native`');
const rawAddon = createRequire(import.meta.url)(addonPath);
rawAddon.__setErrorClass(formulon.FormulonError);

function withRawWorkbook(body) {
  const wb = rawAddon.Workbook.createDefault();
  try {
    return body(wb);
  } finally {
    wb.dispose();
  }
}

async function withAsyncSheet(body) {
  const wb = Workbook.createDefault();
  try {
    await body(wb.sheet(0), wb);
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

const eventLoopTurn = () => new Promise((resolve) => setImmediate(resolve));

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
      assert.throws(run, (error) => isFormulonError(error, StatusCode[name]));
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
    expected_mode: _expectedMode,
    on_cancel: _onCancel,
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
      return () => wb.getHostFunction(input.name);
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
        const registered = expected(spec.before.register);
        const { onCancel: _onCancel, ...registeredInput } = registered;
        registeredInput.name ??= 'HOSTTEST';
        const registeredCallback = registeredInput.mode === HostFunctionMode.Stream ? () => undefined : () => 7;
        assert.equal(wb.addHostFunction(registeredInput, registeredCallback), registeredInput.name);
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
        const action = spec.operation ?? 'add';
        if (Object.hasOwn(spec, 'expected_name')) {
          assert.equal(action === 'get' ? (got?.name ?? null) : got, spec.expected_name);
        } else if (action === 'add') {
          assert.equal(got, spec.name ?? 'HOSTTEST');
        }
        if (Object.hasOwn(spec, 'expected_mode')) {
          const record = action === 'get' ? got : wb.getHostFunction(got ?? spec.name ?? 'HOSTTEST');
          assert.equal(record?.mode ?? null, spec.expected_mode);
        }
      }
    });
    registrationsPassed++;
  });
}

const asyncCases = CASES.async.filter((row) => !row.only || row.only.includes('js'));
let asyncCasesPassed = 0;

function asyncStatusName(status) {
  return status
    .toLowerCase()
    .split('_')
    .map((word) => word[0].toUpperCase() + word.slice(1))
    .join('');
}

function rawHostFunctionSpec(name, mode) {
  return {
    name,
    description: null,
    params: [],
    repeatingCount: 0,
    recalcAlways: false,
    mode,
  };
}

function runExpectedPost(status, action) {
  if (status === 'OK') {
    action();
  } else {
    assertFailure(action, asyncStatusName(status));
  }
}

async function runAsyncCase(row) {
  const wb = Workbook.createDefault();
  const ws = wb.sheet(0);
  const calls = [];
  let cancels = 0;
  let destroyed = false;
  const mode = row.spec.mode === 1 ? HostFunctionMode.Async : HostFunctionMode.Stream;
  try {
    wb.setCalcMode(row.fixture.calc_mode === 'auto' ? CalcMode.Auto : CalcMode.Manual);
    for (const [cell, value] of Object.entries(row.fixture.sheet)) ws.setValue(cell, expected(value));
    wb.addHostFunction(
      {
        name: 'HOSTTEST',
        mode,
        params: row.spec.params.map((param, index) => ({
          name: `arg${index + 1}`,
          kind: param.kind,
          optional: param.optional,
        })),
      },
      (call, ...args) => {
        const invocation = { call, args };
        calls.push(invocation);
        assert.equal(call.caller, null);
        call.setCancelListener(() => {
          cancels += 1;
        });
        if (row.callback?.inline) {
          const value = callbackResult(row.callback.inline.post);
          if (mode === HostFunctionMode.Async) return Promise.resolve(value);
          call.emit(value);
          if (row.callback.inline.final) call.end();
          return undefined;
        }
        if (mode === HostFunctionMode.Async) {
          return new Promise((resolve, reject) => {
            invocation.resolve = resolve;
            invocation.reject = reject;
          });
        }
        return undefined;
      },
    );
    for (const [cell, formula] of Object.entries(row.fixture.formulas)) ws.setFormula(cell, formula);

    for (const [verb, payload] of row.steps.map((step) => Object.entries(step)[0])) {
      switch (verb) {
        case 'set_formula':
          ws.setFormula(payload.cell, payload.formula);
          break;
        case 'set_value':
          ws.setValue(payload.cell, expected(payload.value));
          break;
        case 'clear':
          ws.setBlank(payload.cell);
          break;
        case 'insert_rows': {
          const target = wb.sheet(payload.sheet);
          target.insertRows(payload.at, payload.at + payload.count - 1);
          break;
        }
        case 'recalc':
          wb.recalc();
          break;
        case 'recalc_full':
          wb.recalcFull();
          break;
        case 'read':
          assert.deepEqual(ws.getValue(payload.cell), expected(payload.expect), row.id);
          break;
        case 'cf':
          assert.equal(ws.evaluateCfFormula(payload.cell, payload.cell, '=HOSTTEST(1)'), payload.expect, row.id);
          break;
        case 'post': {
          assert.notEqual(payload.thread, 'other', `${row.id}: a binding row cannot post from another thread`);
          const invocation = calls[payload.token - 1];
          assert.ok(invocation, `${row.id}: token ${payload.token} has an invocation`);
          const value = expected(Object.hasOwn(payload, 'value') ? payload.value : payload.array);
          if (mode === HostFunctionMode.Async) {
            if (!payload.final) {
              assertFailure(() => invocation.call.emit(value), 'PreconditionFailed');
            } else if (payload.status === 'OK') {
              invocation.resolve(value);
            } else {
              assert.fail(`${row.id}: async settlement has no synchronous status result`);
            }
          } else {
            runExpectedPost(payload.status, () => {
              invocation.call.emit(value);
              if (payload.final) invocation.call.end();
            });
          }
          break;
        }
        case 'end': {
          assert.notEqual(payload.thread, 'other', `${row.id}: a binding row cannot end from another thread`);
          const invocation = calls[payload.token - 1];
          assert.ok(invocation, `${row.id}: token ${payload.token} has an invocation`);
          runExpectedPost(payload.status, () => invocation.call.end());
          break;
        }
        case 'remove':
          wb.removeHostFunction('HOSTTEST');
          break;
        case 'expect':
          if (payload.invocations !== undefined) assert.equal(calls.length, payload.invocations, row.id);
          if (payload.cancels !== undefined) assert.equal(cancels, payload.cancels, row.id);
          if (payload.pending !== undefined) assert.equal(wb.hasPendingHostCalls(), payload.pending, row.id);
          break;
        case 'destroy':
          wb.dispose();
          destroyed = true;
          break;
        default:
          assert.fail(`${row.id}: unknown step ${verb}`);
      }
      await eventLoopTurn();
    }

    assert.equal(calls.length, row.invocations, row.id);
    assert.equal(cancels, row.cancels, row.id);
  } finally {
    if (!destroyed && !wb.disposed) wb.dispose();
  }
}

for (const row of asyncCases) {
  test(`host function async case: ${row.id}`, async () => {
    await runAsyncCase(row);
    asyncCasesPassed += 1;
  });
}

test('mode default', () => {
  withSheet((_ws, wb) => {
    assert.equal(
      wb.addHostFunction({ name: 'HOSTTEST' }, () => 7),
      'HOSTTEST',
    );
    assert.equal(wb.getHostFunction('HOSTTEST').mode, HostFunctionMode.Sync);
  });
});

test('raw post carrier', () => {
  withRawWorkbook((wb) => {
    wb.setCalcMode(CalcMode.Manual);
    let token;
    wb.addHostFunction(rawHostFunctionSpec('RAWSTREAM', HostFunctionMode.Stream), {
      invoke(call) {
        token = call.createToken();
        return undefined;
      },
      cancel() {},
    });
    wb.setFormula(0, 3, 3, '=RAWSTREAM()');
    wb.recalc();
    assert.equal(wb.hasPendingHostCalls(), true);
    assert.throws(
      () => wb.postHostResult(token, null, false),
      (error) => error instanceof TypeError && /^Workbook\.postHostResult value .+$/.test(error.message),
    );
    wb.postHostResult(token, { kind: ValueKind.Blank }, false);
    wb.recalc();
    assert.equal(formulon.toNative(wb.getValue(0, 3, 3)), 0);
    wb.postHostResult(token, null, true);
    wb.recalc();
    assert.equal(formulon.toNative(wb.getValue(0, 3, 3)), 0);
    assertFailure(() => wb.postHostResult(token, { kind: ValueKind.Blank }, false), 'NotFound');
  });
});

test('raw reentry before validation', () => {
  withRawWorkbook((wb) => {
    let caught;
    wb.addHostFunction(rawHostFunctionSpec('RAWREENTRY', HostFunctionMode.Sync), {
      invoke() {
        try {
          wb.getValue(-1, 0, 0);
        } catch (error) {
          caught = error;
        }
        return { kind: 1, number: 7 };
      },
      cancel: null,
    });
    wb.setFormula(0, 3, 3, '=RAWREENTRY()');
    wb.recalc();
    assert.ok(isFormulonError(caught, StatusCode.GraphRecalcReentrant));
    assert.deepEqual(wb.getValue(0, 3, 3), { kind: 1, number: 7 });
  });
});

test('ListenerCoalesces', async () => {
  await withAsyncSheet(async (ws, wb) => {
    wb.setCalcMode(CalcMode.Manual);
    let call;
    wb.addHostFunction({ name: 'HOSTTEST', mode: HostFunctionMode.Stream }, (hostCall) => {
      call = hostCall;
      return undefined;
    });
    ws.setFormula('D5', '=HOSTTEST()');
    wb.recalc();
    let notifications = 0;
    wb.setHostResultListener(() => {
      notifications += 1;
    });
    call.emit(1);
    call.emit(2);
    assert.equal(notifications, 0);
    await Promise.resolve();
    assert.equal(notifications, 1);
  });
});

test('DisposeStopsNotifications', async () => {
  await withAsyncSheet(async (ws, wb) => {
    wb.setCalcMode(CalcMode.Manual);
    let call;
    wb.addHostFunction({ name: 'HOSTTEST', mode: HostFunctionMode.Stream }, (hostCall) => {
      call = hostCall;
      return undefined;
    });
    ws.setFormula('D5', '=HOSTTEST()');
    wb.recalc();
    let notifications = 0;
    wb.setHostResultListener(() => {
      notifications += 1;
    });
    call.emit(1);
    wb.dispose();
    await eventLoopTurn();
    assert.equal(notifications, 0);
  });
});

test('ListenerMayRecalc', async () => {
  await withAsyncSheet(async (ws, wb) => {
    wb.setCalcMode(CalcMode.Manual);
    let call;
    wb.addHostFunction({ name: 'HOSTTEST', mode: HostFunctionMode.Stream }, (hostCall) => {
      call = hostCall;
      return undefined;
    });
    ws.setFormula('D5', '=HOSTTEST()');
    wb.recalc();
    const observed = [];
    wb.setHostResultListener(() => {
      wb.recalc();
      observed.push(ws.getValue('D5'));
      call.emit(43);
      wb.dispose();
    });
    call.emit(42);
    await eventLoopTurn();
    assert.deepEqual(observed, [42]);
    assert.equal(wb.disposed, true);
  });
});

test('async thenable', async () => {
  await withAsyncSheet(async (ws, wb) => {
    const unhandled = [];
    const onUnhandled = (reason) => unhandled.push(reason);
    process.on('unhandledRejection', onUnhandled);
    try {
      wb.addHostFunction({ name: 'RESOLVED', mode: HostFunctionMode.Async }, () => ({
        // biome-ignore lint/suspicious/noThenProperty: a thenable that is not a Promise is the case under test
        then(resolve) {
          resolve(12);
        },
      }));
      wb.addHostFunction({ name: 'REJECTED', mode: HostFunctionMode.Async }, () =>
        Promise.reject(new Error('callback failed')),
      );
      wb.addHostFunction({ name: 'IMMEDIATE', mode: HostFunctionMode.Async }, () => 14);
      ws.setFormula('D5', '=RESOLVED()');
      ws.setFormula('D6', '=REJECTED()');
      ws.setFormula('D7', '=IMMEDIATE()');
      assert.deepEqual(ws.getValue('D5'), new ExcelError(ErrorCode.Busy));
      assert.deepEqual(ws.getValue('D6'), new ExcelError(ErrorCode.Busy));
      assert.equal(ws.getValue('D7'), 14);
      await eventLoopTurn();
      assert.equal(ws.getValue('D5'), 12);
      assert.deepEqual(ws.getValue('D6'), new ExcelError(ErrorCode.Value));
      assert.deepEqual(unhandled, []);
    } finally {
      process.off('unhandledRejection', onUnhandled);
    }
  });
});

test('end without value', async () => {
  await withAsyncSheet(async (ws, wb) => {
    let modeError;
    wb.addHostFunction({ name: 'ENDWITHVALUE', mode: HostFunctionMode.Stream }, (call) => {
      call.emit(42);
      call.end();
      return undefined;
    });
    wb.addHostFunction({ name: 'ENDONLY', mode: HostFunctionMode.Stream }, (call) => {
      call.end();
      return undefined;
    });
    wb.addHostFunction({ name: 'SYNC', mode: HostFunctionMode.Sync }, (call) => {
      try {
        call.emit(1);
      } catch (error) {
        modeError = error;
      }
      return 7;
    });
    ws.setFormula('D5', '=ENDWITHVALUE()');
    ws.setFormula('D6', '=ENDONLY()');
    ws.setFormula('D7', '=SYNC()');
    assert.deepEqual(ws.getValue('D5'), new ExcelError(ErrorCode.Busy));
    await eventLoopTurn();
    assert.equal(ws.getValue('D5'), 42);
    assert.deepEqual(ws.getValue('D6'), new ExcelError(ErrorCode.Busy));
    await eventLoopTurn();
    assert.deepEqual(ws.getValue('D6'), new ExcelError(ErrorCode.Busy));
    assert.equal(wb.hasPendingHostCalls(), false);
    assert.equal(ws.getValue('D7'), 7);
    assert.ok(isFormulonError(modeError, StatusCode.PreconditionFailed));
    let cellNumber = 8;
    for (const mode of [HostFunctionMode.Sync, HostFunctionMode.Async]) {
      for (const method of ['emit', 'end']) {
        let caught;
        const name = `WRONGMODE${cellNumber}`;
        wb.addHostFunction({ name, mode }, (call) => {
          try {
            if (method === 'emit') call.emit(1);
            else call.end();
          } catch (error) {
            caught = error;
          }
          return 8;
        });
        const cell = `D${cellNumber}`;
        ws.setFormula(cell, `=${name}()`);
        assert.equal(ws.getValue(cell), 8);
        assert.ok(isFormulonError(caught, StatusCode.PreconditionFailed));
        cellNumber += 1;
      }
    }
  });
});

test('cancel listener replacement / late registration', async () => {
  await withAsyncSheet(async (ws, wb) => {
    wb.setCalcMode(CalcMode.Manual);
    let call;
    let first = 0;
    let replacement = 0;
    wb.addHostFunction({ name: 'HOSTTEST', mode: HostFunctionMode.Stream }, (hostCall) => {
      call = hostCall;
      call.setCancelListener(() => {
        first += 1;
      });
      return undefined;
    });
    ws.setFormula('D5', '=HOSTTEST()');
    wb.recalc();
    wb.removeHostFunction('HOSTTEST');
    assert.doesNotThrow(() => call.emit(42));
    call.setCancelListener(() => {
      replacement += 1;
    });
    await eventLoopTurn();
    assert.equal(first, 0);
    assert.equal(replacement, 1);
    call.setCancelListener(() => {
      first += 1;
    });
    await eventLoopTurn();
    assert.equal(first, 0);
    assert.equal(replacement, 1);
  });

  await withAsyncSheet(async (ws, wb) => {
    wb.setCalcMode(CalcMode.Manual);
    let call;
    let delivered = 0;
    wb.addHostFunction({ name: 'HOSTTEST', mode: HostFunctionMode.Stream }, (hostCall) => {
      call = hostCall;
      return undefined;
    });
    ws.setFormula('D5', '=HOSTTEST()');
    wb.recalc();
    wb.removeHostFunction('HOSTTEST');
    call.setCancelListener(() => {
      delivered += 1;
    });
    await eventLoopTurn();
    assert.equal(delivered, 1);
  });

  await withAsyncSheet(async (ws, wb) => {
    wb.setCalcMode(CalcMode.Manual);
    let call;
    let delivered = 0;
    wb.addHostFunction({ name: 'HOSTTEST', mode: HostFunctionMode.Stream }, (hostCall) => {
      call = hostCall;
      hostCall.setCancelListener(() => {
        delivered += 1;
      });
      return undefined;
    });
    ws.setFormula('D5', '=HOSTTEST()');
    wb.recalc();
    wb.removeHostFunction('HOSTTEST');
    call.setCancelListener(null);
    await eventLoopTurn();
    assert.equal(delivered, 0);
    call.setCancelListener(() => {
      delivered += 1;
    });
    await eventLoopTurn();
    assert.equal(delivered, 1);
  });

  await withAsyncSheet(async (ws, wb) => {
    let immediateCancel = 0;
    let syncError;
    wb.addHostFunction({ name: 'IMMEDIATE', mode: HostFunctionMode.Async }, (call) => {
      call.setCancelListener(() => {
        immediateCancel += 1;
      });
      return 9;
    });
    wb.addHostFunction({ name: 'SYNC', mode: HostFunctionMode.Sync }, (call) => {
      try {
        call.setCancelListener(5);
      } catch (error) {
        syncError = error;
      }
      return 8;
    });
    ws.setFormula('D5', '=IMMEDIATE()');
    ws.setFormula('D6', '=SYNC()');
    assert.equal(ws.getValue('D5'), 9);
    assert.equal(ws.getValue('D6'), 8);
    assert.ok(isFormulonError(syncError, StatusCode.PreconditionFailed));
    wb.removeHostFunction('IMMEDIATE');
    await eventLoopTurn();
    assert.equal(immediateCancel, 0);
  });
});

test('invalid emit and settlement', async () => {
  await withAsyncSheet(async (ws, wb) => {
    wb.setCalcMode(CalcMode.Manual);
    let call;
    wb.addHostFunction({ name: 'HOSTTEST', mode: HostFunctionMode.Stream }, (hostCall) => {
      call = hostCall;
      return undefined;
    });
    ws.setFormula('D5', '=HOSTTEST()');
    wb.recalc();
    assert.deepEqual(ws.getValue('D5'), new ExcelError(ErrorCode.Busy));
    assert.throws(() => call.emit([[1], [1, 2]]), TypeError);
    assert.equal(wb.hasPendingHostCalls(), true);
    assertFailure(() => call.emit(String.fromCharCode(0xd800)), 'BindingUtf8EncodingError');
    assert.equal(wb.hasPendingHostCalls(), true);
    call.emit(42);
    call.end();
    wb.recalc();
    assert.equal(ws.getValue('D5'), 42);
    assert.throws(() => call.emit([[1], [1, 2]]), TypeError);
  });

  await withAsyncSheet(async (ws, wb) => {
    wb.addHostFunction({ name: 'HOSTTEST', mode: HostFunctionMode.Async }, () => Promise.resolve([[1], [1, 2]]));
    ws.setFormula('D5', '=HOSTTEST()');
    assert.deepEqual(ws.getValue('D5'), new ExcelError(ErrorCode.Busy));
    await eventLoopTurn();
    assert.deepEqual(ws.getValue('D5'), new ExcelError(ErrorCode.Value));
  });
});

test('raw createToken lifetime', () => {
  withRawWorkbook((wb) => {
    let token;
    let createToken;
    wb.addHostFunction(rawHostFunctionSpec('RAWTOKEN', HostFunctionMode.Async), {
      invoke(call) {
        createToken = call.createToken;
        token = call.createToken();
        return undefined;
      },
      cancel() {},
    });
    wb.setFormula(0, 3, 3, '=RAWTOKEN()');
    wb.recalc();
    assert.equal(wb.hasPendingHostCalls(), true);
    assert.ok(
      isFormulonError(
        (() => {
          try {
            createToken();
          } catch (error) {
            return error;
          }
          return null;
        })(),
        StatusCode.PreconditionFailed,
      ),
    );
    assert.ok(
      isFormulonError(
        (() => {
          try {
            wb.postHostResult(0, { kind: 1, number: 1 }, true);
          } catch (error) {
            return error;
          }
          return null;
        })(),
        StatusCode.NotFound,
      ),
    );
    assert.throws(() => wb.postHostResult(0.5, { kind: 1, number: 1 }, true), RangeError);
    assertFailure(() => wb.postHostResult(-1, { kind: 1, number: 1 }, true), 'InvalidArgument');
    assert.equal(typeof token, 'number');
  });
});

test('result listener read at microtask time', async () => {
  await withAsyncSheet(async (ws, wb) => {
    const logs = [];
    const unhandled = [];
    const onUnhandled = (reason) => unhandled.push(reason);
    formulon.setLogSink((entry) => logs.push(entry));
    formulon.setLogMinLevel(LogLevel.Warn);
    process.on('unhandledRejection', onUnhandled);
    try {
      wb.setCalcMode(CalcMode.Manual);
      let call;
      wb.addHostFunction({ name: 'HOSTTEST', mode: HostFunctionMode.Stream }, (hostCall) => {
        call = hostCall;
        return undefined;
      });
      ws.setFormula('D5', '=HOSTTEST()');
      wb.recalc();
      let original = 0;
      let replacement = 0;
      wb.setHostResultListener(() => {
        original += 1;
      });
      call.emit(1);
      wb.setHostResultListener(() => {
        replacement += 1;
      });
      await Promise.resolve();
      assert.equal(original, 0);
      assert.equal(replacement, 1);

      wb.setHostResultListener(() => {
        throw new Error('listener failed');
      });
      call.emit(2);
      await eventLoopTurn();
      assert.ok(
        logs.some(
          (entry) => entry.event === 'binding.host_result_listener.failed' && !Object.hasOwn(entry, 'function'),
        ),
      );
      assert.deepEqual(unhandled, []);
    } finally {
      process.off('unhandledRejection', onUnhandled);
      formulon.setLogSink(null);
      formulon.setLogMinLevel(LogLevel.Off);
    }
  });
});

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
      mode: HostFunctionMode.Sync,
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
      // Manual entry calls each formula once; the recalc after the inputs change calls each again.
      for (let row = 1; row <= 16; row++) ws.setFormula(`B${row}`, `=HOSTTEST(A${row})`);
      assert.equal(count, 16);
      for (let row = 1; row <= 16; row++) ws.setValue(`A${row}`, row);
      count = 0;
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
  assert.ok(asyncCases.length > 0);
  assert.equal(asyncCasesPassed, asyncCases.length, 'all admitted async rows passed');
});

async function withHostLogs(body) {
  const logs = [];
  const unhandled = [];
  const onUnhandled = (reason) => unhandled.push(reason);
  formulon.setLogSink((record) => logs.push(record));
  formulon.setLogMinLevel(LogLevel.Warn);
  process.on('unhandledRejection', onUnhandled);
  const wb = Workbook.createDefault();
  try {
    wb.setCalcMode(CalcMode.Manual);
    await body(wb.sheet(0), wb, logs);
    await eventLoopTurn();
    assert.deepEqual(unhandled, []);
  } finally {
    process.off('unhandledRejection', onUnhandled);
    if (!wb.disposed) wb.dispose();
    formulon.setLogMinLevel(LogLevel.Off);
    formulon.setLogSink(null);
  }
}

// Engine records can reach the sink after the call that produced them.
async function logEntry(logs, predicate) {
  const deadline = Date.now() + 1000;
  for (;;) {
    const found = logs.find(predicate);
    if (found !== undefined || Date.now() >= deadline) return found;
    await new Promise((resolve) => setTimeout(resolve, 5));
  }
}

test('async failure diagnostics carry the bare rejection message and the conversion error', async () => {
  await withHostLogs(async (ws, wb, logs) => {
    wb.addHostFunction({ name: 'REJECTS', mode: HostFunctionMode.Async }, () =>
      Promise.reject(new Error('lookup failed')),
    );
    wb.addHostFunction({ name: 'RAGGED', mode: HostFunctionMode.Async }, () => Promise.resolve([[1], [1, 2]]));
    ws.setFormula('D5', '=REJECTS()');
    ws.setFormula('D6', '=RAGGED()');
    wb.recalc();
    await eventLoopTurn();
    wb.recalc();
    assert.deepEqual(ws.getValue('D5'), new ExcelError(ErrorCode.Value));
    assert.deepEqual(ws.getValue('D6'), new ExcelError(ErrorCode.Value));
    const failure = (name) => logEntry(logs, (r) => r.event === 'eval.host_function.failed' && r.function === name);
    assert.equal((await failure('REJECTS'))?.message, 'lookup failed');
    assert.equal((await failure('RAGGED'))?.message, 'host function callback result must be a rectangular array');
  });
});

test('each throwing cancel listener is logged and does not skip the other deliveries', async () => {
  await withHostLogs(async (ws, wb, logs) => {
    const delivered = [];
    wb.addHostFunction(
      { name: 'HOSTTEST', mode: HostFunctionMode.Stream, params: [{ name: 'cell' }] },
      (call, cell) => {
        call.setCancelListener(() => {
          delivered.push(cell);
          throw new Error(`cancel ${cell} failed`);
        });
        return undefined;
      },
    );
    ws.setFormula('D5', '=HOSTTEST("D5")');
    ws.setFormula('D6', '=HOSTTEST("D6")');
    wb.recalc();
    wb.removeHostFunction('HOSTTEST');
    await eventLoopTurn();
    assert.deepEqual(delivered.sort(), ['D5', 'D6']);
    const entries = logs.filter((r) => r.event === 'binding.host_function.cancel_listener_failed');
    assert.deepEqual(entries.map((r) => [r.function, r.message]).sort(), [
      ['HOSTTEST', 'cancel D5 failed'],
      ['HOSTTEST', 'cancel D6 failed'],
    ]);
  });
});

test('a settlement after dispose, removal or cancellation is a no-op', async () => {
  for (const ending of ['dispose', 'remove', 'cancel']) {
    await withHostLogs(async (ws, wb, logs) => {
      const resolvers = [];
      wb.addHostFunction(
        { name: 'HOSTTEST', mode: HostFunctionMode.Async },
        () =>
          new Promise((resolve) => {
            resolvers.push(resolve);
          }),
      );
      ws.setFormula('D5', '=HOSTTEST()');
      wb.recalc();
      assert.equal(wb.hasPendingHostCalls(), true, ending);
      if (ending === 'dispose') {
        wb.dispose();
      } else {
        if (ending === 'remove') {
          wb.removeHostFunction('HOSTTEST');
        } else {
          ws.setBlank('D5');
          wb.recalc();
        }
        assert.equal(wb.hasPendingHostCalls(), false, ending);
      }
      resolvers[0](42);
      await eventLoopTurn();
      assert.deepEqual(
        logs.filter((r) => r.event === 'binding.host_function.settlement_failed'),
        [],
        ending,
      );
    });
  }
});

test('switching the date system re-invokes a pending STREAM call and converts by the new call date system', async () => {
  await withHostLogs(async (ws, wb) => {
    const day = new Date(2000, 0, 1);
    const dayUtc = Date.UTC(day.getFullYear(), day.getMonth(), day.getDate());
    const serial1900 = (dayUtc - Date.UTC(1899, 11, 30)) / 86400000;
    const serial1904 = (dayUtc - Date.UTC(1904, 0, 1)) / 86400000;
    assert.equal(serial1900 - serial1904, 1462);

    wb.setDate1904(false);
    const calls = [];
    const cancels = [];
    wb.addHostFunction({ name: 'HOSTTEST', mode: HostFunctionMode.Stream }, (call) => {
      const index = calls.length;
      calls.push(call);
      cancels.push(0);
      call.setCancelListener(() => {
        cancels[index] += 1;
      });
      return undefined;
    });
    ws.setFormula('D5', '=HOSTTEST()');
    wb.recalc();
    assert.equal(calls.length, 1);
    assert.deepEqual(ws.getValue('D5'), new ExcelError(ErrorCode.Busy));

    // The date system is part of the call key: the next recalc invokes again and cancels the old call.
    wb.setDate1904(true);
    wb.recalc();
    await eventLoopTurn();
    assert.equal(calls.length, 2);
    assert.deepEqual(cancels, [1, 0]);

    calls[0].emit(day);
    calls[1].emit(day);
    wb.recalc();
    assert.equal(ws.getValue('D5'), serial1904);
  });
});

test('a refused failure message is posted again with the default diagnostic', async () => {
  await withHostLogs(async (ws, wb, logs) => {
    wb.addHostFunction({ name: 'HOSTTEST', mode: HostFunctionMode.Async }, () =>
      Promise.reject(new Error(String.fromCharCode(0xd800))),
    );
    ws.setFormula('D5', '=HOSTTEST()');
    wb.recalc();
    await eventLoopTurn();
    assert.equal(wb.hasPendingHostCalls(), false);
    wb.recalc();
    assert.deepEqual(ws.getValue('D5'), new ExcelError(ErrorCode.Value));
    const refusal = logs.find((r) => r.event === 'binding.host_function.settlement_failed');
    assert.equal(refusal?.function, 'HOSTTEST');
  });
});

test('an undefined emitted value reads as 0, as an undefined callback result does', async () => {
  await withHostLogs(async (ws, wb) => {
    wb.addHostFunction({ name: 'HOSTTEST', mode: HostFunctionMode.Stream }, (call) => {
      call.emit(undefined);
      call.end();
      return undefined;
    });
    ws.setFormula('D5', '=HOSTTEST()');
    wb.recalc();
    wb.recalc();
    assert.equal(ws.getValue('D5'), 0);
  });
});

test('a STREAM callback that returns a value gives #VALUE! with a TypeError diagnostic', async () => {
  await withHostLogs(async (ws, wb, logs) => {
    wb.addHostFunction({ name: 'HOSTTEST', mode: HostFunctionMode.Stream }, () => 7);
    ws.setFormula('D5', '=HOSTTEST()');
    wb.recalc();
    assert.deepEqual(ws.getValue('D5'), new ExcelError(ErrorCode.Value));
    assert.equal(wb.hasPendingHostCalls(), false);
    const failure = await logEntry(logs, (r) => r.event === 'eval.host_function.failed');
    assert.equal(failure?.message, 'host function callback result must be undefined in STREAM mode');
  });
});

test('a callback result the raw value reader refuses is reported as the shared result diagnostic', async () => {
  const badError = { kind: ValueKind.Error, errorCode: 1.5 };
  const cases = [
    ['HOSTSCALAR', () => badError, 'host function callback result must be a value'],
    ['HOSTARRAY', () => [[badError]], 'host function callback result must contain valid values'],
  ];
  for (const [name, callback, message] of cases) {
    await withHostLogs(async (ws, wb, logs) => {
      wb.addHostFunction({ name }, callback);
      ws.setFormula('D5', `=${name}()`);
      wb.recalc();
      assert.deepEqual(ws.getValue('D5'), new ExcelError(ErrorCode.Value), name);
      const failure = await logEntry(logs, (r) => r.event === 'eval.host_function.failed' && r.function === name);
      assert.equal(failure?.message, message, name);
    });
  }
});

test('a thenable returned in STREAM mode gives #VALUE! and its rejection is consumed', async () => {
  await withHostLogs(async (ws, wb) => {
    wb.addHostFunction({ name: 'HOSTTEST', mode: HostFunctionMode.Stream }, () =>
      Promise.reject(new Error('stream failed')),
    );
    ws.setFormula('D5', '=HOSTTEST()');
    wb.recalc();
    assert.deepEqual(ws.getValue('D5'), new ExcelError(ErrorCode.Value));
  });
});
