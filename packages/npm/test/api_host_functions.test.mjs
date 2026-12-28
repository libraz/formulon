// Host functions through the staged WASM package and shared case tables.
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

const pkgRoot = path.resolve(testDir, '..');
const pkg = JSON.parse(await readFile(path.join(pkgRoot, 'package.json'), 'utf8'));
const entry = process.env.FORMULON_NPM_ENTRY ?? '.';
const target = pkg.exports?.[entry]?.import;
if (!target) throw new Error('package.json "exports" has no import target for the selected entry');
const entryPath = path.resolve(pkgRoot, target);
const mod = await import(pathToFileURL(entryPath).href);
const formulon = await mod.createFormulon();

async function table(name) {
  return JSON.parse(await readFile(path.join(repoRoot, 'tools', 'api', name), 'utf8'));
}

const CASES = await table('host_function_cases.json');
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
      return () => {
        const record = wb.getHostFunction(input.name);
        if (record === null) return null;
        return Object.hasOwn(spec, 'expected_mode') ? record : record.name;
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
        const { on_cancel: _beforeCancel, ...beforeFields } = spec.before.register;
        const input = { name: 'HOSTTEST', ...expected(beforeFields) };
        assert.equal(
          wb.addHostFunction(input, () => 7),
          input.name,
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
        if (Object.hasOwn(spec, 'expected_name')) {
          assert.equal(got && typeof got === 'object' ? got.name : got, spec.expected_name);
        } else if ((spec.operation ?? 'add') === 'add') {
          assert.equal(got, spec.name ?? 'HOSTTEST');
        }
        if (Object.hasOwn(spec, 'expected_mode')) assert.equal(got.mode, spec.expected_mode);
      }
    });
    registrationsPassed++;
  });
}

const asyncRows = CASES.async.filter((row) => !row.only || row.only.includes('js'));
let asyncPassed = 0;

function turn() {
  return new Promise((resolve) => setImmediate(resolve));
}

function asyncTableCallback(row, state) {
  return (call) => {
    assert.equal(call.caller, null);
    const invocation = { call, resolve: null };
    state.invocations.push(invocation);
    call.setCancelListener(() => {
      state.cancels += 1;
    });
    const inline = row.callback?.inline;
    if (inline) {
      if (row.spec.mode === HostFunctionMode.Async) return Promise.resolve(expected(inline.post));
      call.emit(expected(inline.post));
      if (inline.final) call.end();
      return undefined;
    }
    if (row.spec.mode === HostFunctionMode.Async) {
      return new Promise((resolve) => {
        invocation.resolve = resolve;
      });
    }
    return undefined;
  };
}

function tablePost(row, invocation, post) {
  assert.equal(post.status, 'OK', `${row.id} uses a status not exposed by the JS facade`);
  const value = Object.hasOwn(post, 'array') ? expected(post.array) : expected(post.value);
  if (row.spec.mode === HostFunctionMode.Async) {
    if (post.final) {
      assert.equal(typeof invocation.resolve, 'function', `${row.id} token has no pending settlement`);
      invocation.resolve(value);
    } else {
      assertFailure(() => invocation.call.emit(value), 'PreconditionFailed');
    }
    return;
  }
  invocation.call.emit(value);
  if (post.final) invocation.call.end();
}

async function runAsyncCase(row) {
  const wb = Workbook.createDefault();
  let disposed = false;
  const ws = wb.sheet(0);
  const state = { invocations: [], cancels: 0 };
  try {
    wb.setCalcMode(row.fixture.calc_mode === 'auto' ? CalcMode.Auto : CalcMode.Manual);
    for (const [cell, value] of Object.entries(row.fixture.sheet)) ws.setValue(cell, expected(value));
    wb.addHostFunction(
      {
        name: 'HOSTTEST',
        mode: row.spec.mode,
        params: row.spec.params.map((param, index) => ({ name: `arg${index + 1}`, ...param })),
      },
      asyncTableCallback(row, state),
    );
    for (const [cell, formula] of Object.entries(row.fixture.formulas)) ws.setFormula(cell, formula);

    for (const step of row.steps) {
      if (step.set_formula) {
        ws.setFormula(step.set_formula.cell, step.set_formula.formula);
      } else if (step.set_value) {
        ws.setValue(step.set_value.cell, expected(step.set_value.value));
      } else if (step.clear) {
        ws.setBlank(step.clear.cell);
      } else if (step.insert_rows) {
        const edit = step.insert_rows;
        wb.sheet(edit.sheet).insertRows(edit.at, edit.at + edit.count - 1);
      } else if (step.recalc) {
        wb.recalc();
      } else if (step.recalc_full) {
        wb.recalcFull();
      } else if (step.read) {
        assert.deepEqual(ws.getValue(step.read.cell), expected(step.read.expect));
      } else if (step.cf) {
        assert.equal(ws.evaluateCfFormula(step.cf.cell, step.cf.cell, '=HOSTTEST(1)'), step.cf.expect);
      } else if (step.post) {
        const invocation = state.invocations[step.post.token - 1];
        assert.ok(invocation, `${row.id} has no invocation for token ${step.post.token}`);
        tablePost(row, invocation, step.post);
      } else if (step.end) {
        const invocation = state.invocations[step.end.token - 1];
        assert.ok(invocation, `${row.id} has no invocation for token ${step.end.token}`);
        if (row.spec.mode === HostFunctionMode.Async) {
          assertFailure(() => invocation.call.end(), step.end.status);
        } else {
          invocation.call.end();
        }
      } else if (step.remove) {
        wb.removeHostFunction('HOSTTEST');
      } else if (step.expect) {
        if (Object.hasOwn(step.expect, 'invocations')) assert.equal(state.invocations.length, step.expect.invocations);
        if (Object.hasOwn(step.expect, 'cancels')) assert.equal(state.cancels, step.expect.cancels);
        if (Object.hasOwn(step.expect, 'pending')) assert.equal(wb.hasPendingHostCalls(), step.expect.pending);
      } else if (step.destroy) {
        wb.dispose();
        disposed = true;
      } else {
        assert.fail(`unknown async case step in ${row.id}`);
      }
      await turn();
    }
    assert.equal(state.invocations.length, row.invocations);
    assert.equal(state.cancels, row.cancels);
  } finally {
    if (!disposed) {
      wb.dispose();
      await turn();
    }
  }
}

for (const row of asyncRows) {
  test(`host function async case: ${row.id}`, async () => {
    await runAsyncCase(row);
    asyncPassed += 1;
  });
}

let rawRuntime;
async function makeRawWorkbook() {
  const core = entry === './threads' ? 'formulon_threads_core.js' : 'formulon_core.js';
  const glue = pathToFileURL(path.join(path.dirname(entryPath), core)).href;
  rawRuntime ??= import(glue).then(({ default: createModule }) => createModule({ FormulonError: mod.FormulonError }));
  return (await rawRuntime).Workbook.createDefault();
}

function addRawHost(raw, mode, invoke, cancel = () => {}) {
  const holder = { invoke, cancel: mode === HostFunctionMode.Sync ? null : cancel, release() {} };
  const registeredName = raw.addHostFunction(
    { name: 'HOSTTEST', description: null, mode, params: [], repeatingCount: 0, recalcAlways: false },
    new WeakRef(holder),
  );
  assert.equal(registeredName, 'HOSTTEST');
  return holder;
}

test('raw result posts carry a tagged blank and a valueless final', async () => {
  const raw = await makeRawWorkbook();
  try {
    raw.setCalcMode(CalcMode.Manual);
    let token;
    const holder = addRawHost(raw, HostFunctionMode.Stream, (call) => {
      token = call.createToken();
      return undefined;
    });
    raw.setFormula(0, 4, 3, '=HOSTTEST()');
    raw.recalc();
    assert.equal(typeof token, 'number');
    assert.throws(
      () => raw.postHostResult(token, null, false),
      (error) => error instanceof TypeError && /^Workbook\.postHostResult value .+$/.test(error.message),
    );
    raw.postHostResult(token, { kind: ValueKind.Blank }, false);
    raw.recalc();
    assert.equal(mod.toNative(raw.getValue(0, 4, 3)), 0);
    raw.postHostResult(token, null, true);
    raw.recalc();
    assert.equal(raw.hasPendingHostCalls(), false);
    assert.equal(mod.toNative(raw.getValue(0, 4, 3)), 0);
    assertFailure(() => raw.postHostResult(token, { kind: ValueKind.Blank }, false), 'NotFound');
    assert.equal(holder.invoke instanceof Function, true);
  } finally {
    raw.dispose();
    raw.delete();
  }
});

test('raw callback reentry is refused before positional validation', async () => {
  const raw = await makeRawWorkbook();
  try {
    raw.setCalcMode(CalcMode.Manual);
    let refusal;
    addRawHost(raw, HostFunctionMode.Sync, () => {
      try {
        raw.getSheetName(-1);
      } catch (error) {
        refusal = error;
      }
      return { kind: ValueKind.Number, number: 7 };
    });
    raw.setFormula(0, 4, 3, '=HOSTTEST()');
    raw.recalc();
    assert.equal(refusal?.code, StatusCode.GraphRecalcReentrant);
    assert.equal(mod.toNative(raw.getValue(0, 4, 3)), 7);
  } finally {
    raw.dispose();
    raw.delete();
  }
});

test('raw token creation expires with its callback and raw token arguments are guarded', async () => {
  const raw = await makeRawWorkbook();
  try {
    raw.setCalcMode(CalcMode.Manual);
    let token;
    let createTokenLater;
    addRawHost(raw, HostFunctionMode.Async, (call) => {
      createTokenLater = call.createToken;
      token = call.createToken();
      return undefined;
    });
    raw.setFormula(0, 4, 3, '=HOSTTEST()');
    raw.recalc();
    assert.equal(typeof token, 'number');
    assert.equal(raw.hasPendingHostCalls(), true);
    assertFailure(() => createTokenLater(), 'PreconditionFailed');
    assertFailure(() => raw.postHostResult(0, { kind: ValueKind.Number, number: 1 }, true), 'NotFound');
    assert.throws(() => raw.postHostResult(1.5, { kind: ValueKind.Number, number: 1 }, true), RangeError);
    assertFailure(() => raw.postHostResult(-1, { kind: ValueKind.Number, number: 1 }, true), 'InvalidArgument');
  } finally {
    raw.dispose();
    raw.delete();
  }
});

test('async callbacks assimilate thenables, report rejection, and keep immediate results tokenless', async () => {
  const unhandled = [];
  const onUnhandled = (reason) => unhandled.push(reason);
  process.on('unhandledRejection', onUnhandled);
  try {
    const success = Workbook.createDefault();
    try {
      const ws = success.sheet(0);
      success.setCalcMode(CalcMode.Auto);
      success.addHostFunction({ name: 'HOSTTEST', mode: HostFunctionMode.Async }, () => ({
        // biome-ignore lint/suspicious/noThenProperty: a thenable that is not a Promise is the case under test
        then(resolve) {
          resolve(42);
        },
      }));
      ws.setFormula('D5', '=HOSTTEST()');
      assert.deepEqual(ws.getValue('D5'), new ExcelError(ErrorCode.Busy));
      await turn();
      assert.equal(ws.getValue('D5'), 42);
    } finally {
      success.dispose();
    }

    const rejected = Workbook.createDefault();
    try {
      const ws = rejected.sheet(0);
      rejected.setCalcMode(CalcMode.Auto);
      rejected.addHostFunction({ name: 'HOSTTEST', mode: HostFunctionMode.Async }, () =>
        Promise.reject(new Error('settlement failed')),
      );
      ws.setFormula('D5', '=HOSTTEST()');
      assert.deepEqual(ws.getValue('D5'), new ExcelError(ErrorCode.Busy));
      await turn();
      assert.deepEqual(ws.getValue('D5'), new ExcelError(ErrorCode.Value));
    } finally {
      rejected.dispose();
    }

    const immediate = Workbook.createDefault();
    try {
      const ws = immediate.sheet(0);
      immediate.setCalcMode(CalcMode.Auto);
      let cancellations = 0;
      immediate.addHostFunction({ name: 'HOSTTEST', mode: HostFunctionMode.Async }, (call) => {
        call.setCancelListener(() => {
          cancellations += 1;
        });
        return 9;
      });
      ws.setFormula('D5', '=HOSTTEST()');
      assert.equal(ws.getValue('D5'), 9);
      assert.equal(immediate.hasPendingHostCalls(), false);
      immediate.removeHostFunction('HOSTTEST');
      await turn();
      assert.equal(cancellations, 0);
    } finally {
      immediate.dispose();
    }
    assert.deepEqual(unhandled, []);
  } finally {
    process.off('unhandledRejection', onUnhandled);
  }
});

test('valueless stream end stays busy, and sync modes refuse stream calls', async () => {
  const noValue = Workbook.createDefault();
  try {
    const ws = noValue.sheet(0);
    noValue.setCalcMode(CalcMode.Manual);
    noValue.addHostFunction({ name: 'HOSTTEST', mode: HostFunctionMode.Stream }, (call) => call.end());
    ws.setFormula('D5', '=HOSTTEST()');
    noValue.recalc();
    noValue.recalc();
    assert.deepEqual(ws.getValue('D5'), new ExcelError(ErrorCode.Busy));
  } finally {
    noValue.dispose();
  }

  for (const mode of [HostFunctionMode.Sync, HostFunctionMode.Async]) {
    const wb = Workbook.createDefault();
    try {
      const ws = wb.sheet(0);
      wb.setCalcMode(CalcMode.Manual);
      const refusals = [];
      let calls = 0;
      wb.addHostFunction({ name: 'HOSTTEST', mode }, (call) => {
        calls++;
        for (const attempt of [() => call.emit(1), () => call.end()]) {
          try {
            attempt();
          } catch (error) {
            refusals.push(error);
          }
        }
        return mode === HostFunctionMode.Async ? Promise.resolve(7) : 7;
      });
      ws.setFormula('D5', '=HOSTTEST()');
      wb.recalc();
      assert.ok(calls > 0);
      assert.equal(refusals.length, 2 * calls);
      for (const error of refusals) assert.equal(error.code, StatusCode.PreconditionFailed);
      if (mode === HostFunctionMode.Async) await turn();
      wb.recalc();
      assert.equal(ws.getValue('D5'), 7);
    } finally {
      wb.dispose();
    }
  }
});

test('cancel listeners can be replaced, cleared, registered late, and are delivered once', async () => {
  async function cancelCase(initialListener, changeBeforeDelivery, expected) {
    const wb = Workbook.createDefault();
    const ws = wb.sheet(0);
    const delivered = [];
    let call;
    try {
      wb.setCalcMode(CalcMode.Manual);
      wb.addHostFunction({ name: 'HOSTTEST', mode: HostFunctionMode.Stream }, (hostCall) => {
        call = hostCall;
        if (initialListener) call.setCancelListener(() => delivered.push('initial'));
      });
      ws.setFormula('D5', '=HOSTTEST()');
      wb.recalc();
      wb.removeHostFunction('HOSTTEST');
      changeBeforeDelivery?.(call, delivered);
      await turn();
      assert.deepEqual(delivered, expected);
      call.setCancelListener(() => delivered.push('late-after-delivery'));
      await turn();
      assert.deepEqual(delivered, expected.length === 0 ? ['late-after-delivery'] : expected);
    } finally {
      wb.dispose();
      await turn();
    }
  }

  await cancelCase(true, (call) => call.setCancelListener(null), []);
  await cancelCase(true, (call, delivered) => call.setCancelListener(() => delivered.push('replacement')), [
    'replacement',
  ]);
  await cancelCase(false, (call, delivered) => call.setCancelListener(() => delivered.push('late')), ['late']);

  const sync = Workbook.createDefault();
  try {
    const ws = sync.sheet(0);
    sync.setCalcMode(CalcMode.Manual);
    let refusal;
    sync.addHostFunction({ name: 'HOSTTEST' }, (call) => {
      try {
        call.setCancelListener(5);
      } catch (error) {
        refusal = error;
      }
      return 7;
    });
    ws.setFormula('D5', '=HOSTTEST()');
    sync.recalc();
    assert.equal(refusal?.code, StatusCode.PreconditionFailed);
  } finally {
    sync.dispose();
  }
});

test('invalid stream emits throw without closing the stream and invalid settlements fail the cell', async () => {
  const stream = Workbook.createDefault();
  try {
    const ws = stream.sheet(0);
    stream.setCalcMode(CalcMode.Manual);
    let refused;
    let hostCall;
    stream.addHostFunction({ name: 'HOSTTEST', mode: HostFunctionMode.Stream }, (call) => {
      hostCall = call;
      try {
        call.emit([[1], [2, 3]]);
      } catch (error) {
        refused = error;
      }
      assert.equal(stream.hasPendingHostCalls(), true);
      assertFailure(() => call.emit(String.fromCharCode(0xd800)), 'BindingUtf8EncodingError');
      assert.equal(stream.hasPendingHostCalls(), true);
      call.emit(42);
      call.end();
    });
    ws.setFormula('D5', '=HOSTTEST()');
    stream.recalc();
    assert.equal(refused instanceof TypeError, true);
    assert.throws(() => hostCall.emit([[1], [2, 3]]), TypeError);
    stream.recalc();
    assert.equal(ws.getValue('D5'), 42);
  } finally {
    stream.dispose();
  }

  const asyncWb = Workbook.createDefault();
  try {
    const ws = asyncWb.sheet(0);
    asyncWb.setCalcMode(CalcMode.Auto);
    asyncWb.addHostFunction({ name: 'HOSTTEST', mode: HostFunctionMode.Async }, () => Promise.resolve([[1], [2, 3]]));
    ws.setFormula('D5', '=HOSTTEST()');
    assert.deepEqual(ws.getValue('D5'), new ExcelError(ErrorCode.Busy));
    await turn();
    assert.deepEqual(ws.getValue('D5'), new ExcelError(ErrorCode.Value));
  } finally {
    asyncWb.dispose();
  }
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
    const labels = ['Workbook.listHostFunctions', 'Workbook.listSheets', 'Sheet.name'];
    for (const [i, error] of errors.entries()) {
      assertFailure(() => {
        throw error;
      }, 'GraphRecalcReentrant');
      // A method's and a getter's message alike lead with the call.
      assert.equal(error.message, `${labels[i]} cannot call a Workbook method from a host function callback`);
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
  assert.ok(asyncRows.length > 0);
  assert.equal(asyncPassed, asyncRows.length, 'all admitted asynchronous rows passed');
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
    await turn();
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
    await turn();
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
    await turn();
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
      await turn();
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
    await turn();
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
    await turn();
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
