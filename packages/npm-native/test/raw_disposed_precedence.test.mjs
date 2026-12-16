// Contract of the raw native addon (no JS facade): a disposed workbook is refused with BindingInvalidHandle before
// the arguments are read, so a bad argument never shadows the disposal.

import assert from 'node:assert/strict';
import { existsSync } from 'node:fs';
import { createRequire } from 'node:module';
import path from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';

const testDir = path.dirname(fileURLToPath(import.meta.url));
const repoRoot = path.resolve(testDir, '..', '..', '..');
const addonPath =
  process.env.FORMULON_NODE_ADDON ??
  [
    path.resolve(repoRoot, 'build', 'bin', 'formulon.node'),
    path.resolve(testDir, '..', 'dist', 'prebuilds', `${process.platform}-${process.arch}`, 'formulon.node'),
    path.resolve(testDir, '..', 'dist', 'formulon.node'),
  ].find((candidate) => existsSync(candidate));
assert.ok(addonPath, 'native addon not found; set FORMULON_NODE_ADDON or run `make node-native`');
const addon = createRequire(import.meta.url)(addonPath);

/** Records the code the addon constructs its error with. */
class RawError extends Error {
  constructor(code, message) {
    super(message);
    this.code = code;
  }
}
addon.__setErrorClass(RawError);

const kBindingInvalidHandle = 7000;

function disposedWorkbook() {
  const wb = addon.Workbook.createDefault();
  wb.dispose();
  return wb;
}

function assertDisposed(call) {
  assert.throws(call, (error) => error instanceof RawError && error.code === kBindingInvalidHandle);
}

test('a disposed workbook is refused before a non-string addSheet name is read', () => {
  const wb = disposedWorkbook();
  assertDisposed(() => wb.addSheet(5, 0));
});

test('a disposed workbook is refused before a bad setRangeXfIndex rect is read', () => {
  const wb = disposedWorkbook();
  assertDisposed(() => wb.setRangeXfIndex(0, { firstRow: 'x' }, 0));
  assertDisposed(() => wb.setRangeXfIndex(0, null, 0));
});

test('a disposed workbook is refused before the positional guard checks the arguments', () => {
  const wb = disposedWorkbook();
  assertDisposed(() => wb.updateIterative(5));
  assertDisposed(() => wb.getFormula('x', 0, 0));
});

test('a live workbook still reports the bad argument', () => {
  const wb = addon.Workbook.createDefault();
  try {
    assert.throws(
      () => wb.updateIterative(5),
      (error) => error instanceof TypeError,
    );
  } finally {
    wb.dispose();
  }
});

test('dispose and getMemoryUsage still run on a disposed workbook', () => {
  const wb = disposedWorkbook();
  assert.equal(wb.disposed, true);
  assert.equal(wb.getMemoryUsage(), 0);
  wb.dispose();
});
