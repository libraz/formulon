// Validation and sparkline ids, validation / conditional-format updates, the ooxml style-table setters and theme
// script font lists on the public entry.
// FORMULON_NPM_ENTRY selects the staged subpath: "." (default) or "./threads".

import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import { describe, it } from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';

const pkgRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const entry = process.env.FORMULON_NPM_ENTRY ?? '.';

async function loadPackage() {
  const pkg = JSON.parse(await readFile(path.join(pkgRoot, 'package.json'), 'utf8'));
  const target = pkg.exports?.[entry]?.import;
  if (!target) throw new Error(`package.json "exports" has no import target for ${entry}`);
  return import(pathToFileURL(path.resolve(pkgRoot, target)).href);
}

const f = await (await loadPackage()).createFormulon();

const { StatusCode, ValidationType, CfRuleType, FontScheme, FillPattern, BorderStyle } = f;

/** Runs `body(ws, wb)` on a default workbook, then disposes it. */
function withSheet(body) {
  const wb = f.Workbook.createDefault();
  try {
    return body(wb.sheet(0), wb);
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

function expectCode(fn, code) {
  assert.throws(fn, (e) => {
    assert.equal(e.name, 'FormulonError', `expected a FormulonError, got ${e}`);
    assert.equal(e.code, code, `code ${e.code}`);
    return true;
  });
}

const expectTypeError = (fn) => assert.throws(fn, (e) => e instanceof TypeError, 'expected a TypeError');

const whole = (ranges, extra = {}) => ({ type: ValidationType.Whole, ranges, formula1: '1', formula2: '5', ...extra });
const group = (source, location) => ({ sparklines: [{ source, location }] });

describe('a data-validation rule has an id', () => {
  it('addValidation returns the id the listed rule carries, and ids differ per rule', () => {
    withSheet((ws) => {
      const first = ws.addValidation(whole('A1:A3'));
      const second = ws.addValidation(whole('B1:B3'));
      assert.equal(typeof first, 'string');
      assert.notEqual(first, second);
      assert.deepEqual(
        ws.listValidations().map((v) => v.id),
        [first, second],
      );
    });
  });

  it('an id on the input is ignored and a re-added record gets a fresh id', () => {
    withSheet((ws) => {
      const first = ws.addValidation(whole('A1:A3'));
      const again = ws.addValidation(ws.listValidations()[0]);
      const withId = ws.addValidation({ ...whole('C1:C3'), id: first });
      assert.equal(new Set([first, again, withId]).size, 3);
      assert.equal(ws.listValidations().length, 3);
    });
  });

  it('an empty or malformed id on the input is ignored too', () => {
    withSheet((ws) => {
      const first = ws.addValidation(whole('A1:A3'));
      const empty = ws.addValidation({ ...whole('B1:B3'), id: '' });
      const malformed = ws.addValidation({ ...whole('C1:C3'), id: 'not-a-guid' });
      assert.equal(new Set([first, empty, malformed]).size, 3);
      assert.equal(ws.listValidations().length, 3);
    });
  });

  it('a rule keeps its id across row edits and a removal does not reuse it', () => {
    withSheet((ws) => {
      const first = ws.addValidation(whole('A1:A3'));
      const second = ws.addValidation(whole('B1:B3'));
      ws.insertRows(0, 1);
      const moved = ws.listValidations();
      assert.deepEqual(
        moved.map((v) => v.id),
        [first, second],
      );
      assert.equal(moved[0].ranges[0].firstRow, 2);
      ws.removeValidation(first);
      const third = ws.addValidation(whole('D1:D3'));
      assert.notEqual(third, first);
      assert.notEqual(third, second);
    });
  });

  it('remove, update and the read accept the id or the position', () => {
    withSheet((ws) => {
      const first = ws.addValidation(whole('A1:A3'));
      const second = ws.addValidation(whole('B1:B3'));
      ws.updateValidation(second, { errorMessage: 'by id' });
      ws.updateValidation(0, { errorMessage: 'by position' });
      assert.equal(ws.listValidations()[1].errorMessage, 'by id');
      assert.equal(ws.listValidations()[0].errorMessage, 'by position');
      ws.removeValidation(first);
      assert.deepEqual(
        ws.listValidations().map((v) => v.id),
        [second],
      );
      ws.removeValidation(0);
      assert.equal(ws.listValidations().length, 0);
    });
  });

  it('an id no rule has is NotFound, a position past the end or below zero is IndexOutOfRange', () => {
    withSheet((ws) => {
      const id = ws.addValidation(whole('A1:A3'));
      expectCode(() => ws.updateValidation('no-such-id', {}), StatusCode.NotFound);
      expectCode(() => ws.removeValidation('no-such-id'), StatusCode.NotFound);
      expectCode(() => ws.removeValidation(1), StatusCode.IndexOutOfRange);
      expectCode(() => ws.updateValidation(5, {}), StatusCode.IndexOutOfRange);
      expectCode(() => ws.removeValidation(-1), StatusCode.IndexOutOfRange);
      ws.removeValidation(id);
      expectCode(() => ws.removeValidation(id), StatusCode.NotFound);
    });
  });

  it('a string that looks like a position is an id', () => {
    withSheet((ws) => {
      const id = ws.addValidation(whole('A1:A3'));
      ws.removeValidation(id);
      ws.addValidation(whole('A1:A3'));
      expectCode(() => ws.removeValidation(id), StatusCode.NotFound);
      assert.equal(ws.listValidations().length, 1);
    });
  });

  it('validateValue names the applied rule by id and none without a rule', () => {
    withSheet((ws) => {
      const id = ws.addValidation(whole('B1:B3'));
      assert.equal(ws.validateValue('B1', 9).ruleId, id);
      assert.equal(ws.validateValue('B1', 9).valid, false);
      assert.equal(ws.validateValue('B1', 3).ruleId, id);
      assert.equal(ws.validateValue('D9', 3).ruleId, null);
      assert.equal(ws.validateValue('D9', 3).valid, true);
    });
  });

  it('every rule has an id again after save and load', () => {
    withSheet((ws, wb) => {
      ws.addValidation(whole('A1:A3'));
      ws.addValidation(whole('B1:B3'));
      const back = f.Workbook.load(wb.save());
      try {
        const ids = back
          .sheet(0)
          .listValidations()
          .map((v) => v.id);
        assert.equal(ids.length, 2);
        assert.equal(new Set(ids).size, 2);
        for (const id of ids) assert.equal(typeof id, 'string');
      } finally {
        back.dispose();
      }
    });
  });
});

describe('updateValidation changes the named keys and keeps the rest', () => {
  it('an operator outside its domain is refused by its public name', () => {
    withSheet((ws) => {
      ws.addValidation(whole('A1:A3'));
      assert.throws(() => ws.updateValidation(0, { operator: 99 }), {
        name: 'FormulonError',
        code: StatusCode.InvalidArgument,
        message: 'Sheet.updateValidation patch.operator 99 is out of range',
        context: 'patch.operator=99 min=0 max=7',
      });
    });
  });

  it('a patch with one key leaves every other key as it was', () => {
    withSheet((ws) => {
      const id = ws.addValidation(whole('A1:A3', { errorMessage: 'old', promptTitle: 'P', allowBlank: false }));
      const before = ws.listValidations()[0];
      ws.updateValidation(id, { errorMessage: 'new' });
      assert.deepEqual(ws.listValidations()[0], { ...before, errorMessage: 'new' });
    });
  });

  it('each of the four flags can be set to false and back to true', () => {
    withSheet((ws) => {
      const id = ws.addValidation(whole('A1:A3'));
      for (const key of ['allowBlank', 'showInputMessage', 'showErrorMessage', 'showInCellDropdown']) {
        for (const value of [false, true]) {
          ws.updateValidation(id, { [key]: value });
          assert.equal(ws.listValidations()[0][key], value, key);
        }
      }
    });
  });

  it('an empty patch changes nothing', () => {
    withSheet((ws) => {
      const id = ws.addValidation(whole('A1:A3', { errorMessage: 'old' }));
      const before = ws.listValidations()[0];
      ws.updateValidation(id, {});
      assert.deepEqual(ws.listValidations()[0], before);
    });
  });

  it('null clears the two formulas and the four texts and no other key', () => {
    withSheet((ws) => {
      const id = ws.addValidation(
        whole('A1:A3', { errorTitle: 'et', errorMessage: 'em', promptTitle: 'pt', promptMessage: 'pm' }),
      );
      ws.updateValidation(id, { formula2: null, errorTitle: null, errorMessage: null, promptTitle: null });
      const rule = ws.listValidations()[0];
      assert.equal(rule.formula2, null);
      assert.equal(rule.errorTitle, null);
      assert.equal(rule.errorMessage, null);
      assert.equal(rule.promptTitle, null);
      assert.equal(rule.promptMessage, 'pm');
      assert.equal(rule.formula1, '=1');
      ws.updateValidation(id, { formula1: null, promptMessage: null });
      assert.equal(ws.listValidations()[0].formula1, null);
      for (const key of [
        'type',
        'operator',
        'errorStyle',
        'allowBlank',
        'showInputMessage',
        'showErrorMessage',
        'showInCellDropdown',
        'ranges',
      ]) {
        expectTypeError(() => ws.updateValidation(id, { [key]: null }));
      }
    });
  });

  it('type, operator and ranges are replaced when given', () => {
    withSheet((ws) => {
      const id = ws.addValidation(whole('A1:A3'));
      ws.updateValidation(id, { operator: f.ComparisonOperator.GreaterThan, ranges: 'C1:C2' });
      const rule = ws.listValidations()[0];
      assert.equal(rule.operator, f.ComparisonOperator.GreaterThan);
      assert.deepEqual(rule.ranges, [{ firstRow: 0, firstCol: 2, lastRow: 1, lastCol: 2 }]);
      ws.updateValidation(id, { type: ValidationType.Decimal });
      assert.equal(ws.listValidations()[0].type, ValidationType.Decimal);
    });
  });

  it('an empty range list is InvalidArgument and an unknown key is a TypeError', () => {
    withSheet((ws) => {
      const id = ws.addValidation(whole('A1:A3'));
      const before = ws.listValidations()[0];
      expectCode(() => ws.updateValidation(id, { ranges: [] }), StatusCode.InvalidArgument);
      expectTypeError(() => ws.updateValidation(id, { bogus: 1 }));
      assert.deepEqual(ws.listValidations()[0], before);
    });
  });

  it('a formula that does not parse fails with its parser status and leaves the rule unchanged', () => {
    withSheet((ws) => {
      const id = ws.addValidation(whole('A1:A3'));
      const before = ws.listValidations()[0];
      assert.throws(
        () => ws.updateValidation(id, { formula1: '((' }),
        (e) => e.name === 'FormulonError' && e.code >= 1000 && e.code <= 1014,
      );
      assert.deepEqual(ws.listValidations()[0], before);
    });
  });

  it('the record the list returns passes back as it is', () => {
    withSheet((ws) => {
      ws.addValidation(whole('A1:A3', { errorMessage: 'em' }));
      const record = ws.listValidations()[0];
      ws.updateValidation(0, record);
      assert.deepEqual(ws.listValidations()[0], record);
    });
  });
});

describe('a sparkline group has an id', () => {
  it('addSparklineGroup returns the id the listed group carries', () => {
    withSheet((ws) => {
      const first = ws.addSparklineGroup(group('Sheet1!A1:D1', 'F1'));
      const second = ws.addSparklineGroup(group('Sheet1!A2:D2', 'F2'));
      assert.equal(typeof first, 'string');
      assert.notEqual(first, second);
      assert.deepEqual(
        ws.listSparklineGroups().map((g) => g.id),
        [first, second],
      );
    });
  });

  it('update and remove accept the id or the position, and an unknown id is NotFound', () => {
    withSheet((ws) => {
      const first = ws.addSparklineGroup(group('Sheet1!A1:D1', 'F1'));
      const second = ws.addSparklineGroup(group('Sheet1!A2:D2', 'F2'));
      ws.updateSparklineGroup(second, { markers: true });
      ws.updateSparklineGroup(0, { high: true });
      assert.equal(ws.listSparklineGroups()[1].markers, true);
      assert.equal(ws.listSparklineGroups()[0].high, true);
      expectCode(() => ws.updateSparklineGroup('no-such-id', { markers: true }), StatusCode.NotFound);
      expectCode(() => ws.removeSparklineGroup('no-such-id'), StatusCode.NotFound);
      expectCode(() => ws.removeSparklineGroup(2), StatusCode.IndexOutOfRange);
      expectCode(() => ws.removeSparklineGroup(-1), StatusCode.IndexOutOfRange);
      ws.removeSparklineGroup(first);
      assert.deepEqual(
        ws.listSparklineGroups().map((g) => g.id),
        [second],
      );
      expectCode(() => ws.removeSparklineGroup(first), StatusCode.NotFound);
    });
  });

  it('a group keeps its id across row edits and a removed id is not reused', () => {
    withSheet((ws) => {
      const first = ws.addSparklineGroup(group('Sheet1!A1:D1', 'F1'));
      ws.insertRows(0, 0);
      const [moved] = ws.listSparklineGroups();
      assert.equal(moved.id, first);
      assert.deepEqual(moved.sparklines[0].location, { row: 1, col: 5 });
      ws.removeSparklineGroup(first);
      const second = ws.addSparklineGroup(group('Sheet1!A1:D1', 'F1'));
      assert.notEqual(second, first);
    });
  });

  it('an id on the input is ignored, an empty or malformed one included', () => {
    withSheet((ws) => {
      const first = ws.addSparklineGroup(group('Sheet1!A1:D1', 'F1'));
      const read = ws.addSparklineGroup({ ...group('Sheet1!A2:D2', 'F2'), id: first });
      const empty = ws.addSparklineGroup({ ...group('Sheet1!A3:D3', 'F3'), id: '' });
      const malformed = ws.addSparklineGroup({ ...group('Sheet1!A4:D4', 'F4'), id: 'not-a-guid' });
      assert.equal(new Set([first, read, empty, malformed]).size, 4);
      assert.equal(ws.listSparklineGroups().length, 4);
    });
  });

  it('the read record passes back through updateSparklineGroup as it is', () => {
    withSheet((ws) => {
      const id = ws.addSparklineGroup({ ...group('Sheet1!A1:D1', 'F1'), markers: true });
      const record = ws.listSparklineGroups()[0];
      ws.updateSparklineGroup(id, record);
      assert.deepEqual(ws.listSparklineGroups()[0], record);
    });
  });
});

describe('updateCfRule changes the named keys of one rule', () => {
  const expression = { type: CfRuleType.Expression, ranges: 'A1:A5', formula1: 'A1>1' };

  it('sets and clears dxfIndex on a rule addressed by position or id', () => {
    withSheet((ws, wb) => {
      wb.ooxml.addDxf({ font: { bold: true } });
      ws.addCfRule(expression);
      ws.updateCfRule(0, { dxfIndex: 0 });
      assert.equal(ws.listCfRules()[0].dxfIndex, 0);
      ws.updateCfRule(ws.listCfRules()[0].id, { dxfIndex: null });
      assert.equal(ws.listCfRules()[0].dxfIndex, null);
    });
  });

  it('a patch keeps every key it does not name', () => {
    withSheet((ws) => {
      ws.addCfRule({ ...expression, stopIfTrue: true });
      const before = ws.listCfRules()[0];
      ws.updateCfRule(0, { formula1: 'A1>2' });
      assert.deepEqual(ws.listCfRules()[0], { ...before, formula1: '=A1>2' });
    });
  });

  it('a required formula1 refuses a null clear; dxfIndex clears and ranges replace', () => {
    withSheet((ws, wb) => {
      wb.ooxml.addDxf({ font: { bold: true } });
      ws.addCfRule({ ...expression, dxfIndex: 0 });
      // An expression rule requires its formula, so clearing it is refused and changes nothing.
      expectCode(() => ws.updateCfRule(0, { formula1: null }), StatusCode.InvalidArgument);
      assert.equal(ws.listCfRules()[0].dxfIndex, 0);
      ws.updateCfRule(0, { ranges: 'B1:B2', dxfIndex: null });
      const rule = ws.listCfRules()[0];
      assert.deepEqual(rule.ranges, [{ firstRow: 0, firstCol: 1, lastRow: 1, lastCol: 1 }]);
      assert.notEqual(rule.formula1, null);
      assert.equal(rule.dxfIndex, null);
      expectTypeError(() => ws.updateCfRule(0, { ranges: null }));
      expectCode(() => ws.updateCfRule(0, { ranges: [] }), StatusCode.InvalidArgument);
    });
  });

  it('an empty patch changes nothing', () => {
    withSheet((ws) => {
      ws.addCfRule(expression);
      const before = ws.listCfRules()[0];
      ws.updateCfRule(0, {});
      assert.deepEqual(ws.listCfRules()[0], before);
    });
  });

  it('a key the rule type has no use for is InvalidArgument and an unknown key a TypeError', () => {
    withSheet((ws) => {
      ws.addCfRule(expression);
      const before = ws.listCfRules()[0];
      assert.throws(() => ws.updateCfRule(0, { rank: 3 }), {
        name: 'FormulonError',
        code: StatusCode.InvalidArgument,
        message: 'Sheet.updateCfRule patch.rank is not used by the rule type',
        context: 'field=patch.rank',
      });
      assert.throws(() => ws.updateCfRule(0, { operator: f.ComparisonOperator.GreaterThan }), {
        name: 'FormulonError',
        code: StatusCode.InvalidArgument,
        message: 'Sheet.updateCfRule patch.operator is not used by the rule type',
        context: 'field=patch.operator',
      });
      expectTypeError(() => ws.updateCfRule(0, { bogus: 1 }));
      assert.deepEqual(ws.listCfRules()[0], before);
    });
  });

  it('a type change is InvalidArgument and leaves the rule as it was', () => {
    withSheet((ws) => {
      ws.addCfRule(expression);
      const before = ws.listCfRules()[0];
      expectCode(() => ws.updateCfRule(0, { type: CfRuleType.CellIs }), StatusCode.InvalidArgument);
      assert.deepEqual(ws.listCfRules()[0], before);
    });
  });

  it('a dxf index past the table is IndexOutOfRange', () => {
    withSheet((ws) => {
      ws.addCfRule(expression);
      expectCode(() => ws.updateCfRule(0, { dxfIndex: 50 }), StatusCode.IndexOutOfRange);
    });
  });

  it('a color-filter, sort-condition or table-style dxf index past the table is IndexOutOfRange', () => {
    withSheet((ws, wb) => {
      const dxf = wb.ooxml.addDxf({});
      const count = wb.ooxml.listDxfs().length;
      const colorFilter = (dxfIndex) => ({
        range: 'A1:A4',
        columns: [{ columnOffset: 0, kind: f.FilterKind.Color, cellColor: true, dxfIndex }],
      });
      const sortFilter = (dxfIndex) => ({
        range: 'A1:A4',
        sort: { range: 'A2:A4', conditions: [{ range: 'A2:A4', sortBy: f.SortBy.CellColor, dxfIndex }] },
      });
      for (const make of [colorFilter, sortFilter]) {
        expectCode(() => ws.setAutoFilter(make(count)), StatusCode.IndexOutOfRange);
        expectCode(() => ws.setAutoFilter(make(4294967295)), StatusCode.IndexOutOfRange);
        ws.setAutoFilter(make(dxf));
      }
      expectCode(
        () => wb.setTableStyle({ name: 'S', elements: [{ type: f.TableStyleElementType.HeaderRow, dxfIndex: count }] }),
        StatusCode.IndexOutOfRange,
      );
      wb.setTableStyle({ name: 'S', elements: [{ type: f.TableStyleElementType.HeaderRow, dxfIndex: dxf }] });
    });
  });

  it('an id no rule has is NotFound and a position past the end is IndexOutOfRange', () => {
    withSheet((ws) => {
      ws.addCfRule(expression);
      expectCode(() => ws.updateCfRule('no-such-id', {}), StatusCode.NotFound);
      expectCode(() => ws.updateCfRule(5, {}), StatusCode.IndexOutOfRange);
      expectCode(() => ws.updateCfRule(-1, {}), StatusCode.IndexOutOfRange);
    });
  });

  it('the record the list returns passes back as it is', () => {
    withSheet((ws) => {
      ws.addCfRule({ ...expression, stopIfTrue: true });
      const record = ws.listCfRules()[0];
      ws.updateCfRule(0, record);
      assert.deepEqual(ws.listCfRules()[0], record);
    });
  });

  it('a value rule keeps its payload and updates its operator', () => {
    withSheet((ws) => {
      ws.addCfRule({
        type: CfRuleType.CellIs,
        ranges: 'A1:A5',
        operator: f.ComparisonOperator.GreaterThan,
        formula1: '5',
      });
      ws.updateCfRule(0, { operator: f.ComparisonOperator.LessThan, formula1: '7' });
      const rule = ws.listCfRules()[0];
      assert.equal(rule.operator, f.ComparisonOperator.LessThan);
      assert.equal(rule.formula1, '=7');
    });
  });
});

describe('a rule payload key left at its default reads the default', () => {
  const ranges = 'A1:A5';
  const dataBar = { min: { type: f.CfValueObjectType.Min }, max: { type: f.CfValueObjectType.Max }, fill: '#0000FF' };
  const iconSet = {
    name: 2,
    thresholds: [
      { type: f.CfValueObjectType.Percent, value: '33' },
      { type: f.CfValueObjectType.Percent, value: '67' },
    ],
  };

  it('an omitted or null data-bar showValue and length reads true, 10 and 90', () => {
    for (const extra of [{}, { showValue: null, minLengthPct: null, maxLengthPct: null }]) {
      withSheet((ws) => {
        ws.addCfRule({ type: CfRuleType.DataBar, ranges, dataBar: { ...dataBar, ...extra } });
        const bar = ws.listCfRules()[0].dataBar;
        assert.equal(bar.showValue, true);
        assert.equal(bar.minLengthPct, 10);
        assert.equal(bar.maxLengthPct, 90);
      });
    }
  });

  it('gradient and axisPosition always hold a value', () => {
    withSheet((ws) => {
      ws.addCfRule({ type: CfRuleType.DataBar, ranges, dataBar });
      const bar = ws.listCfRules()[0].dataBar;
      assert.equal(bar.gradient, true);
      assert.equal(bar.axisPosition, 0);
    });
  });

  it('an omitted or null icon-set showValue and percent read true', () => {
    for (const extra of [{}, { showValue: null, percent: null }]) {
      withSheet((ws) => {
        ws.addCfRule({ type: CfRuleType.IconSet, ranges, iconSet: { ...iconSet, ...extra } });
        const icons = ws.listCfRules()[0].iconSet;
        assert.equal(icons.showValue, true);
        assert.equal(icons.percent, true);
      });
    }
  });

  it('an omitted or null aboveAverage reads true, and false reads false', () => {
    withSheet((ws) => {
      ws.addCfRule({ type: CfRuleType.AboveAverage, ranges });
      ws.addCfRule({ type: CfRuleType.AboveAverage, ranges, aboveAverage: null });
      ws.addCfRule({ type: CfRuleType.AboveAverage, ranges, aboveAverage: false });
      assert.deepEqual(
        ws.listCfRules().map((rule) => rule.aboveAverage),
        [true, true, false],
      );
    });
  });

  it('null on updateCfRule resets the key to its default', () => {
    withSheet((ws) => {
      ws.addCfRule({
        type: CfRuleType.DataBar,
        ranges,
        dataBar: { ...dataBar, showValue: false, minLengthPct: 20, maxLengthPct: 80, gradient: false },
      });
      ws.updateCfRule(0, { dataBar: { showValue: null, minLengthPct: null, maxLengthPct: null, gradient: null } });
      const bar = ws.listCfRules()[0].dataBar;
      assert.equal(bar.showValue, true);
      assert.equal(bar.minLengthPct, 10);
      assert.equal(bar.maxLengthPct, 90);
      assert.equal(bar.gradient, true);
    });
  });

  it('a stated length reads back and a record passes back as it is', () => {
    withSheet((ws) => {
      ws.addCfRule({ type: CfRuleType.DataBar, ranges, dataBar: { ...dataBar, minLengthPct: 20 } });
      const record = ws.listCfRules()[0];
      assert.equal(record.dataBar.minLengthPct, 20);
      // The record carries its id, so it goes back into another workbook.
      withSheet((other) => {
        other.addCfRule(record);
        assert.deepEqual(other.listCfRules()[0], record);
      });
    });
  });
});

describe('updateCfRule null restores the default of a clearable payload key', () => {
  const ranges = 'A1:A5';
  const { CfValueObjectType: Cfvo, IconSetName } = f;
  const dataBar = { min: { type: Cfvo.Min }, max: { type: Cfvo.Max }, fill: '#0000FF' };
  const thresholds = [
    { type: Cfvo.Percent, value: '33' },
    { type: Cfvo.Percent, value: '67' },
  ];
  const iconSet = { name: IconSetName.ThreeArrows, thresholds };
  const customIcons = [
    { iconSet: IconSetName.ThreeStars, iconIndex: 0 },
    { iconSet: IconSetName.ThreeStars, iconIndex: 1 },
    { iconSet: IconSetName.ThreeStars, iconIndex: 2 },
  ];

  /** Reads the payload of a rule added with defaults only, as the baseline a cleared key must match. */
  const defaultsOf = (type, key, payload) =>
    withSheet((ws) => {
      ws.addCfRule({ type, ranges, [key]: payload });
      return ws.listCfRules()[0][key];
    });

  it('null on each clearable data-bar key reads as a rule added without it', () => {
    const baseline = defaultsOf(CfRuleType.DataBar, 'dataBar', dataBar);
    const custom = {
      showValue: false,
      minLengthPct: 20,
      maxLengthPct: 80,
      gradient: false,
      axisPosition: 1,
      negativeFill: '#FF0000',
      border: '#00FF00',
      negativeBorder: '#FFFF00',
      axisColor: '#808080',
      direction: 2,
    };
    for (const key of Object.keys(custom)) {
      withSheet((ws) => {
        ws.addCfRule({ type: CfRuleType.DataBar, ranges, dataBar: { ...dataBar, ...custom } });
        assert.notDeepEqual(ws.listCfRules()[0].dataBar[key], baseline[key], `${key} was set`);
        ws.updateCfRule(0, { dataBar: { [key]: null } });
        const bar = ws.listCfRules()[0].dataBar;
        assert.deepEqual(bar[key], baseline[key], key);
        for (const other of Object.keys(custom).filter((name) => name !== key)) {
          assert.notDeepEqual(bar[other], baseline[other], `${other} kept beside ${key}`);
        }
      });
    }
  });

  it('null on each clearable icon-set key reads as a rule added without it', () => {
    const baseline = defaultsOf(CfRuleType.IconSet, 'iconSet', iconSet);
    const custom = {
      showValue: false,
      percent: false,
      floor: { type: Cfvo.Number, value: '5' },
      icons: customIcons,
    };
    for (const key of Object.keys(custom)) {
      withSheet((ws) => {
        ws.addCfRule({ type: CfRuleType.IconSet, ranges, iconSet: { ...iconSet, ...custom } });
        assert.notDeepEqual(ws.listCfRules()[0].iconSet[key], baseline[key], `${key} was set`);
        ws.updateCfRule(0, { iconSet: { [key]: null } });
        const icons = ws.listCfRules()[0].iconSet;
        assert.deepEqual(icons[key], baseline[key], key);
        for (const other of Object.keys(custom).filter((name) => name !== key)) {
          assert.notDeepEqual(icons[other], baseline[other], `${other} kept beside ${key}`);
        }
      });
    }
  });

  it('direction: null is accepted', () => {
    withSheet((ws) => {
      ws.addCfRule({ type: CfRuleType.DataBar, ranges, dataBar: { ...dataBar, direction: 2 } });
      ws.updateCfRule(0, { dataBar: { direction: null } });
      assert.equal(ws.listCfRules()[0].dataBar.direction, 0);
    });
  });

  it('addCfRule reads dataBar.direction: null as the default, like an omitted key', () => {
    const omitted = withSheet((ws) => {
      ws.addCfRule({ type: CfRuleType.DataBar, ranges, dataBar });
      return ws.listCfRules()[0].dataBar.direction;
    });
    withSheet((ws) => {
      ws.addCfRule({ type: CfRuleType.DataBar, ranges, dataBar: { ...dataBar, direction: null } });
      assert.equal(ws.listCfRules()[0].dataBar.direction, omitted);
      assert.equal(ws.listCfRules()[0].dataBar.direction, 0);
    });
  });

  it('a read dataBar / iconSet record passed back through updateCfRule changes nothing', () => {
    withSheet((ws) => {
      ws.addCfRule({
        type: CfRuleType.DataBar,
        ranges,
        dataBar: { ...dataBar, showValue: false, minLengthPct: 20, negativeFill: '#FF0000', direction: 2 },
      });
      const before = ws.listCfRules()[0];
      ws.updateCfRule(0, { dataBar: before.dataBar });
      assert.deepEqual(ws.listCfRules()[0], before);
    });
    withSheet((ws) => {
      ws.addCfRule({
        type: CfRuleType.IconSet,
        ranges,
        iconSet: {
          ...iconSet,
          reverse: true,
          showValue: false,
          floor: { type: Cfvo.Number, value: '5' },
          icons: customIcons,
        },
      });
      const before = ws.listCfRules()[0];
      ws.updateCfRule(0, { iconSet: before.iconSet });
      assert.deepEqual(ws.listCfRules()[0], before);
    });
  });

  it('negative bars that share the fill read null, a colour stated for them reads as itself', () => {
    for (const negativeFill of [undefined, dataBar.fill]) {
      withSheet((ws) => {
        ws.addCfRule({ type: CfRuleType.DataBar, ranges, dataBar: { ...dataBar, negativeFill } });
        const before = ws.listCfRules()[0].dataBar;
        assert.deepEqual(before.negativeFill, negativeFill === undefined ? null : before.fill);
        ws.updateCfRule(0, { dataBar: { ...before, fill: '#010203' } });
        assert.deepEqual(ws.listCfRules()[0].dataBar.negativeFill, before.negativeFill);
        ws.updateCfRule(0, { dataBar: { negativeFill: null } });
        assert.equal(ws.listCfRules()[0].dataBar.negativeFill, null);
      });
    }
  });

  it("an iconSet patch without name keeps the rule's icon set", () => {
    withSheet((ws) => {
      ws.addCfRule({ type: CfRuleType.IconSet, ranges, iconSet: { ...iconSet, name: IconSetName.ThreeFlags } });
      ws.updateCfRule(0, { iconSet: { reverse: true } });
      const read = ws.listCfRules()[0].iconSet;
      assert.equal(read.name, IconSetName.ThreeFlags);
      assert.equal(read.reverse, true);
    });
  });

  it('null on a key without a default is a TypeError', () => {
    withSheet((ws) => {
      ws.addCfRule({ type: CfRuleType.DataBar, ranges, dataBar });
      for (const key of ['min', 'max', 'fill']) {
        expectTypeError(() => ws.updateCfRule(0, { dataBar: { [key]: null } }));
      }
    });
    withSheet((ws) => {
      ws.addCfRule({ type: CfRuleType.IconSet, ranges, iconSet });
      for (const key of ['name', 'thresholds', 'reverse']) {
        expectTypeError(() => ws.updateCfRule(0, { iconSet: { [key]: null } }));
      }
    });
    withSheet((ws) => {
      ws.addCfRule({
        type: CfRuleType.ColorScale,
        ranges,
        colorScale: {
          thresholds: [{ type: Cfvo.Min }, { type: Cfvo.Max }],
          colors: ['#FF0000', '#00FF00'],
        },
      });
      for (const key of ['thresholds', 'colors']) {
        expectTypeError(() => ws.updateCfRule(0, { colorScale: { [key]: null } }));
      }
    });
  });

  it('a rule read back passes to updateCfRule unchanged, for every rule type', () => {
    const colorScale = { thresholds: [{ type: Cfvo.Min }, { type: Cfvo.Max }], colors: ['#FF0000', '#00FF00'] };
    const inputs = {
      [CfRuleType.Expression]: { formula1: 'A1>1' },
      [CfRuleType.CellIs]: { operator: f.ComparisonOperator.GreaterThan, formula1: '1' },
      [CfRuleType.ColorScale]: { colorScale },
      [CfRuleType.DataBar]: { dataBar },
      [CfRuleType.IconSet]: { iconSet },
      [CfRuleType.Top10]: { rank: 3 },
      [CfRuleType.AboveAverage]: {},
      [CfRuleType.ContainsText]: { text: 'a' },
      [CfRuleType.NotContainsText]: { text: 'a' },
      [CfRuleType.BeginsWith]: { text: 'a' },
      [CfRuleType.EndsWith]: { text: 'a' },
      [CfRuleType.TimePeriod]: { timePeriod: f.DatePeriod.Today },
      [CfRuleType.ContainsBlanks]: {},
      [CfRuleType.NotContainsBlanks]: {},
      [CfRuleType.ContainsErrors]: {},
      [CfRuleType.NotContainsErrors]: {},
      [CfRuleType.DuplicateValues]: {},
      [CfRuleType.UniqueValues]: {},
    };
    for (const type of Object.values(CfRuleType)) {
      withSheet((ws) => {
        ws.addCfRule({ type, ranges, ...inputs[type] });
        const read = ws.getCfRule(0);
        ws.updateCfRule(0, read);
        assert.deepEqual(ws.getCfRule(0), read, `type ${type}`);
      });
    }
  });

  it('a colour scale with fewer colours than thresholds is refused before the engine', () => {
    withSheet((ws) => {
      const colorScale = { thresholds: [{ type: Cfvo.Min }, { type: Cfvo.Max }], colors: ['#FF0000'] };
      assert.throws(
        () => ws.addCfRule({ type: CfRuleType.ColorScale, ranges, colorScale }),
        (e) => {
          assert.equal(e.name, 'FormulonError', `expected a FormulonError, got ${e}`);
          assert.equal(e.code, StatusCode.InvalidArgument);
          assert.equal(e.message, 'Sheet.addCfRule rule.colorScale must hold as many thresholds as colors');
          assert.equal(e.context, 'rule.colorScale.thresholds=[] count=2 colors=1');
          return true;
        },
      );
      assert.equal(ws.listCfRules().length, 0);
    });
  });
});

describe('the ooxml style tables overwrite a record in place', () => {
  it('setFill takes the record getFill returns, changed', () => {
    withSheet((_ws, wb) => {
      const index = wb.ooxml.addFill({ pattern: FillPattern.Solid, foreground: '#FF0000' });
      const record = wb.ooxml.getFill(index);
      wb.ooxml.setFill(index, record);
      assert.deepEqual(wb.ooxml.getFill(index), record);
      wb.ooxml.setFill(index, { ...record, foreground: '#0000FF' });
      const changed = wb.ooxml.getFill(index);
      assert.equal(changed.pattern, FillPattern.Solid);
      assert.equal(changed.foreground.argb, 0xff0000ff);
      assert.equal(wb.ooxml.listFills().length, 3);
    });
  });

  it('setBorder takes the record getBorder returns, changed', () => {
    withSheet((_ws, wb) => {
      const index = wb.ooxml.addBorder({ left: { style: BorderStyle.Thin } });
      const record = wb.ooxml.getBorder(index);
      wb.ooxml.setBorder(index, record);
      assert.deepEqual(wb.ooxml.getBorder(index), record);
      wb.ooxml.setBorder(index, { ...record, left: { style: BorderStyle.None }, bottom: { style: BorderStyle.Thick } });
      const changed = wb.ooxml.getBorder(index);
      assert.equal(changed.left.style, BorderStyle.None);
      assert.equal(changed.bottom.style, BorderStyle.Thick);
    });
  });

  it('setCellXf takes the record getCellXf returns, changed', () => {
    withSheet((_ws, wb) => {
      const fill = wb.ooxml.addFill({ pattern: FillPattern.Solid, foreground: '#FF0000' });
      const index = wb.ooxml.addCellXf({ fontIndex: 0, fillIndex: 0, borderIndex: 0, numFmtId: 0 });
      const record = wb.ooxml.getCellXf(index);
      wb.ooxml.setCellXf(index, record);
      assert.deepEqual(wb.ooxml.getCellXf(index), record);
      wb.ooxml.setCellXf(index, { ...record, fillIndex: fill, applyFill: true, alignment: { wrapText: true } });
      const changed = wb.ooxml.getCellXf(index);
      assert.equal(changed.fillIndex, fill);
      assert.equal(changed.applyFill, true);
      assert.equal(changed.alignment.wrapText, true);
    });
  });

  it('setDxf takes the record getDxf returns, changed', () => {
    withSheet((_ws, wb) => {
      const index = wb.ooxml.addDxf({ font: { bold: true } });
      const record = wb.ooxml.getDxf(index);
      wb.ooxml.setDxf(index, record);
      assert.deepEqual(wb.ooxml.getDxf(index), record);
      wb.ooxml.setDxf(index, { font: { italic: true } });
      const changed = wb.ooxml.getDxf(index);
      assert.equal(changed.font.italic, true);
      assert.equal(changed.font.bold, null);
    });
  });

  it('a setter restyles every cell format that names the record', () => {
    withSheet((ws, wb) => {
      const fill = wb.ooxml.addFill({ pattern: FillPattern.Solid, foreground: '#FF0000' });
      const xf = wb.ooxml.addCellXf({ fontIndex: 0, fillIndex: fill, borderIndex: 0, numFmtId: 0, applyFill: true });
      ws.setNumber('A1', 1);
      ws.ooxml.setCellXfIndex('A1', xf);
      assert.equal(ws.ooxml.getEffectiveStyle('A1').fillForeground.argb, 0xffff0000);
      wb.ooxml.setFill(fill, { pattern: FillPattern.Solid, foreground: '#00FF00' });
      assert.equal(ws.ooxml.getEffectiveStyle('A1').fillForeground.argb, 0xff00ff00);
    });
  });

  it('an index past the end is IndexOutOfRange and a negative one too', () => {
    withSheet((_ws, wb) => {
      const { ooxml } = wb;
      expectCode(() => ooxml.setFill(999, ooxml.getFill(0)), StatusCode.IndexOutOfRange);
      expectCode(() => ooxml.setBorder(999, ooxml.getBorder(0)), StatusCode.IndexOutOfRange);
      expectCode(() => ooxml.setCellXf(9999, ooxml.getCellXf(0)), StatusCode.IndexOutOfRange);
      expectCode(() => ooxml.setDxf(99, { font: { bold: true } }), StatusCode.IndexOutOfRange);
      expectCode(() => ooxml.setFill(-1, ooxml.getFill(0)), StatusCode.IndexOutOfRange);
      expectCode(() => ooxml.setBorder(-1, ooxml.getBorder(0)), StatusCode.IndexOutOfRange);
      expectCode(() => ooxml.setCellXf(-1, ooxml.getCellXf(0)), StatusCode.IndexOutOfRange);
      expectCode(() => ooxml.setDxf(-1, { font: { bold: true } }), StatusCode.IndexOutOfRange);
    });
  });

  it('a cell format naming a font, fill or border the tables lack is IndexOutOfRange', () => {
    withSheet((_ws, wb) => {
      const index = wb.ooxml.addCellXf({ fontIndex: 0, fillIndex: 0, borderIndex: 0, numFmtId: 0 });
      const record = wb.ooxml.getCellXf(index);
      expectCode(() => wb.ooxml.setCellXf(index, { ...record, fillIndex: 99 }), StatusCode.IndexOutOfRange);
      assert.deepEqual(wb.ooxml.getCellXf(index), record);
    });
  });
});

describe('theme script fonts are listed', () => {
  it('a font set written with setThemeScriptFont appears in its own list only', () => {
    withSheet((_ws, wb) => {
      wb.setThemeScriptFont({ scheme: FontScheme.Major, script: 'Zzzz', typeface: 'Test Face' });
      const major = wb.listThemeScriptFonts(FontScheme.Major);
      const minor = wb.listThemeScriptFonts(FontScheme.Minor);
      assert.deepEqual(
        major.filter((x) => x.script === 'Zzzz'),
        [{ scheme: FontScheme.Major, script: 'Zzzz', typeface: 'Test Face' }],
      );
      assert.equal(
        minor.some((x) => x.script === 'Zzzz'),
        false,
      );
    });
  });

  it('every listed element is what getThemeScriptFont reads for its key', () => {
    withSheet((_ws, wb) => {
      const list = wb.listThemeScriptFonts(FontScheme.Minor);
      assert.ok(list.length > 0);
      for (const entry of list) {
        assert.equal(entry.scheme, FontScheme.Minor);
        assert.deepEqual(wb.getThemeScriptFont({ scheme: entry.scheme, script: entry.script }), entry);
      }
    });
  });

  it('FontScheme.None is InvalidArgument', () => {
    withSheet((_ws, wb) => {
      expectCode(() => wb.listThemeScriptFonts(FontScheme.None), StatusCode.InvalidArgument);
    });
  });
});

describe('the update, setter and list members are present', () => {
  it('Sheet, WorkbookOoxml and Workbook carry them', () => {
    withSheet((ws, wb) => {
      for (const name of ['updateValidation', 'updateCfRule']) assert.equal(typeof ws[name], 'function', name);
      for (const name of ['setFill', 'setBorder', 'setCellXf', 'setDxf']) {
        assert.equal(typeof wb.ooxml[name], 'function', name);
      }
      assert.equal(typeof wb.listThemeScriptFonts, 'function');
    });
  });
});
