// A null or non-object element of an input-record array, and a missing required record field, are a TypeError that
// names the element, and the refused call changes nothing. FORMULON_NPM_ENTRY selects the staged subpath: "." (default)
// or "./threads".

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

/** Runs `body(ws, wb)` on a fresh default workbook and disposes it. */
function withSheet(body) {
  const wb = f.Workbook.createDefault();
  try {
    return body(wb.sheet(0), wb);
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

/** Asserts `fn` throws a TypeError whose message contains `path`; `phrase` (when given) must appear too. */
function expectTypeErrorAt(fn, path, phrase) {
  assert.throws(fn, (e) => {
    assert.ok(e instanceof TypeError, `expected a TypeError, got ${e}`);
    assert.ok(e.message.includes(path), `message ${JSON.stringify(e.message)} does not name ${path}`);
    if (phrase) assert.ok(e.message.includes(phrase), `message ${JSON.stringify(e.message)} lacks "${phrase}"`);
    return true;
  });
}

const expectEngineRefusal = (fn) => assert.throws(fn, (e) => e.name === 'FormulonError');

const column = (columnOffset, extra = {}) => ({ columnOffset, ...extra });

describe('a null or non-object element of an AutoFilter record array is a TypeError', () => {
  const refused = [
    ['a null column', [null], 'columns[0]', 'must not be null'],
    ['a null column after a valid one', [column(0), null], 'columns[1]', 'must not be null'],
    ['a non-object column', [5], 'columns[0]', 'must be an object'],
    ['a null element of a column values list', [column(0, { values: ['a', null] })], 'columns[0].values[1]'],
    ['a null date group', [column(0, { dateGroups: [null] })], 'columns[0].dateGroups[0]'],
    ['a null custom condition', [column(0, { conditions: [null] })], 'columns[0].conditions[0]'],
  ];
  for (const [name, columns, path, phrase] of refused) {
    it(`${name} names ${path} and leaves no filter`, () => {
      withSheet((ws) => {
        expectTypeErrorAt(() => ws.setAutoFilter({ range: 'A1:C4', columns }), path, phrase);
        assert.equal(ws.getAutoFilter(), null);
      });
    });
  }

  it('a null sort condition names sort.conditions[0] and leaves no filter', () => {
    withSheet((ws) => {
      expectTypeErrorAt(
        () => ws.setAutoFilter({ range: 'A1:C4', sort: { range: 'A2:C4', conditions: [null] } }),
        'sort.conditions[0]',
        'must not be null',
      );
      assert.equal(ws.getAutoFilter(), null);
    });
  });

  it('a refused call keeps the filter the sheet already had', () => {
    withSheet((ws) => {
      ws.setAutoFilter({ range: 'A1:C4', columns: [column(1, { values: ['x'] })] });
      const before = ws.getAutoFilter();
      expectTypeErrorAt(() => ws.setAutoFilter({ range: 'A1:C4', columns: [column(0), null] }), 'columns[1]');
      assert.deepEqual(ws.getAutoFilter(), before);
    });
  });
});

describe('a null or missing field of a threaded comment record is a TypeError', () => {
  const withComment = (body) =>
    withSheet((ws, wb) => {
      const person = wb.addPerson({ displayName: 'Bob' });
      return body(ws, person);
    });
  const base = (person) => ({ cell: 'A1', personId: person, text: 'hi @Bob' });

  it('a null mention names mentions[0] and adds no comment', () => {
    withComment((ws, person) => {
      expectTypeErrorAt(() => ws.addThreadedComment({ ...base(person), mentions: [null] }), 'mentions[0]');
      assert.equal(ws.listThreadedComments().length, 0);
    });
  });

  it('a non-object mention names mentions[0]', () => {
    withComment((ws, person) => {
      expectTypeErrorAt(() => ws.addThreadedComment({ ...base(person), mentions: [7] }), 'mentions[0]');
      assert.equal(ws.listThreadedComments().length, 0);
    });
  });

  it('a missing comment personId is a TypeError naming personId', () => {
    withComment((ws) => {
      expectTypeErrorAt(() => ws.addThreadedComment({ cell: 'A1', text: 'hi' }), 'personId');
      assert.equal(ws.listThreadedComments().length, 0);
    });
  });

  it('a non-string text or a non-boolean done names comment.text or comment.done and adds no comment', () => {
    withComment((ws, person) => {
      expectTypeErrorAt(() => ws.addThreadedComment({ ...base(person), text: 5 }), 'comment.text', 'must be a string');
      expectTypeErrorAt(
        () => ws.addThreadedComment({ ...base(person), done: 'y' }),
        'comment.done',
        'must be a boolean',
      );
      assert.equal(ws.listThreadedComments().length, 0);
    });
  });

  it('a missing mention personId, start or end is a TypeError naming it', () => {
    withComment((ws, person) => {
      const cases = [
        [{ start: 0, end: 4 }, 'mentions[0].personId'],
        [{ personId: person, end: 4 }, 'mentions[0].start'],
        [{ personId: person, start: 0 }, 'mentions[0].end'],
      ];
      for (const [mention, path] of cases) {
        expectTypeErrorAt(() => ws.addThreadedComment({ ...base(person), mentions: [mention] }), path);
      }
      assert.equal(ws.listThreadedComments().length, 0);
    });
  });

  it('an empty personId is not a TypeError: the engine refuses it', () => {
    withComment((ws, person) => {
      expectEngineRefusal(() => ws.addThreadedComment({ cell: 'A1', text: 'hi', personId: '' }));
      expectEngineRefusal(() =>
        ws.addThreadedComment({ ...base(person), mentions: [{ personId: '', start: 0, end: 2 }] }),
      );
    });
  });
});

describe('a null element of a scalar array is a TypeError at the element', () => {
  it('a null table column name names columns[1] and adds no table', () => {
    withSheet((ws) => {
      ws.setText('A1', 'A');
      ws.setText('B1', 'B');
      ws.setNumber('A2', 1);
      ws.setNumber('B2', 2);
      expectTypeErrorAt(
        () => ws.addTable({ range: 'A1:B2', name: 'Sales', columns: ['A', null] }),
        'columns[1]',
        'must not be null',
      );
      assert.equal(ws.listTables().length, 0);
    });
  });
});

describe('a non-object element of a conditional-format record array is a TypeError at the element', () => {
  const { CfRuleType, CfValueObjectType: Cfvo, IconSetName } = f;
  const min = { type: Cfvo.Min };
  const max = { type: Cfvo.Max };
  const pct = (value) => ({ type: Cfvo.Percent, value });
  const colorScale = (extra) => ({ thresholds: [min, max], colors: ['#FF0000', '#00FF00'], ...extra });
  const iconSet = (extra) => ({ name: IconSetName.ThreeArrows, thresholds: [pct('33'), pct('67')], ...extra });
  const added = [
    [
      'a colour-scale threshold',
      { type: CfRuleType.ColorScale, colorScale: colorScale({ thresholds: [min, 5, max] }) },
      'colorScale.thresholds[1]',
    ],
    [
      'a colour-scale colour',
      { type: CfRuleType.ColorScale, colorScale: colorScale({ colors: ['#FF0000', 5] }) },
      'colorScale.colors[1]',
    ],
    [
      'an icon-set threshold',
      { type: CfRuleType.IconSet, iconSet: iconSet({ thresholds: [pct('33'), 'x'] }) },
      'iconSet.thresholds[1]',
    ],
    ['an icon-set icon', { type: CfRuleType.IconSet, iconSet: iconSet({ icons: [5] }) }, 'iconSet.icons[0]'],
  ];
  const nulls = [
    [
      'a null colour-scale threshold',
      { type: CfRuleType.ColorScale, colorScale: colorScale({ thresholds: [min, null] }) },
      'colorScale.thresholds[1]',
    ],
    [
      'a null colour-scale colour',
      { type: CfRuleType.ColorScale, colorScale: colorScale({ colors: [null, '#00FF00'] }) },
      'colorScale.colors[0]',
    ],
    [
      'a null icon-set threshold',
      { type: CfRuleType.IconSet, iconSet: iconSet({ thresholds: [null, pct('67')] }) },
      'iconSet.thresholds[0]',
    ],
    ['a null icon-set icon', { type: CfRuleType.IconSet, iconSet: iconSet({ icons: [null] }) }, 'iconSet.icons[0]'],
  ];
  for (const [name, rule, path] of nulls) {
    it(`addCfRule with ${name} names ${path} and adds no rule`, () => {
      withSheet((ws) => {
        expectTypeErrorAt(() => ws.addCfRule({ ranges: 'A1:A5', ...rule }), path, 'must not be null');
        assert.equal(ws.listCfRules().length, 0);
      });
    });
  }
  for (const [name, rule, path] of added) {
    it(`addCfRule with ${name} names ${path} and adds no rule`, () => {
      withSheet((ws) => {
        expectTypeErrorAt(() => ws.addCfRule({ ranges: 'A1:A5', ...rule }), path, 'must be an object');
        assert.equal(ws.listCfRules().length, 0);
      });
    });
  }
  const colorScaleRule = () => ({ type: CfRuleType.ColorScale, ranges: 'A1:A5', colorScale: colorScale({}) });
  const iconSetRule = () => ({ type: CfRuleType.IconSet, ranges: 'A1:A5', iconSet: iconSet({}) });
  const updated = [
    ['a colour-scale threshold', colorScaleRule, { colorScale: { thresholds: [min, 5] } }, 'colorScale.thresholds[1]'],
    ['a colour-scale colour', colorScaleRule, { colorScale: { colors: [5, '#00FF00'] } }, 'colorScale.colors[0]'],
    ['an icon-set threshold', iconSetRule, { iconSet: { thresholds: [pct('33'), 5] } }, 'iconSet.thresholds[1]'],
  ];
  for (const [name, make, patch, path] of updated) {
    it(`updateCfRule with ${name} names ${path} and changes nothing`, () => {
      withSheet((ws) => {
        ws.addCfRule(make());
        const before = ws.listCfRules();
        expectTypeErrorAt(() => ws.updateCfRule(0, patch), path, 'must be an object');
        assert.deepEqual(ws.listCfRules(), before);
      });
    });
  }
});
