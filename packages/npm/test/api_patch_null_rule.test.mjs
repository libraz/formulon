// The null rule of a patch: an omitted key keeps, `null` clears only a key the patch type declares clearable, and
// `null` on any other writable key is a TypeError at the JS boundary. Read-only keys are ignored whatever their value.
// Every clearable key is seeded with a value, read back set, patched to `null` and read back absent; every other
// writable key is refused with `<where> patch.<key> must not be null`.
// FORMULON_NPM_ENTRY selects the staged subpath of the WASM package: "." (default) or "./threads".

import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import { describe, it } from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';

const pkgRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const entry = process.env.FORMULON_NPM_ENTRY ?? '.';

async function loadPackage() {
  const pkg = JSON.parse(await readFile(path.join(pkgRoot, 'package.json'), 'utf8'));
  const target = pkg.exports?.[entry]?.import ?? pkg.main;
  if (!target) throw new Error('package.json has neither an "exports" import target nor "main"');
  return import(pathToFileURL(path.resolve(pkgRoot, target)).href);
}

const f = await (await loadPackage()).createFormulon();

const headerFooterTexts = ['evenFooter', 'evenHeader', 'firstFooter', 'firstHeader', 'oddFooter', 'oddHeader'];
const sparklineColors = [
  'colorAxis',
  'colorFirst',
  'colorHigh',
  'colorLast',
  'colorLow',
  'colorMarkers',
  'colorNegative',
  'colorSeries',
];

const FAMILIES = {
  'Sheet.updateView': {
    keys: [
      'freezeCols',
      'freezeRows',
      'paneTopLeft',
      'rightToLeft',
      'showFormulas',
      'showGridLines',
      'showOutlineSymbols',
      'showRowColumnHeaders',
      'showZeros',
      'splitXTwips',
      'splitYTwips',
      'tabSelected',
      'topLeft',
      'viewMode',
      'zoomPct',
    ],
    readOnly: [],
    clearable: [],
    apply: (ws, patch) => ws.updateView(patch),
  },
  'Sheet.updatePageSetup': {
    keys: [
      'fitToHeight',
      'fitToHeightStated',
      'fitToPage',
      'fitToPageStated',
      'fitToWidth',
      'fitToWidthStated',
      'orientation',
      'paperSize',
      'paperSizeStated',
      'scalePct',
      'scalePctStated',
    ],
    readOnly: ['fitToHeightStated', 'fitToPageStated', 'fitToWidthStated', 'paperSizeStated', 'scalePctStated'],
    clearable: ['orientation'],
    seed: { orientation: f.PageOrientation.Landscape },
    apply: (ws, patch) => ws.updatePageSetup(patch),
    read: (ws) => ws.getPageSetup(),
  },
  'Sheet.updatePageMargins': {
    keys: [
      'bottomIn',
      'bottomInStated',
      'footerIn',
      'footerInStated',
      'headerIn',
      'headerInStated',
      'leftIn',
      'leftInStated',
      'rightIn',
      'rightInStated',
      'topIn',
      'topInStated',
    ],
    readOnly: ['bottomInStated', 'footerInStated', 'headerInStated', 'leftInStated', 'rightInStated', 'topInStated'],
    clearable: [],
    apply: (ws, patch) => ws.updatePageMargins(patch),
  },
  'Sheet.updatePrintOptions': {
    keys: [
      'gridLines',
      'gridLinesStated',
      'headings',
      'headingsStated',
      'horizontalCentered',
      'horizontalCenteredStated',
      'verticalCentered',
      'verticalCenteredStated',
    ],
    readOnly: ['gridLinesStated', 'headingsStated', 'horizontalCenteredStated', 'verticalCenteredStated'],
    clearable: [],
    apply: (ws, patch) => ws.updatePrintOptions(patch),
  },
  'Sheet.updateHeaderFooter': {
    keys: [
      'alignWithMargins',
      'alignWithMarginsStated',
      'differentFirst',
      'differentFirstStated',
      'differentOddEven',
      'differentOddEvenStated',
      'evenFooter',
      'evenHeader',
      'firstFooter',
      'firstHeader',
      'oddFooter',
      'oddHeader',
      'scaleWithDoc',
      'scaleWithDocStated',
    ],
    readOnly: ['alignWithMarginsStated', 'differentFirstStated', 'differentOddEvenStated', 'scaleWithDocStated'],
    clearable: headerFooterTexts,
    seed: Object.fromEntries(headerFooterTexts.map((key) => [key, `&C${key}`])),
    apply: (ws, patch) => ws.updateHeaderFooter(patch),
    read: (ws) => ws.getHeaderFooter(),
  },
  'Sheet.updateFormatDefaults': {
    keys: [
      'baseColumnWidthChars',
      'customHeight',
      'defaultColumnWidthChars',
      'defaultRowHeightPt',
      'effectiveDefaultColumnWidthChars',
      'effectiveDefaultRowHeightPt',
      'effectiveVisibleRowHeightPt',
      'zeroHeight',
    ],
    readOnly: ['effectiveDefaultColumnWidthChars', 'effectiveDefaultRowHeightPt', 'effectiveVisibleRowHeightPt'],
    clearable: ['defaultColumnWidthChars', 'defaultRowHeightPt'],
    seed: { defaultColumnWidthChars: 12, defaultRowHeightPt: 20 },
    apply: (ws, patch) => ws.updateFormatDefaults(patch),
    read: (ws) => ws.getFormatDefaults(),
  },
  'Shape.update': {
    keys: [
      'adjustValues',
      'anchor',
      'description',
      'endConnection',
      'fill',
      'flipH',
      'flipV',
      'fontColor',
      'fontSizePt',
      'hidden',
      'kind',
      'line',
      'name',
      'objectId',
      'presetGeometry',
      'rotationDeg',
      'startConnection',
      'text',
      'textAlign',
      'textAnchor',
      'textBox',
      'textInsetBottomPt',
      'textInsetLeftPt',
      'textInsetRightPt',
      'textInsetTopPt',
      'textVert',
    ],
    readOnly: ['endConnection', 'kind', 'objectId', 'startConnection'],
    // `description` takes `null` on every drawing object.
    clearable: [
      'description',
      'fill',
      'fontColor',
      'fontSizePt',
      'line',
      'textAlign',
      'textAnchor',
      'textInsetBottomPt',
      'textInsetLeftPt',
      'textInsetRightPt',
      'textInsetTopPt',
      'textVert',
    ],
    seed: {
      description: 'alternative text',
      fill: { color: '#FF0000' },
      fontColor: '#0000FF',
      fontSizePt: 14,
      line: { color: '#00FF00', widthPt: 2 },
      textAlign: f.ShapeTextAlign.Center,
      textAnchor: f.ShapeTextAnchor.Center,
      textInsetBottomPt: 5,
      textInsetLeftPt: 6,
      textInsetRightPt: 7,
      textInsetTopPt: 8,
      textVert: f.ShapeTextVert.Vert,
    },
    // The text gives the character keys a run to be written to.
    setup: (ws) =>
      ws.addShape({
        presetGeometry: 'rect',
        text: 'Hello',
        anchor: { kind: f.AnchorKind.OneCell, fromRow: 2, widthEmu: 914400, heightEmu: 457200 },
      }),
    apply: (_ws, patch, shape) => shape.update(patch),
    read: (_ws, shape) => ({ ...shape.getDrawingProperties(), ...shape.getProperties() }),
  },
  'Picture.update': {
    keys: [
      'anchor',
      'bytes',
      'description',
      'flipH',
      'flipV',
      'format',
      'heightPx',
      'hidden',
      'kind',
      'name',
      'objectId',
      'rotationDeg',
      'widthPx',
    ],
    readOnly: ['bytes', 'format', 'heightPx', 'kind', 'objectId', 'widthPx'],
    clearable: ['description'],
    seed: { description: 'alternative text' },
    setup: (ws) =>
      ws.addPicture(
        Uint8Array.from(
          atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='),
          (c) => c.charCodeAt(0),
        ),
      ),
    apply: (_ws, patch, picture) => picture.update(patch),
    read: (_ws, picture) => picture.getDrawingProperties(),
  },
  'Sheet.updateProtectedRange': {
    keys: [
      'algorithmName',
      'hashValue',
      'legacyPasswordHash',
      'name',
      'ranges',
      'saltValue',
      'securityDescriptor',
      'spinCount',
    ],
    readOnly: [],
    clearable: ['algorithmName', 'hashValue', 'legacyPasswordHash', 'saltValue', 'securityDescriptor'],
    // A clearable key is given a value first, and reads back absent after `null`.
    seed: {
      algorithmName: 'SHA-512',
      hashValue: 'aA==',
      legacyPasswordHash: 'CC1A',
      saltValue: 'cw==',
      securityDescriptor: 'O:WDG:WD',
    },
    setup: (ws) =>
      ws.addProtectedRange({
        name: 'Totals',
        ranges: [{ firstRow: 1, firstCol: 1, lastRow: 2, lastCol: 2 }],
      }),
    apply: (ws, patch) => ws.updateProtectedRange(0, patch),
    read: (ws) => ws.listProtectedRanges()[0],
  },
  'Sheet.updateSparklineGroup': {
    keys: [
      ...sparklineColors,
      'dateAxis',
      'dateAxisRange',
      'displayHidden',
      'displayXAxis',
      'emptyCellsAs',
      'first',
      'high',
      'id',
      'last',
      'lineWidthPt',
      'low',
      'manualMax',
      'manualMin',
      'markers',
      'maxAxisType',
      'minAxisType',
      'negative',
      'rightToLeft',
      'sparklines',
      'type',
    ],
    readOnly: ['id'],
    clearable: [...sparklineColors, 'dateAxisRange', 'manualMax', 'manualMin'],
    seed: {
      ...Object.fromEntries(sparklineColors.map((key) => [key, '#FF0000'])),
      dateAxisRange: 'Sheet1!A2:D2',
      manualMax: 9,
      manualMin: -1.5,
    },
    // A date axis range is stored with the date axis switched on.
    seedPatch: (key, value) => (key === 'dateAxisRange' ? { dateAxis: true, [key]: value } : { [key]: value }),
    setup: (ws) => ws.addSparklineGroup({ sparklines: [{ source: 'Sheet1!A1:D1', location: 'F1' }] }),
    apply: (ws, patch, id) => ws.updateSparklineGroup(id, patch),
    read: (ws) => ws.listSparklineGroups()[0],
  },
};

/** Runs `body` on a fresh default workbook's first sheet and disposes the workbook. */
function withSheet(body) {
  const wb = f.Workbook.createDefault();
  try {
    return body(wb.sheet(0));
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

for (const [where, family] of Object.entries(FAMILIES)) {
  const writable = family.keys.filter((key) => !family.readOnly.includes(key));
  describe(`${where}: null on a patch key`, () => {
    it('names only clearable keys that are writable keys of the patch', () => {
      for (const key of family.clearable) assert.ok(writable.includes(key), `${key} is not a writable key`);
    });

    it('seeds and reads every clearable key', () => {
      for (const key of family.clearable) {
        assert.notEqual(family.seed?.[key], undefined, `${key} has no seed`);
        assert.equal(typeof family.read, 'function', `${where} has no reader`);
      }
    });

    for (const key of writable) {
      const clearable = family.clearable.includes(key);
      it(clearable ? `${key} accepts null and clears` : `${key} refuses null with a TypeError`, () => {
        withSheet((ws) => {
          const handle = family.setup?.(ws);
          if (clearable) {
            family.apply(ws, family.seedPatch?.(key, family.seed[key]) ?? { [key]: family.seed[key] }, handle);
            assert.notEqual(family.read(ws, handle)[key] ?? null, null, `${key} was not stored`);
            family.apply(ws, { [key]: null }, handle);
            assert.equal(family.read(ws, handle)[key] ?? null, null, `null did not clear ${key}`);
          } else {
            const message = `${where} patch.${key} must not be null`;
            assert.throws(() => family.apply(ws, { [key]: null }, handle), { name: 'TypeError', message });
          }
        });
      });
    }
  });
}
