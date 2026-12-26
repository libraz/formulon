// Shape flips, picture rotation and flips, and rotation stored as given, on the public entry.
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

const PNG_1X1 = Uint8Array.from(
  atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='),
  (c) => c.charCodeAt(0),
);

function withSheet(body) {
  const wb = f.Workbook.createDefault();
  try {
    return body(wb.sheet(0), wb);
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

const expectTypeError = (fn) => assert.throws(fn, (e) => e instanceof TypeError, 'expected a TypeError');
const expectCode = (fn, code) =>
  assert.throws(fn, (e) => {
    assert.equal(e.name, 'FormulonError', `expected a FormulonError, got ${e}`);
    assert.equal(e.code, code, `code ${e.code}`);
    return true;
  });
const box = { fromRow: 1, fromCol: 1, toRow: 5, toCol: 4 };
const formats = () => [f.WorkbookFormat.Xlsx, f.WorkbookFormat.Xlsb];

describe('shape flips and raw rotation', () => {
  it('flipH and flipV read false until set, and a patch to false clears them', () => {
    withSheet((ws) => {
      const plain = ws.addShape({ anchor: box });
      assert.equal(plain.getProperties().flipH, false);
      assert.equal(plain.getProperties().flipV, false);
      const shape = ws.addShape({ anchor: box, flipH: true });
      assert.equal(shape.getProperties().flipH, true);
      assert.equal(shape.getProperties().flipV, false);
      shape.update({ flipV: true, flipH: false });
      assert.equal(shape.getProperties().flipH, false);
      assert.equal(shape.getProperties().flipV, true);
      shape.update({ flipV: true });
      assert.equal(shape.getProperties().flipV, true);
    });
  });

  it('a connector takes flips too', () => {
    withSheet((ws) => {
      const line = ws.addShape({
        presetGeometry: 'straightConnector1',
        anchor: { kind: f.AnchorKind.OneCell, fromRow: 1, widthEmu: 914400, heightEmu: 457200 },
        flipV: true,
      });
      assert.equal(line.getProperties().kind, f.DrawingObjectKind.Connector);
      assert.equal(line.getProperties().flipV, true);
    });
  });

  it('null on add reads as omitted; null or a non-boolean flip is a TypeError on update', () => {
    withSheet((ws) => {
      const shape = ws.addShape({ anchor: box });
      for (const key of ['flipH', 'flipV']) {
        assert.equal(ws.addShape({ anchor: box, [key]: null }).getProperties()[key], false);
        expectTypeError(() => shape.update({ [key]: null }));
        expectTypeError(() => shape.update({ [key]: 'yes' }));
        expectTypeError(() => shape.update({ [key]: 1 }));
      }
      assert.equal(shape.getProperties().flipH, false);
    });
  });

  it('rotationDeg is stored as given and round-trips through both save formats', () => {
    withSheet((ws, wb) => {
      const shape = ws.addShape({ anchor: box, rotationDeg: 360, flipH: true });
      assert.equal(shape.getProperties().rotationDeg, 360);
      shape.update({ rotationDeg: -90 });
      assert.equal(shape.getProperties().rotationDeg, -90);
      shape.update({ rotationDeg: 400 });
      assert.equal(shape.getProperties().rotationDeg, 400);
      shape.update({ rotationDeg: -30, flipV: true });
      for (const format of formats()) {
        const loaded = f.Workbook.load(wb.save(format));
        try {
          const props = loaded.sheet(0).shape(shape.objectId).getProperties();
          assert.equal(props.rotationDeg, -30, `format ${format}`);
          assert.equal(props.flipH, true, `format ${format}`);
          assert.equal(props.flipV, true, `format ${format}`);
        } finally {
          loaded.dispose();
        }
      }
      shape.update({ rotationDeg: 0 });
      assert.equal(shape.getProperties().rotationDeg, 0);
    });
  });

  it('a rotation that is not finite or does not fit 1/60000 degree in an int32 is refused', () => {
    withSheet((ws) => {
      const shape = ws.addShape({ anchor: box, rotationDeg: 10 });
      for (const bad of [35792, -35792, 1e12]) {
        expectCode(() => shape.update({ rotationDeg: bad }), f.StatusCode.InvalidArgument);
        expectCode(() => ws.addShape({ anchor: box, rotationDeg: bad }), f.StatusCode.InvalidArgument);
      }
      for (const bad of [Number.NaN, Number.POSITIVE_INFINITY]) {
        assert.throws(() => shape.update({ rotationDeg: bad }));
      }
      assert.equal(shape.getProperties().rotationDeg, 10);
      shape.update({ rotationDeg: 35791 });
      assert.equal(shape.getProperties().rotationDeg, 35791);
    });
  });
});

describe('picture rotation and flips', () => {
  it('a new picture is unrotated and unflipped, and its properties keep the image keys', () => {
    withSheet((ws) => {
      const props = ws.addPicture(PNG_1X1).getProperties();
      assert.equal(props.rotationDeg, 0);
      assert.equal(props.flipH, false);
      assert.equal(props.flipV, false);
      assert.equal(props.widthPx, 1);
      assert.deepEqual(props.bytes, PNG_1X1);
    });
  });

  it('update sets the transform, keeps the anchor and applies beside the common keys', () => {
    withSheet((ws) => {
      const picture = ws.addPicture(PNG_1X1, { anchor: { kind: f.AnchorKind.OneCell, fromRow: 2, fromCol: 3 } });
      const before = picture.getDrawingProperties().anchor;
      picture.update({ rotationDeg: -90, flipH: true });
      assert.deepEqual(picture.getDrawingProperties().anchor, before);
      let props = picture.getProperties();
      assert.equal(props.rotationDeg, -90);
      assert.equal(props.flipH, true);
      assert.equal(props.flipV, false);
      picture.update({ rotationDeg: 360, flipH: false, flipV: true, name: 'Turned' });
      props = picture.getProperties();
      assert.equal(props.rotationDeg, 360);
      assert.equal(props.flipH, false);
      assert.equal(props.flipV, true);
      assert.equal(picture.name, 'Turned');
      // A read record passes back; the image keys are ignored.
      picture.update(props);
      assert.equal(picture.getProperties().rotationDeg, 360);
    });
  });

  it('the transform survives a save and reload in both formats', () => {
    withSheet((ws, wb) => {
      const picture = ws.addPicture(PNG_1X1);
      picture.update({ rotationDeg: 45, flipH: true, flipV: true });
      for (const format of formats()) {
        const loaded = f.Workbook.load(wb.save(format));
        try {
          const props = loaded.sheet(0).picture(picture.objectId).getProperties();
          assert.equal(props.rotationDeg, 45, `format ${format}`);
          assert.equal(props.flipH, true, `format ${format}`);
          assert.equal(props.flipV, true, `format ${format}`);
        } finally {
          loaded.dispose();
        }
      }
    });
  });

  it('null, a non-number rotation, a non-boolean flip and an unknown key are a TypeError', () => {
    withSheet((ws) => {
      const picture = ws.addPicture(PNG_1X1);
      expectTypeError(() => picture.update({ rotationDeg: null }));
      expectTypeError(() => picture.update({ rotationDeg: '90' }));
      expectTypeError(() => picture.update({ flipH: null }));
      expectTypeError(() => picture.update({ flipV: 'yes' }));
      expectTypeError(() => picture.update({ presetGeometry: 'rect' }));
      assert.equal(picture.getProperties().rotationDeg, 0);
    });
  });

  it('a rotation that does not fit is InvalidArgument and changes nothing', () => {
    withSheet((ws) => {
      const picture = ws.addPicture(PNG_1X1);
      picture.update({ rotationDeg: 20 });
      for (const bad of [35792, -35792]) {
        expectCode(() => picture.update({ rotationDeg: bad, name: 'Never' }), f.StatusCode.InvalidArgument);
      }
      assert.throws(() => picture.update({ rotationDeg: Number.NaN }));
      assert.equal(picture.getProperties().rotationDeg, 20);
      assert.notEqual(picture.name, 'Never');
    });
  });
});

describe('shape adjust values, text direction and connections', () => {
  const callout = (ws, extra = {}) => ws.addShape({ anchor: box, presetGeometry: 'wedgeRectCallout', ...extra });

  it('adjustValues reads by guide name and is empty without any', () => {
    withSheet((ws) => {
      assert.deepEqual(ws.addShape({ anchor: box }).getProperties().adjustValues, {});
      const shape = callout(ws, { adjustValues: { adj1: -20833, adj2: 62500 } });
      assert.deepEqual(shape.getProperties().adjustValues, { adj1: -20833, adj2: 62500 });
    });
  });

  it('a patch merges by name: a number sets, null removes, a guide not named is kept', () => {
    withSheet((ws) => {
      const shape = callout(ws, { adjustValues: { adj1: 1000, adj2: 2000 } });
      shape.update({ adjustValues: { adj1: 5000, adj2: null } });
      assert.deepEqual(shape.getProperties().adjustValues, { adj1: 5000 });
      shape.update({ adjustValues: { adj2: 16667 } });
      assert.deepEqual(shape.getProperties().adjustValues, { adj1: 5000, adj2: 16667 });
      shape.update({ adjustValues: {} });
      assert.deepEqual(shape.getProperties().adjustValues, { adj1: 5000, adj2: 16667 });
    });
  });

  it('adjustValues survive a save and reload in both formats', () => {
    withSheet((ws, wb) => {
      const shape = callout(ws, { adjustValues: { adj1: 1234 } });
      for (const format of formats()) {
        const loaded = f.Workbook.load(wb.save(format));
        try {
          const props = loaded.sheet(0).shape(shape.objectId).getProperties();
          assert.deepEqual(props.adjustValues, { adj1: 1234 }, `format ${format}`);
        } finally {
          loaded.dispose();
        }
      }
    });
  });

  it('a null map on add reads as omitted; null on update, a non-number value, a malformed name and more than 64 guides are refused', () => {
    withSheet((ws) => {
      const shape = callout(ws);
      assert.deepEqual({ ...callout(ws, { adjustValues: null }).getProperties().adjustValues }, {});
      expectTypeError(() => shape.update({ adjustValues: null }));
      expectTypeError(() => callout(ws, { adjustValues: { adj1: null } }));
      expectTypeError(() => callout(ws, { adjustValues: { adj1: 'wide' } }));
      expectCode(() => callout(ws, { adjustValues: { '': 1 } }), f.StatusCode.InvalidArgument);
      expectCode(() => shape.update({ adjustValues: { '1adj': 1 } }), f.StatusCode.InvalidArgument);
      // A name the preset does not define, and any name on a preset without adjust guides.
      expectCode(() => shape.update({ adjustValues: { adj3: 1 } }), f.StatusCode.InvalidArgument);
      expectCode(() => ws.addShape({ anchor: box, adjustValues: { adj: 1 } }), f.StatusCode.InvalidArgument);
      const many = Object.fromEntries(Array.from({ length: 65 }, (_, i) => [`g${i}`, i]));
      expectCode(() => callout(ws, { adjustValues: many }), f.StatusCode.SecurityResourceLimit);
      expectCode(() => shape.update({ adjustValues: many }), f.StatusCode.SecurityResourceLimit);
      assert.deepEqual(shape.getProperties().adjustValues, {});
    });
  });

  it('textVert is null until set, applies on add and update, and null clears it', () => {
    withSheet((ws) => {
      assert.equal(ws.addShape({ anchor: box }).getProperties().textVert, null);
      const shape = ws.addShape({ anchor: box, textVert: f.ShapeTextVert.Vert270 });
      assert.equal(shape.getProperties().textVert, f.ShapeTextVert.Vert270);
      shape.update({ textVert: f.ShapeTextVert.EaVert });
      assert.equal(shape.getProperties().textVert, f.ShapeTextVert.EaVert);
      shape.update({ textVert: f.ShapeTextVert.Horz });
      assert.equal(shape.getProperties().textVert, f.ShapeTextVert.Horz);
      shape.update({ textVert: null });
      assert.equal(shape.getProperties().textVert, null);
    });
  });

  it('textVert on add states none for null and is InvalidArgument out of range or on a connector', () => {
    withSheet((ws) => {
      assert.equal(ws.addShape({ anchor: box, textVert: null }).getProperties().textVert, null);
      expectCode(() => ws.addShape({ anchor: box, textVert: 7 }), f.StatusCode.InvalidArgument);
      const line = { anchor: box, presetGeometry: 'straightConnector1' };
      expectCode(() => ws.addShape({ ...line, textVert: f.ShapeTextVert.Vert }), f.StatusCode.InvalidArgument);
      const connector = ws.addShape(line);
      expectCode(() => connector.update({ textVert: f.ShapeTextVert.Vert }), f.StatusCode.InvalidArgument);
      assert.equal(connector.getProperties().textVert, null);
    });
  });

  it('textVert survives a save and reload in both formats', () => {
    withSheet((ws, wb) => {
      const shape = ws.addShape({ anchor: box, textVert: f.ShapeTextVert.WordArtVertRtl });
      for (const format of formats()) {
        const loaded = f.Workbook.load(wb.save(format));
        try {
          const props = loaded.sheet(0).shape(shape.objectId).getProperties();
          assert.equal(props.textVert, f.ShapeTextVert.WordArtVertRtl, `format ${format}`);
        } finally {
          loaded.dispose();
        }
      }
    });
  });

  it('a shape and a free connector read no connection, and the read keys are ignored on update', () => {
    withSheet((ws) => {
      const shape = ws.addShape({ anchor: box });
      const connector = ws.addShape({ anchor: box, presetGeometry: 'straightConnector1' });
      for (const object of [shape, connector]) {
        const props = object.getProperties();
        assert.equal(props.startConnection, null);
        assert.equal(props.endConnection, null);
        object.update({ startConnection: null, endConnection: { objectId: 1, siteIndex: 0 } });
      }
    });
  });
});

const TEXT_KEYS = [
  'textAnchor',
  'textAlign',
  'textInsetLeftPt',
  'textInsetTopPt',
  'textInsetRightPt',
  'textInsetBottomPt',
  'fontSizePt',
  'fontColor',
];
const RED_TEXT = { base: { kind: f.ColorKind.Rgb, argb: 0xffff0000, theme: 0, tint: 0, indexed: 0 } };
const textKeys = (props) => Object.fromEntries(TEXT_KEYS.map((key) => [key, props[key]]));
const argbOf = (color) => color.resolved.argb >>> 0;

describe('shape text properties', () => {
  it('a default shape reads the body Excel writes, a text box no alignment and a connector nothing', () => {
    withSheet((ws) => {
      const shape = textKeys(ws.addShape({ anchor: box }).getProperties());
      assert.equal(shape.textAnchor, f.ShapeTextAnchor.Top);
      assert.equal(shape.textAlign, f.ShapeTextAlign.Left);
      assert.equal(shape.fontSizePt, 11);
      assert.equal(shape.fontColor, null);
      for (const key of ['textInsetLeftPt', 'textInsetTopPt', 'textInsetRightPt', 'textInsetBottomPt']) {
        assert.equal(shape[key], null, key);
      }

      const textBox = ws.addShape({ anchor: box, textBox: true }).getProperties();
      assert.equal(textBox.textVert, f.ShapeTextVert.Horz);
      assert.equal(textBox.textAlign, null);

      const connector = ws.addShape({ anchor: box, presetGeometry: 'straightConnector1' }).getProperties();
      assert.deepEqual(textKeys(connector), Object.fromEntries(TEXT_KEYS.map((key) => [key, null])));
    });
  });

  it('every key is stated on add, read back, replaced on update and cleared by null', () => {
    withSheet((ws) => {
      const shape = ws.addShape({
        anchor: box,
        textAnchor: f.ShapeTextAnchor.Center,
        textAlign: f.ShapeTextAlign.Right,
        textInsetLeftPt: 1.5,
        textInsetTopPt: 2.5,
        textInsetRightPt: 3.5,
        textInsetBottomPt: 4.5,
        fontSizePt: 14,
        fontColor: RED_TEXT,
      });
      let props = shape.getProperties();
      assert.equal(props.textAnchor, f.ShapeTextAnchor.Center);
      assert.equal(props.textAlign, f.ShapeTextAlign.Right);
      assert.deepEqual(
        [props.textInsetLeftPt, props.textInsetTopPt, props.textInsetRightPt, props.textInsetBottomPt],
        [1.5, 2.5, 3.5, 4.5],
      );
      assert.equal(props.fontSizePt, 14);
      assert.equal(props.fontColor.base.argb >>> 0, 0xffff0000);
      assert.equal(argbOf(props.fontColor), 0xffff0000);

      shape.update({
        textAnchor: f.ShapeTextAnchor.Bottom,
        textAlign: f.ShapeTextAlign.JustifyLow,
        textInsetLeftPt: -1,
        fontSizePt: 10.557,
      });
      props = shape.getProperties();
      assert.equal(props.textAnchor, f.ShapeTextAnchor.Bottom);
      assert.equal(props.textAlign, f.ShapeTextAlign.JustifyLow);
      assert.equal(props.textInsetLeftPt, -1);
      assert.equal(props.textInsetTopPt, 2.5);
      assert.equal(props.fontSizePt, 10.56);

      for (const key of TEXT_KEYS) {
        shape.update({ [key]: null });
        assert.equal(shape.getProperties()[key], null, key);
      }
    });
  });

  it('a colour string or a Color is a font colour as the base form is', () => {
    withSheet((ws) => {
      const wrapped = ws.addShape({ anchor: box, fontColor: RED_TEXT }).getProperties().fontColor;
      const added = ws.addShape({ anchor: box, fontColor: '#FF0000' });
      assert.deepEqual(added.getProperties().fontColor, wrapped);
      const patched = ws.addShape({ anchor: box });
      patched.update({ fontColor: '#FF0000' });
      assert.deepEqual(patched.getProperties().fontColor, wrapped);
      patched.update({ fontColor: null });
      patched.update({ fontColor: RED_TEXT.base });
      assert.deepEqual(patched.getProperties().fontColor, wrapped);
      expectTypeError(() => ws.addShape({ anchor: box, fontColor: 5 }));
      expectTypeError(() => patched.update({ fontColor: 'red' }));
    });
  });

  it('the keys survive a save and reload in both formats', () => {
    withSheet((ws, wb) => {
      const shape = ws.addShape({
        anchor: box,
        textAnchor: f.ShapeTextAnchor.Distributed,
        textAlign: f.ShapeTextAlign.Distributed,
        textInsetBottomPt: 6,
        fontSizePt: 18,
        fontColor: RED_TEXT,
      });
      const want = textKeys(shape.getProperties());
      for (const format of formats()) {
        const loaded = f.Workbook.load(wb.save(format));
        try {
          const got = textKeys(loaded.sheet(0).shape(shape.objectId).getProperties());
          assert.equal(got.textAnchor, want.textAnchor, `format ${format}`);
          assert.equal(got.textAlign, want.textAlign, `format ${format}`);
          assert.equal(got.textInsetBottomPt, 6, `format ${format}`);
          assert.equal(got.fontSizePt, 18, `format ${format}`);
          assert.equal(got.fontColor.base.argb >>> 0, 0xffff0000, `format ${format}`);
        } finally {
          loaded.dispose();
        }
      }
    });
  });

  it('updating a shape with its own properties changes nothing', () => {
    withSheet((ws) => {
      const shapes = [
        ws.addShape({ anchor: box, text: 'Hello' }),
        ws.addShape({ anchor: box, textBox: true, text: 'Box', textAlign: f.ShapeTextAlign.Center }),
        ws.addShape({ anchor: box, presetGeometry: 'straightConnector1' }),
      ];
      for (const shape of shapes) {
        const before = shape.getProperties();
        shape.update(before);
        assert.deepEqual(shape.getProperties(), before);
      }
    });
  });

  it('a connector refuses a text key that differs from what it reads and takes the null it reads', () => {
    withSheet((ws) => {
      const connector = ws.addShape({ anchor: box, presetGeometry: 'straightConnector1' });
      for (const patch of [
        { textAnchor: f.ShapeTextAnchor.Center },
        { textAlign: f.ShapeTextAlign.Right },
        { textInsetLeftPt: 1 },
        { fontSizePt: 14 },
        { fontColor: RED_TEXT },
      ]) {
        expectCode(() => connector.update(patch), f.StatusCode.InvalidArgument);
      }
      connector.update({ textAnchor: null, fontColor: null });
      assert.deepEqual(textKeys(connector.getProperties()), Object.fromEntries(TEXT_KEYS.map((key) => [key, null])));
    });
  });

  it('an enum out of its range is InvalidArgument and a number of the wrong type is a TypeError', () => {
    withSheet((ws) => {
      const shape = ws.addShape({ anchor: box });
      expectCode(() => shape.update({ textAnchor: 5 }), f.StatusCode.InvalidArgument);
      expectCode(() => shape.update({ textAlign: 7 }), f.StatusCode.InvalidArgument);
      expectCode(() => shape.update({ fontSizePt: 0 }), f.StatusCode.InvalidArgument);
      expectCode(() => shape.update({ fontSizePt: 4000.004 }), f.StatusCode.InvalidArgument);
      expectCode(() => shape.update({ textInsetTopPt: Number.NaN }), f.StatusCode.InvalidArgument);
      expectTypeError(() => shape.update({ textAnchor: '1' }));
      expectTypeError(() => shape.update({ fontSizePt: true }));
      assert.equal(shape.getProperties().textAnchor, f.ShapeTextAnchor.Top);
    });
  });
});

describe('shape effective style', () => {
  it('a default shape draws the accent fill and line with the light minor font', () => {
    withSheet((ws) => {
      const style = ws.addShape({ anchor: box }).getEffectiveStyle();
      assert.equal(style.fill.none, false);
      assert.equal(style.fill.other, false);
      assert.equal(argbOf(style.fill.color), 0xff156082);
      assert.equal(style.line.none, false);
      assert.equal(argbOf(style.line.color), 0xff042433);
      assert.equal(style.line.widthPt, 1.5);
      assert.equal(style.fontScheme, f.FontScheme.Minor);
      assert.equal(argbOf(style.fontColor), 0xffffffff);
      assert.equal(style.fontSizePt, 11);
    });
  });

  it('a text box is white with a grey 0.75 pt line and a connector has no fill', () => {
    withSheet((ws) => {
      const textBox = ws.addShape({ anchor: box, textBox: true }).getEffectiveStyle();
      assert.equal(argbOf(textBox.fill.color), 0xffffffff);
      assert.equal(argbOf(textBox.line.color), 0xffbcbcbc);
      assert.equal(textBox.line.widthPt, 0.75);

      const connector = ws.addShape({ anchor: box, presetGeometry: 'straightConnector1' }).getEffectiveStyle();
      assert.equal(connector.fill.none, true);
      assert.equal(connector.line.none, false);
      assert.equal(argbOf(connector.line.color), 0xff156082);
      assert.equal(connector.line.widthPt, 1.5);
    });
  });

  it('an explicit paint overrides the style', () => {
    withSheet((ws) => {
      const shape = ws.addShape({ anchor: box, fill: { color: '#FF0000' }, line: { none: true } });
      const style = shape.getEffectiveStyle();
      assert.equal(argbOf(style.fill.color), 0xffff0000);
      assert.equal(style.line.none, true);
      assert.equal(style.line.widthPt, null);
    });
  });

  it('the stated font size and colour win over the style', () => {
    withSheet((ws) => {
      const shape = ws.addShape({ anchor: box, text: 'Hi', fontSizePt: 20, fontColor: RED_TEXT });
      const style = shape.getEffectiveStyle();
      assert.equal(style.fontSizePt, 20);
      assert.equal(argbOf(style.fontColor), 0xffff0000);
    });
  });
});
