import assert from 'node:assert/strict';
import { deflateSync } from 'node:zlib';
import {
  AnchorEditAs,
  AnchorKind,
  ChartPlotType,
  ColorKind,
  DrawingObjectKind,
  FontScheme,
  ImageFormat,
  ShapeTextAlign,
  ShapeTextAnchor,
  ShapeTextVert,
  StatusCode,
} from '../../packages/npm/common.mjs';
import { expectFailure, readZipEntryText, zipNames, zipStore } from './smoke_support.mjs';

const EMU_PER_PX = 9525;

function crc32(buf) {
  let c = ~0;
  for (const b of buf) {
    c ^= b;
    for (let k = 0; k < 8; k += 1) c = (c >>> 1) ^ (0xedb88320 & -(c & 1));
  }
  return ~c >>> 0;
}

function chunk(type, data) {
  const out = Buffer.alloc(12 + data.length);
  out.writeUInt32BE(data.length, 0);
  out.write(type, 4, 'latin1');
  data.copy(out, 8);
  out.writeUInt32BE(crc32(out.subarray(4, 8 + data.length)), 8 + data.length);
  return out;
}

// A solid-colour 8-bit RGB PNG of the given pixel size.
function makePng(width, height) {
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8;
  ihdr[9] = 2;
  const raw = Buffer.alloc((1 + width * 3) * height, 0x7f);
  for (let y = 0; y < height; y += 1) raw[y * (1 + width * 3)] = 0;
  return new Uint8Array(
    Buffer.concat([
      Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
      chunk('IHDR', ihdr),
      chunk('IDAT', deflateSync(raw)),
      chunk('IEND', Buffer.alloc(0)),
    ]),
  );
}

function withWorkbook(Module, fn) {
  const wb = Module.Workbook.createDefault();
  try {
    fn(wb);
  } finally {
    wb.dispose();
  }
}

export function registerDrawing(Module, test) {
  test('drawing enums keep their C ordinals', () => {
    assert.equal(ImageFormat.Bmp, 4);
    assert.equal(DrawingObjectKind.GraphicFrame, 5);
    assert.equal(DrawingObjectKind.Other, 6);
    assert.equal(AnchorKind.Default, 0);
    assert.equal(AnchorKind.Absolute, 3);
    assert.equal(AnchorEditAs.Default, 0);
    assert.equal(AnchorEditAs.OneCell, 1);
    assert.equal(AnchorEditAs.OneCell, AnchorKind.OneCell);
  });

  test('getImageInfo reports the format and pixel size, and rejects non-images', () => {
    const info = Module.getImageInfo(makePng(3, 2));
    assert.equal(info.format, ImageFormat.Png);
    assert.equal(info.widthPx, 3);
    assert.equal(info.heightPx, 2);
    expectFailure(() => Module.getImageInfo(new Uint8Array([1, 2, 3, 4])));
  });

  test('addImage, listDrawingObjects, getPicture and removeDrawing round-trip through save and load', () => {
    withWorkbook(Module, (wb) => {
      const png = makePng(4, 3);
      assert.equal(wb.listDrawingObjects(0).length, 0);
      wb.listDrawingObjects(0);

      const ins = wb.addImage(0, png, {
        name: 'Logo',
        description: 'alt text',
        anchor: { fromRow: 2, fromCol: 1, fromColOffsetEmu: 100 },
      });
      assert.ok(ins > 0);

      const check = (book) => {
        const list = book.listDrawingObjects(0);
        assert.equal(list.length, 1);
        const o = list[0];
        assert.equal(o.objectId, ins);
        assert.equal(o.kind, DrawingObjectKind.Picture);
        assert.equal(o.anchor.kind, AnchorKind.OneCell);
        assert.equal(o.anchor.fromRow, 2);
        assert.equal(o.anchor.fromCol, 1);
        assert.equal(o.anchor.fromColOffsetEmu, 100);
        assert.equal(o.anchor.widthEmu, 4 * EMU_PER_PX);
        assert.equal(o.anchor.heightEmu, 3 * EMU_PER_PX);
        assert.equal(o.hidden, false);
        assert.equal(o.name, 'Logo');
        assert.equal(o.description, 'alt text');
        const found = book.getPicture(0, o.objectId);
        const img = found;
        assert.equal(img.format, ImageFormat.Png);
        assert.equal(img.widthPx, 4);
        assert.equal(img.heightPx, 3);
        assert.ok(img.bytes instanceof Uint8Array);
        assert.deepEqual(Buffer.from(img.bytes), Buffer.from(png));
      };
      check(wb);

      const saved = wb.save();
      const loaded = Module.Workbook.load(saved);
      try {
        check(loaded);
        loaded.removeDrawingObject(0, ins);
        assert.equal(loaded.listDrawingObjects(0).length, 0);
        assert.equal(loaded.getPicture(0, ins), null);
        expectFailure(() => loaded.removeDrawingObject(0, ins), StatusCode.NotFound);
      } finally {
        loaded.dispose();
      }
    });
  });

  test('insertImage honours a two-cell anchor, an explicit size and the editAs mode', () => {
    withWorkbook(Module, (wb) => {
      const ins = wb.addImage(0, makePng(2, 2), {
        anchor: {
          kind: AnchorKind.TwoCell,
          editAs: AnchorEditAs.OneCell,
          widthEmu: 2 * EMU_PER_PX * 10,
          heightEmu: EMU_PER_PX * 20,
        },
      });
      const o = wb.listDrawingObjects(0)[0];
      assert.equal(o.anchor.kind, AnchorKind.TwoCell);
      assert.equal(o.anchor.editAs, AnchorEditAs.OneCell);
      assert.equal(o.anchor.widthEmu, 2 * EMU_PER_PX * 10);
      assert.equal(o.anchor.heightEmu, EMU_PER_PX * 20);
      // Default names count from 1 (the id is one ahead) with the profile's word.
      assert.equal(o.name, `Picture ${ins - 1}`);
    });
  });

  test('image calls throw on failure and return null for a missing image', () => {
    withWorkbook(Module, (wb) => {
      expectFailure(() => wb.addImage(0, new Uint8Array([1, 2, 3, 4])));
      expectFailure(() => wb.addImage(99, makePng(1, 1)));
      expectFailure(() => wb.addImage(0, makePng(1, 1), { anchor: { kind: AnchorKind.Absolute } }));
      expectFailure(() => wb.listDrawingObjects(99));
      assert.equal(wb.getPicture(0, 12345), null);
    });
  });

  test('updateDrawing merges an anchor patch per key and keeps the object id', () => {
    withWorkbook(Module, (wb) => {
      const ins = wb.addImage(0, makePng(4, 3), { name: 'Logo', anchor: { fromRow: 1, fromCol: 1 } });
      wb.updateDrawing(0, ins, { anchor: { fromRow: 5, fromRowOffsetEmu: 1000 } });
      let o = wb.listDrawingObjects(0)[0];
      assert.equal(o.objectId, ins);
      assert.equal(o.name, 'Logo');
      assert.equal(o.anchor.kind, AnchorKind.OneCell);
      assert.equal(o.anchor.fromRow, 5);
      assert.equal(o.anchor.fromCol, 1);
      assert.equal(o.anchor.fromRowOffsetEmu, 1000);
      assert.equal(o.anchor.widthEmu, 4 * EMU_PER_PX);

      wb.updateDrawing(0, ins, {
        anchor: { kind: AnchorKind.TwoCell, editAs: AnchorEditAs.OneCell, toRow: 9, toCol: 6 },
      });
      o = wb.listDrawingObjects(0)[0];
      assert.equal(o.anchor.kind, AnchorKind.TwoCell);
      assert.equal(o.anchor.editAs, AnchorEditAs.OneCell);
      assert.equal(o.anchor.fromRow, 5);
      assert.equal(o.anchor.toRow, 9);
      assert.equal(o.anchor.toCol, 6);

      expectFailure(() => wb.updateDrawing(0, ins, { anchor: { widthEmu: 1 } }), StatusCode.InvalidArgument);
      expectFailure(() => wb.updateDrawing(0, 9999, {}), StatusCode.NotFound);
      assert.throws(() => wb.updateDrawing(0, ins, { anchor: { fromRow: 'x' } }), TypeError);
      assert.throws(() => wb.updateDrawing(0, ins, { anchor: { fromRow: null } }), TypeError);
    });
  });

  test('updateDrawing sets name, description and hidden on any drawing object', () => {
    withWorkbook(Module, (wb) => {
      const ins = wb.addImage(0, makePng(2, 2), { name: 'A', description: 'alt' });
      wb.updateDrawing(0, ins, { name: 'B', description: 'new', hidden: true });
      let o = wb.getDrawingObject(0, ins);
      assert.equal(o.name, 'B');
      assert.equal(o.description, 'new');
      assert.equal(o.hidden, true);
      wb.updateDrawing(0, ins, { description: null, hidden: false });
      o = wb.getDrawingObject(0, ins);
      assert.equal(o.description, null);
      assert.equal(o.hidden, false);
      assert.throws(() => wb.updateDrawing(0, ins, { name: null }), TypeError);
      assert.throws(() => wb.updateDrawing(0, ins, { hidden: null }), TypeError);
    });
  });

  test('setDrawingZOrder reorders pictures in listDrawingObjects order', () => {
    withWorkbook(Module, (wb) => {
      const a = wb.addImage(0, makePng(2, 2), { anchor: { fromRow: 0 } });
      const b = wb.addImage(0, makePng(2, 2), { anchor: { fromRow: 3 } });
      const c = wb.addImage(0, makePng(2, 2), { anchor: { fromRow: 6 } });
      const ids = () => Array.from(wb.listDrawingObjects(0), (o) => o.objectId);
      assert.deepEqual(ids(), [a, b, c]);
      wb.setDrawingZOrder(0, c, 0);
      assert.deepEqual(ids(), [c, a, b]);
      expectFailure(() => wb.setDrawingZOrder(0, c, 3));
      expectFailure(() => wb.setDrawingZOrder(0, 9999, 0));
      assert.deepEqual(ids(), [c, a, b]);
    });
  });

  test('snapshotDrawing and restoreDrawing bring back a removed, moved or copied picture', () => {
    withWorkbook(Module, (wb) => {
      const png = makePng(4, 3);
      const a = wb.addImage(0, png, { name: 'A', anchor: { fromRow: 1 } });
      const b = wb.addImage(0, makePng(2, 2), { name: 'B', anchor: { fromRow: 4 } });
      const snap = wb.snapshotDrawing(0, a);
      assert.ok(snap instanceof Uint8Array);
      assert.ok(snap.length > 0);
      const ids = () => Array.from(wb.listDrawingObjects(0), (o) => o.objectId);

      wb.removeDrawingObject(0, a);
      const restored = wb.restoreDrawing(0, snap);
      assert.equal(restored, a);
      assert.deepEqual(ids(), [a, b]);
      assert.deepEqual(Buffer.from(wb.getPicture(0, a).bytes), Buffer.from(png));

      wb.updateDrawing(0, a, { anchor: { fromRow: 9 } });
      wb.setDrawingZOrder(0, a, 1);
      wb.restoreDrawing(0, snap, {});
      assert.deepEqual(ids(), [a, b]);
      assert.equal(wb.listDrawingObjects(0)[0].anchor.fromRow, 1);

      const copy = wb.restoreDrawing(0, snap, { assignNewId: true });
      assert.notEqual(copy, a);
      assert.deepEqual(ids(), [a, b, copy]);

      expectFailure(() => wb.restoreDrawing(0, new Uint8Array([1, 2, 3, 4])));
      expectFailure(() => wb.snapshotDrawing(0, 9999));
    });
  });

  test('addShape takes placement keys and reads shape fields apart from the common record', () => {
    withWorkbook(Module, (wb) => {
      const id = wb.addShape(0, {
        name: 'Box',
        description: 'a box',
        hidden: true,
        anchor: { fromRow: 1, fromCol: 1, toRow: 4, toCol: 4 },
        presetGeometry: 'rect',
        text: 'hi',
      });
      const common = wb.getDrawingObject(0, id);
      assert.equal(common.kind, DrawingObjectKind.Shape);
      assert.equal(common.name, 'Box');
      assert.equal(common.description, 'a box');
      assert.equal(common.hidden, true);
      assert.equal(common.anchor.kind, AnchorKind.TwoCell);
      assert.equal(common.anchor.toRow, 4);

      const shape = wb.getShape(0, id);
      assert.equal(shape.presetGeometry, 'rect');
      assert.equal(shape.text, 'hi');
      assert.equal(shape.fill, null);
      assert.equal(shape.line, null);
      assert.equal('name' in shape, false);
      assert.equal('fromRow' in shape, false);

      wb.updateShape(0, id, { fill: { color: { kind: 1, argb: 0xffff0000 } } });
      const fill = wb.getShape(0, id).fill;
      assert.equal(fill.none, false);
      assert.equal(fill.color.base.argb, 0xffff0000);
      assert.equal(fill.color.resolved.argb, 0xffff0000);
      wb.updateShape(0, id, { fill: null });
      assert.equal(wb.getShape(0, id).fill, null);

      wb.removeDrawingObject(0, id);
      assert.equal(wb.getShape(0, id), null);
    });
  });

  const BOX = { anchor: { fromRow: 1, fromCol: 1, toRow: 4, toCol: 4 }, presetGeometry: 'rect' };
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
  const drawingXml = (wb) => {
    const saved = wb.save();
    return readZipEntryText(
      saved,
      zipNames(saved).find((name) => name.startsWith('xl/drawings/drawing')),
    );
  };

  test('a shape inserted without text keys reads the default body and no stated size or colour of its own', () => {
    withWorkbook(Module, (wb) => {
      const shape = wb.getShape(0, wb.addShape(0, { ...BOX, textVert: null }));
      assert.equal(shape.textVert, null);
      assert.equal(shape.textAnchor, ShapeTextAnchor.Top);
      assert.equal(shape.textAlign, ShapeTextAlign.Left);
      assert.equal(shape.textInsetLeftPt, null);
      assert.equal(shape.textInsetTopPt, null);
      assert.equal(shape.textInsetRightPt, null);
      assert.equal(shape.textInsetBottomPt, null);
      assert.equal(shape.fontSizePt, 11);
      assert.equal(shape.fontColor, null);

      const box = wb.getShape(0, wb.addShape(0, { ...BOX, textBox: true }));
      assert.equal(box.textVert, ShapeTextVert.Horz);
      assert.equal(box.textAlign, null);
    });
  });

  test('the text keys set on insert and update read back, and null clears each', () => {
    withWorkbook(Module, (wb) => {
      const id = wb.addShape(0, {
        ...BOX,
        text: 'Text',
        textAnchor: ShapeTextAnchor.Center,
        textAlign: ShapeTextAlign.Right,
        textInsetLeftPt: 1.5,
        textInsetTopPt: 2.5,
        textInsetRightPt: 3.5,
        textInsetBottomPt: 4.5,
        fontSizePt: 14,
        fontColor: { base: { kind: ColorKind.Rgb, argb: 0xff112233 } },
      });
      const added = wb.getShape(0, id);
      assert.equal(added.textAnchor, ShapeTextAnchor.Center);
      assert.equal(added.textAlign, ShapeTextAlign.Right);
      assert.deepEqual(
        [added.textInsetLeftPt, added.textInsetTopPt, added.textInsetRightPt, added.textInsetBottomPt],
        [1.5, 2.5, 3.5, 4.5],
      );
      assert.equal(added.fontSizePt, 14);
      assert.equal(added.fontColor.base.argb & 0xffffff, 0x112233);

      wb.updateShape(0, id, {
        textAnchor: ShapeTextAnchor.Bottom,
        textAlign: ShapeTextAlign.Center,
        textInsetLeftPt: 5,
        textInsetTopPt: 6,
        textInsetRightPt: 7,
        textInsetBottomPt: -1,
        fontSizePt: 20,
        fontColor: { base: { kind: ColorKind.Theme, theme: 4 } },
      });
      const set = wb.getShape(0, id);
      assert.equal(set.textAnchor, ShapeTextAnchor.Bottom);
      assert.equal(set.textAlign, ShapeTextAlign.Center);
      assert.deepEqual(
        [set.textInsetLeftPt, set.textInsetTopPt, set.textInsetRightPt, set.textInsetBottomPt],
        [5, 6, 7, -1],
      );
      assert.equal(set.fontSizePt, 20);
      assert.equal(set.fontColor.base.kind, ColorKind.Theme);
      assert.equal(set.fontColor.base.theme, 4);

      // A bare `Color` reads back as the `{ base }` form does.
      const red = { kind: ColorKind.Rgb, argb: 0xffff0000 };
      wb.updateShape(0, id, { fontColor: { base: red } });
      const wrapped = wb.getShape(0, id).fontColor;
      wb.updateShape(0, id, { fontColor: null });
      wb.updateShape(0, id, { fontColor: red });
      assert.deepEqual(wb.getShape(0, id).fontColor, wrapped);
      const bareId = wb.addShape(0, { ...BOX, fontColor: red });
      assert.deepEqual(wb.getShape(0, bareId).fontColor, wrapped);

      // An omitted key keeps; each key clears on its own.
      wb.updateShape(0, id, { textAnchor: null });
      const kept = wb.getShape(0, id);
      assert.equal(kept.textAnchor, null);
      assert.equal(kept.textAlign, ShapeTextAlign.Center);
      assert.equal(kept.fontSizePt, 20);

      wb.updateShape(0, id, Object.fromEntries(TEXT_KEYS.map((key) => [key, null])));
      const cleared = wb.getShape(0, id);
      for (const key of TEXT_KEYS) assert.equal(cleared[key], null, key);
    });
  });

  test('text keys outside their domain are refused and write nothing', () => {
    withWorkbook(Module, (wb) => {
      const id = wb.addShape(0, { ...BOX, text: 'Text' });
      const before = drawingXml(wb);
      const bad = [
        { textAnchor: 5 },
        { textAnchor: -1 },
        { textAlign: 7 },
        { fontSizePt: 0 },
        { fontSizePt: 4000.004 },
        { fontSizePt: Number.NaN },
        { textInsetTopPt: Number.NaN },
        { textInsetLeftPt: Number.POSITIVE_INFINITY },
        { fontColor: { base: { kind: ColorKind.Indexed, indexed: 3 } } },
        { fontColor: { base: { kind: ColorKind.Theme, theme: 12 } } },
      ];
      for (const patch of bad) {
        expectFailure(() => wb.updateShape(0, id, patch), StatusCode.InvalidArgument);
        expectFailure(() => wb.addShape(0, { ...BOX, ...patch }), StatusCode.InvalidArgument);
      }
      assert.throws(() => wb.updateShape(0, id, { textAnchor: 'top' }), TypeError);
      // The raw layer takes a `Color` bare, as a chart fill colour does; a colour string is the facade's.
      for (const value of ['#112233', 5]) {
        assert.throws(
          () => wb.updateShape(0, id, { fontColor: value }),
          (e) => e instanceof TypeError && e.message.includes('patch.fontColor') && !e.message.includes('fill'),
        );
        assert.throws(
          () => wb.addShape(0, { ...BOX, fontColor: value }),
          (e) => e instanceof TypeError && e.message.includes('spec.fontColor') && !e.message.includes('fill'),
        );
      }
      assert.throws(
        () => wb.addShape(0, { ...BOX, fontColor: { base: '#112233' } }),
        (e) => e instanceof TypeError && e.message.includes('spec.fontColor.base') && !e.message.includes('fill'),
      );
      assert.equal(drawingXml(wb), before);
    });
  });

  test('updating a shape with its own read writes nothing, for a shape, a text box and a connector', () => {
    withWorkbook(Module, (wb) => {
      const ids = [
        wb.addShape(0, { ...BOX, text: 'Text', textAnchor: ShapeTextAnchor.Center, fontSizePt: 14 }),
        wb.addShape(0, { ...BOX, textBox: true, text: 'Box' }),
        wb.addShape(0, { ...BOX, presetGeometry: 'straightConnector1' }),
      ];
      for (const id of ids) {
        const before = drawingXml(wb);
        const { objectId, kind, presetGeometry, startConnection, endConnection, adjustValues, ...own } = wb.getShape(
          0,
          id,
        );
        wb.updateShape(0, id, { ...own, adjustValues });
        assert.equal(drawingXml(wb), before);
      }
    });
  });

  test('a connector refuses a text key that differs from what it reads', () => {
    withWorkbook(Module, (wb) => {
      const id = wb.addShape(0, { ...BOX, presetGeometry: 'straightConnector1' });
      const connector = wb.getShape(0, id);
      for (const key of TEXT_KEYS) assert.equal(connector[key], null, key);
      const before = drawingXml(wb);
      expectFailure(() => wb.updateShape(0, id, { textAnchor: ShapeTextAnchor.Center }), StatusCode.InvalidArgument);
      expectFailure(() => wb.updateShape(0, id, { fontSizePt: 14 }), StatusCode.InvalidArgument);
      wb.updateShape(0, id, { textAnchor: null, fontColor: null });
      assert.equal(drawingXml(wb), before);
    });
  });

  test('getShapeEffectiveStyle resolves the paint and font of a default rectangle against the theme', () => {
    withWorkbook(Module, (wb) => {
      const style = wb.getShapeEffectiveStyle(0, wb.addShape(0, BOX));
      assert.equal(style.fill.none, false);
      assert.equal(style.fill.color.resolved.argb >>> 0, 0xff156082);
      assert.equal(style.line.none, false);
      assert.equal(style.line.color.resolved.argb >>> 0, 0xff042433);
      assert.equal(style.line.widthPt, 1.5);
      assert.equal(style.fontScheme, FontScheme.Minor);
      assert.equal(style.fontColor.resolved.argb >>> 0, 0xffffffff);
      assert.equal(style.fontSizePt, 11);

      const connector = wb.getShapeEffectiveStyle(0, wb.addShape(0, { ...BOX, presetGeometry: 'straightConnector1' }));
      assert.equal(connector.fill.none, true);
      assert.equal(connector.line.color.resolved.argb >>> 0, 0xff156082);

      assert.equal(wb.getShapeEffectiveStyle(0, 9999), null);
    });
  });

  // The value is read at a fixed width, so the same file reads the same on every target.
  test('a colour transform value outside the 32-bit range reads as no colour', () => {
    withWorkbook(Module, (wb) => {
      const id = wb.addShape(0, { anchor: { fromRow: 1, fromCol: 1, toRow: 4, toCol: 4 }, presetGeometry: 'rect' });
      const color = { base: { kind: 1, argb: 0xff123456 }, transforms: [{ name: 'lumMod', value: 50000 }] };
      wb.updateShape(0, id, { fill: { color } });
      assert.equal(wb.getShape(0, id).fill.color.transforms[0].value, 50000);
      const saved = wb.save();
      const entries = zipNames(saved).map((name) => [name, readZipEntryText(saved, name)]);
      const drawing = entries.find(([name]) => name.startsWith('xl/drawings/drawing'));
      assert.ok(drawing[1].includes('<a:lumMod val="50000"/>'), drawing[1]);
      drawing[1] = drawing[1].replace('<a:lumMod val="50000"/>', '<a:lumMod val="2147483648"/>');
      const loaded = Module.Workbook.load(zipStore(entries));
      try {
        assert.equal(loaded.getShape(0, id).fill.color, null);
      } finally {
        loaded.dispose();
      }
    });
  });

  test('patching a glued shape reroutes or moves its connectors', () => {
    withWorkbook(Module, (wb) => {
      const at = (fromCol, widthEmu, heightEmu) => ({
        anchor: { kind: AnchorKind.OneCell, fromRow: 1, fromCol, widthEmu, heightEmu },
      });
      const start = wb.addShape(0, { ...at(1, 914400, 457200), presetGeometry: 'rect' });
      const end = wb.addShape(0, { ...at(6, 914400, 457200), presetGeometry: 'rect' });
      const both = wb.addShape(0, { ...at(2, 914400, 1), presetGeometry: 'straightConnector1' });
      const one = wb.addShape(0, { ...at(3, 914400, 1), presetGeometry: 'straightConnector1' });
      const saved = wb.save();
      const entries = zipNames(saved).map((name) => [name, readZipEntryText(saved, name)]);
      const drawing = entries.find(([name]) => name.startsWith('xl/drawings/drawing'));
      const glue = (id, ends) => {
        const pattern = new RegExp(`(<xdr:cNvPr id="${id}"[^>]*/>\\s*)<xdr:cNvCxnSpPr/>`);
        assert.ok(pattern.test(drawing[1]), drawing[1]);
        drawing[1] = drawing[1].replace(pattern, `$1<xdr:cNvCxnSpPr>${ends}</xdr:cNvCxnSpPr>`);
      };
      glue(both, `<a:stCxn id="${start}" idx="3"/><a:endCxn id="${end}" idx="1"/>`);
      glue(one, `<a:endCxn id="${end}" idx="1"/>`);
      const loaded = Module.Workbook.load(zipStore(entries));
      try {
        const box = (id) => loaded.getDrawingObject(0, id).anchor;
        loaded.updateShape(0, end, { anchor: { fromColOffsetEmu: 254000 } });
        const routed = box(both);
        const moved = box(one);
        loaded.updateShape(0, end, { anchor: { fromColOffsetEmu: 381000 } });
        // Glued at both ends, the connector runs between the two sites; glued at one, it moves whole.
        const rerouted = box(both);
        assert.equal(rerouted.widthEmu, routed.widthEmu + 127000);
        assert.equal(rerouted.heightEmu, 0);
        assert.equal(rerouted.fromColOffsetEmu, routed.fromColOffsetEmu);
        const translated = box(one);
        assert.equal(translated.widthEmu, moved.widthEmu);
        assert.equal(translated.fromColOffsetEmu, moved.fromColOffsetEmu + 127000);
        const shape = loaded.getShape(0, both);
        assert.equal(shape.startConnection.objectId, start);
        assert.equal(shape.endConnection.siteIndex, 1);
      } finally {
        loaded.dispose();
      }
    });
  });

  // Only null removes a colour; a colour of kind None is not a way to say it.
  test('a colour set with no base is refused on a shape and on chart label text', () => {
    withWorkbook(Module, (wb) => {
      const none = { kind: 0, argb: 0, theme: 0, tint: 0, indexed: 0 };
      const red = { kind: 1, argb: 0xffff0000, theme: 0, tint: 0, indexed: 0 };
      const id = wb.addShape(0, {
        anchor: { fromRow: 1, fromCol: 1, toRow: 4, toCol: 4 },
        presetGeometry: 'rect',
        fill: { color: red },
        line: { color: red },
      });
      expectFailure(() => wb.updateShape(0, id, { fill: { color: none } }), StatusCode.InvalidArgument);
      expectFailure(() => wb.updateShape(0, id, { line: { color: none } }), StatusCode.InvalidArgument);
      const shape = wb.getShape(0, id);
      assert.equal(shape.fill.color.base.argb >>> 0, 0xffff0000);
      assert.equal(shape.line.color.base.argb >>> 0, 0xffff0000);

      wb.setNumber(0, 0, 0, 1);
      wb.setNumber(0, 1, 0, 2);
      const chart = wb.addChart(0, { type: ChartPlotType.Bar, source: 'A1:A2' });
      wb.updateChartSeries(0, chart, 0, 0, { labels: { showValue: true, fontColor: red } });
      expectFailure(
        () => wb.updateChartSeries(0, chart, 0, 0, { labels: { fontColor: none } }),
        StatusCode.InvalidArgument,
      );
      assert.equal(wb.getChartProperties(0, chart).plots[0].series[0].labels.fontColor.argb >>> 0, 0xffff0000);
    });
  });

  test('sparkline groups are addressed by their id', () => {
    withWorkbook(Module, (wb) => {
      const a = wb.addSparklineGroup(0, { sparklines: [{ formula: 'Sheet1!A1:C1', location: 'D1' }] });
      const b = wb.addSparklineGroup(0, { sparklines: [{ formula: 'Sheet1!A2:C2', location: 'D2' }] });
      assert.equal(typeof a, 'string');
      assert.notEqual(a, b);
      assert.equal(wb.getSparklineGroupCount(0), 2);
      assert.equal(wb.getSparklineGroup(0, 0).id, a);
      assert.equal(wb.getSparklineGroup(0, 1).id, b);

      assert.throws(() => wb.updateSparklineGroup(0, b, { sparklines: 'x' }), TypeError);
      assert.deepEqual(wb.getSparklineGroup(0, 1).sparklines, [{ formula: '=Sheet1!A2:C2', location: 'D2' }]);
      wb.updateSparklineGroup(0, b, { markers: true });
      assert.equal(wb.getSparklineGroup(0, 1).markers, true);
      wb.removeSparklineGroup(0, a);
      assert.equal(wb.getSparklineGroupCount(0), 1);
      assert.equal(wb.getSparklineGroup(0, 0).id, b);
      expectFailure(() => wb.removeSparklineGroup(0, a), StatusCode.NotFound);
      expectFailure(() => wb.updateSparklineGroup(0, a, {}), StatusCode.NotFound);
    });
  });
}
