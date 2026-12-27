/** Format and pixel size of an image. */
export interface ImageInfo {
  /** The image's file format. */
  readonly format: ImageFormat;
  /** Image width in pixels. */
  readonly widthPx: number;
  /** Image height in pixels. */
  readonly heightPx: number;
}

/** An image as stored: its format, pixel size and a copy of its media bytes. */
export interface ImageProperties extends ImageInfo {
  /** A copy of the image's media bytes. */
  readonly bytes: Uint8Array<ArrayBuffer>;
}

/** Return type of `Picture.getProperties()`: the picture's {@link ImageProperties} and its transform. */
export interface PictureProperties extends ImageProperties {
  /** Clockwise rotation in degrees, as stored: 360 reads 360 and -90 reads -90. */
  readonly rotationDeg: number;
  /** `true` when the picture is flipped horizontally.
   *  Excel's Flip command toggles this flag and sets the rotation to (360 - r) mod 360. */
  readonly flipH: boolean;
  /** `true` when the picture is flipped vertically.
   *  Excel's Flip command toggles this flag and sets the rotation to (360 - r) mod 360. */
  readonly flipV: boolean;
}

/** The picture-specific keys of `Picture.update`, each optional; a key left out is unchanged and no key accepts
 *  `null`. `Picture.update` also takes the {@link DrawingPatch} keys. A rotation change alone never moves the anchor;
 *  in one call the transform applies first, then the anchor resolves against the new rotation. The read-only keys of a
 *  {@link PictureProperties} (`bytes`, `format`, `widthPx`, `heightPx`) are ignored; any other unknown key fails with
 *  a `TypeError`. */
export interface PicturePatch {
  /** The new clockwise rotation in degrees, stored as given to 1/60000 degree; 0 removes it. A value that is not
   *  finite, or beyond about +/-35791 degrees, fails with `StatusCode.InvalidArgument`. */
  rotationDeg?: number;
  /** Whether the picture is flipped horizontally; `false` removes the attribute.
   *  Excel's Flip command toggles this flag and sets the rotation to (360 - r) mod 360. */
  flipH?: boolean;
  /** Whether the picture is flipped vertically; `false` removes the attribute.
   *  Excel's Flip command toggles this flag and sets the rotation to (360 - r) mod 360. */
  flipV?: boolean;
}

/** Return type of `Drawing.getDrawingProperties()`: the fields every anchored object of a sheet's drawing has,
 *  whatever its kind. */
export interface DrawingProperties {
  /** The object's id in the sheet's drawing. */
  readonly objectId: number;
  /** The object's kind: picture, shape, chart, group, connector, other graphic frame or other. */
  readonly kind: DrawingObjectKind;
  /** The object's name. */
  readonly name: string;
  /** The object's alternative text; `null` when it has none. */
  readonly description: string | null;
  /** `true` when the object is hidden. */
  readonly hidden: boolean;
  /** Where the object sits on the sheet. */
  readonly anchor: DrawingAnchor;
}

/** The anchor of a drawing object, as a read returns it: every field is present. */
export interface DrawingAnchor {
  /** The anchor kind: absolute, one-cell or two-cell. */
  readonly kind: AnchorKind;
  /** How the object follows row and column edits (it moves and resizes, moves only, or stays put); written for a
   *  two-cell anchor only. */
  readonly editAs: AnchorEditAs;
  /** 0-based row of the top-left marker. */
  readonly fromRow: number;
  /** 0-based column of the top-left marker. */
  readonly fromCol: number;
  /** Vertical offset of the top-left corner within `fromRow`, in EMU; for an absolute anchor, the y position from A1. */
  readonly fromRowOffsetEmu: number;
  /** Horizontal offset of the top-left corner within `fromCol`, in EMU; for an absolute anchor, the x position from A1. */
  readonly fromColOffsetEmu: number;
  /** 0-based row of the bottom-right marker of a two-cell anchor. 0 unless the anchor is two-cell. */
  readonly toRow: number;
  /** 0-based column of the bottom-right marker of a two-cell anchor. 0 unless the anchor is two-cell. */
  readonly toCol: number;
  /** Vertical offset of the bottom-right corner within `toRow`, in EMU. 0 unless the anchor is two-cell. */
  readonly toRowOffsetEmu: number;
  /** Horizontal offset of the bottom-right corner within `toCol`, in EMU. 0 unless the anchor is two-cell. */
  readonly toColOffsetEmu: number;
  /** The object's own unrotated width in EMU; a two-cell anchor's width is its box, 0 when its end lies before its
   *  start within a column. */
  readonly widthEmu: number;
  /** The object's own unrotated height in EMU; a two-cell anchor's height is its box, 0 when its end lies before its
   *  start within a row. */
  readonly heightEmu: number;
}

/** The anchor of a new drawing object: the keys of {@link DrawingAnchor}, each optional. A two-cell anchor takes its
 *  box from `toRow` / `toCol` and their offsets, and ignores `widthEmu` / `heightEmu` unless all four `to*` keys are 0,
 *  when the size sizes the box; a one-cell anchor takes the size and ignores `to*`. A zero size is the image's pixel
 *  size times 9525 for a picture and Excel's default frame for a chart; a shape or slicer needs a non-zero one. A
 *  two-cell `to*` cell in an earlier row or column than the `from*` cell is refused; an end before the start inside
 *  one row or column is kept as given, and the box is 0 along that axis, as Excel draws it. */
export interface DrawingAnchorInput {
  /** The anchor kind: absolute, one-cell or two-cell; an absolute kind is not added. Omitted is the operation's
   *  default: `OneCell` for a picture, `TwoCell` for a chart, shape or slicer. */
  kind?: AnchorKind;
  /** How the object follows row and column edits (it moves and resizes, moves only, or stays put); written for a
   *  two-cell anchor only. Omitted is the anchor's own kind. */
  editAs?: AnchorEditAs;
  /** 0-based row of the top-left marker. */
  fromRow?: number;
  /** 0-based column of the top-left marker. */
  fromCol?: number;
  /** Vertical offset of the top-left corner within `fromRow`, in EMU; for an absolute anchor, the y position from A1. */
  fromRowOffsetEmu?: number;
  /** Horizontal offset of the top-left corner within `fromCol`, in EMU; for an absolute anchor, the x position from A1. */
  fromColOffsetEmu?: number;
  /** 0-based row of the bottom-right marker of a two-cell anchor. Not accepted on a one-cell anchor. */
  toRow?: number;
  /** 0-based column of the bottom-right marker of a two-cell anchor. Not accepted on a one-cell anchor. */
  toCol?: number;
  /** Vertical offset of the bottom-right corner within `toRow`, in EMU. Not accepted on a one-cell anchor. */
  toRowOffsetEmu?: number;
  /** Horizontal offset of the bottom-right corner within `toCol`, in EMU. Not accepted on a one-cell anchor. */
  toColOffsetEmu?: number;
  /** The object's own unrotated width in EMU. Not accepted on a two-cell anchor, except as the size of an all-zero
   *  bottom-right marker box on add. */
  widthEmu?: number;
  /** The object's own unrotated height in EMU. Not accepted on a two-cell anchor, except as the size of an all-zero
   *  bottom-right marker box on add. */
  heightEmu?: number;
}

/** An anchor update: the keys of {@link DrawingAnchorInput}, each optional, merged into the object's current
 *  anchor. An omitted key keeps its value and an omitted `kind` keeps the object's kind; a given `kind` converts
 *  the anchor (a two-cell anchor made from a one-cell or absolute one takes its `to*` box from the current size
 *  unless the patch gives it, and a one-cell anchor made from a two-cell one keeps the box's size). A `to*` key on
 *  an anchor that ends up one-cell, or a size key on one that ends up two-cell, fails with
 *  `StatusCode.InvalidArgument`. No key accepts `null`; an unknown key fails with a `TypeError`. */
export interface DrawingAnchorPatch {
  /** The anchor kind: absolute, one-cell or two-cell. Absolute is kept on an object whose anchor is absolute, with
   *  `fromRow` and `fromCol` 0 and the offsets as its position from A1; no other anchor becomes absolute. */
  kind?: AnchorKind;
  /** How the object follows row and column edits (it moves and resizes, moves only, or stays put); written for a
   *  two-cell anchor only. */
  editAs?: AnchorEditAs;
  /** 0-based row of the top-left marker. */
  fromRow?: number;
  /** 0-based column of the top-left marker. */
  fromCol?: number;
  /** Vertical offset of the top-left corner within `fromRow`, in EMU; for an absolute anchor, the y position from A1. */
  fromRowOffsetEmu?: number;
  /** Horizontal offset of the top-left corner within `fromCol`, in EMU; for an absolute anchor, the x position from A1. */
  fromColOffsetEmu?: number;
  /** 0-based row of the bottom-right marker of a two-cell anchor. Not accepted on a one-cell anchor. */
  toRow?: number;
  /** 0-based column of the bottom-right marker of a two-cell anchor. Not accepted on a one-cell anchor. */
  toCol?: number;
  /** Vertical offset of the bottom-right corner within `toRow`, in EMU. Not accepted on a one-cell anchor. */
  toRowOffsetEmu?: number;
  /** Horizontal offset of the bottom-right corner within `toCol`, in EMU. Not accepted on a one-cell anchor. */
  toColOffsetEmu?: number;
  /** The object's own unrotated width in EMU. Not accepted on a two-cell anchor, except as the size of an all-zero
   *  bottom-right marker box on add. */
  widthEmu?: number;
  /** The object's own unrotated height in EMU. Not accepted on a two-cell anchor, except as the size of an all-zero
   *  bottom-right marker box on add. */
  heightEmu?: number;
}

/** The placement of a new drawing object: a picture (`Sheet.addPicture`), and the base of {@link ChartInput},
 *  {@link ShapeInput} and {@link SlicerInput}. */
export interface DrawingPlacementInput {
  /** The object's name; omitted takes the kind's default (`Picture <id>` for a picture; a chart or shape has its own)
   *  and `''` is `StatusCode.InvalidArgument` (api-conventions §5 rule 30). */
  name?: string;
  /** The object's alternative text; omitted and `''` both mean none (api-conventions §5 rule 30). */
  description?: string;
  /** Whether the object is hidden; unset means shown. */
  hidden?: boolean;
  /** Where the object is placed; unset takes the operation's default anchor kind at A1. */
  anchor?: DrawingAnchorInput;
}

/** Argument of `Drawing.update`, valid for every kind: the fields every drawing object has. A key left out is
 *  unchanged; no key other than `description` accepts `null` (a `TypeError`). The keys of a {@link DrawingProperties}
 *  that cannot be updated (`objectId`, `kind`) are ignored; any other unknown key fails with a `TypeError`. */
export interface DrawingPatch {
  /** The new name; it cannot be empty and duplicates are allowed. A slicer's name cannot be set (it ties the frame to
   *  the slicer part) and fails with `StatusCode.PreconditionFailed`. */
  name?: string;
  /** The new alternative text; `null` and `''` both remove the description (api-conventions §5 rule 30). */
  description?: string | null;
  /** Whether the object is hidden. */
  hidden?: boolean;
  /** Update merged into the object's current anchor, as {@link DrawingAnchorPatch} describes. */
  anchor?: DrawingAnchorPatch;
}

/** Return type of `Shape.getProperties()`: the shape-specific fields of a shape, connector or group. The anchor, name,
 *  description and visibility are read with `getDrawingProperties()`. `fill` / `line` read as a chart's paint does
 *  ({@link ChartFill}, {@link ChartLine}). */
export interface ShapeProperties {
  /** The object's id in the sheet's drawing. */
  readonly objectId: number;
  /** The object's kind: shape, connector or group. */
  readonly kind: DrawingObjectKind;
  /** Name of the preset geometry; `null` for custom geometry or a group. */
  readonly presetGeometry: string | null;
  /** The shape's text, paragraphs joined with a newline. */
  readonly text: string;
  /** `true` when the shape is a text box. */
  readonly textBox: boolean;
  /** The shape's own fill; `null` when it has none and draws its style's. */
  readonly fill: ChartFill | null;
  /** The shape's own outline; `null` when it has none and draws its style's. */
  readonly line: ChartLine | null;
  /** Clockwise rotation in degrees, as stored: 360 reads 360 and -90 reads -90. */
  readonly rotationDeg: number;
  /** `true` when the shape is flipped horizontally.
   *  Excel's Flip command toggles this flag and sets the rotation to (360 - r) mod 360. */
  readonly flipH: boolean;
  /** `true` when the shape is flipped vertically.
   *  Excel's Flip command toggles this flag and sets the rotation to (360 - r) mod 360. */
  readonly flipV: boolean;
  /** The shape the connector's start is glued to; `null` when the start is free or the object is not a connector. */
  readonly startConnection: ShapeConnection | null;
  /** The shape the connector's end is glued to; `null` when the end is free or the object is not a connector. */
  readonly endConnection: ShapeConnection | null;
  /** The preset geometry's adjust values stated as plain values, by guide name, in the preset's raw DrawingML units;
   *  `{}` when there are none. */
  readonly adjustValues: Readonly<Record<string, number>>;
  /** The text direction; `null` when the shape states none, which Excel draws horizontal. */
  readonly textVert: ShapeTextVert | null;
  /** The vertical position of the text; `null` when the body states none (Excel draws it at the top), for a
   *  connector or group, and for a token the enum does not hold. */
  readonly textAnchor: ShapeTextAnchor | null;
  /** The alignment of the first paragraph; `null` when it states none (Excel draws left), for a connector or group,
   *  and for a token the enum does not hold. */
  readonly textAlign: ShapeTextAlign | null;
  /** The left inset of the text in points; `null` when the body states none (Excel draws 7.2). */
  readonly textInsetLeftPt: number | null;
  /** The top inset of the text in points; `null` when the body states none (Excel draws 3.6). */
  readonly textInsetTopPt: number | null;
  /** The right inset of the text in points; `null` when the body states none (Excel draws 7.2). */
  readonly textInsetRightPt: number | null;
  /** The bottom inset of the text in points; `null` when the body states none (Excel draws 3.6). */
  readonly textInsetBottomPt: number | null;
  /** The character size in points, read from the first run or, when the first paragraph has no run, from its
   *  paragraph mark; `null` when the text states none (Excel draws 11). The size drawn is
   *  {@link ShapeEffectiveStyle.fontSizePt}. */
  readonly fontSizePt: number | null;
  /** The character colour, read from the first run's solid fill or, when the first paragraph has no run, from its
   *  paragraph mark; `null` when the text states none or fills with something other than a solid colour. The colour
   *  drawn is {@link ShapeEffectiveStyle.fontColor}. */
  readonly fontColor: DrawingColor | null;
}

/** Return type of `Shape.getEffectiveStyle()`: what a shape draws, with its style references resolved against the
 *  workbook's current theme (a theme without a format scheme resolves against Excel's default one). Unlike
 *  {@link ShapeProperties}, no member reads as unstated. */
export interface ShapeEffectiveStyle {
  /** The fill drawn: `none: true` for no fill, `other: true` for a gradient, pattern, picture or group fill, else a
   *  solid colour with its rendered value. Never `null`. */
  readonly fill: ChartFill;
  /** The outline drawn, as `fill` is; its width (0.75 points when neither the shape nor its style states one), dash
   *  and ends are set unless `none` is `true`, in which case `widthPt` is `null`. Never `null`. */
  readonly line: ChartLine;
  /** The font scheme the shape's style references; `FontScheme.None` when it has no style font. */
  readonly fontScheme: FontScheme;
  /** The colour of the text: the first run's solid colour, or the paragraph mark's when the first paragraph has no
   *  run, else the style's font colour, else black. Never `null`; its `resolved` is `null` only for a transform the
   *  engine does not model. */
  readonly fontColor: DrawingColor;
  /** The character size in points: the first run's, or the paragraph mark's when the first paragraph has no run,
   *  else 11. */
  readonly fontSizePt: number;
}

/** One glued end of a connector (`a:stCxn` / `a:endCxn`). */
export interface ShapeConnection {
  /** The id of the shape the end is glued to, in the same drawing. */
  readonly objectId: number;
  /** The connection site on that shape, from 0. */
  readonly siteIndex: number;
}

/** Argument of `Sheet.addShape`: the {@link DrawingPlacementInput} keys (its anchor needs a non-zero size or a
 *  `to*` box; `name` defaults to the locale's word and the object id less one for a text box or a preset of Excel's
 *  shape gallery (connectors included), else `Shape <id>`) and the shape fields; a key left out is not applied.
 *  `fill` / `line` take whole paint records ({@link ChartFillInput}, {@link ChartLineInput}).
 *
 *  The shape carries what Excel writes for an inserted one: style references (accent fill and outline and light
 *  text for a closed preset, outline only and dark text for `arc` and the bracket and brace presets, the accent
 *  outline for a connector, a plain style for a text box), even when `fill` or `line` is given, and a text body with
 *  an empty paragraph (none on a connector). A text box also carries a white fill and a grey outline, and reads
 *  `textVert` as `ShapeTextVert.Horz`. A shape that states no `fill` / `line` draws its style's; pass
 *  `fill: { none: true }` / `line: { none: true }` to draw nothing. {@link Shape.getEffectiveStyle} reads what is
 *  drawn. */
export interface ShapeInput extends DrawingPlacementInput {
  /** Name of the preset geometry; omitted is rect, `''` is `StatusCode.InvalidArgument` (api-conventions §5 rule 30), and a line or
   *  connector geometry makes a connector. */
  presetGeometry?: string;
  /** The shape's text, paragraphs joined with a newline; omitted and `''` both mean none (api-conventions §5 rule 30), and a connector
   *  holds none. */
  text?: string;
  /** Whether the shape is a text box. */
  textBox?: boolean;
  /** The shape's own fill; omitted or `null` draws the shape style's. The `other` of a read {@link ChartFill} is
   *  ignored, so a fill read with `other` set and passed back draws the shape style's. */
  fill?: ChartFillInput | null;
  /** The shape's own outline; omitted or `null` draws the shape style's. The `other` of a read {@link ChartLine} is
   *  ignored, so an outline read with `other` set and passed back draws the shape style's. */
  line?: ChartLineInput | null;
  /** Clockwise rotation in degrees, stored as given to 1/60000 degree; 0 for none. A value that is not finite, or
   *  beyond about +/-35791 degrees, fails with `StatusCode.InvalidArgument`. */
  rotationDeg?: number;
  /** Whether the shape is flipped horizontally; omitted is not flipped. Excel's Flip command toggles this flag and
   *  sets the rotation to (360 - r) mod 360. */
  flipH?: boolean;
  /** Whether the shape is flipped vertically; omitted is not flipped. Excel's Flip command toggles this flag and sets
   *  the rotation to (360 - r) mod 360. */
  flipV?: boolean;
  /** Adjust values of the preset geometry by guide name, in the preset's raw DrawingML units; omitted writes none. A
   *  malformed name, a name the preset does not define (any name on a preset without
   *  adjust guides), or a guide on a shape without preset geometry, fails with
   *  `StatusCode.InvalidArgument`; more than 64 guides fails with `StatusCode.SecurityResourceLimit`. */
  adjustValues?: Record<string, number>;
  /** The text direction; omitted and `null` state none, and a connector or group fails with
   *  `StatusCode.InvalidArgument`. */
  textVert?: ShapeTextVert | null;
  /** The vertical position of the text; omitted and `null` state none (drawn at the top). A value outside
   *  {@link ShapeTextAnchor} fails with `StatusCode.InvalidArgument`; a connector or group fails the same way. */
  textAnchor?: ShapeTextAnchor | null;
  /** The alignment, written to every paragraph; omitted and `null` state none (drawn left). A value outside
   *  {@link ShapeTextAlign} fails with `StatusCode.InvalidArgument`; a connector or group fails the same way. */
  textAlign?: ShapeTextAlign | null;
  /** The left inset of the text in points, any finite value (negative allowed) whose rounding to EMU fits an int32,
   *  else `StatusCode.InvalidArgument`; omitted and `null` state none (drawn 7.2). A connector or group fails with
   *  `StatusCode.InvalidArgument`. */
  textInsetLeftPt?: number | null;
  /** The top inset of the text in points, as `textInsetLeftPt`; omitted and `null` state none (drawn 3.6). */
  textInsetTopPt?: number | null;
  /** The right inset of the text in points, as `textInsetLeftPt`; omitted and `null` state none (drawn 7.2). */
  textInsetRightPt?: number | null;
  /** The bottom inset of the text in points, as `textInsetLeftPt`; omitted and `null` state none (drawn 3.6). */
  textInsetBottomPt?: number | null;
  /** The character size in points, written to every run and to the paragraph marks that exist, to a hundredth of a
   *  point; 1 to 4000 and finite, else `StatusCode.InvalidArgument`. Omitted and `null` state none (drawn 11). A
   *  connector or group fails with `StatusCode.InvalidArgument`. */
  fontSizePt?: number | null;
  /** The character colour, written to every run and to the paragraph marks that exist: a colour string, a
   *  {@link Color} or a {@link DrawingColorInput} with optional transforms; a {@link DrawingColor} read from a
   *  shape passes as is. Indexed and automatic colours fail with `StatusCode.InvalidArgument`. Omitted and `null` state none (drawn as the style's colour). A connector or
   *  group fails with `StatusCode.InvalidArgument`. */
  fontColor?: ColorInput | DrawingColorInput | null;
}

/** The shape-specific keys of `Shape.update`: those of {@link ShapeInput} except the placement keys, each optional. A
 *  key left out is unchanged and no key other than `fill` / `line` / `textVert` and the eight text keys (`textAnchor`,
 *  `textAlign`, the four `textInset*Pt`, `fontSizePt`, `fontColor`) accepts `null`. `fill` / `line` merge as a chart
 *  series' do. A text key is written to every paragraph or run (`textAlign` to every paragraph; `fontSizePt` and
 *  `fontColor` to every run), and a key equal to what {@link ShapeProperties} reads for it writes nothing, so
 *  `shape.update(shape.getProperties())` leaves any shape unchanged; a connector or group refuses a text key that
 *  differs from what it reads (`null`) with `StatusCode.InvalidArgument`. `Shape.update` also takes the
 *  {@link DrawingPatch} keys. `objectId` and `kind` of a {@link ShapeProperties} are ignored (`startConnection` and
 *  `endConnection` included); any other unknown key fails with a `TypeError`. */
export interface ShapePatch {
  /** The new preset geometry name. */
  presetGeometry?: string;
  /** The new text, paragraphs joined with a newline; applies to a shape only. */
  text?: string;
  /** Whether the shape is a text box. */
  textBox?: boolean;
  /** Update merged into the shape's own fill; `null`, or clearing every clearable member, removes it so the shape
   *  draws its style's. */
  fill?: ChartFillPatch | null;
  /** Update merged into the shape's own outline; `null`, or clearing every clearable member, removes it so the shape
   *  draws its style's. */
  line?: ChartLinePatch | null;
  /** The new clockwise rotation in degrees, stored as given to 1/60000 degree; 0 removes it. */
  rotationDeg?: number;
  /** Whether the shape is flipped horizontally; `false` removes the attribute.
   *  Excel's Flip command toggles this flag and sets the rotation to (360 - r) mod 360.
   *  A flip or rotation patched on a connector unglues both of its ends. */
  flipH?: boolean;
  /** Whether the shape is flipped vertically; `false` removes the attribute.
   *  Excel's Flip command toggles this flag and sets the rotation to (360 - r) mod 360. */
  flipV?: boolean;
  /** Adjust values by guide name, applied after a `presetGeometry` change (which drops every guide): a number sets the
   *  guide, `null` removes it so the preset's default applies, and a guide not named is kept. A malformed name, a name
   *  the shape's preset does not define, or an object without preset geometry, fails with
   *  `StatusCode.InvalidArgument`; more than 64 entries fails with
   *  `StatusCode.SecurityResourceLimit`. */
  adjustValues?: Record<string, number | null>;
  /** The new text direction; `null` removes it. Applies to a shape only. */
  textVert?: ShapeTextVert | null;
  /** The new vertical position of the text; `null` removes it (drawn at the top). A value outside
   *  {@link ShapeTextAnchor} fails with `StatusCode.InvalidArgument`. */
  textAnchor?: ShapeTextAnchor | null;
  /** The new alignment, written to every paragraph; `null` removes it (drawn left). A value outside
   *  {@link ShapeTextAlign} fails with `StatusCode.InvalidArgument`. */
  textAlign?: ShapeTextAlign | null;
  /** The new left inset of the text in points, any finite value (negative allowed) whose rounding to EMU fits an
   *  int32, else `StatusCode.InvalidArgument`; `null` removes it (drawn 7.2). */
  textInsetLeftPt?: number | null;
  /** The new top inset of the text in points, as `textInsetLeftPt`; `null` removes it (drawn 3.6). */
  textInsetTopPt?: number | null;
  /** The new right inset of the text in points, as `textInsetLeftPt`; `null` removes it (drawn 7.2). */
  textInsetRightPt?: number | null;
  /** The new bottom inset of the text in points, as `textInsetLeftPt`; `null` removes it (drawn 3.6). */
  textInsetBottomPt?: number | null;
  /** The new character size in points, written to every run and to the paragraph marks that exist, to a hundredth of
   *  a point; 1 to 4000 and finite, else `StatusCode.InvalidArgument`. `null` removes it (drawn 11). */
  fontSizePt?: number | null;
  /** The new character colour, written to every run and to the paragraph marks that exist: a colour string, a
   *  {@link Color} or a {@link DrawingColorInput} with optional transforms; a {@link DrawingColor} read from a
   *  shape passes as is. Indexed and automatic colours fail with `StatusCode.InvalidArgument`. `null` removes it (drawn as the style's colour). */
  fontColor?: ColorInput | DrawingColorInput | null;
}

/** Return type of `Slicer.getProperties()`: the slicer-specific fields of a table slicer of a worksheet. Its anchor,
 *  name, description and visibility are read with `getDrawingProperties()`; the selection itself lives in the
 *  table's AutoFilter. */
export interface SlicerProperties {
  /** The id of the slicer's frame in the sheet's drawing. */
  readonly objectId: number;
  /** The caption shown in the slicer header. */
  readonly caption: string;
  /** The name of the slicer cache the slicer belongs to. */
  readonly cacheName: string;
  /** The name of the table the slicer filters. */
  readonly tableName: string;
  /** The name of the table column the slicer filters. */
  readonly columnName: string;
  /** The name of the slicer style; `null` without a style. */
  readonly styleName: string | null;
  /** The number of columns the slicer lays its item buttons out in. */
  readonly columnCount: number;
  /** The height of each item row in points. */
  readonly rowHeightPt: number;
  /** The order the slicer lists its items in. */
  readonly sortOrder: SlicerSortOrder;
  /** How the slicer cross-filters its items (items with data listed first, items without data shown in place, or no
   *  cross-filtering). */
  readonly crossFilter: SlicerCrossFilter;
}

/** Argument of `Sheet.addSlicer`: the {@link DrawingPlacementInput} keys and the slicer fields; a key left out is
 *  not applied. The anchor is two-cell (`kind` omitted or `TwoCell`) and needs its `to*` box or a non-zero size.
 *  `name` defaults to the column name (made unique) and cannot be updated. */
export interface SlicerInput extends DrawingPlacementInput {
  /** The caption shown in the slicer header; the column name when omitted or `''` (api-conventions §5 rule 30). */
  caption?: string;
  /** The name of the slicer style; `null` creates the slicer without a style and an empty string is rejected. Omitted
   *  leaves the default. */
  styleName?: string | null;
  /** The number of columns the slicer lays its item buttons out in; 1 when omitted. */
  columnCount?: number;
  /** The height of each item row in points, finite and not negative (otherwise `StatusCode.InvalidArgument`); Excel's
   *  default of 19 when omitted. */
  rowHeightPt?: number;
  /** The order the slicer lists its items in; ascending when omitted. */
  sortOrder?: SlicerSortOrder;
  /** How the slicer cross-filters its items (items with data listed first, items without data shown in place, or no
   *  cross-filtering); the default cross filter when omitted. */
  crossFilter?: SlicerCrossFilter;
}

/** The slicer-specific keys of `Slicer.update`: those of {@link SlicerInput} except the placement keys, each optional.
 *  A key left out is unchanged and no key other than `styleName` accepts `null` (a `TypeError`). `Slicer.update` also
 *  takes the {@link DrawingPatch} keys except `name`. The keys of a {@link SlicerProperties} that cannot be updated
 *  (`objectId`, `cacheName`, `tableName`, `columnName`) are ignored; any other unknown key fails with a `TypeError`. */
export interface SlicerPatch {
  /** The caption shown in the slicer header. Left out, the value is unchanged. */
  caption?: string;
  /** The name of the slicer style; `null` removes the style and an empty string is `StatusCode.InvalidArgument`. Left
   *  out, the style is unchanged. */
  styleName?: string | null;
  /** The number of columns the slicer lays its item buttons out in. Left out, the value is unchanged. */
  columnCount?: number;
  /** The height of each item row in points, finite and not negative. Left out, the value is unchanged. */
  rowHeightPt?: number;
  /** The order the slicer lists its items in. Left out, the value is unchanged. */
  sortOrder?: SlicerSortOrder;
  /** How the slicer cross-filters its items (items with data listed first, items without data shown in place, or no
   *  cross-filtering). Left out, the value is unchanged. */
  crossFilter?: SlicerCrossFilter;
}
