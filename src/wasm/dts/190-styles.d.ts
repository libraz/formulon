/** Horizontal alignment of a cell (OOXML `ST_HorizontalAlignment`). */
export const HorizontalAlign: Readonly<{
  General: 0;
  Left: 1;
  Center: 2;
  Right: 3;
  Fill: 4;
  Justify: 5;
  CenterContinuous: 6;
  Distributed: 7;
}>;
/** Union of the {@link HorizontalAlign} ordinals. */
export type HorizontalAlign = 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7;

/** Vertical alignment of a cell (OOXML `ST_VerticalAlignment`). */
export const VerticalAlign: Readonly<{
  Top: 0;
  Center: 1;
  Bottom: 2;
  Justify: 3;
  Distributed: 4;
}>;
/** Union of the {@link VerticalAlign} ordinals. */
export type VerticalAlign = 0 | 1 | 2 | 3 | 4;

/** Text direction of a cell (OOXML `readingOrder`). */
export const ReadingOrder: Readonly<{
  Context: 0;
  LeftToRight: 1;
  RightToLeft: 2;
}>;
/** Union of the {@link ReadingOrder} ordinals. */
export type ReadingOrder = 0 | 1 | 2;

/** Underline of a font (OOXML `ST_UnderlineValues`). */
export const UnderlineStyle: Readonly<{
  None: 0;
  Single: 1;
  Double: 2;
  SingleAccounting: 3;
  DoubleAccounting: 4;
}>;
/** Union of the {@link UnderlineStyle} ordinals. */
export type UnderlineStyle = 0 | 1 | 2 | 3 | 4;

/** Baseline position of a font (OOXML `<vertAlign>`). */
export const FontVerticalAlign: Readonly<{
  Baseline: 0;
  Superscript: 1;
  Subscript: 2;
}>;
/** Union of the {@link FontVerticalAlign} ordinals. */
export type FontVerticalAlign = 0 | 1 | 2;

/** Theme font a font follows (OOXML `<scheme>`); `None` follows none. */
export const FontScheme: Readonly<{
  None: 0;
  Major: 1;
  Minor: 2;
}>;
/** Union of the {@link FontScheme} ordinals. */
export type FontScheme = 0 | 1 | 2;

/** Font family class (OOXML `<family>`). */
export const FontFamily: Readonly<{
  /** The absent value: a font stating it has no `<family>` element. */
  NotApplicable: 0;
  Roman: 1;
  Swiss: 2;
  Modern: 3;
  Script: 4;
  Decorative: 5;
}>;
/** Union of the {@link FontFamily} ordinals. */
export type FontFamily = 0 | 1 | 2 | 3 | 4 | 5;

/** Pattern of a fill (OOXML `ST_PatternType`). */
export const FillPattern: Readonly<{
  None: 0;
  Solid: 1;
  MediumGray: 2;
  DarkGray: 3;
  LightGray: 4;
  DarkHorizontal: 5;
  DarkVertical: 6;
  DarkDown: 7;
  DarkUp: 8;
  DarkGrid: 9;
  DarkTrellis: 10;
  LightHorizontal: 11;
  LightVertical: 12;
  LightDown: 13;
  LightUp: 14;
  LightGrid: 15;
  LightTrellis: 16;
  Gray125: 17;
  Gray0625: 18;
}>;
/** Union of the {@link FillPattern} ordinals. */
export type FillPattern = 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11 | 12 | 13 | 14 | 15 | 16 | 17 | 18;

/** Shape of a gradient fill (OOXML `ST_GradientType`). */
export const GradientType: Readonly<{
  Linear: 0;
  Path: 1;
}>;
/** Union of the {@link GradientType} ordinals. */
export type GradientType = 0 | 1;

/** Line style of a border side (OOXML `ST_BorderStyle`). */
export const BorderStyle: Readonly<{
  None: 0;
  Thin: 1;
  Medium: 2;
  Dashed: 3;
  Dotted: 4;
  Thick: 5;
  Double: 6;
  Hair: 7;
  MediumDashed: 8;
  DashDot: 9;
  MediumDashDot: 10;
  DashDotDot: 11;
  MediumDashDotDot: 12;
  SlantDashDot: 13;
}>;
/** Union of the {@link BorderStyle} ordinals. */
export type BorderStyle = 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11 | 12 | 13;

/** Return type of `Workbook.ooxml.getCellXf(xfIndex)`. */
export interface CellXf {
  /** Index of the font in the workbook font table. */
  readonly fontIndex: number;
  /** Index of the fill in the workbook fill table. */
  readonly fillIndex: number;
  /** Index of the border in the workbook border table. */
  readonly borderIndex: number;
  /** The number format id: a built-in id or one declared in `<numFmts>`. */
  readonly numFmtId: number;
  /** The `<alignment>` child; `null` when the record has none. */
  readonly alignment: Alignment | null;
  /** Whether the record applies its number format: on a cell format it overrides the parent named style's, on a named
   *  style it is part of the style. */
  readonly applyNumberFormat: boolean;
  /** Whether the record applies its font: on a cell format it overrides the parent named style's, on a named
   *  style it is part of the style. */
  readonly applyFont: boolean;
  /** Whether the record applies its fill: on a cell format it overrides the parent named style's, on a named
   *  style it is part of the style. */
  readonly applyFill: boolean;
  /** Whether the record applies its border: on a cell format it overrides the parent named style's, on a named
   *  style it is part of the style. */
  readonly applyBorder: boolean;
  /** Whether the record applies its alignment: on a cell format it overrides the parent named style's, on a named
   *  style it is part of the style. */
  readonly applyAlignment: boolean;
  /** Whether the record applies its protection: on a cell format it overrides the parent named style's, on a named
   *  style it is part of the style. */
  readonly applyProtection: boolean;
  /** Whether the cell text carries a leading apostrophe that marks it as text. */
  readonly quotePrefix: boolean;
  /** The `<protection>` child; `null` when the record has none. */
  readonly protection: CellProtection | null;
  /** Index into `<cellStyleXfs>` of the named style this format inherits from; always 0 for a record read back from a
   *  named style. */
  readonly styleXfIndex?: number;
}

/** Which selector a `Color` carries. */
export const ColorKind: Readonly<{
  None: 0;
  Rgb: 1;
  Theme: 2;
  Indexed: 3;
  Auto: 4;
}>;
/** Union of the {@link ColorKind} ordinals. */
export type ColorKind = 0 | 1 | 2 | 3 | 4;

/** A colour as an OOXML `<color>` element states it: `kind` selects the meaningful field. `ColorKind.None`
 *  is no colour. A theme, indexed or automatic colour is not resolved here; `Workbook.resolveColor` renders
 *  it. Where an input takes a {@link ColorInput}, `"#RRGGBB"` / `"#AARRGGBB"` is accepted too. */
export interface Color {
  /** Which selector the colour carries; only the matching field below is meaningful. */
  readonly kind: ColorKind;
  /** The colour as 0xAARRGGBB; meaningful when `kind` is RGB. */
  readonly argb: number;
  /** The theme colour index; meaningful when `kind` is theme. */
  readonly theme: number;
  /** The tint from -1 (darker) to 1 (lighter). A spreadsheet colour (cell, font, fill, border, conditional format, tab,
   *  sparkline) carries it on any kind and draws it on all but none, auto and indexed 64, storing it as Excel does, a
   *  signed 16-bit fraction of 32767 truncated toward zero, so a set tint reads back quantised (0.5 reads back as
   *  16383/32767) and one that truncates to 0 reads back as 0. A chart or shape colour reads it only when `kind` is
   *  theme and keeps its 1e-5 quantisation. Must be finite; NaN or infinity fails with
   *  `StatusCode.InvalidArgument`. */
  readonly tint: number;
  /** The legacy palette index; meaningful when `kind` is indexed. */
  readonly indexed: number;
}

/**
 * Plain-data shape of a font record (OOXML `<font>`), as `Workbook.ooxml.getFont` returns it.
 *
 * A font with `scheme` minor or major takes the name of the theme's face for the workbook profile's script (the
 * script entry for a ja, ko, zh or th profile, the latin face for any other), whenever the font, the theme or the
 * profile changes; the name given for it is replaced. A theme with no entry for the script leaves the name as it is.
 *
 * A cell font saves a `false` flag (`bold` through `extend`) the way Excel does, as no flag at all, so after a save and
 * reload it reads `null`; a differential font keeps `false`.
 */
export interface Font {
  /** The typeface name; `null` when the font names none. */
  readonly name: string | null;
  /** The font size in points; `null` without a `<sz>` element, which on a differential font leaves the size unchanged
   *  (a workbook font always has one). */
  readonly sizePt: number | null;
  /** Whether the font is bold (`<b>`); `null` without the element, which on a differential font leaves bold unchanged,
   *  while `false` switches it off. */
  readonly bold: boolean | null;
  /** Whether the font is italic (`<i>`), with the same `null` rule as `bold`. */
  readonly italic: boolean | null;
  /** Whether the text is struck through (`<strike>`), with the same `null` rule as `bold`. */
  readonly strike: boolean | null;
  /** Whether the glyphs are drawn as outlines (`<outline>`), with the same `null` rule as `bold`. */
  readonly outline: boolean | null;
  /** Whether the glyphs carry a shadow (`<shadow>`), with the same `null` rule as `bold`. */
  readonly shadow: boolean | null;
  /** Whether the glyphs are condensed (`<condense>`), with the same `null` rule as `bold`. */
  readonly condense: boolean | null;
  /** Whether the glyphs are extended (`<extend>`), with the same `null` rule as `bold`. */
  readonly extend: boolean | null;
  /** The underline style. */
  readonly underline: UnderlineStyle;
  /** The vertical alignment of the text run (baseline, superscript or subscript). */
  readonly vertAlign: FontVerticalAlign;
  /** The font-family class; `null` without a `<family>` element. */
  readonly family: FontFamily | null;
  /** The charset codepage id, 0 to 255 (for example 128 for Shift_JIS); `null` without a `<charset>` element. */
  readonly charset: number | null;
  /** The theme font set the font links to (major or minor); the none value when the font has no `<scheme>` element.
   *  Meaningful only on a workbook that carries a theme part. */
  readonly scheme: FontScheme;
  /** The `<color>` element; the none kind without one, which renders as the automatic colour. */
  readonly color: Color;
}

/** Argument of `Workbook.ooxml.addFont` / `setFont` / `Workbook.setDefaultFont`, and the `font` of a {@link DxfInput}:
 *  a font record whose keys are all optional. A colour takes `"#RRGGBB"` / `"#AARRGGBB"` too. The {@link Font} a read
 *  returns passes as is. */
export interface FontInput {
  /** The typeface name; omitted or `null` takes the Normal style's name on a workbook font and is absent on a
   *  differential font. A workbook font refuses an empty name. */
  name?: string | null;
  /** The font size in points; omitted or `null` takes the Normal style's size on a workbook font and leaves the size
   *  unchanged on a differential font. */
  sizePt?: number | null;
  /** Whether the font is bold; omitted or `null` is absent, which on a differential font leaves bold unchanged. */
  bold?: boolean | null;
  /** Whether the font is italic; omitted or `null` is absent. */
  italic?: boolean | null;
  /** Whether the text is struck through; omitted or `null` is absent. */
  strike?: boolean | null;
  /** Whether the glyphs are drawn as outlines; omitted or `null` is absent. */
  outline?: boolean | null;
  /** Whether the glyphs carry a shadow; omitted or `null` is absent. */
  shadow?: boolean | null;
  /** Whether the glyphs are condensed; omitted or `null` is absent. */
  condense?: boolean | null;
  /** Whether the glyphs are extended; omitted or `null` is absent. */
  extend?: boolean | null;
  /** The underline style; omitted is none. */
  underline?: UnderlineStyle;
  /** The vertical alignment of the text run; omitted is none. */
  vertAlign?: FontVerticalAlign;
  /** The font-family class; omitted, `null` or 0 is absent. */
  family?: FontFamily | null;
  /** The charset codepage id, 0 to 255; omitted, `null` or 0 is absent. Outside that range is `InvalidArgument`. */
  charset?: number | null;
  /** The theme font set the font links to; omitted is none. */
  scheme?: FontScheme;
  /** The font colour; omitted is no colour, and a hex string such as #RRGGBB is accepted. */
  color?: ColorInput | null;
}

/** Plain-data shape of a fill record (OOXML `<fill>`), as `Workbook.ooxml.getFill` returns it. */
export interface Fill {
  /** The fill pattern (none, solid or one of the standard patterns). */
  readonly pattern: FillPattern;
  /** The pattern's `<fgColor>`; the none kind when the element is absent. */
  readonly foreground: Color;
  /** The pattern's `<bgColor>`; the none kind when the element is absent. */
  readonly background: Color;
  /** The gradient of a `<gradientFill>`, which makes the pattern fields ignored; `null` for a pattern fill. */
  readonly gradient: GradientFill | null;
}

/** A gradient fill. */
export interface GradientFill {
  /** Whether the gradient is linear or path. */
  readonly type: GradientType;
  /** The angle of a linear gradient in degrees. */
  readonly angleDeg: number;
  /** The left edge (0..1) of a path gradient's focus. */
  readonly left: number;
  /** The right edge (0..1) of a path gradient's focus. */
  readonly right: number;
  /** The top edge (0..1) of a path gradient's focus. */
  readonly top: number;
  /** The bottom edge (0..1) of a path gradient's focus. */
  readonly bottom: number;
  /** The gradient's colour stops. */
  readonly stops: readonly GradientStop[];
}

/** One stop of a `GradientFill`. */
export interface GradientStop {
  /** The position of the stop along the gradient, 0..1. */
  readonly position: number;
  /** The colour at the stop. */
  readonly color: Color;
}

/** Argument of `Workbook.ooxml.addFill`, and the `fill` of a {@link DxfInput}: a fill record whose keys are all
 *  optional. A colour takes `"#RRGGBB"` / `"#AARRGGBB"` too. The {@link Fill} a read returns passes as is. */
export interface FillInput {
  /** The fill pattern; omitted is none. */
  pattern?: FillPattern;
  /** The pattern's foreground colour; omitted is no colour. */
  foreground?: ColorInput;
  /** The pattern's background colour; omitted is no colour. */
  background?: ColorInput;
  /** A gradient; when given, the record is a gradient fill and the pattern fields are ignored. */
  gradient?: GradientFillInput | null;
}

/** A gradient of a {@link FillInput}; an omitted key is 0 (`type` linear). */
export interface GradientFillInput {
  /** Whether the gradient is linear or path; omitted is linear. */
  type?: GradientType;
  /** The angle of a linear gradient in degrees; omitted is 0.
   *  Must be finite; NaN or infinity fails with `StatusCode.InvalidArgument`
   *  unless it restates the value the record holds (a loaded file's). */
  angleDeg?: number;
  /** The left edge (0..1) of a path gradient's focus.
   *  Must be finite; NaN or infinity fails with `StatusCode.InvalidArgument`
   *  unless it restates the value the record holds (a loaded file's). */
  left?: number;
  /** The right edge (0..1) of a path gradient's focus.
   *  Must be finite; NaN or infinity fails with `StatusCode.InvalidArgument`
   *  unless it restates the value the record holds (a loaded file's). */
  right?: number;
  /** The top edge (0..1) of a path gradient's focus.
   *  Must be finite; NaN or infinity fails with `StatusCode.InvalidArgument`
   *  unless it restates the value the record holds (a loaded file's). */
  top?: number;
  /** The bottom edge (0..1) of a path gradient's focus.
   *  Must be finite; NaN or infinity fails with `StatusCode.InvalidArgument`
   *  unless it restates the value the record holds (a loaded file's). */
  bottom?: number;
  /** The gradient's colour stops; omitted is none. More than 1024 fails with `StatusCode.SecurityResourceLimit`. */
  stops?: readonly GradientStopInput[];
}

/** One stop of a {@link GradientFillInput}; an omitted key is 0 (`color` none). */
export interface GradientStopInput {
  /** The position of the stop along the gradient, 0..1; omitted is 0.
   *  Must be finite; NaN or infinity fails with `StatusCode.InvalidArgument`
   *  unless it restates the value the record holds (a loaded file's). */
  position?: number;
  /** The colour at the stop; omitted is no colour. */
  color?: ColorInput;
}

/** One side of a `Border`. */
export interface BorderSide {
  /** The line style of the side (none, thin, medium, dashed, ...). */
  readonly style: BorderStyle;
  /** The side's `<color>`; the none kind without one. */
  readonly color: Color;
}

/** Argument of `Workbook.ooxml.addBorder`, and the `border` of a {@link DxfInput}: a border record whose keys
 *  are all optional. The {@link Border} a read returns
 *  passes as is. */
export interface BorderInput {
  /** The left side; omitted has no line style and no colour. */
  left?: BorderSideInput;
  /** The right side; omitted has no line style and no colour. */
  right?: BorderSideInput;
  /** The top side; omitted has no line style and no colour. */
  top?: BorderSideInput;
  /** The bottom side; omitted has no line style and no colour. */
  bottom?: BorderSideInput;
  /** The diagonal line; omitted has no line style and no colour. */
  diagonal?: BorderSideInput;
  /** Whether the diagonal runs from bottom left to top right; omitted is `false`. */
  diagonalUp?: boolean;
  /** Whether the diagonal runs from top left to bottom right; omitted is `false`. */
  diagonalDown?: boolean;
}

/** One side of a {@link BorderInput}; an omitted `style` is `None`. */
export interface BorderSideInput {
  /** The line style of the side; omitted is none. */
  style?: BorderStyle;
  /** The side's colour; omitted is no colour. */
  color?: ColorInput;
}

/** Plain-data shape of a border record (OOXML `<border>`), as `Workbook.ooxml.getBorder` returns it. */
export interface Border {
  /** The left side. */
  readonly left: BorderSide;
  /** The right side. */
  readonly right: BorderSide;
  /** The top side. */
  readonly top: BorderSide;
  /** The bottom side. */
  readonly bottom: BorderSide;
  /** The line drawn diagonally; `diagonalUp` and `diagonalDown` choose its directions. */
  readonly diagonal: BorderSide;
  /** Whether the diagonal runs from bottom left to top right. */
  readonly diagonalUp: boolean;
  /** Whether the diagonal runs from top left to bottom right. */
  readonly diagonalDown: boolean;
}

/** Argument of `Workbook.ooxml.addCellXf`: an `<xf>` record.
 *  `<alignment>` is written when `alignment` is given and `<protection>` when `protection` is.
 *  The {@link CellXf} a read returns passes as is. An `apply*` flag's default depends on the table: included for a
 *  named style (`addCellStyleXf` / `setCellStyleXf`), not applied for a cell format (`addCellXf` / `setCellXf`). */
export interface CellXfInput {
  /** Index of the font in the workbook font table. */
  fontIndex: number;
  /** Index of the fill in the workbook fill table. */
  fillIndex: number;
  /** Index of the border in the workbook border table. */
  borderIndex: number;
  /** The number format id: a built-in id or one declared in `<numFmts>`. */
  numFmtId: number;
  /** The `<alignment>` child; omitted or `null` writes none, `{}` an empty `<alignment/>`. */
  alignment?: AlignmentInput | null;
  /** Whether the record applies its number format, as on {@link CellXf}; omitted or `null` takes the default above. */
  applyNumberFormat?: boolean | null;
  /** Whether the record applies its font, as on {@link CellXf}; omitted or `null` takes the default above. */
  applyFont?: boolean | null;
  /** Whether the record applies its fill, as on {@link CellXf}; omitted or `null` takes the default above. */
  applyFill?: boolean | null;
  /** Whether the record applies its border, as on {@link CellXf}; omitted or `null` takes the default above. */
  applyBorder?: boolean | null;
  /** Whether the record applies its alignment, as on {@link CellXf}; omitted or `null` takes the default above. */
  applyAlignment?: boolean | null;
  /** Whether the record applies its protection, as on {@link CellXf}; omitted or `null` takes the default above. */
  applyProtection?: boolean | null;
  /** Whether the cell text carries a leading apostrophe that marks it as text; omitted is `false`. */
  quotePrefix?: boolean;
  /** The `<protection>` child; omitted or `null` writes none, `{}` an empty `<protection/>`. */
  protection?: CellProtectionInput | null;
  /** Index into `<cellStyleXfs>` of the named style this format inherits from; it must name an entry added as a
   *  named-style format. Defaults to 0. */
  styleXfIndex?: number;
}

/** Return type of `Sheet.getCellFormat`: the format a cell shows, read from its effective XF (cell, then row,
 *  then column, then the default). Conditional formatting is not applied. The XF indexes live under
 *  `Sheet.ooxml`: the effective one in `getEffectiveStyle`, the cell's own in `getCellXfIndex`. */
export interface CellFormat {
  /** Which layer (cell, row, column or default) the effective XF came from. */
  readonly source: EffectiveStyleSource;
  /** The number format code, as `getNumberFormat` reads it. `General` for General. */
  readonly numberFormat: string;
  /** The cell's font. */
  readonly font: Font;
  /** The cell's fill. */
  readonly fill: Fill;
  /** The cell's border. */
  readonly border: Border;
  /** The XF's alignment, as stated: every field is `null` when the XF states none. */
  readonly alignment: Alignment;
  /** The XF's protection, as stated: every field is `null` when the XF states none. */
  readonly protection: CellProtection;
}

/** How a cell's text is placed (OOXML `<alignment>`). A field is `null` when the attribute is omitted and carries
 *  its value when stated, a schema default (`General`, `Bottom`, `false`, 0) included. */
export interface Alignment {
  /** The horizontal alignment; `null` when omitted. */
  readonly horizontal: HorizontalAlign | null;
  /** The vertical alignment; `null` when omitted (bottom). */
  readonly vertical: VerticalAlign | null;
  /** Whether text wraps within the cell; `null` when omitted. */
  readonly wrapText: boolean | null;
  /** Whether text shrinks to fit the cell width; `null` when omitted. */
  readonly shrinkToFit: boolean | null;
  /** The indent level, 0 to 255; `null` when omitted. */
  readonly indent: number | null;
  /** The text rotation in degrees, 0 to 180, or 255 for vertical text; `null` when omitted. A file can store 181
   *  to 254, which `setCellXf` / `setCellStyleXf` take back when it equals the replaced record's. */
  readonly textRotation: number | null;
  /** The text reading order; `null` when omitted. */
  readonly readingOrder: ReadingOrder | null;
  /** Whether the last line is justified, effective with distributed horizontal alignment; `null` when omitted. */
  readonly justifyLastLine: boolean | null;
  /** The signed indent relative to the parent style; `null` when omitted. */
  readonly relativeIndent: number | null;
}

/** The `<alignment>` attributes to write. An omitted or `null` key leaves the attribute out; a value is written as
 *  stated, a schema default included. The {@link Alignment} a read returns passes as is. */
export interface AlignmentInput {
  /** The horizontal alignment. */
  horizontal?: HorizontalAlign | null;
  /** The vertical alignment. */
  vertical?: VerticalAlign | null;
  /** Whether text wraps within the cell. */
  wrapText?: boolean | null;
  /** Whether text shrinks to fit the cell width. */
  shrinkToFit?: boolean | null;
  /** The indent level, 0 to 255. */
  indent?: number | null;
  /** The text rotation in degrees, 0 to 180, or 255 for vertical text; 181 to 254 only when it equals the rotation
   *  of the record `setCellXf` / `setCellStyleXf` replaces. */
  textRotation?: number | null;
  /** The text reading order. */
  readingOrder?: ReadingOrder | null;
  /** Whether the last line is justified, effective with distributed horizontal alignment. */
  justifyLastLine?: boolean | null;
  /** The signed indent relative to the parent style. */
  relativeIndent?: number | null;
}

/** Whether a cell is locked and its formula hidden while the sheet is protected (OOXML `<protection>`). A field is
 *  `null` when the attribute is omitted and carries its value when stated, a schema default (locked, not hidden)
 *  included. */
export interface CellProtection {
  /** `true` when the cell is locked, so it cannot be edited while its sheet is protected; `null` when omitted
   *  (locked). */
  readonly locked: boolean | null;
  /** `true` when the cell's formula is hidden from the formula bar while its sheet is protected; `null` when omitted
   *  (not hidden). */
  readonly hidden: boolean | null;
}

/** The `<protection>` attributes to write. An omitted or `null` key leaves the attribute out; a value is written as
 *  stated, a schema default included. The {@link CellProtection} a read returns passes as is. */
export interface CellProtectionInput {
  /** Whether cells are locked once the sheet is protected. */
  locked?: boolean | null;
  /** Whether the formula is hidden once the sheet is protected. */
  hidden?: boolean | null;
}

/** The record form of a {@link ColorInput}: a {@link Color} whose selector fields may be left out. An omitted or
 *  `null` `argb`, `theme`, `tint` or `indexed` is 0. A {@link Color} a read returns passes as is. */
export interface ColorFieldsInput {
  /** Which selector the colour carries; only the matching field below is meaningful. */
  kind: ColorKind;
  /** The colour as 0xAARRGGBB; meaningful when `kind` is RGB. */
  argb?: number | null;
  /** The theme colour index; meaningful when `kind` is theme. */
  theme?: number | null;
  /** The tint from -1 (darker) to 1 (lighter), stored as {@link Color.tint} describes. */
  tint?: number | null;
  /** The legacy palette index; meaningful when `kind` is indexed. */
  indexed?: number | null;
}

/** A colour in a format patch: `"#RRGGBB"` or `"#AARRGGBB"` (either case; alpha defaults to `FF`), or a
 *  {@link ColorFieldsInput}. */
export type ColorInput = string | ColorFieldsInput;

/** The font keys of a {@link CellFormatPatch}; an omitted key keeps its value. */
export interface FontPatch {
  /** The typeface name; omitted keeps it, `null` resets it to the Normal style's font name. A stated name, even
   *  the current one, with `scheme` omitted also sets `scheme` to `None`, as Excel unlinks a font from the theme
   *  when its name is entered: a theme-linked font is drawn with the theme's face whatever name it stores. A
   *  different name with `family` and `charset` both omitted also gives the font the family and charset Excel uses
   *  for the new face (those of the Normal font when the face is the Normal font's); a same-face rename keeps them. */
  readonly name?: string | null;
  /** The font size in points, 1 to 409; omitted keeps it, `null` resets it to the Normal style's font size. */
  readonly sizePt?: number | null;
  /** Whether the font is bold; omitted keeps it, `null` removes the `<b>` element. */
  readonly bold?: boolean | null;
  /** Whether the font is italic; omitted keeps it, `null` removes the `<i>` element. */
  readonly italic?: boolean | null;
  /** Whether the text is struck through; omitted keeps it, `null` removes the `<strike>` element. */
  readonly strike?: boolean | null;
  /** Whether the glyphs are drawn as outlines; omitted keeps it, `null` removes the `<outline>` element. */
  readonly outline?: boolean | null;
  /** Whether the glyphs carry a shadow; omitted keeps it, `null` removes the `<shadow>` element. */
  readonly shadow?: boolean | null;
  /** Whether the glyphs are condensed; omitted keeps it, `null` removes the `<condense>` element. */
  readonly condense?: boolean | null;
  /** Whether the glyphs are extended; omitted keeps it, `null` removes the `<extend>` element. */
  readonly extend?: boolean | null;
  /** The underline style; omitted keeps it. */
  readonly underline?: UnderlineStyle;
  /** The vertical alignment of the text run (baseline, superscript or subscript); omitted keeps it. */
  readonly vertAlign?: FontVerticalAlign;
  /** The font-family class; omitted keeps it, `null` or 0 removes the `<family>` element. A different name resets it;
   *  state it to keep a value. */
  readonly family?: FontFamily | null;
  /** The charset codepage id; omitted keeps it, `null` or 0 removes the `<charset>` element. A different name resets
   *  it; state it to keep a value. */
  readonly charset?: number | null;
  /** The theme font set the font links to; omitted keeps it. */
  readonly scheme?: FontScheme;
  /** The font colour; omitted keeps it, `null` removes the `<color>` element. */
  readonly color?: ColorInput | null;
}

/** The fill keys of a {@link CellFormatPatch}. Any fill key but `gradient` drops a gradient. */
export interface FillPatch {
  /** The fill pattern; omitted keeps it. */
  readonly pattern?: FillPattern;
  /** The pattern's foreground colour; omitted keeps it. Setting it on a fill without a pattern makes the fill solid
   *  unless `pattern` is given. */
  readonly foreground?: ColorInput;
  /** The pattern's background colour; omitted keeps it. Setting it on a fill without a pattern makes the fill solid
   *  unless `pattern` is given. */
  readonly background?: ColorInput;
  /** A gradient to set, which replaces the pattern; omitted keeps it, `null` drops the gradient. */
  readonly gradient?: GradientFillInput | null;
}

/** One border side of a {@link BorderPatch}. */
export interface BorderSidePatch {
  /** The line style of the side; omitted keeps it. */
  readonly style?: BorderStyle;
  /** The colour of the side; omitted keeps it. */
  readonly color?: ColorInput;
}

/** The border keys of a {@link CellFormatPatch}; each side merges into the current side. */
export interface BorderPatch {
  /** Changes to the left side, merged into the current side; omitted keeps it. */
  readonly left?: BorderSidePatch;
  /** Changes to the right side, merged into the current side; omitted keeps it. */
  readonly right?: BorderSidePatch;
  /** Changes to the top side, merged into the current side; omitted keeps it. */
  readonly top?: BorderSidePatch;
  /** Changes to the bottom side, merged into the current side; omitted keeps it. */
  readonly bottom?: BorderSidePatch;
  /** Changes to the diagonal line, merged into the current line; omitted keeps it. */
  readonly diagonal?: BorderSidePatch;
  /** Whether the diagonal runs from bottom left to top right; omitted keeps it. */
  readonly diagonalUp?: boolean;
  /** Whether the diagonal runs from top left to bottom right; omitted keeps it. */
  readonly diagonalDown?: boolean;
}

/** The alignment keys of a {@link CellFormatPatch}. `null` clears a key, which then reads back `null` (the attribute
 *  is omitted); the {@link Alignment} a read returns copies exactly. */
export interface AlignmentPatch {
  /** The horizontal alignment; omitted keeps it, `null` clears it. */
  readonly horizontal?: HorizontalAlign | null;
  /** The vertical alignment; omitted keeps it, `null` clears it. */
  readonly vertical?: VerticalAlign | null;
  /** Whether text wraps within the cell; omitted keeps it, `null` clears it. */
  readonly wrapText?: boolean | null;
  /** Whether text shrinks to fit the cell width; omitted keeps it, `null` clears it. */
  readonly shrinkToFit?: boolean | null;
  /** The indent level, 0 to 255; omitted keeps it, `null` clears it. */
  readonly indent?: number | null;
  /** The text rotation in degrees, 0 to 180, or 255 for vertical text, or 181 to 254 when every cell of the range
   *  already holds it; omitted keeps it, `null` clears it. */
  readonly textRotation?: number | null;
  /** The text reading order; omitted keeps it, `null` clears it. */
  readonly readingOrder?: ReadingOrder | null;
  /** Whether the last line is justified, effective with distributed horizontal alignment; omitted keeps it, `null`
   *  clears it. */
  readonly justifyLastLine?: boolean | null;
  /** The signed indent relative to the parent style; omitted keeps it, `null` clears it. */
  readonly relativeIndent?: number | null;
}

/** The protection keys of a {@link CellFormatPatch}. `null` clears a key, which then reads back `null` (the attribute
 *  is omitted); the {@link CellProtection} a read returns copies exactly. */
export interface CellProtectionPatch {
  /** Whether cells are locked once the sheet is protected; omitted keeps it, `null` clears it. */
  readonly locked?: boolean | null;
  /** Whether the formula is hidden once the sheet is protected; omitted keeps it, `null` clears it. */
  readonly hidden?: boolean | null;
}

/** Argument of `Sheet.updateCellFormat`: the format keys to change, each group merged into the current format.
 *  An omitted key keeps its value. `null` is taken where the key's own doc gives it a meaning: it clears the
 *  attribute (`Font.bold`, `Font.family`, `Alignment.horizontal`, `CellProtection.locked`, ...), resets `Font.name`
 *  and `Font.sizePt` to the Normal style's, and removes the font `<color>`; on any other key it throws `TypeError`.
 *  A group also takes the matching record `getCellFormat` returns, so
 *  `updateCellFormat(range, ws.getCellFormat(cell))` copies a format (`source` is ignored); any
 *  other key throws `TypeError`. A group whose keys are all omitted (`font: {}`) changes nothing. A code a file
 *  holds with a character Excel narrows on entry but keeps on open reads back as stored, and is narrowed when
 *  passed back. */
export interface CellFormatPatch {
  /** A number format code, read as `addNumberFormat` reads it; `General` resets it. */
  readonly numberFormat?: string;
  /** Changes to the font. */
  readonly font?: FontPatch;
  /** Changes to the fill. */
  readonly fill?: FillPatch;
  /** Changes to the border. */
  readonly border?: BorderPatch;
  /** Changes to the alignment. */
  readonly alignment?: AlignmentPatch;
  /** Changes to the protection. */
  readonly protection?: CellProtectionPatch;
}

/** One `<rPh>` block: `text` reads the half-open span `[start, end)` of the
 *  cell's surface text, measured in UTF-16 code units. */
export interface PhoneticRun {
  /** The inclusive start of the span, in UTF-16 code units. */
  readonly start: number;
  /** The exclusive end of the span, in UTF-16 code units. */
  readonly end: number;
  /** The kana reading of the span. */
  readonly text: string;
}

/** Kana form of a phonetic guide (`<phoneticPr type>`). */
export const PhoneticType: Readonly<{
  HalfwidthKatakana: 0;
  FullwidthKatakana: 1;
  Hiragana: 2;
  NoConversion: 3;
}>;
/** Union of the {@link PhoneticType} ordinals. */
export type PhoneticType = 0 | 1 | 2 | 3;

/** Distribution of a phonetic guide over its base text (`<phoneticPr alignment>`). */
export const PhoneticAlignment: Readonly<{
  NoControl: 0;
  Left: 1;
  Center: 2;
  Distributed: 3;
}>;
/** Union of the {@link PhoneticAlignment} ordinals. */
export type PhoneticAlignment = 0 | 1 | 2 | 3;

/** How a cell's phonetic guide renders (OOXML `<phoneticPr>`). `fontIndex`
 *  indexes the workbook's font table for the ruby text; `type` is the kana
 *  form and `alignment` how the kana is distributed. The all-zero triple
 *  (`HalfwidthKatakana`, `NoControl`) is what Excel infers for a guide written
 *  with no `<phoneticPr>` element. */
export interface PhoneticPropertiesInput {
  /** The index into the workbook's font table of the ruby text. */
  fontIndex: number;
  /** The kana form, a `PhoneticType` value. */
  type: PhoneticType;
  /** How the kana is distributed over the characters it covers, a `PhoneticAlignment` value. */
  alignment: PhoneticAlignment;
}

/** Return type of `Sheet.getCellPhoneticProperties(row, col)`. */
export interface PhoneticProperties extends PhoneticPropertiesInput {
  /** `true` when the properties are explicit: a phoneticPr element or a set call, an all-zero triple included; `false`
   *  for the state an absent element resolves to. Ignored on input. */
  readonly stated: boolean;
}

/** Return type of `Workbook.ooxml.getDxf(dxfIndex)`. */
export interface Dxf {
  /** The font part; `null` when the format sets none. */
  readonly font: Font | null;
  /** The fill part; `null` when the format sets none. */
  readonly fill: Fill | null;
  /** The border part; `null` when the format sets none. */
  readonly border: Border | null;
  /** The number format code; `null` when the format sets none, as `getNumberFormat` reads it. The format's id is
   *  assigned on save. */
  readonly numberFormat: string | null;
  /** The alignment part; `null` when the format sets none. */
  readonly alignment: Alignment | null;
  /** The protection part; `null` when the format sets none. */
  readonly protection: CellProtection | null;
}

/** Argument of `Workbook.ooxml.addDxf`: the parts of a differential format, each optional; each is optional. The {@link
 *  Dxf} record `getDxf` returns is accepted as is; a code a file holds with a character Excel narrows on entry but
 *  keeps on open reads back as stored, and is narrowed when passed back. */
export interface DxfInput {
  /** The font part; omitted or `null` is not set. */
  font?: FontInput | null;
  /** The fill part; omitted or `null` is not set. */
  fill?: FillInput | null;
  /** The border part; omitted or `null` is not set. */
  border?: BorderInput | null;
  /** A number format code, read as `addNumberFormat` reads it; omitted or `null` is not set. The
   *  format's id is assigned on save. */
  numberFormat?: string | null;
  /** The alignment part; omitted or `null` is not set. */
  alignment?: AlignmentInput | null;
  /** The protection part; omitted or `null` is not set. */
  protection?: CellProtectionInput | null;
}
