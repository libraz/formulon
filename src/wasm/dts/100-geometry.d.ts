/** Which figure a geometry call uses for column widths and the default row height.
 *  `Display` is the screen figure of the workbook profile's host: Windows `Range.Width` at 96 DPI, or Mac Excel's
 *  whole-point layout. `Print` is the DPI-stable Windows figure pagination breaks on, on every host. A sheet that
 *  declares no default row height lays rows out at the Normal font's row height in `Display` and at 102/7 pt in
 *  `Print`. */
export const GeometryMode: Readonly<{
  Display: 0;
  Print: 1;
}>;
/** Union of the {@link GeometryMode} ordinals. */
export type GeometryMode = 0 | 1;

/** Windows or Mac column-width model. */
export const WidthPlatform: Readonly<{
  Win: 0;
  Mac: 1;
}>;
/** Union of the {@link WidthPlatform} ordinals. */
export type WidthPlatform = 0 | 1;

/** Return type of `Sheet.getWidthModel(...)`. `pointsPerChar` and `paddingPt` are per displayed
 *  character: `chars * pointsPerChar + paddingPt`; stored widths go through `convertColumnCharsToPt`, which
 *  snaps to whole screen pixels (whole points under a Mac profile, where a pixel is a point). */
export interface WidthModel {
  /** The points added per displayed character. */
  readonly pointsPerChar: number;
  /** The constant padding in points. */
  readonly paddingPt: number;
  /** The point size of the Normal font. */
  readonly normalFontSizePt: number;
  /** `false` when the Normal font is not a measured column-width calibration point of the platform and that platform's
   *  Calibri 11 figure was extrapolated. */
  readonly calibrated: boolean;
  /** The name of the Normal font the metrics were looked up for. Under a Mac profile a Normal font that follows the
   *  theme reports the theme's font. */
  readonly normalFontName: string;
  /** The `WidthPlatform` whose metrics the model uses. `Print` mode always reports Windows. */
  readonly platform: WidthPlatform;
}

/** Sheet default column / row metrics (`<sheetFormatPr>`). `defaultColumnWidthChars` and `defaultRowHeightPt`
 *  are `null` when the sheet stores none; on update, `null` clears the stored value and an omitted key keeps it.
 *  The ranges below are what an update accepts; a sheet loaded from a file Excel itself refuses can read a width or
 *  base above 255, and an `.xlsb` save writes the format's default in its place and counts it in
 *  `deferredFeatureCount`. */
export interface SheetFormatDefaultsInput {
  /** The stored default column width in characters, column padding included, 0 to 255; `null` when the sheet stores
   *  none (on update, `null` clears it). */
  readonly defaultColumnWidthChars: number | null;
  /** The stored default row height in points, 0 to 409.6; `null` when the sheet stores none (on update, `null` clears
   *  it). Excel reads an `.xlsb` default above 409.5 as 409.5. An update that sets it without `customHeight` also sets
   *  `customHeight` to `true`, and one that clears it sets `customHeight` to `false`, as Excel stores a default row
   *  height the user chose. */
  readonly defaultRowHeightPt: number | null;
  /** The base column width in characters, a whole number from 0 to 255, from which Excel derives the default column
   *  width when none is stored; the OOXML default is 8. */
  readonly baseColumnWidthChars: number;
  /** `true` when `defaultRowHeightPt` is an explicit override that stays as written, rather than a cached figure Excel
   *  recomputes from the Normal font; an omitted key on update keeps the stored flag, unless the same update sets or
   *  clears `defaultRowHeightPt`. */
  readonly customHeight: boolean;
  /** `true` when rows are hidden by default unless they say otherwise; an omitted key on update keeps the stored flag. */
  readonly zeroHeight: boolean;
}

/** Argument of `Sheet.updateFormatDefaults`. `null` clears `defaultColumnWidthChars` and `defaultRowHeightPt`; the
 *  other keys have no cleared form. */
export type SheetFormatDefaultsPatch = Patch<
  SheetFormatDefaultsInput,
  'defaultColumnWidthChars' | 'defaultRowHeightPt'
>;

/** Return type of `Sheet.getFormatDefaults()`. The effective
 *  values are read-only and ignored by `updateFormatDefaults`. */
export interface SheetFormatDefaults extends SheetFormatDefaultsInput {
  /** Stored width in characters the sheet lays columns out with: the stated default column width when set, else the
   *  width Excel derives from the base column width and the Normal font (Windows, Calibri 11, base 8: 9.140625, shown
   *  as 8.43; Mac, Calibri 11, base 10: 10.83203125, shown as 10). Under a Mac profile a sheet that stores no default
   *  row height (no `<sheetFormatPr>`) derives it from base 10, although `baseColumnWidthChars` still reads 8.
   *  Read-only. */
  readonly effectiveDefaultColumnWidthChars: number;
  /** Points the sheet lays rows out with on screen: the stated default row height when set, else the Normal font's row
   *  height on the profile's host (Windows Calibri 11: 15). On a Mac profile a stated height without `customHeight`
   *  gives way to the Normal font's when that font is measured. 0 when the sheet hides rows by default. Read-only. */
  readonly effectiveDefaultRowHeightPt: number;
  /** Points a row with no height of its own takes when it is shown: the figure `effectiveDefaultRowHeightPt` reads on
   *  a sheet that does not hide rows by default, whatever `zeroHeight` says. Read-only. */
  readonly effectiveVisibleRowHeightPt: number;
}
