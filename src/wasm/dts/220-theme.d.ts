/** The theme's typefaces; `*EastAsian` is the `a:ea` face, else the `Jpan` script face. */
export interface ThemeFonts {
  /** The Latin typeface of the major (heading) font set. */
  readonly majorLatin: string;
  /** The East Asian typeface of the major (heading) font set: the `a:ea` face, else the Jpan script face. */
  readonly majorEastAsian: string;
  /** The Latin typeface of the minor (body) font set. */
  readonly minorLatin: string;
  /** The East Asian typeface of the minor (body) font set: the `a:ea` face, else the Jpan script face. */
  readonly minorEastAsian: string;
}

/**
 * One `a:font script="..." typeface="..."` entry of the theme's major or minor
 * font set.
 *
 * To pick the face for text whose font has `scheme` major or minor, choose the
 * script from the font's `charset`: 128 -> `Jpan`, 129 -> `Hang`, 134 -> `Hans`,
 * 136 -> `Hant`, 222 -> `Thai`, anything else -> the latin face
 * (`ThemeFonts.majorLatin` / `minorLatin`; charsets such as 204 have no script
 * entry). Use the same table when choosing by the script of the characters.
 */
export interface ThemeScriptFont {
  /** The font set the face belongs to: major (heading) or minor (body). */
  readonly scheme: FontScheme;
  /** The ISO 15924 script code, such as Jpan. */
  readonly script: string;
  /** The typeface used for the script. */
  readonly typeface: string;
}

/** Return type of `Workbook.getThemeColors()`. */
export interface ThemeColors {
  /** Where the theme came from: the theme part, or the default theme when the part is absent or unparseable. */
  readonly source: ThemeSource;
  /** The 12 scheme colours as `Color` values, each an RGB colour with alpha FF, in `a:clrScheme` order: dk1, lt1, dk2,
   *  lt2, accent1 to accent6, hlink, folHlink. This is not the order of a colour's theme index, which swaps the first
   *  two pairs (0 = lt1, 1 = dk1, 2 = lt2, 3 = dk2). A value read here passes to `Workbook.setThemeColors` unchanged. */
  readonly colors: readonly Color[];
}

/** Argument of `Workbook.setThemeColors`: the 12 scheme colours, each a {@link ColorInput} (an RGB colour). */
export interface ThemeColorsInput {
  /** The 12 scheme colours in `a:clrScheme` order: dk1, lt1, dk2, lt2, accent1 to accent6, hlink, folHlink. Each is an
   *  RGB colour; its alpha is ignored. */
  colors: readonly ColorInput[];
}

/** Argument of `Workbook.setThemeScriptFont`: one script's typeface in the major (`FontScheme.Major`) or minor
 *  (`FontScheme.Minor`) font set. */
export interface ThemeScriptFontInput {
  /** The font set to change: major (heading) or minor (body); the none value is rejected. */
  scheme: FontScheme;
  /** The ISO 15924 script code, such as Jpan. */
  script: string;
  /** The typeface used for the script. */
  typeface: string;
}

/** The key of a {@link ThemeScriptFont}: the font set and the script. */
export type ThemeScriptFontKey = Pick<ThemeScriptFontInput, 'scheme' | 'script'>;

/** A resolved colour: 0xFFRRGGBB plus how it was obtained. */
export interface ResolvedColor {
  /** The resolved colour as 0xAARRGGBB. */
  readonly argb: number;
  /** How the colour was obtained (exact, default theme, out-of-range index, unparseable theme or automatic). */
  readonly resolution: ColorResolution;
}

/** The resolved protection of an {@link EffectiveStyle}: the flags a cell has once its XF is resolved. */
export interface EffectiveProtection {
  /** `true` when the cell is locked once its sheet is protected. */
  readonly locked: boolean;
  /** `true` when the cell's formula is hidden once its sheet is protected. */
  readonly hidden: boolean;
}

/** The resolved colour of each border side of an {@link EffectiveStyle}. */
export interface EffectiveBorders {
  /** The resolved colour of the left border. */
  readonly left: ResolvedColor;
  /** The resolved colour of the right border. */
  readonly right: ResolvedColor;
  /** The resolved colour of the top border. */
  readonly top: ResolvedColor;
  /** The resolved colour of the bottom border. */
  readonly bottom: ResolvedColor;
  /** The resolved colour of the diagonal border. */
  readonly diagonal: ResolvedColor;
}

/** Return type of `Sheet.ooxml.getEffectiveStyle(...)`. */
export interface EffectiveStyle {
  /** The index of the selected cell format record. */
  readonly xfIndex: number;
  /** The level that supplied the format record, an `EffectiveStyleSource` value. */
  readonly source: EffectiveStyleSource;
  /** The index into the font table. */
  readonly fontIndex: number;
  /** The index into the fill table. */
  readonly fillIndex: number;
  /** The index into the border table. */
  readonly borderIndex: number;
  /** The resolved font color. */
  readonly fontColor: ResolvedColor;
  /** The resolved foreground (pattern) color of the fill. */
  readonly fillForeground: ResolvedColor;
  /** The resolved background color of the fill. */
  readonly fillBackground: ResolvedColor;
  /** The resolved color of each border. */
  readonly borders: EffectiveBorders;
  /** The cell protection flags. */
  readonly protection: EffectiveProtection;
  /** The number format code, as `getNumberFormat` reads it. */
  readonly numberFormat: string;
}

/** Return type of `Workbook.getIterative()`. */
export interface IterativeSettings {
  /** `true` when iterative calculation is switched on. */
  readonly enabled: boolean;
  /** The stored iteration count; meaningful even while `enabled` is `false`. A file's count runs verbatim and may lie
   *  outside 1..32767; 0 runs no pass. A count above 2147483647 reads as 2147483647. */
  readonly maxIterations: number;
  /** The stored absolute convergence threshold; meaningful even while `enabled` is `false`. */
  readonly maxChange: number;
}

/** Argument of `Workbook.updateIterative`; every field is required when given, so `null` throws `TypeError`. */
export type IterativeSettingsPatch = Patch<IterativeSettings>;
