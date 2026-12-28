/** An inclusive 0-based span of rows or columns. */
export interface Span {
  /** The 0-based first row or column. */
  readonly first: number;
  /** The 0-based last row or column, inclusive. */
  readonly last: number;
}

/** The rows and columns repeated on every printed page (`_xlnm.Print_Titles`); an axis that does not repeat is
 *  `null`. */
export interface PrintTitles {
  /** The rows repeated at the top of every printed page; `null` when no rows repeat. */
  readonly rows: Span | null;
  /** The columns repeated at the left of every printed page; `null` when no columns repeat. */
  readonly columns: Span | null;
}

/** Argument of `Sheet.setPrintTitles`: each axis is a {@link Span}, a span string (`$` allowed; a string that does not
 *  parse fails with the parser's status and `parseError`, a span on the wrong axis with `StatusCode.InvalidArgument`) or
 *  `null` for no repeat. The {@link PrintTitles} a read returns passes as is. */
export interface PrintTitlesInput {
  /** The rows to repeat: a span, a row span string (such as `'3'` or `'1:2'`), or `null` for no repeat. */
  rows: Span | string | null;
  /** The columns to repeat: a span, a column span string (such as `'B'` or `'A:B'`), or `null` for no repeat. */
  columns: Span | string | null;
}

/** One row break (`<rowBreaks><brk>`). */
export interface RowBreak {
  /** 0-based row the break sits before. */
  readonly row: number;
  /** The first column the break covers (OOXML `min`). */
  readonly first: number;
  /** The last column the break covers (OOXML `max`). */
  readonly last: number;
  /** `true` for a break a user placed, `false` for one Excel computed. */
  readonly manual: boolean;
}

/** One column break (`<colBreaks><brk>`). */
export interface ColumnBreak {
  /** 0-based column the break sits before. */
  readonly col: number;
  /** The first row the break covers (OOXML `min`). */
  readonly first: number;
  /** The last row the break covers (OOXML `max`). */
  readonly last: number;
  /** `true` for a break a user placed, `false` for one Excel computed. */
  readonly manual: boolean;
}

/** Argument of `Sheet.setRowBreak` / `Sheet.setColumnBreak`. A {@link RowBreak} / {@link ColumnBreak} read back is
 *  accepted; its `row` / `col` is ignored. */
export interface PageBreakInput {
  /** The first row or column the break covers on the perpendicular axis; 0 together with `last` covers the whole row or
   *  column. */
  first?: number;
  /** The last row or column the break covers on the perpendicular axis; 0 together with `first` covers the whole row or
   *  column. */
  last?: number;
  /** `true` for a break a user placed, `false` for one Excel would compute; defaults to `true`. */
  manual?: boolean;
}

/** Page orientation as `<pageSetup orientation>` states it; without the attribute (the printer default) the
 *  orientation reads `null`. */
export const PageOrientation: Readonly<{
  Portrait: 0;
  Landscape: 1;
}>;
/** Union of the {@link PageOrientation} ordinals. */
export type PageOrientation = 0 | 1;

/** The `<pageSetup>` values `Sheet.updatePageSetup` accepts. Only the keys present are applied; every
 * other attribute in the stored XML — including ones this engine does not
 * model, such as `r:id`, `horizontalDpi` and `copies` — is left alone.
 *
 * "Fit onto one page" needs `fitToPage`, `fitToWidth` and `fitToHeight` together. */
export interface PageSetupInput {
  /** The page orientation (portrait or landscape). */
  orientation: PageOrientation;
  /** OOXML paperSize code, a number so that unknown codes round-trip; the common ones are named in `PaperSize` (A4 is
   *  9). A chartsheet stores it but prints on its locale's paper. */
  paperSize: number;
  /** Print scale percentage; a value outside [10, 400] is rejected, not clamped. */
  scalePct: number;
  /** The number of pages across the fit-to-page mode targets. */
  fitToWidth: number;
  /** The number of pages down the fit-to-page mode targets. */
  fitToHeight: number;
  /** `true` selects the fit-to-page mode, stored on `<sheetPr><pageSetUpPr>` rather than `<pageSetup>`. */
  fitToPage: boolean;
}

/** Named OOXML `paperSize` codes the engine knows. `PageSetup.paperSize` stays a `number`: the code set is open
 *  and an unknown code round-trips. B4 and B5 are the JIS sizes. */
export const PaperSize: Readonly<{
  Letter: 1;
  Legal: 5;
  A3: 8;
  A4: 9;
  A5: 11;
  B4: 12;
  B5: 13;
  A6: 70;
}>;

/** Argument of `Sheet.updatePageSetup`. `orientation: null` removes the attribute; the sheet then prints portrait,
 *  or landscape if it is a chartsheet left with no `<pageSetup>`. The other keys have no cleared form. */
export type PageSetupPatch = Patch<PageSetupInput, 'orientation'>;

/** Result of `Sheet.getPageSetup`. Every value carries the setting
 * in force; the `*Stated` flags say whether the XML declares it, which is
 * the only way to tell `scale="100"` from an absent attribute. */
export interface PageSetup {
  /** The stated page orientation; `null` when the file states none. Such a sheet prints portrait, except a
   *  chartsheet with no `<pageSetup>`, which prints landscape. */
  readonly orientation: PageOrientation | null;
  /** The OOXML paperSize code; an open set, so unknown codes round-trip. When `paperSizeStated` is `true` it is the
   *  stated code; when `false` it is the default: the locale's paper for a worksheet with no `<pageSetup>` and for a
   *  chartsheet, 1 (Letter) otherwise. A chartsheet prints on its locale's paper whatever it states. A code the
   *  profile's host does not lay out on prints on Letter under a Mac profile and on A4 under a Windows one. */
  readonly paperSize: number;
  /** The print scale as a percentage, 10 to 400; 100 when the attribute is absent. */
  readonly scalePct: number;
  /** The number of pages across the fit-to-page mode targets. */
  readonly fitToWidth: number;
  /** The number of pages down the fit-to-page mode targets. */
  readonly fitToHeight: number;
  /** `true` when the fit-to-page mode is selected; read from `<sheetPr><pageSetUpPr>`, not `<pageSetup>`. */
  readonly fitToPage: boolean;
  /** `true` when the XML states `paperSize`; `false` means it reads a default. */
  readonly paperSizeStated: boolean;
  /** `true` when the XML states `scalePct`; `false` means it reads a default. */
  readonly scalePctStated: boolean;
  /** `true` when the XML states `fitToWidth`; `false` means it reads a default. */
  readonly fitToWidthStated: boolean;
  /** `true` when the XML states `fitToHeight`; `false` means it reads a default. */
  readonly fitToHeightStated: boolean;
  /** `true` when the XML states `fitToPage`; `false` means it reads a default. */
  readonly fitToPageStated: boolean;
}

/** The `<pageMargins>` values `Sheet.updatePageMargins` accepts, in inches. A negative, infinite or NaN
 * margin is rejected: the paginator subtracts these from the paper. */
export interface PageMarginsInput {
  /** The left margin in inches. */
  leftIn: number;
  /** The right margin in inches. */
  rightIn: number;
  /** The top margin in inches. */
  topIn: number;
  /** The bottom margin in inches. */
  bottomIn: number;
  /** The distance in inches from the top edge of the paper to the header. */
  headerIn: number;
  /** The distance in inches from the bottom edge of the paper to the footer. */
  footerIn: number;
}

/** Argument of `Sheet.updatePageMargins`. */
export type PageMarginsPatch = Patch<PageMarginsInput>;

/** Result of `Sheet.getPageMargins`, in inches. */
export interface PageMargins {
  /** The left margin in inches. */
  readonly leftIn: number;
  /** The right margin in inches. */
  readonly rightIn: number;
  /** The top margin in inches. */
  readonly topIn: number;
  /** The bottom margin in inches. */
  readonly bottomIn: number;
  /** The distance in inches from the top edge of the paper to the header. */
  readonly headerIn: number;
  /** The distance in inches from the bottom edge of the paper to the footer. */
  readonly footerIn: number;
  /** `true` when the XML states `leftIn`; `false` means it reads a default. */
  readonly leftInStated: boolean;
  /** `true` when the XML states `rightIn`; `false` means it reads a default. */
  readonly rightInStated: boolean;
  /** `true` when the XML states `topIn`; `false` means it reads a default. */
  readonly topInStated: boolean;
  /** `true` when the XML states `bottomIn`; `false` means it reads a default. */
  readonly bottomInStated: boolean;
  /** `true` when the XML states `headerIn`; `false` means it reads a default. */
  readonly headerInStated: boolean;
  /** `true` when the XML states `footerIn`; `false` means it reads a default. */
  readonly footerInStated: boolean;
}

/** The `<printOptions>` flags `Sheet.updatePrintOptions` accepts. */
export interface PrintOptionsInput {
  /** `true` to print the cell gridlines. */
  gridLines: boolean;
  /** `true` to print the row and column headings. */
  headings: boolean;
  /** `true` to center the print area horizontally on the page. */
  horizontalCentered: boolean;
  /** `true` to center the print area vertically on the page. */
  verticalCentered: boolean;
}

/** Argument of `Sheet.updatePrintOptions`: partial `<printOptions>` update. No key has a cleared form. */
export type PrintOptionsPatch = Patch<PrintOptionsInput>;

/** Result of `Sheet.getPrintOptions`. An attribute the XML does not state reads `false`, with its `*Stated` flag
 *  `false`. */
export interface PrintOptions {
  /** `true` when the cell gridlines are printed. */
  readonly gridLines: boolean;
  /** `true` when the row and column headings are printed. */
  readonly headings: boolean;
  /** `true` when the print area is centered horizontally on the page. */
  readonly horizontalCentered: boolean;
  /** `true` when the print area is centered vertically on the page. */
  readonly verticalCentered: boolean;
  /** `true` when the XML states `gridLines`; `false` means it reads a default. */
  readonly gridLinesStated: boolean;
  /** `true` when the XML states `headings`; `false` means it reads a default. */
  readonly headingsStated: boolean;
  /** `true` when the XML states `horizontalCentered`; `false` means it reads a default. */
  readonly horizontalCenteredStated: boolean;
  /** `true` when the XML states `verticalCentered`; `false` means it reads a default. */
  readonly verticalCenteredStated: boolean;
}

/** The `<headerFooter>` values `Sheet.updateHeaderFooter` accepts. Section text is the decoded string. */
export interface HeaderFooterInput {
  /** The decoded text of the header of odd pages (every page unless `differentOddEven` or `differentFirst` apply). */
  oddHeader: string;
  /** The decoded text of the footer of odd pages (every page unless `differentOddEven` or `differentFirst` apply). */
  oddFooter: string;
  /** The decoded text of the header of even pages, used when `differentOddEven` is set. */
  evenHeader: string;
  /** The decoded text of the footer of even pages, used when `differentOddEven` is set. */
  evenFooter: string;
  /** The decoded text of the header of the first page, used when `differentFirst` is set. */
  firstHeader: string;
  /** The decoded text of the footer of the first page, used when `differentFirst` is set. */
  firstFooter: string;
  /** `true` when odd and even pages use different headers and footers. */
  differentOddEven: boolean;
  /** `true` when the first page uses its own header and footer. */
  differentFirst: boolean;
  /** `true` when the header and footer scale with the document's print scale. */
  scaleWithDoc: boolean;
  /** `true` when the header and footer align with the page margins. */
  alignWithMargins: boolean;
}

/** Argument of `Sheet.updateHeaderFooter`: partial `<headerFooter>` update.
 *
 * A section cleared with `null` or `""` is removed; the flags have no cleared form. Section text is the
 * decoded string, so Excel's formatting codes go in plainly (`'&C&"MS Gothic"Report &P/&N'`); the engine
 * applies the XML escaping that turns each leading `&` into the `&amp;` Excel stores. A section, its `&L`/`&C`/`&R`
 * parts and formatting codes included, is at most 255 UTF-16 code units; a longer one that differs from the held
 * text fails with `StatusCode.InvalidArgument`. */
export type HeaderFooterPatch = Patch<
  HeaderFooterInput,
  'oddHeader' | 'oddFooter' | 'evenHeader' | 'evenFooter' | 'firstHeader' | 'firstFooter'
>;

/** Result of `Sheet.getHeaderFooter`. Section text is decoded as `updateHeaderFooter` takes it. A flag the XML does
 *  not state reads its schema default, with its `*Stated` flag `false`. */
export interface HeaderFooter {
  /** The decoded text of the header of odd pages (every page unless `differentOddEven` or `differentFirst` apply);
   *  `null` when the sheet has no such section. */
  readonly oddHeader: string | null;
  /** The decoded text of the footer of odd pages (every page unless `differentOddEven` or `differentFirst` apply);
   *  `null` when the sheet has no such section. */
  readonly oddFooter: string | null;
  /** The decoded text of the header of even pages, used when `differentOddEven` is set; `null` when the sheet has no
   *  such section. */
  readonly evenHeader: string | null;
  /** The decoded text of the footer of even pages, used when `differentOddEven` is set; `null` when the sheet has no
   *  such section. */
  readonly evenFooter: string | null;
  /** The decoded text of the header of the first page, used when `differentFirst` is set; `null` when the sheet has no
   *  such section. */
  readonly firstHeader: string | null;
  /** The decoded text of the footer of the first page, used when `differentFirst` is set; `null` when the sheet has no
   *  such section. */
  readonly firstFooter: string | null;
  /** `true` when odd and even pages use different headers and footers; reads `false` when unstated. */
  readonly differentOddEven: boolean;
  /** `true` when the first page uses its own header and footer; reads `false` when unstated. */
  readonly differentFirst: boolean;
  /** `true` when the header and footer scale with the document's print scale; reads `true` when unstated. */
  readonly scaleWithDoc: boolean;
  /** `true` when the header and footer align with the page margins; reads `true` when unstated. */
  readonly alignWithMargins: boolean;
  /** `true` when the XML states `differentOddEven`; `false` means it reads a default. */
  readonly differentOddEvenStated: boolean;
  /** `true` when the XML states `differentFirst`; `false` means it reads a default. */
  readonly differentFirstStated: boolean;
  /** `true` when the XML states `scaleWithDoc`; `false` means it reads a default. */
  readonly scaleWithDocStated: boolean;
  /** `true` when the XML states `alignWithMargins`; `false` means it reads a default. */
  readonly alignWithMarginsStated: boolean;
}
