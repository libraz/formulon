/** Resolved print geometry for one worksheet. All coordinates are 0-based. */
export interface Pagination {
  /** The rectangles of the sheet-scoped `_xlnm.Print_Area`, none when the sheet declares no print area; it is not
   *  backfilled with the used range. Pagination still falls back to the used range in that case, so `pageCount` can
   *  be non-zero while this lists no rectangle. */
  readonly printArea: readonly CellRect[];
  /** The row breaks in effect, ascending by `row`. */
  readonly rowBreaks: readonly RowBreak[];
  /** The column breaks in effect, ascending by `col`. */
  readonly columnBreaks: readonly ColumnBreak[];
  /** The number of physical pages. */
  readonly pageCount: number;
  /** The paper the layout ran on, after the orientation swap. Its `known` is false when the profile's host does not
   *  lay out on the sheet's paper size code and a substitute was used. */
  readonly paper: PaginationPaper;
  /** The page margins. */
  readonly margins: PaginationMargins;
  /** The cell-body rectangle before print-title reservation, measured from the page's top-left corner. */
  readonly printable: RectPt;
  /** The effective print scale as a percentage (100 is 100%). */
  readonly scalePct: number;
  /** The order in which pages are numbered over the print area, a `PageOrder` value. */
  readonly pageOrder: PageOrder;
  /** The repeat rows and columns in effect; `null` when neither axis repeats. */
  readonly printTitles: PrintTitles | null;
  /** The physical pages in print order. */
  readonly pages: readonly PaginationPage[];
}

/** Page order of a printed sheet, in `ST_PageOrder` order. */
export const PageOrder: Readonly<{
  DownThenOver: 0;
  OverThenDown: 1;
}>;
/** Union of the {@link PageOrder} ordinals. */
export type PageOrder = 0 | 1;

/** `Pagination.paper`. `known` is false when the profile's host does not lay out
 *  on the sheet's `paperSize` code and a substitute was used. */
export interface PaginationPaper {
  /** The paper width in points, after the orientation swap. */
  readonly widthPt: number;
  /** The paper height in points, after the orientation swap. */
  readonly heightPt: number;
  /** `true` when the paper is laid out landscape. */
  readonly landscape: boolean;
  /** `false` when the profile's host does not lay out on the sheet's paper size code and a substitute was used:
   *  Letter under a Mac profile, A4 under a Windows one. */
  readonly known: boolean;
}

/** `Pagination.margins`, in inches; `headerIn` / `footerIn` are measured
 *  from the page edge to the header / footer band. */
export interface PaginationMargins {
  /** The left page margin in inches. */
  readonly leftIn: number;
  /** The right page margin in inches. */
  readonly rightIn: number;
  /** The top page margin in inches. */
  readonly topIn: number;
  /** The bottom page margin in inches. */
  readonly bottomIn: number;
  /** The distance in inches from the page top edge to the header band. */
  readonly headerIn: number;
  /** The distance in inches from the page bottom edge to the footer band. */
  readonly footerIn: number;
}

/** A rectangle in points. */
export interface RectPt {
  /** The distance in points from the rectangle's origin to its left edge. */
  readonly x: number;
  /** The distance in points from the rectangle's origin to its top edge. */
  readonly y: number;
  /** The width in points. */
  readonly widthPt: number;
  /** The height in points. */
  readonly heightPt: number;
}

/** One physical page of a `Pagination`. */
export interface PaginationPage {
  /** 0-based index of the print area this page belongs to (0 for the used-range fallback). */
  readonly areaIndex: number;
  /** The cell block the page carries. */
  readonly range: CellRect;
  /** Horizontal position in points of the cell block's left edge on the paper. */
  readonly originXPt: number;
  /** Vertical position in points of the cell block's top edge on the paper. */
  readonly originYPt: number;
  /** Scaled width in points of the page's cell block, repeated title columns excluded. */
  readonly widthPt: number;
  /** Scaled height in points of the page's cell block, repeated title rows excluded. */
  readonly heightPt: number;
}
