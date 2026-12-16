/**
 * A wall-clock reading in local civil fields: read back from {@link Workbook.getPinnedNow}, passed to
 * `setPinnedNow`, and the argument and result of `Formulon.convertCivilToSerial` /
 * `convertSerialToCivil`. `month` is 1-12 and `day` is 1-31; the other
 * fields follow the usual 24-hour ranges.
 */
export interface CivilTime {
  /** The calendar year, 1900 to 9999 (1904 to 9999 in a 1904 date-system conversion). */
  readonly year: number;
  /** The month, 1 to 12. */
  readonly month: number;
  /** The day of the month, 1 to the length of that month. */
  readonly day: number;
  /** The hour, 0 to 23. */
  readonly hour: number;
  /** The minute, 0 to 59. */
  readonly minute: number;
  /** The second, 0 to 59. */
  readonly second: number;
}

/**
 * Where a workbook is saved, read back from {@link Workbook.getLocation}. The location is metadata only: it is never
 * read from or written to a file system.
 *
 * `directory` is absolute in one of three canonical forms: POSIX (`/a/b`, a backslash being a literal character,
 * `/` alone the root), drive (`C:/a`, given as `C:\a`, `C:/a` or `c:\a\`; the drive root `C:/`) or UNC
 * (`//server/share/a`, given as `\\server\share\a` or `//server/share/a`). The trailing separator is stripped
 * except at a root.
 */
export interface WorkbookLocation {
  /** The folder in canonical form; `null` when the workbook has a name but no folder. */
  readonly directory: string | null;
  /** The file name, extension included. */
  readonly fileName: string;
}

/** The location `Workbook.setLocation` takes; a {@link WorkbookLocation} is accepted as is. */
export interface WorkbookLocationInput {
  /** The folder, absolute in one of the forms {@link WorkbookLocation} lists; omitted or `null` is no folder. */
  directory?: string | null;
  /** The file name, extension included; required. */
  fileName: string;
}

/** A {@link CivilTime} whose time of day may be left out; an omitted `hour`, `minute` or `second` is 0. */
export interface CivilTimeInput {
  /** The calendar year, 1900 to 9999 (1904 to 9999 in a 1904 date-system conversion). */
  readonly year: number;
  /** The month, 1 to 12. */
  readonly month: number;
  /** The day of the month, 1 to the length of that month. */
  readonly day: number;
  /** The hour, 0 to 23; omitted is 0. */
  readonly hour?: number;
  /** The minute, 0 to 59; omitted is 0. */
  readonly minute?: number;
  /** The second, 0 to 59; omitted is 0. */
  readonly second?: number;
}

/** Options of `Formulon.convertCivilToSerial` / `convertSerialToCivil`. */
export interface DateSystemOptions {
  /** `true` selects the 1904 date system; omitted is the 1900 system. A non-boolean value throws `TypeError`. */
  date1904?: boolean;
}

/** A date-time input: a {@link CivilTimeInput} (`hour`, `minute` and `second` are 0 when omitted) or a `Date`. A
 *  `Date` is read as year through seconds, milliseconds dropped; a pinned clock (`setPinnedNow`) keeps the local
 *  reading; an Invalid Date is a `RangeError`.
 *
 *  @remarks A `Date` is read through its local getters, as Python reads a naive `datetime`. The one exception is
 *  `ThreadedCommentInput.created`, which reads the UTC getters and takes civil fields as UTC, because threaded
 *  comments store their stamp in UTC. */
export type DateInput = CivilTimeInput | Date;
