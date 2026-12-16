/** Workbook-level protection (`<workbookProtection>`). The host computes the hash fields. */
export interface WorkbookProtection {
  /** `true` when the workbook structure is locked, so sheets cannot be added, deleted, renamed, moved or hidden. */
  readonly lockStructure: boolean;
  /** `true` when the workbook windows are locked, so they cannot be moved or resized. */
  readonly lockWindows: boolean;
  /** `true` when the workbook is locked for revisions (shared-workbook tracking cannot be switched off). */
  readonly lockRevision: boolean;
  /** The legacy 16-bit hash of the structure-lock password, as the hex text Excel writes; `null` when absent. */
  readonly workbookLegacyPasswordHash: string | null;
  /** The name of the hash algorithm of the structure-lock password; `null` when absent. */
  readonly workbookAlgorithmName: string | null;
  /** The hash of the structure-lock password, stored as given; `null` when absent. */
  readonly workbookHashValue: string | null;
  /** The salt of the structure-lock password hash, stored as given; `null` when absent. */
  readonly workbookSaltValue: string | null;
  /** The number of hash iterations of the structure-lock password; 0 when absent. */
  readonly workbookSpinCount: number;
  /** The legacy 16-bit hash of the revision-lock password, as the hex text Excel writes; `null` when absent. */
  readonly revisionsLegacyPasswordHash: string | null;
  /** The name of the hash algorithm of the revision-lock password; `null` when absent. */
  readonly revisionsAlgorithmName: string | null;
  /** The hash of the revision-lock password, stored as given; `null` when absent. */
  readonly revisionsHashValue: string | null;
  /** The salt of the revision-lock password hash, stored as given; `null` when absent. */
  readonly revisionsSaltValue: string | null;
  /** The number of hash iterations of the revision-lock password; 0 when absent. */
  readonly revisionsSpinCount: number;
}

/** Argument of `Workbook.setWorkbookProtection`. Every key is optional. The {@link WorkbookProtection} a read
 *  returns passes as is. A hash, salt or algorithm string that is omitted or `null` is absent; an empty one fails with
 *  `StatusCode.InvalidArgument` (api-conventions §5 rule 30). */
export interface WorkbookProtectionInput {
  /** `true` locks the workbook structure; omitted is `false`. */
  lockStructure?: boolean;
  /** `true` locks the workbook windows; omitted is `false`. */
  lockWindows?: boolean;
  /** `true` locks the workbook for revisions; omitted is `false`. */
  lockRevision?: boolean;
  /** The legacy 16-bit hash of the structure-lock password, as the hex text Excel writes; omitted or `null` is absent. */
  workbookLegacyPasswordHash?: string | null;
  /** The name of the hash algorithm of the structure-lock password; omitted or `null` is absent. */
  workbookAlgorithmName?: string | null;
  /** The hash of the structure-lock password, stored as given; omitted or `null` is absent. */
  workbookHashValue?: string | null;
  /** The salt of the structure-lock password hash, stored as given; omitted or `null` is absent. */
  workbookSaltValue?: string | null;
  /** The number of hash iterations of the structure-lock password; omitted is 0, which is absent. */
  workbookSpinCount?: number;
  /** The legacy 16-bit hash of the revision-lock password, as the hex text Excel writes; omitted or `null` is absent. */
  revisionsLegacyPasswordHash?: string | null;
  /** The name of the hash algorithm of the revision-lock password; omitted or `null` is absent. */
  revisionsAlgorithmName?: string | null;
  /** The hash of the revision-lock password, stored as given; omitted or `null` is absent. */
  revisionsHashValue?: string | null;
  /** The salt of the revision-lock password hash, stored as given; omitted or `null` is absent. */
  revisionsSaltValue?: string | null;
  /** The number of hash iterations of the revision-lock password; omitted is 0, which is absent. */
  revisionsSpinCount?: number;
}

/** One `<protectedRange>`: a named range users may edit on a protected sheet,
 *  covering the rectangles of `ranges`. A range loaded from a file can carry a name longer than 255 UTF-16 units or
 *  more than 8191 rectangles; it reads back as stored, the add and update setters refuse those values, and an `.xlsb`
 *  save of it fails with `StatusCode.IoFeatureNotWritable`. */
export interface ProtectedRange {
  /** The range's name, unique among the sheet's protected ranges. */
  readonly name: string;
  /** The rectangles the protected range covers. */
  readonly ranges: readonly CellRect[];
  /** The legacy 16-bit password hash, as the hex text Excel writes; `null` when absent. */
  readonly legacyPasswordHash: string | null;
  /** The name of the hash algorithm that produced `hashValue`; `null` when absent. */
  readonly algorithmName: string | null;
  /** The password hash, stored as given; `null` when absent. */
  readonly hashValue: string | null;
  /** The salt the password hash was computed with, stored as given; `null` when absent. */
  readonly saltValue: string | null;
  /** The number of hash iterations; 0 when absent. */
  readonly spinCount: number;
  /** The security descriptor (SDDL text) naming who may edit the range without a password, in the spelling Excel
   *  saves, which need not be the spelling it was given; `null` when absent, including when Excel drops it. */
  readonly securityDescriptor: string | null;
}

/** Argument of `Sheet.addProtectedRange`: `name` and `ranges` are required, every other key is optional. The
 *  {@link ProtectedRange} a read returns passes as is. A hash, salt, algorithm or descriptor string that is omitted or
 *  `null` is absent; an empty one fails with `StatusCode.InvalidArgument` (api-conventions §5 rule 30). */
export interface ProtectedRangeInput {
  /** The range's name, 1..255 UTF-16 units (an astral character counts 2), unused by the sheet's other protected ranges. */
  name: string;
  /** The rectangles the range covers: a list of `CellRect`s and A1 ranges, or one A1 string; at least one is required. */
  ranges: readonly (CellRect | string)[] | string;
  /** The legacy 16-bit password hash, as the hex text Excel writes; omitted or `null` is absent. */
  legacyPasswordHash?: string | null;
  /** The name of the hash algorithm that produced `hashValue`; omitted or `null` is absent. */
  algorithmName?: string | null;
  /** The password hash, stored as given; omitted or `null` is absent. */
  hashValue?: string | null;
  /** The salt the password hash was computed with, stored as given; omitted or `null` is absent. */
  saltValue?: string | null;
  /** The number of hash iterations; omitted is 0, which is absent. */
  spinCount?: number;
  /** The security descriptor (SDDL text) naming who may edit the range without a password; omitted or `null` is absent.
   *  A form Excel encodes is stored in Excel's spelling (aliases upper-cased, sections in owner, group, DACL order,
   *  rights as tokens, a lone object ACE dropped) and saves to `.xlsb`. A descriptor Excel drops (one naming a
   *  domain-relative SID alias such as `DA` or an unknown SID alias, or text with no upper-case letter) is not stored
   *  and the range is kept.
   *  Any other SDDL text is kept as given and fails the `.xlsb` save with `StatusCode.IoFeatureNotWritable`. */
  securityDescriptor?: string | null;
}

/** Argument of `updateProtectedRange`: every {@link ProtectedRangeInput} key, each optional. A key left out is
 *  unchanged; `null` clears `legacyPasswordHash`, `algorithmName`, `hashValue`, `saltValue` and
 *  `securityDescriptor`, and any other `null` is a `TypeError`. The empty string fails with
 *  `StatusCode.InvalidArgument`.
 *  Leaving `ranges` out keeps the stored ranges, including any the engine cannot parse; an empty `ranges` fails
 *  with `StatusCode.InvalidArgument`.
 *  A `ProtectedRange` read back passes as is; any unknown key fails with a `TypeError`. */
export type ProtectedRangePatch = Patch<
  ProtectedRangeInput,
  'legacyPasswordHash' | 'algorithmName' | 'hashValue' | 'saltValue' | 'securityDescriptor'
>;

/** Sheet-wide comment entry returned by `Sheet.listComments()`. Extends `Comment` with the anchor `cell`, so
 *  comments on otherwise-empty cells can be found without already knowing their address. */
export interface SheetComment extends Comment {
  /** The cell the comment is anchored to. */
  readonly cell: CellAddress;
}
