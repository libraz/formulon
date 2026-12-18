/** Workbook-wide cell coordinate used by trace results. `sheet` is the
 *  0-based sheet index. */
export interface CellNode {
  /** The 0-based index of the sheet. */
  readonly sheet: number;
  /** The 0-based row. */
  readonly row: number;
  /** The 0-based column. */
  readonly col: number;
}

/** One error value's spelling under an Excel profile. */
export interface LocaleErrorName {
  /** The canonical (en-invariant) error text. */
  readonly canonical: string;
  /** The profile's Excel spelling of the error. */
  readonly localized: string;
  /** `false` when the localized spelling is assumed rather than captured from Excel. */
  readonly measured: boolean;
}

/** Order in which a locale writes day, month and year. */
export const LocaleDateOrder: Readonly<{
  Mdy: 0;
  Ymd: 1;
  Dmy: 2;
}>;
/** Union of the {@link LocaleDateOrder} ordinals. */
export type LocaleDateOrder = 0 | 1 | 2;

/** Scalar locale facts of one {@link ProfileId}. Every scalar field is captured in each Mac locale, so `measured`
 *  covers them all; only `errorNames` carries per-entry flags. */
export interface LocaleFacts {
  /** The decimal separator. */
  readonly decimalSeparator: string;
  /** The digit group (thousands) separator. */
  readonly groupSeparator: string;
  /** The separator between function arguments in formulas. */
  readonly listSeparator: string;
  /** The separator between columns in an array constant. */
  readonly arrayColumnSeparator: string;
  /** The separator between rows in an array constant. */
  readonly arrayRowSeparator: string;
  /** The spelling of the logical value TRUE. */
  readonly trueName: string;
  /** The spelling of the logical value FALSE. */
  readonly falseName: string;
  /** The order of year, month and day in short dates, a `LocaleDateOrder` value. */
  readonly dateOrder: LocaleDateOrder;
  /** The currency symbol. */
  readonly currencySymbol: string;
  /** `true` when the currency symbol follows the number. */
  readonly currencySuffix: boolean;
  /** `true` when one space separates the currency symbol and the number. */
  readonly currencySpace: boolean;
  /** The number of decimal places the currency format shows by default. */
  readonly currencyDefaultDecimals: number;
  /** `true` for an Excel-backed profile (every mac profile and win-365-ja_JP); `false` for an estimated one. */
  readonly measured: boolean;
  /** `true` when the text collation of the profile was captured from Excel (every mac profile); `false` for the
   *  estimated win profiles, including win-365-ja_JP, whose `measured` is `true` for the other facts. */
  readonly collationMeasured: boolean;
  /** The spelling of each error value under the profile, indexed by error-code ordinal. */
  readonly errorNames: readonly LocaleErrorName[];
}

/** Result of `Formulon.getCollationClasses`. */
export interface CollationClasses {
  /** One class id per input value, dense from 0 in ascending sort order. */
  readonly classIds: Uint32Array;
  /** The number of distinct classes. */
  readonly classCount: number;
}

/** How far the engine implements a built-in function. */
export const FunctionAvailability: Readonly<{
  Implemented: 0;
  ImplementedUnverified: 1;
  EnvironmentBound: 2;
  UnavailableStub: 3;
}>;
/** Union of the {@link FunctionAvailability} ordinals. */
export type FunctionAvailability = 0 | 1 | 2 | 3;

/** Metadata of a registered function, as `getFunctionMetadata(name, profileId)` returns it. `mergeFunctionMetadata` fills
 *  `signature` and `description` from a host-supplied provider document (`docs/function-metadata-schema.md`): the
 *  engine ships no human-readable function text. */
export interface FunctionMetadata {
  /** The canonical function name. */
  readonly name: string;
  /** The minimum number of arguments written at entry on the profile's host. */
  readonly minArity: number;
  /** The maximum number of arguments written at entry on the profile's host; `null` for an open argument list. */
  readonly maxArity: number | null;
  /** How far the engine implements a function the profile's host offers: a real implementation, host-bound, or an intentionally unavailable
   *  fixed-error stub. */
  readonly availability: FunctionAvailability;
  /** The signature template; `null` until a host metadata document fills it in. */
  readonly signature: string | null;
  /** The human-readable description; `null` until a host metadata document fills it in. */
  readonly description: string | null;
}

/** Per-locale display overrides inside a {@link FunctionMetadataEntry}. */
export interface FunctionMetadataLocalized {
  /** The locale-specific signature template; it overrides the entry's default signature for that locale, and omitted
   *  falls back to the default. */
  signature?: string;
  /** The locale-specific description; it overrides the entry's default description for that locale, and omitted falls
   *  back to the default. */
  description?: string;
}

/** One host-injected metadata entry, keyed by canonical UPPERCASE function
 *  name inside a {@link FunctionMetadataProvider}. Display-only metadata
 *  (see `docs/function-metadata-schema.md`); it never affects formula
 *  parsing or evaluation. */
export interface FunctionMetadataEntry {
  /** The default (locale-agnostic) signature template. */
  signature?: string;
  /** The default (locale-agnostic) description. */
  description?: string;
  /** A map from BCP-47 locale tag to the localized display name. */
  aliases?: Record<string, string>;
  /** A map from BCP-47 locale tag to the per-locale signature and description overrides. */
  localized?: Record<string, FunctionMetadataLocalized>;
}

/** A whole host metadata document's `functions` map: canonical UPPERCASE
 *  function name -> {@link FunctionMetadataEntry}. */
export type FunctionMetadataProvider = Record<string, FunctionMetadataEntry>;

/** Result of a {@link MergeFunctionMetadata} call: a
 *  {@link FunctionMetadata} with the resolved localized display name
 *  attached. */
export interface MergedFunctionMetadata extends FunctionMetadata {
  /** `entry.aliases[locale]` when present, else the canonical function name. */
  readonly localizedName: string;
}

/** Merges a host-supplied {@link FunctionMetadataEntry} over the engine's
 *  structural `getFunctionMetadata()` result.
 *
 *  Field precedence (first non-nullish wins):
 *    - `signature`: `entry.localized[locale].signature` ->
 *      `entry.signature` -> `base.signature`
 *    - `description`: `entry.localized[locale].description` ->
 *      `entry.description` -> `base.description`
 *    - `localizedName`: `entry.aliases[locale]` -> `base.name`
 *
 *  When `entry` is `undefined`, the result is `base` with `localizedName`
 *  set to `base.name`. `locale` is a BCP-47 display tag matching
 *  the keys in `aliases` / `localized`, independent of the profile id
 *  passed to the engine locale calls. See `docs/function-metadata-schema.md`.
 *
 *  A pure host-side helper: it touches no engine state, reached as
 *  `Formulon.mergeFunctionMetadata` and as a named export of both packages. */
export function mergeFunctionMetadata(
  base: FunctionMetadata,
  entry: FunctionMetadataEntry | undefined,
  locale: string,
): MergedFunctionMetadata;

/** Maps a {@link Value} to its native JS value, as the primary reads return it: Blank to `null`, Number to a `number`,
 *  Bool to a `boolean`, Text to a `string`, Error to an {@link ExcelError}, Picture to an {@link ExcelPicture} and an `ArrayValue` to its rows. A
 *  `RefValue` or `LambdaValue`, which no read returns, and anything that is not a `Value` throw `TypeError`.
 *
 *  A pure host-side helper, reached as `Formulon.toNative` and as a named export of both packages; Python's counterpart
 *  is `formulon.to_native`. */
export function toNative(value: BlankValue): null;
export function toNative(value: NumberValue): number;
export function toNative(value: BoolValue): boolean;
export function toNative(value: TextValue): string;
export function toNative(value: ErrorValue): ExcelError;
export function toNative(value: PictureValue): ExcelPicture;
export function toNative(value: ArrayValue): readonly (readonly NativeValue[])[];
export function toNative(value: Value): NativeValue;

/** The key `value` has in the ordinal table `enumType` (`enumName(CfRuleType, 3)` is `'DataBar'`); `null` when no key
 *  has it (`enumName(StatusCode, 2)` is the status spelling, `'InvalidArgument'`). A pure host-side helper, reached as
 *  `Formulon.enumName` and as a named export of both packages. */
export function enumName<T extends Readonly<Record<string, number>>>(
  enumType: T,
  value: number,
): (keyof T & string) | null;

// Without this, a declaration file exports every top-level declaration, the two above included.
// biome-ignore lint/complexity/noUselessEmptyExport: it stops the declarations above from being exported.
export {};

/** Signature of {@link mergeFunctionMetadata}. */
export type MergeFunctionMetadata = typeof mergeFunctionMetadata;
