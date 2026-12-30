/** Iterative-solver progress callback. Receives the current
 *  iteration number, the maximum residual seen, and the configured
 *  iteration count. Returning `false` or any other falsy value except
 *  `undefined` aborts the solve; returning `true`, `undefined` or any
 *  truthy value continues.
 *
 *  Throwing also aborts the solve, and the recalc that ran the callback
 *  rethrows that same exception. A counted edit whose calculation runs the
 *  callback rethrows that same exception too, and the edit stays in effect.
 *  Cells committed by the sweeps that already ran keep their values, and the workbook stays
 *  usable — the next recalc behaves as if the aborted one had been
 *  cancelled deliberately.
 *
 *  The callback runs inside the solver, which holds the workbook mid-sweep:
 *  it must not call any method on the workbook. Such calls, reads included,
 *  throw `FormulonError` with `code === StatusCode.GraphRecalcReentrant` (4005) and
 *  change nothing; `dispose()` throws the same error, as during any other active call. */
export type IterativeProgressCallback = (
  iteration: number,
  maxResidual: number,
  maxIterations: number,
) => boolean | undefined | void;

/** The cell whose stored formula invoked a host function. */
export interface HostCaller {
  /** The 0-based index of the sheet containing the formula. */
  readonly sheetIndex: number;
  /** The cell containing the formula. */
  readonly cell: CellAddress;
}

/** The context passed to a host callback. */
export interface HostCall {
  /** The formula cell, or `null` for ASYNC and STREAM calls and for ad-hoc, conditional-format, validation and
   *  data-table substitution evaluation. */
  readonly caller: HostCaller | null;
  /** Posts a partial value for a STREAM call. Only the latest partial accepted before a recalculation is
   *  published. An invalid value throws without posting, even after the stream ends; a valid value has no effect
   *  after the stream ends or is cancelled. The value converts as a callback result does, so `undefined` and
   *  `null` read as `0` as a blank does. An unconvertible value and a ragged grid throw `TypeError`; a grid past
   *  the Excel grid fails with `StatusCode.InvalidArgument` and one past the engine element limit with
   *  `StatusCode.SecurityResourceLimit`. A lone surrogate fails with `StatusCode.BindingUtf8EncodingError` only
   *  while the stream is open, and the stream stays open. A non-STREAM call throws `FormulonError` with
   *  `code === StatusCode.PreconditionFailed`. */
  emit(value: HostFunctionResult): void;
  /** Ends a STREAM call and keeps its last emitted value. A stream that ended without a value reads as
   *  `#BUSY!`. Calls after the stream ends or is cancelled have no effect. A non-STREAM call throws
   *  `FormulonError` with `code === StatusCode.PreconditionFailed`. */
  end(): void;
  /** Installs or replaces the cancellation listener for this call. Pass `null` to clear it. The listener may be
   *  set after the callback returns and is read when cancellation is delivered. It runs at most once. On a SYNC
   *  call this throws `FormulonError` with `code === StatusCode.PreconditionFailed` before checking the listener.
   *  ASYNC and STREAM calls throw `TypeError` for a value other than a function or `null`. A throwing listener
   *  is logged as `binding.host_function.cancel_listener_failed`. Removal, clearing or explicit disposal can
   *  deliver a queued cancellation. Garbage collection drops cancellation delivery. */
  setCancelListener(listener: (() => void) | null): void;
}

/** One area of a reference passed to a host function. */
export interface HostArea {
  /** Sheet and inclusive rectangle. For a whole axis, the rectangle covers the entire axis. */
  readonly range: SheetRect;
  /** Name of the worksheet containing this area. */
  readonly sheetName: string;
  /** Values in row order. For a whole axis, these cover its populated head. Blank cells are `null`. */
  readonly values: readonly (readonly NativeValue[])[];
}

/** The areas of a reference passed to a host function. */
export interface HostReference {
  /** Areas in reference order. */
  readonly areas: readonly HostArea[];
}

type HostFunctionResult = CellValueInput | undefined | void | readonly (readonly (CellValueInput | undefined)[])[];

/** Computes a scalar or rectangular array result. The callback receives one argument per declared parameter,
 *  in order, with `undefined` for omitted arguments, followed by any additional arguments supplied for
 *  repeating groups. Blank arguments are `null`. A blank result, whole or as an array element, reads as `0`
 *  as a built-in formula's blank does.
 *
 *  The callback runs synchronously during calculation on the thread that called it. In SYNC mode, return a
 *  value. A thrown exception gives `#VALUE!` and a diagnostic. In ASYNC mode, a `PromiseLike` return creates a
 *  pending call: fulfillment posts its value (an unconvertible value gives `#VALUE!` and a diagnostic logged on
 *  the next calculation), and rejection gives `#VALUE!` with its diagnostic logged on the next calculation. A
 *  failure to post the settled result is logged as `binding.host_function.settlement_failed`. A promise that
 *  never settles leaves the call pending until it is cancelled: the cell keeps `#BUSY!` and
 *  `hasPendingHostCalls()` stays `true`, so the host bounds any wait on it or removes the function. A
 *  non-promise return is an immediate result.
 *  In STREAM mode, use `call.emit` and `call.end`, then return `undefined`. Returning another value gives
 *  `#VALUE!` and a diagnostic. A returned thenable in SYNC or STREAM mode is rejected with `TypeError`, and its
 *  rejection is consumed.
 *
 *  Workbook methods called from the callback throw `FormulonError` with
 *  `code === StatusCode.GraphRecalcReentrant`, except `hasPendingHostCalls()`. */
export type HostFunctionCallback = (
  call: HostCall,
  ...args: (
    | null
    | number
    | boolean
    | string
    | ExcelError
    | ExcelPicture
    | readonly (readonly NativeValue[])[]
    | HostReference
    | undefined
  )[]
) => HostFunctionResult | PromiseLike<HostFunctionResult>;

/** Parameter metadata as read from a registered host function. */
export interface HostParam {
  /** The parameter name shown in function metadata. */
  readonly name: string;
  /** The description, or `null` when absent. */
  readonly description: string | null;
  /** How the function receives the argument. */
  readonly kind: HostParamKind;
  /** Whether the argument may be omitted. */
  readonly optional: boolean;
}

/** Declares one parameter of a host function. A {@link HostParam} from a read passes as is. */
export interface HostParamInput {
  /** The parameter name shown in function metadata. */
  name: string;
  /** The description shown in function metadata. Omit it or pass `null` for no description; an empty string
   *  fails with `StatusCode.InvalidArgument`. */
  description?: string | null;
  /** How the function receives the argument. Omit for `HostParamKind.Value`. */
  kind?: HostParamKind | null;
  /** Whether the argument may be omitted. Omission or `null` makes it required. */
  optional?: boolean | null;
}

/** Metadata supplied to `Workbook.addHostFunction`. The `minArity` and `maxArity` of a {@link HostFunction}
 *  passed back are accepted and ignored; the registration derives both from `params`. */
export interface HostFunctionInput {
  /** Name used in formulas: a valid defined name of at most 255 UTF-16 units that opens with neither `_`
   *  nor U+FF3F, holds none of `?`, `\`, U+FF1F, U+FF3C and U+FEFF, and that no locale reads as a cell
   *  reference. */
  name: string;
  /** The description, or `null` for no description. An empty string fails with `StatusCode.InvalidArgument`. */
  description?: string | null;
  /** Parameters in formula order, with required parameters before optional ones. Omission means no parameters. */
  params?: readonly HostParamInput[];
  /** Number of trailing parameters that repeat as a group. Omit for a fixed parameter list. */
  repeatingCount?: number | null;
  /** Whether formulas that use the function recalculate on every pass. Omission or `null` uses `false`. */
  recalcAlways?: boolean | null;
  /** Callback mode. Omission means `HostFunctionMode.Sync`. `Async` accepts a `PromiseLike` result and `Stream`
   *  uses the callback's {@link HostCall.emit} and {@link HostCall.end} methods. A string throws `TypeError`, an
   *  ordinal outside this enum fails with `StatusCode.InvalidArgument`, and `recalcAlways: true` with `Async` or
   *  `Stream` also fails with `StatusCode.InvalidArgument`. */
  mode?: HostFunctionMode | null;
}

/** Metadata returned for a registered host function. */
export interface HostFunction {
  /** The name exactly as registered. */
  readonly name: string;
  /** The description, or `null` when absent. */
  readonly description: string | null;
  /** Parameters in formula order. */
  readonly params: readonly HostParam[];
  /** Number of trailing parameters that repeat as a group. */
  readonly repeatingCount: number;
  /** The smallest accepted argument count. */
  readonly minArity: number;
  /** The greatest accepted argument count. */
  readonly maxArity: number;
  /** Whether formulas that use the function recalculate on every pass. */
  readonly recalcAlways: boolean;
  /** The mode used by this registration. */
  readonly mode: HostFunctionMode;
}

/** A sheet passed by its `Sheet` handle, its 0-based index, or its name (resolved by name identity, see
 *  {@link Workbook}). A `Sheet` of another workbook fails with `StatusCode.InvalidArgument`. */
export type SheetRef = Sheet | number | string;

/** Options of `Workbook.addSheet`. */
export interface AddSheetOptions {
  /** The sheet the new one goes before; omitted, `null` or the sheet count appends. */
  insertBefore?: SheetRef | null;
}

/** Options of `Workbook.copySheet`. */
export interface CopySheetOptions {
  /** The sheet the copy goes before; omitted, `null` or the sheet count appends. */
  insertBefore?: SheetRef | null;
  /** The copy's name; omitted or `null` names it `Src (2)`. */
  newName?: string | null;
}

/** Bytes a method takes: a `Uint8Array`, an `ArrayBuffer` or any `ArrayBufferView` (a `DataView` included). Anything
 *  else throws `TypeError`. */
export type BytesInput = Uint8Array | ArrayBuffer | ArrayBufferView;

/** A table passed by its sheet-local position (its index in `Sheet.listTables()`), its name (the name formulas use,
 *  resolved by name identity, see {@link Workbook}; a stored display name from a loaded file also resolves) or its
 *  `Table` handle. A string is always a name, digits included.
 *  A position past the end fails with `StatusCode.IndexOutOfRange`, a name no table of the sheet has with
 *  `StatusCode.NotFound`, and a handle of another sheet with `StatusCode.InvalidArgument`. Resolving a name reads the
 *  table list, so removing tables by name in a loop is quadratic. */
export type TableRef = number | string | Table;
/** A pivot table passed by its index on the sheet (its position in `listPivots()`), its name (the first of
 *  several pivots with that name) or its `Pivot` handle. Resolved as {@link TableRef} is; a handle of another
 *  sheet fails with `StatusCode.InvalidArgument`. */
export type PivotRef = number | string | Pivot;
/** A pivot cache passed by its `cacheId` or its `PivotCache` handle. A cache id the workbook has none of fails
 *  with `StatusCode.NotFound`, and a handle of another workbook with `StatusCode.InvalidArgument`. */
export type PivotCacheRef = number | PivotCache;
/** A pivot field passed by its index (the pivot field index, which is the cache field index) or by its source name,
 *  resolved by name identity (see {@link Workbook}); a calculated field is named by its name. An index past the last
 *  field fails with `StatusCode.IndexOutOfRange`, a name no field has with `StatusCode.NotFound`. */
export type PivotFieldRef = number | string;
/** The id of a conditional-format rule, as `ConditionalFormat.id` reads it and `Sheet.addCfRule` returns it: a
 *  brace-wrapped GUID. A file can hold rules that share one id; an id names the first of them in list order, and a later one is addressed by its position. */
export type CfRuleId = string;
/** A conditional-format rule passed by its flattened position (in `listCfRules()`) or its {@link CfRuleId}; a
 *  string is always an id. A position past the end fails with `StatusCode.IndexOutOfRange`, an id no rule of the
 *  sheet has with `StatusCode.NotFound`. A file can hold rules that share one id; an id names the first of them in list order, and a later one is addressed by its position. */
export type CfRuleRef = number | CfRuleId;
/** The opaque id of a data-validation rule, as `DataValidation.id` reads it and `Sheet.addValidation` returns it:
 *  a session handle issued by the workbook, valid only in it; an `id` from a read record is ignored on add. */
export type ValidationId = string;
/** A data-validation rule passed by its position (in `listValidations()`) or its {@link ValidationId}; a string is
 *  always an id. A position past the end fails with `StatusCode.IndexOutOfRange`, an id no rule of the sheet has
 *  with `StatusCode.NotFound`. */
export type ValidationRef = number | ValidationId;
/** The opaque id of a sparkline group, as `SparklineGroup.id` reads it and `Sheet.addSparklineGroup` returns it:
 *  a session handle issued by the workbook, valid only in it; an `id` from a read record is ignored on add. */
export type SparklineGroupId = string;
/** A sparkline group passed by its position (in `listSparklineGroups()`) or its {@link SparklineGroupId}.
 *  Resolved as {@link ValidationRef} is. */
export type SparklineGroupRef = number | SparklineGroupId;
/** A protected range passed by its position (in `listProtectedRanges()`) or its name; a string is always a name.
 *  A position past the end fails with `StatusCode.IndexOutOfRange`, a name no range of the sheet has with
 *  `StatusCode.NotFound`. A position addresses that range even when names repeat (possible only in a loaded file); a
 *  name names the first match in list order. */
export type ProtectedRangeRef = number | string;
