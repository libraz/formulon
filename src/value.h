//
// `Value` is Formulon's scalar atom: the tagged union that the parser,
// evaluator, and Excel error model all sit on top of.
//
// The current scope of this header covers the scalar variants `Blank`,
// `Number`, `Bool`, `Error`, and `Text`, plus `Array` (non-owning pointer
// to an arena-backed `ArrayValue`) and `Lambda` (non-owning pointer to an
// arena-backed `eval::LambdaValue`). All pointer-shaped variants share the
// `Text` lifetime contract: callers must keep the arena alive for as long
// as any `Value` references it. The `Ref` variant carries a `RefForm`; a
// single own-workbook area or 3-D span lives inline, every other form is an
// arena-backed `RefValue`. The `Picture` variant names an entry of the
// workbook's picture table and carries its CalcOrigin byte.
//
// `Value` is intentionally trivially copyable so it can be passed freely
// through the evaluator's value stack without heap allocation. The `Array`
// variant preserves this property because its payload is a single 8-byte
// pointer.

#ifndef FORMULON_VALUE_H_
#define FORMULON_VALUE_H_

#include <cstddef>
#include <cstdint>
#include <iterator>
#include <optional>
#include <string>
#include <string_view>
#include <type_traits>

namespace formulon {

namespace eval {
struct LambdaValue;
}  // namespace eval

class Arena;
struct ArrayValue;
enum class ErrorCode : std::uint16_t;

/// Discriminator tag for every variant a cell may hold.
///
/// The numeric assignments are load-bearing: downstream code (evaluator
/// dispatch tables, bindings) relies on the dense 0..8 range to index
/// jump tables. Do not reorder.
enum class ValueKind : std::uint8_t {
  Blank = 0,
  Number = 1,
  Bool = 2,
  Text = 3,
  Error = 4,
  Array = 5,
  Ref = 6,
  Lambda = 7,
  Picture = 8,
};

/// Surface projection for a blank cell when it is materialised into a
/// top-level dynamic-array grid. All variants remain `ValueKind::Blank`;
/// this metadata is consumed only at array/grid boundaries and by the
/// provenance-sensitive COUNTA implementation.
enum class BlankGridProjection : std::uint8_t {
  kPreserve = 0,
  /// A blank copied from a raw worksheet reference. It projects to zero at
  /// the terminal grid boundary, but remains excluded from COUNTA until an
  /// array materialiser copies it into a value array.
  kReferenceGridZero = 1,
  /// A blank owned by a derived array. It projects to zero at the terminal
  /// grid boundary and is counted by COUNTA as an occupied array cell.
  kValueArrayZero = 2,
  /// A blank standing for a reference-grid element that holds no cell. It
  /// exists only inside the evaluator and never crosses a value boundary.
  kOpaqueElement = 3,
  /// A blank standing for element `n` of the grids a reshaping function is
  /// given (`Value::grid_element`). Evaluator-internal, as `kOpaqueElement`.
  kGridElement = 4,
};

/// Shape of a reference value.
enum class RefForm : std::uint8_t {
  /// One 2-D area on one sheet.
  kArea,
  /// An ordered list of 2-D areas.
  kUnion,
  /// One area repeated over a run of sheets (`first:last!A1`).
  kSpan3D,
  /// A rows x cols array whose elements are each an area, an error or a value.
  kGrid,
};

/// How a reference's text was produced.
enum class RefOrigin : std::uint8_t { kImplicit = 0, kSpelled = 1, kDerived = 2 };

/// One rectangular reference. Trivially copyable, 16 bytes. An error element
/// has `sheet_first == kErrorElement` and the `ErrorCode` in `row_first`; a
/// grid's value element has `sheet_first == kValueElement`, its value at the
/// same index of `RefValue::element_values`, where an error element may keep
/// its error value with its handle.
struct RefArea {
  /// `sheet_first` / `sheet_last` value meaning the formula's own sheet.
  static constexpr std::uint16_t kHomeSheet = 0xFFFF;
  /// `sheet_first` value marking an error element.
  static constexpr std::uint16_t kErrorElement = 0xFFFE;
  /// `sheet_first` value marking a value element.
  static constexpr std::uint16_t kValueElement = 0xFFFD;
  /// Masks fitting a value into the 14-bit column fields and the 2-bit `origin` field.
  static constexpr std::uint32_t kColumnMask = 0x3FFFU;
  static constexpr std::uint32_t kOriginMask = 0x3U;

  std::uint32_t row_first;  ///< Inclusive.
  std::uint32_t row_last;   ///< Inclusive.
  std::uint16_t col_first : 14;
  std::uint16_t origin : 2;  ///< `RefOrigin`.
  std::uint16_t col_last : 14;
  std::uint16_t whole_col : 1;
  std::uint16_t whole_row : 1;
  std::uint16_t sheet_first;  ///< Workbook order.
  std::uint16_t sheet_last;

  /// Builds an error element carrying `code`.
  static RefArea error_element(ErrorCode code) noexcept {
    RefArea a{};
    a.row_first = static_cast<std::uint32_t>(code);
    a.sheet_first = kErrorElement;
    return a;
  }
  /// Builds a value element; its value is stored beside it in the grid.
  static RefArea value_element() noexcept {
    RefArea a{};
    a.sheet_first = kValueElement;
    return a;
  }
  bool is_error_element() const noexcept { return sheet_first == kErrorElement; }
  bool is_value_element() const noexcept { return sheet_first == kValueElement; }
  /// Precondition: `is_error_element()`.
  ErrorCode error_code() const noexcept { return static_cast<ErrorCode>(row_first); }
};

class Value;

/// Payload of a `Picture`: an entry of the workbook's picture table and the
/// media it shows.
struct PicturePayload {
  std::uint32_t picture_id;
  std::uint32_t media_id;
};

/// CalcOrigin of a picture placed in a cell.
inline constexpr std::uint8_t kPlacedPictureOrigin = 5;

/// Out-of-line reference payload. Arena-allocated, trivially destructible.
struct RefValue {
  const RefArea* areas;                ///< kUnion: `area_count` areas; kGrid: rows * cols, row-major.
  const std::uint16_t* element_books;  ///< kGrid only; nullptr = every element is in `book`.
  std::uint32_t area_count;
  std::uint32_t rows;
  std::uint32_t cols;
  std::uint16_t book;  ///< 0 = this workbook, n = `external_links()[n-1]`.
  RefForm form;
  const Value* element_values;  ///< kGrid only; per element, read at value and error elements; nullptr when none.
};

/// Read-only view of any `Ref`, inline or out-of-line. Valid while the
/// viewed `Value` (inline form) or its arena (out-of-line form) is alive.
struct RefView {
  const RefArea* areas;
  const std::uint16_t* element_books;
  std::uint32_t area_count;
  std::uint32_t rows;  ///< kGrid only; 0 otherwise.
  std::uint32_t cols;  ///< kGrid only; 0 otherwise.
  std::uint16_t book;
  RefForm form;
  const Value* element_values;  ///< kGrid only; nullptr when no element keeps a value.
};

/// Excel-visible error codes that surface in cell values.
///
/// This enum is distinct from Formulon's internal `FormulonErrorCode`
/// (see `utils/error.h`): `ErrorCode` represents business-level formula
/// errors that appear inside a cell (`#DIV/0!`, `#VALUE!`, ...), whereas
/// `FormulonErrorCode` represents engine-level failures that propagate
/// through `Expected<T, Error>`.
///
/// The sequential numbering here is an implementation detail of the
/// in-memory tag. It is *not* the OOXML wire code; use `ooxml_code()` for
/// that mapping. The 17 variants below cover:
///
///   * Classic 7 errors (pre-2007): `Null`, `Div0`, `Value`, `Ref`, `Name`,
///     `Num`, `NA`.
///   * Excel 2007+: `GettingData`.
///   * Dynamic array era (2018+): `Spill`, `Calc`.
///   * Linked data types (2019+): `Field`.
///   * 2021+: `Blocked`, `Connect`, `External`.
///   * Excel 365 (2023+): `Busy`, `Python`, plus the catch-all `Unknown`.
enum class ErrorCode : std::uint16_t {
  // Classic 7 (pre-2007).
  Null = 0,
  Div0,
  Value,
  Ref,
  Name,
  Num,
  NA,
  // Excel 2007+.
  GettingData,
  // Dynamic array (2018+).
  Spill,
  Calc,
  // Linked data types (2019+).
  Field,
  // 2021+.
  Blocked,
  Connect,
  External,
  // Excel 365 (2023+).
  Busy,
  Python,
  Unknown,
};

/// Per-`ErrorCode` lookup row consolidating the Excel-visible display
/// name and the OOXML wire code into a single source of truth. The table
/// `kErrorTable` below is indexed directly by the `ErrorCode` ordinal,
/// which is why `ErrorCode` must remain contiguous and start at 0.
struct ErrorCodeInfo {
  /// Tokenised Excel display name (e.g. `"#DIV/0!"`). Static string
  /// literal with program lifetime.
  const char* display_name;
  /// ECMA-376 / [MS-XLSB] wire code (>= 0 for every known code).
  std::int32_t ooxml_code;
};

/// One entry per `ErrorCode`, in enum order. Adding a new `ErrorCode`
/// requires appending a row here — the `static_assert` below catches a
/// missed update at compile time.
inline constexpr ErrorCodeInfo kErrorTable[] = {
    {"#NULL!", 0},          // ErrorCode::Null
    {"#DIV/0!", 7},         // ErrorCode::Div0
    {"#VALUE!", 15},        // ErrorCode::Value
    {"#REF!", 23},          // ErrorCode::Ref
    {"#NAME?", 29},         // ErrorCode::Name
    {"#NUM!", 36},          // ErrorCode::Num
    {"#N/A", 42},           // ErrorCode::NA
    {"#GETTING_DATA", 43},  // ErrorCode::GettingData
    {"#SPILL!", 14},        // ErrorCode::Spill
    {"#CALC!", 13},         // ErrorCode::Calc
    {"#FIELD!", 10},        // ErrorCode::Field
    {"#BLOCKED!", 12},      // ErrorCode::Blocked
    {"#CONNECT!", 11},      // ErrorCode::Connect
    {"#EXTERNAL!", 19},     // ErrorCode::External
    {"#BUSY!", 16},         // ErrorCode::Busy
    {"#PYTHON!", 17},       // ErrorCode::Python
    {"#UNKNOWN!", 9},       // ErrorCode::Unknown
};

// `ErrorCode::Unknown` is the last enumerator; the table length must match
// the enum size exactly so the `kErrorTable[ordinal]` lookup is total.
static_assert(std::size(kErrorTable) == static_cast<std::size_t>(ErrorCode::Unknown) + 1,
              "kErrorTable must have one entry per ErrorCode, in enum order");

/// Returns the lookup row for `e`. Precondition: `e` is a valid enumerator
/// (the in-memory tag is `std::uint16_t` but only the 17 declared codes
/// produce a defined result).
constexpr const ErrorCodeInfo& error_info(ErrorCode e) noexcept {
  return kErrorTable[static_cast<std::size_t>(e)];
}

/// Returns the OOXML wire code for `e`.
///
/// The mapping follows the ECMA-376 / [MS-XLSB] convention.
constexpr std::int32_t ooxml_code(ErrorCode e) noexcept {
  return error_info(e).ooxml_code;
}

/// Inverse of `ooxml_code`: maps a wire code back to its `ErrorCode`.
///
/// Every `kErrorTable` row round-trips through this pair of functions, so
/// a reader and a writer that both go through `ooxml_code` /
/// `error_from_ooxml_code` can never drift apart the way two
/// hand-duplicated switch statements can. Wire codes with no matching row
/// (including genuinely unknown codes) resolve to `ErrorCode::Unknown`.
constexpr ErrorCode error_from_ooxml_code(std::int32_t code) noexcept {
  for (std::size_t i = 0; i < std::size(kErrorTable); ++i) {
    if (kErrorTable[i].ooxml_code == code) {
      return static_cast<ErrorCode>(i);
    }
  }
  return ErrorCode::Unknown;
}

/// Inverse of `display_name`: maps an Excel-visible error token back to its
/// `ErrorCode`, or returns empty for an unrecognised spelling.
constexpr std::optional<ErrorCode> error_from_display_name(std::string_view text) noexcept {
  for (std::size_t i = 0; i < std::size(kErrorTable); ++i) {
    if (text == kErrorTable[i].display_name) {
      return static_cast<ErrorCode>(i);
    }
  }
  return std::nullopt;
}

/// Returns the tokenised Excel display name for `e` (e.g. `"#DIV/0!"`).
///
/// The pointer references a static string literal with program lifetime.
constexpr const char* display_name(ErrorCode e) noexcept {
  return error_info(e).display_name;
}

/// Scalar `Value` atom of the Formulon calc engine.
///
/// The scalar variants (`Blank`, `Number`, `Bool`, `Error`, `Text`) carry
/// factories, as do `Array` (payload: non-owning pointer to an arena-backed
/// `ArrayValue`), `Lambda` (payload: non-owning pointer to an arena-backed
/// `eval::LambdaValue`) and `Ref` (one own-workbook area inline, or a
/// non-owning pointer to an arena-backed `RefValue`). All factories are
/// `noexcept` and never allocate. The `Text`, `Array`, `Lambda` and
/// out-of-line `Ref` payloads are non-owning views into arena storage: the caller is
/// responsible for keeping the underlying storage alive for at least the
/// lifetime of the `Value`.
///
/// Accessors (`as_number()`, `as_boolean()`, `as_error()`, `as_text()`,
/// `as_array()` / `as_array_rows()` / `as_array_cols()` /
/// `as_array_cells()`, `as_lambda()`) are precondition-checked: invoking
/// one on a mismatched kind aborts the process via `FM_CHECK`. Callers
/// must gate access with the corresponding `is_*()` query, or branch on
/// `kind()`.
class Value {
 public:
  /// Builds a `Blank` value. This is the zero-state used by empty cells.
  /// The projection metadata records whether a copied raw-reference blank or
  /// a derived-array blank should display as numeric zero at a grid boundary.
  static Value blank(BlankGridProjection projection = BlankGridProjection::kPreserve) noexcept {
    Value v;
    v.kind_ = ValueKind::Blank;
    v.blank_projection_ = projection;
    v.data_.number = 0.0;
    return v;
  }

  /// Builds a `Number` value. `v` may be any finite, infinite, or NaN double.
  static Value number(double v) noexcept {
    Value out;
    out.kind_ = ValueKind::Number;
    out.data_.number = v;
    return out;
  }

  /// Builds a `Bool` value.
  static Value boolean(bool v) noexcept {
    Value out;
    out.kind_ = ValueKind::Bool;
    out.data_.boolean = v;
    return out;
  }

  /// Builds an `Error` value carrying the Excel-visible code `c` and no origin handle.
  static Value error(ErrorCode c) noexcept { return error(c, 0U); }

  /// Builds an `Error` value whose rich detail is entry `handle` of the evaluating
  /// thread's error-origin table (`eval/error_origin.h`); 0 is no detail. A
  /// handle is valid only inside the evaluation that minted it.
  static Value error(ErrorCode c, std::uint32_t handle) noexcept {
    Value out;
    out.kind_ = ValueKind::Error;
    out.data_.error = ErrorPayload{c, 0U, handle, nullptr};
    return out;
  }

  /// Builds the #VALUE! a GROUPBY / PIVOTBY result cell holds when the group's
  /// function returned the array `group_value`. Every reader that does not
  /// ask for the array sees a plain #VALUE!; `computed` records that the
  /// function computed it element by element. Valid only inside the
  /// evaluation that built it (see `without_group_value`).
  static Value group_value_error(const ArrayValue* group_value, bool computed) noexcept {
    Value out = error(ErrorCode::Value);
    out.data_.error.group_value = group_value;
    out.aux_ = computed ? kGroupValueComputed : 0U;
    return out;
  }

  /// Builds a `Text` value referencing `s`. The caller owns the backing
  /// storage and must keep it alive for the lifetime of the returned value.
  static Value text(std::string_view s) noexcept {
    Value out;
    out.kind_ = ValueKind::Text;
    out.data_.text = s;
    return out;
  }

  /// Builds an `Array` value referencing `arr`. The caller owns the
  /// arena-backed storage (both the `ArrayValue` itself and its `cells`
  /// buffer) and must keep it alive for the lifetime of the returned value,
  /// matching the `Text` lifetime contract.
  static Value array(const ArrayValue* arr) noexcept {
    Value out;
    out.kind_ = ValueKind::Array;
    out.data_.array = arr;
    return out;
  }

  /// Builds a `Ref` holding one own-workbook area inline. The form is
  /// `kSpan3D` when the sheets differ and `kArea` otherwise.
  static Value ref_area(const RefArea& area) noexcept {
    Value out;
    out.kind_ = ValueKind::Ref;
    out.aux_ = static_cast<std::uint8_t>(area.sheet_first != area.sheet_last ? RefForm::kSpan3D : RefForm::kArea);
    out.data_.area = area;
    return out;
  }

  /// Builds an out-of-line `Ref` over arena-backed `rv`; same lifetime
  /// contract as `array`. Prefer `make_ref`, which picks inline or
  /// out-of-line storage.
  static Value ref_out_of_line(const RefValue* rv) noexcept {
    Value out;
    out.kind_ = ValueKind::Ref;
    out.aux_ = static_cast<std::uint8_t>(static_cast<std::uint8_t>(rv->form) | kRefOutOfLine);
    out.data_.ref = rv;
    return out;
  }

  /// Builds a `Lambda` value referencing the closure `lv`. The caller owns
  /// the arena-backed `LambdaValue` (which itself transitively borrows the
  /// parameter array, the body AST, and the captured environment) and must
  /// keep it alive for the lifetime of the returned value, matching the
  /// `Text` / `Array` lifetime contract.
  static Value lambda(const eval::LambdaValue* lv) noexcept {
    Value out;
    out.kind_ = ValueKind::Lambda;
    out.data_.lambda = lv;
    return out;
  }

  /// Builds a `Picture` showing `payload`, saved with CalcOrigin `origin`.
  static Value picture(PicturePayload payload, std::uint8_t origin) noexcept {
    Value out;
    out.kind_ = ValueKind::Picture;
    out.aux_ = origin;
    out.data_.picture = payload;
    return out;
  }

  /// Returns the discriminator tag for this value.
  ValueKind kind() const noexcept { return kind_; }

  // Kind queries: one per variant.
  bool is_blank() const noexcept { return kind_ == ValueKind::Blank; }
  bool is_number() const noexcept { return kind_ == ValueKind::Number; }
  bool is_boolean() const noexcept { return kind_ == ValueKind::Bool; }
  bool is_error() const noexcept { return kind_ == ValueKind::Error; }
  bool is_text() const noexcept { return kind_ == ValueKind::Text; }
  bool is_array() const noexcept { return kind_ == ValueKind::Array; }
  bool is_ref() const noexcept { return kind_ == ValueKind::Ref; }
  bool is_lambda() const noexcept { return kind_ == ValueKind::Lambda; }
  bool is_picture() const noexcept { return kind_ == ValueKind::Picture; }

  /// Returns whether this is a Blank marking a reference-grid element.
  bool is_opaque_element() const noexcept {
    return is_blank() && blank_projection_ == BlankGridProjection::kOpaqueElement;
  }

  /// A Blank standing for element `index` of the grids a reshaping function is given.
  static Value grid_element(std::uint32_t index) noexcept {
    Value v = blank(BlankGridProjection::kGridElement);
    v.data_.number = static_cast<double>(index);
    return v;
  }
  bool is_grid_element() const noexcept { return is_blank() && blank_projection_ == BlankGridProjection::kGridElement; }
  /// Precondition: `is_grid_element()`.
  std::uint32_t grid_element_index() const noexcept { return static_cast<std::uint32_t>(data_.number); }

  /// Returns the form of a `Ref`. Aborts if `kind() != Ref`.
  RefForm ref_form() const;

  /// Whether this is a `Ref` marked as built from a computed (dynamic)
  /// address; false for every other kind.
  bool ref_is_dynamic() const noexcept { return kind_ == ValueKind::Ref && (aux_ & kRefDynamic) != 0; }

  /// Returns this value with the dynamic mark set when it is a `Ref`;
  /// any other value is returned unchanged.
  Value with_ref_dynamic() const noexcept {
    Value out = *this;
    if (kind_ == ValueKind::Ref) {
      out.aux_ = static_cast<std::uint8_t>(out.aux_ | kRefDynamic);
    }
    return out;
  }

  /// Whether this is an `Array` INDEX picked out of a GROUPBY / PIVOTBY group
  /// cell whose array the function did not compute element by element; false
  /// for every other value.
  bool array_selected() const noexcept { return kind_ == ValueKind::Array && (aux_ & kArraySelected) != 0; }

  /// Returns this value with the selected mark set when it is an `Array`;
  /// any other value is returned unchanged.
  Value with_array_selected() const noexcept {
    Value out = *this;
    if (kind_ == ValueKind::Array) {
      out.aux_ = static_cast<std::uint8_t>(out.aux_ | kArraySelected);
    }
    return out;
  }

  /// Returns this value without the selected mark.
  Value without_array_selected() const noexcept {
    Value out = *this;
    if (kind_ == ValueKind::Array) {
      out.aux_ = static_cast<std::uint8_t>(out.aux_ & ~kArraySelected);
    }
    return out;
  }

  /// Returns a view of a `Ref`. Aborts if `kind() != Ref`.
  RefView as_ref() const;

  /// Returns the payload of a `Picture`. Aborts if `kind() != Picture`.
  PicturePayload as_picture() const;

  /// Returns the CalcOrigin of a `Picture`. Aborts if `kind() != Picture`.
  std::uint8_t picture_origin() const;

  /// Returns this value with CalcOrigin `origin` when it is a `Picture`;
  /// any other value is returned unchanged.
  Value with_picture_origin(std::uint8_t origin) const noexcept {
    Value out = *this;
    if (kind_ == ValueKind::Picture) {
      out.aux_ = origin;
    }
    return out;
  }

  /// Returns whether this Blank should project to numeric zero at a
  /// top-level array/grid boundary. Non-Blank values always return false.
  bool blank_projects_to_zero() const noexcept {
    return is_blank() && blank_projection_ != BlankGridProjection::kPreserve;
  }

  /// Returns whether this blank is counted by COUNTA. Plain blanks and
  /// reference-grid blanks are not occupied values; only blanks born in a
  /// derived value array count as populated array cells.
  bool blank_counts_for_counta() const noexcept {
    return is_blank() && blank_projection_ == BlankGridProjection::kValueArrayZero;
  }

  /// Promotes only a raw-reference blank copied into a derived array. The
  /// operation is idempotent: plain blanks remain plain, and value-array
  /// blanks remain value-array blanks.
  Value promote_reference_blank_to_value_array() const noexcept {
    if (!is_blank() || blank_projection_ != BlankGridProjection::kReferenceGridZero) {
      return *this;
    }
    return Value::blank(BlankGridProjection::kValueArrayZero);
  }

  /// This value as an element of a computed array: a blank read from a cell
  /// becomes the value-array blank; evaluator-internal blanks are unchanged.
  Value to_value_array_element() const noexcept {
    if (is_blank() && blank_projection_ == BlankGridProjection::kPreserve) {
      return Value::blank(BlankGridProjection::kValueArrayZero);
    }
    return promote_reference_blank_to_value_array();
  }

  /// This value as an element a branching function picks into its array: a
  /// blank is the number 0; evaluator-internal blanks are unchanged.
  Value to_picked_element() const noexcept {
    const Value element = to_value_array_element();
    return element.blank_counts_for_counta() ? number(0.0) : element;
  }

  /// Returns the numeric payload. Aborts if `kind() != Number`.
  double as_number() const;

  /// Returns the boolean payload. Aborts if `kind() != Bool`.
  bool as_boolean() const;

  /// Returns the error-code payload. Aborts if `kind() != Error`.
  ErrorCode as_error() const;

  /// The error's origin handle; 0 for no detail and for every non-error value.
  std::uint32_t error_handle() const noexcept { return kind_ == ValueKind::Error ? data_.error.handle : 0U; }

  /// This value with no origin handle: what a store that outlives the
  /// evaluation keeps.
  Value without_error_handle() const noexcept {
    Value out = without_group_value();
    if (kind_ == ValueKind::Error && data_.error.handle != 0U) {
      note_error_handle_strip();
      out.data_.error.handle = 0U;
    }
    return out;
  }

  /// The array a GROUPBY / PIVOTBY group's #VALUE! carries; null for every other value.
  const ArrayValue* error_group_value() const noexcept {
    return kind_ == ValueKind::Error ? data_.error.group_value : nullptr;
  }

  /// True when the carried group array was computed element by element.
  bool error_group_value_computed() const noexcept {
    return error_group_value() != nullptr && (aux_ & kGroupValueComputed) != 0;
  }

  /// This value as the plain error a reader that made its own error, or a
  /// store, keeps: without the group array.
  Value without_group_value() const noexcept {
    Value out = *this;
    if (kind_ == ValueKind::Error) {
      out.data_.error.group_value = nullptr;
      out.aux_ = 0U;
    }
    return out;
  }

  /// Returns the text payload as a non-owning view. Aborts if
  /// `kind() != Text`.
  std::string_view as_text() const;

  /// Returns the (non-owning) array payload pointer. Aborts if
  /// `kind() != Array`.
  const ArrayValue* as_array() const;

  /// Returns the array's row count. Aborts if `kind() != Array`.
  std::uint32_t as_array_rows() const;

  /// Returns the array's column count. Aborts if `kind() != Array`.
  std::uint32_t as_array_cols() const;

  /// Returns the array's row-major cell pointer. Aborts if
  /// `kind() != Array`. Indexing: cell `(r, c)` is `cells[r * cols + c]`.
  const Value* as_array_cells() const;

  /// Returns the (non-owning) lambda payload pointer. Aborts if
  /// `kind() != Lambda`.
  const eval::LambdaValue* as_lambda() const;

  /// Debug-formatting helper, not an Excel display string.
  ///
  /// Examples: `"Blank"`, `"Number(42)"`, `"Bool(true)"`,
  /// `"Error(#DIV/0!)"`. The exact number format is not load-bearing and
  /// uses a fixed six-decimal rendering; Excel-exact formatting is implemented separately.
  std::string debug_to_string() const;

  /// Value-level equality.
  ///
  /// `Blank == Blank`. `Number` values compare via `operator==` on
  /// `double`, which means `NaN != NaN` (aligned with Excel's `#NUM!`
  /// propagation model: the evaluator handles NaN coercion separately).
  /// `Bool` compares bools; `Error` compares `ErrorCode`, not the origin
  /// handle. `Picture` is
  /// structural: both ids and the origin. Values with different kinds are
  /// never equal.
  friend bool operator==(const Value& a, const Value& b) noexcept;
  friend bool operator!=(const Value& a, const Value& b) noexcept { return !(a == b); }

 private:
  static void note_error_handle_strip() noexcept;

  Value() noexcept : kind_(ValueKind::Blank), blank_projection_(BlankGridProjection::kPreserve), aux_(0), data_{} {}

  /// The error arm: the code and the origin handle, in bytes the wider arms
  /// leave unused.
  struct ErrorPayload {
    ErrorCode code;
    std::uint16_t reserved;
    std::uint32_t handle;
    const ArrayValue* group_value;
  };

  union Payload {
    double number;
    bool boolean;
    ErrorPayload error;
    /// Transitional text payload: a non-owning view borrowed from
    /// arena-interned storage. The long-term plan is to replace this with a
    /// `uint32_t text_id` indexing a workbook-scoped SharedStringPool,
    /// which will shrink the union back toward 8 bytes.
    std::string_view text;
    /// Non-owning pointer into arena-allocated `ArrayValue` storage; same
    /// lifetime contract as `text`.
    const ArrayValue* array;
    /// Non-owning pointer into arena-allocated `eval::LambdaValue` storage;
    /// same lifetime contract as `text` / `array`. Holds parameter list,
    /// body AST, and captured `NameEnv` chain for an Excel `LAMBDA` form.
    const eval::LambdaValue* lambda;
    /// Inline own-workbook `kArea` / `kSpan3D` reference.
    RefArea area;
    /// Out-of-line reference, selected by the out-of-line bit of `aux_`.
    const RefValue* ref;
    PicturePayload picture;
    Payload() noexcept : number(0.0) {}
  };

  /// Out-of-line bit of a `Ref`'s `aux_`; the low bits hold the `RefForm`.
  static constexpr std::uint8_t kRefOutOfLine = 0x80;
  /// Dynamic bit of a `Ref`'s `aux_`: the reference came from a computed address.
  static constexpr std::uint8_t kRefDynamic = 0x40;
  /// Bit of a group #VALUE!'s `aux_`: its array was computed element by element.
  static constexpr std::uint8_t kGroupValueComputed = 0x01;
  /// Bit of an `Array`'s `aux_`: INDEX selected it from an uncomputed group cell.
  static constexpr std::uint8_t kArraySelected = 0x01;

  ValueKind kind_;
  BlankGridProjection blank_projection_;
  // Per-kind byte: `Ref` form and flags, `Picture` CalcOrigin; 0 otherwise.
  std::uint8_t aux_ = 0;
  Payload data_;

  static_assert(sizeof(ErrorPayload) <= sizeof(RefArea), "the error arm must not widen the payload union");
};

/// Backing storage for `Value::Array`. Allocated in the per-evaluation
/// `Arena` alongside its `cells` array (also arena-allocated). Both pointers
/// must remain valid for as long as any `Value::Array` references them, the
/// same contract as the non-owning `string_view` of `Value::Text`. Cells are
/// stored in row-major order; index `(r, c)` is `cells[r * cols + c]`.
struct ArrayValue {
  std::uint32_t rows;
  std::uint32_t cols;
  const Value* cells;  // arena-owned; row-major; size = rows * cols
};

// `ArrayValue` is created via `Arena::create<>` which forbids destructors.
static_assert(std::is_trivially_destructible_v<ArrayValue>,
              "ArrayValue must be trivially destructible to live in Arena::create");

static_assert(std::is_trivially_destructible_v<RefValue>,
              "RefValue must be trivially destructible to live in Arena::create");
static_assert(std::is_trivially_copyable_v<RefArea>, "RefArea must be trivially copyable");
static_assert(sizeof(RefArea) == 16, "RefArea must stay 16 bytes");

// Keeping `Value` trivially copyable means the evaluator can pass values by
// value through the VM stack and arg packs without moves or allocations.
// Every variant payload (including the `Array` and `Lambda` 8-byte pointers)
// preserves this property, and `Ref` stores either a 16-byte `RefArea` or an
// 8-byte pointer.
static_assert(std::is_trivially_copyable_v<Value>, "Value must be trivially copyable");

// The payload union is driven by the 16-byte `string_view` text member and
// the 16-byte `RefArea`; the 8-byte pointers fit inside. With the tag bytes
// and alignment padding the struct lands at 24 bytes.
static_assert(sizeof(Value) == 24, "Value must be exactly 24 bytes");

/// How many handles `Value::without_error_handle` has stripped on this
/// thread; a work count for the error-origin table (`eval/error_origin.h`).
std::uint64_t error_handle_strips() noexcept;

/// Resets `error_handle_strips()` to 0.
void reset_error_handle_strips() noexcept;

/// Builds a `Ref` of `form` over `area_count` areas, copying the areas (and,
/// for `kGrid`, `element_books` of `rows * cols` entries when non-null) into
/// `arena`; `element_values`, for `kGrid`, holds one value per element, read
/// at its value elements. An own-workbook single area is stored inline (`kSpan3D` when its
/// sheets differ); every other shape is an arena-backed `RefValue`. `rows`
/// and `cols` apply to `kGrid` only. Aborts when `form` is `kArea` /
/// `kSpan3D` and `area_count != 1`.
Value make_ref(Arena& arena, RefForm form, std::uint16_t book, const RefArea* areas, std::uint32_t area_count,
               std::uint32_t rows = 0, std::uint32_t cols = 0, const std::uint16_t* element_books = nullptr,
               const Value* element_values = nullptr);

/// Returns whether `v` must never cross a value boundary (binding, spill,
/// cached cell value, memo, evaluation result): a `Ref` of any form, or a
/// Blank marking a reference-grid element.
inline bool escapes_boundary(const Value& v) noexcept {
  return v.is_ref() || v.is_opaque_element() || v.is_grid_element();
}

/// `#VALUE!` for a `Picture`, `v` otherwise: the reading of a picture by a
/// consumer whose Excel behaviour over pictures is not modelled.
inline Value picture_read_as_value_error(const Value& v) noexcept {
  return v.is_picture() ? Value::error(ErrorCode::Value) : v;
}

/// `v` unless it would escape the evaluator; an escaping value asserts in
/// Debug and degrades to #VALUE! in Release, so a user formula never aborts.
Value contain_escape(Value v) noexcept;

/// Copies a Text payload into `arena` and returns the re-homed value. All
/// non-Text variants, including pointer-backed Array and Lambda values, pass
/// through unchanged.
Value adopt_text_into(Arena& arena, Value value) noexcept;

}  // namespace formulon

#endif  // FORMULON_VALUE_H_
