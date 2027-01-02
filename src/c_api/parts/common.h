//
// Shared private helpers for the C-ABI implementation split across
// `src/c_api/parts/*.cpp`. These leak no symbols outside the binary
// because the per-part TUs are linked into `formulon_core` only.
//
// Surface intentionally narrow: opaque-handle definition, thread-local
// diagnostic storage, the per-handle text-store + interning helper, the
// `value_to_fm` marshaller, and the validation helpers that every part
// needs.

#ifndef FORMULON_C_API_PARTS_COMMON_H_
#define FORMULON_C_API_PARTS_COMMON_H_

#include <array>
#include <cstddef>
#include <cstdint>
#include <deque>
#include <initializer_list>
#include <limits>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "c_api/borrowed_arena.h"
#include "c_api/formulon_c.h"
#include "eval/formula_entry.h"
#include "utils/error.h"
#include "utils/strings.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
class Arena;
namespace eval {
struct FormulaNotation;
}  // namespace eval
namespace parser {
class AstNode;
struct ParseFailure;
}  // namespace parser

namespace c_api {
namespace parts {

// Per-handle UTF-8 storage. `std::deque` is used (matching the OOXML
// reader) for pointer stability: we hand out `c_str()` pointers from
// elements deep inside the container, so a `std::vector` reallocation
// would invalidate every previously surfaced view.
using TextStore = std::deque<std::string>;

// Appends a copy to `store` and returns its stable NUL-terminated view.
const char* store_cstr(TextStore& store, std::string_view text);

// `store_cstr` of `text`, or NULL when it is empty (an absent optional string).
const char* store_cstr_or_null(TextStore& store, std::string_view text);

// Allocates an owned copy of `bytes` for a C-ABI out parameter. The caller
// remains responsible for validating the out pointers before calling this;
// zero-length input intentionally still uses `new[]` so `fm_buffer_destroy` can
// release the returned pointer exactly like a non-empty buffer. Returns `FM_STATUS_OUT_OF_MEMORY` with both out
// parameters unchanged when the heap cannot hold the copy.
fm_status_t copy_owned_bytes(const std::vector<std::uint8_t>& bytes, std::uint8_t** out_bytes, std::size_t* out_len);

// Resets the thread-local diagnostics, the parse-error record included.
// Called at the start of every fallible entry point so a successful return
// surfaces an empty error message rather than the previous call's residue.
void clear_last_error();

// Captures `err` into the thread-local buffers and returns its numeric
// status code. The Error code is mirrored bit-for-bit into `fm_status_t`.
// An XML allocation that failed in this call is reported in its place: what
// `err` says may rest on a document that misses content.
fm_status_t set_last_error(const formulon::Error& err);

// Maps a void result to a status: 0 on success, else `set_last_error` of its error.
fm_status_t finish_status(const formulon::Expected<void, formulon::Error>& r);

// `finish_status` for the end of an edit that rebuilds kept XML and is not a counted one: an XML allocation that
// failed since the call began is an error as well. The `finish_*_edit` family asks the same.
fm_status_t finish_xml_edit(
    const formulon::Expected<void, formulon::Error>& r = formulon::Expected<void, formulon::Error>::Ok());

// Checks reentry and settles pending work before applying an edit.
fm_status_t begin_counted_edit(fm_workbook_t* wb, formulon::EditSettle settle);
// Preserves edit failures and identifies calculation failures after an applied edit.
fm_status_t finish_counted_edit(fm_workbook_t* wb, fm_status_t applied, formulon::EditPasses passes);
// `begin_counted_edit` for a cell write, which an edit batch admits without settling.
fm_status_t begin_cell_edit(fm_workbook_t* wb, formulon::EditSettle settle);
// `finish_counted_edit` for a cell write; inside an edit batch its passes wait for the batch's end.
fm_status_t finish_cell_edit(fm_workbook_t* wb, fm_status_t applied, formulon::EditPasses passes);
// Ends `wb`'s edit batch; a calculation failure at the end carries `edit=applied` like a counted edit's.
fm_status_t end_edit_batch(fm_workbook_t* wb);
// `finish_counted_edit` of one pass for a formula entry that wrote the formula cells of `anchors`; in manual
// calculation each is evaluated once.
fm_status_t finish_formula_entry(fm_workbook_t* wb, fm_status_t applied, std::size_t sheet,
                                 const formulon::MergeRange& anchors);
// Chooses the pending-work policy for a validated formula write.
formulon::EditSettle formula_edit_settle(fm_workbook_t* wb, std::size_t sheet, std::uint32_t first_row,
                                         std::uint32_t first_col, std::uint32_t last_row, std::uint32_t last_col,
                                         std::string_view formula);
// As above, for a formula `Workbook::prepare_formula` already prepared.
formulon::EditSettle formula_edit_settle(fm_workbook_t* wb, std::size_t sheet, std::uint32_t first_row,
                                         std::uint32_t first_col, std::uint32_t last_row, std::uint32_t last_col,
                                         const formulon::PreparedFormula& formula);

// As above, for a formula at (`anchor_row`, `anchor_col`) written as part of a write over the rectangle.
formulon::EditSettle formula_edit_settle(fm_workbook_t* wb, std::size_t sheet, std::uint32_t anchor_row,
                                         std::uint32_t anchor_col, std::uint32_t first_row, std::uint32_t first_col,
                                         std::uint32_t last_row, std::uint32_t last_col,
                                         const formulon::PreparedFormula& formula);
// True when the pending-work policy of a formula write depends on whether the write closes a cycle.
bool formula_edit_probes_closure(fm_workbook_t* wb);
// Appends `row=<row> col=<col>` to the diagnostic context of the failure just set, unless it already names a row.
void note_cell_in_error(std::uint32_t row, std::uint32_t col);

// Convenience wrapper for the very common "binding misuse" case (NULL
// pointer argument, unknown handle, ...). `context` is appended verbatim;
// callers should keep it short and machine-friendly (key=value).
fm_status_t set_binding_error(formulon::FormulonErrorCode code, const char* message, std::string context);
fm_status_t set_binding_error(formulon::FormulonErrorCode code, const char* message);

// Binding error for a NULL required argument: "a required argument must not be NULL".
fm_status_t null_argument();

// Binding error for a NULL required argument: "<what> must not be NULL".
fm_status_t null_argument(const char* what);

// Rejects a NULL `wb` by name, then any NULL entry of `args` with the general
// text; 0 when every pointer is set. Entry points run it ahead of their other
// pointer refusals, so a NULL workbook is the one named whatever else is NULL.
fm_status_t check_wb_pointers(const fm_workbook_t* wb, std::initializer_list<const void*> args);

// A required pointer argument and the name its refusal gives it.
struct NamedArgument {
  const void* pointer;
  const char* name;
};

// As check_wb_pointers, but a NULL entry of `args` is refused by its name.
fm_status_t check_wb_args(const fm_workbook_t* wb, std::initializer_list<NamedArgument> args);

// kBindingNullPointer binding error "<field> must not be NULL" (context
// "<field>=NULL"): a record or patch field that is required is NULL.
fm_status_t null_field(const std::string& field);

// The C path of `member` under the record at `path`: `<path>.<member>`, or `member` alone for an empty `path` (a
// patch member is rooted bare). Refusal texts name record members by this path.
std::string member_path(std::string_view path, std::string_view member);

// Spells the name of record member `member` under `path`.
using MemberNamer = std::string (*)(std::string_view path, std::string_view member);

// `<path>[<index>]`.
std::string element_path(std::string_view path, std::size_t index);

// kInvalidArgument binding error "<field> must not be empty" (context
// "field=<field>"): a required string field is the empty string.
fm_status_t empty_field(const char* field);
/// `empty_field` for a field name held in a string.
fm_status_t empty_field(std::string_view field);

// A nullable text and the field name `check_no_empty_text` reports it under.
struct OptionalText {
  const char* value;
  const char* field;
};

// `empty_field` for the first entry of `texts` that is non-NULL and empty, in order; `NULL` is the absent value.
fm_status_t check_no_empty_text(std::initializer_list<OptionalText> texts);

// kInvalidArgument binding error with the sentence `what`, carrying `context`.
fm_status_t invalid_argument(const char* what, std::string context = std::string());

// `invalid_argument` with the sentence `subject` followed by `constraint`.
fm_status_t invalid_argument_at(const std::string& subject, const char* constraint,
                                std::string context = std::string());

// True when `error` is an `ErrorCode` ordinal (0 through `ErrorCode::Unknown`).
bool is_valid_error_code(int32_t error);

// kInvalidArgument binding error "<path> <error> is not an error code" for `error`.
fm_status_t invalid_error_code(int32_t error, const std::string& path);

// The context naming caller text: `key="value"`, verbatim; an empty `value` is `key=`.
std::string quoted_context(std::string_view key, std::string_view value);

// A double as a context value: `NaN`, `Infinity`, `-Infinity`, else `fixed_string(value, 6)`.
std::string context_number(double value);

// kNotFound binding error with the sentence `what`, carrying `context`: a
// natural key (name, id, cell) that names nothing.
fm_status_t not_found(const char* what, std::string context = std::string());

// `not_found` with the sentence `subject` followed by `constraint`.
fm_status_t not_found_at(const std::string& subject, const char* constraint, std::string context = std::string());

// kPreconditionFailed binding error with the sentence `what`, carrying
// `context`: a refusal the workbook's state causes (a hidden sheet, the only
// visible sheet), which the same arguments pass in another state.
fm_status_t precondition_failed(const char* what, std::string context = std::string());

// A patch `<field>_op` is KEEP, CLEAR or SET; anything else is FM_STATUS_INVALID_ARGUMENT.
inline bool patch_op_ok(fm_patch_op_t op) noexcept {
  return op == FM_PATCH_OP_KEEP || op == FM_PATCH_OP_CLEAR || op == FM_PATCH_OP_SET;
}

// A field its record does not list as clearable takes KEEP or SET only.
inline bool patch_op_ok_without_clear(fm_patch_op_t op) noexcept {
  return op == FM_PATCH_OP_KEEP || op == FM_PATCH_OP_SET;
}

// A patch `<field>_op` that carries a new value.
inline bool patch_op_is_set(fm_patch_op_t op) noexcept {
  return op == FM_PATCH_OP_SET;
}

// The refusal of `<field>_op`: `<field> must not be null` for a CLEAR on a field
// that cannot be cleared, `<field>_op is not a patch op` for an ordinal outside 0..2.
fm_status_t patch_op_refusal(fm_patch_op_t op, const std::string& field);

// 0 when `op` is KEEP or SET, or CLEAR on a `clearable` field; else `patch_op_refusal`.
fm_status_t check_patch_op(fm_patch_op_t op, const char* field, bool clearable);

// One `<field>_op` of a patch record, named by its C field without the `_op` suffix.
struct PatchOpField {
  fm_patch_op_t op;
  const char* field;
  bool clearable;
};

// The first `check_patch_op` refusal of `fields` in order; 0 when every op passes.
fm_status_t check_patch_ops(std::initializer_list<PatchOpField> fields);

// `text` as an owned string; NULL reads as empty.
inline std::string text_or_empty(const char* text) {
  return text != nullptr ? std::string(text) : std::string();
}

// Read side of an optional string: `text`'s own view, or NULL when it is empty (absent).
inline const char* c_str_or_null(const std::string& text) noexcept {
  return text.empty() ? nullptr : text.c_str();
}

// Rejects `text` that is not well-formed UTF-8 (`sheet_names::valid_utf8`:
// surrogate code points, overlong forms and truncated sequences fail) with
// `kBindingUtf8EncodingError` ("text is not valid UTF-8", `context`).
// The context string is built only on failure; the keyed forms spell it
// `<key>=<value>` / `<key>=<index>`.
fm_status_t check_utf8(std::string_view text, std::string_view context);
fm_status_t check_utf8(std::string_view text, std::string_view key, std::string_view value);
fm_status_t check_utf8(std::string_view text, std::string_view key, std::size_t index);

// `check_utf8` of every non-NULL entry of `texts`, context `text_index=<i>`.
// NULL entries are left to the caller's own NULL rule.
fm_status_t check_utf8(std::initializer_list<const char*> texts);

// Rejects cell text longer than Excel's 32,767 UTF-16 code units
// (`eval::kExcelTextCapUnits`) as kInvalidArgument, context
// `<field>_units=<n>`. Run after `check_utf8`.
fm_status_t check_cell_text_length(std::string_view text, const char* field);

// Entry form of formula text stored outside a cell (CF, DV, defined name, CF
// threshold): a non-empty `formula` must pass the entry parse check
// (`check_entered_cell_formula` without its bind and R1C1 fallback), and
// `*out` receives the stored spelling a cell would take
// (`Workbook::normalize_formula_text`, `kEntered`) without its one leading
// '=', the spelling files carry and readers produce; a second leading '=' is
// refused, and so is a table reference whose table name opens with an R1C1 reference
// of `wb`'s profile locale, and a LAMBDA. An empty `formula` yields "".
fm_status_t check_stored_formula(const fm_workbook_t* wb, std::string_view formula, std::string_view context,
                                 std::string* out);

// `check_stored_formula` for a defined-name body, which may also be a bare
// comma list of references (`Sheet1!$A$1,Sheet1!$B$1`).
fm_status_t check_stored_name_body(const fm_workbook_t* wb, std::string_view formula, std::string_view context,
                                   std::string* out);

// Stored form of a `formula` that passed `check_stored_formula`, taken as the
// entry commits: `Workbook::ingest_entered_formula` (which binds the books it
// names) without the one leading '='. An empty `formula` yields "".
std::string ingest_entered_formula(fm_workbook_t* wb, std::string_view formula);

// The opaque id string a collection addressed by session id (data validations,
// sparkline groups) hands out for engine id `id`.
std::string format_runtime_id(std::uint32_t id);

// The engine id behind an id string `format_runtime_id` produced; false for any other text.
bool parse_runtime_id(std::string_view text, std::uint32_t* out);

// Entry check for formula text entered at (`sheet`, `row`, `col`): refuses
// malformed UTF-8 (`check_utf8`), binds the structured references at that
// cell (`Workbook::bind_entered_structured_refs`: `[@Qty]` and `ROWS(T)` take
// their stored forms), then on the bound text refuses the whitespace Excel
// refuses (`parser::has_refused_whitespace`: a tab, a carriage return, a run
// between a built-in's name and its `(`) and requires
// `eval::parse_formula_entry` to accept its storage normalization. Text that
// fails that, or that `eval::needs_r1c1_entry` sends to R1C1, is taken as
// `eval::translate_r1c1_entry` at the cell when that passes the same checks.
// Typed `_xlpm.` before a cell-shaped name is refused everywhere. Returns 0,
// or fails through `formula_parse_failed` with `context`. `*bound` receives the bound (or translated) text with one
// leading '=', the spelling the readers store, not yet normalized, for
// `Workbook::set_cell_formula`. A non-null `parsed` receives the entry parse
// for `Workbook::prepare_formula` to reuse.
fm_status_t check_entered_cell_formula(const fm_workbook_t* wb, std::size_t sheet, std::uint32_t row, std::uint32_t col,
                                       std::string_view formula, std::string_view context, std::string* bound,
                                       formulon::PreparedFormula* parsed = nullptr);

// AST of ad-hoc `formula`, bound to `bound`, owned by `arena`; nullptr with
// `*rc` set by `formula_parse_failed` (position in `formula`) when it does
// not parse.
const formulon::parser::AstNode* parse_evaluated_formula(std::string_view formula, std::string_view bound,
                                                         formulon::Arena& arena, fm_status_t* rc);

// Display name of the table whose range holds (`sheet`, `row`, `col`), or ""
// outside every table.
std::string_view table_display_name_at(const formulon::Workbook& book, std::size_t sheet, std::uint32_t row,
                                       std::uint32_t col);

// Whether a getter may spell `model` differently from the model: the
// structured-reference display form and the self-book spelling need a `[`,
// a cell-shaped name's display form an `_xl` prefix, a quoted span end `:'`.
inline bool may_respell_formula(std::string_view model) noexcept {
  return model.find('[') != std::string_view::npos || model.find(":'") != std::string_view::npos ||
         formulon::strings::case_insensitive_contains(model, "_xl");
}

// `model` as the getters spell it for a formula in `own_table`'s range
// (empty outside every table): `parser::display_structured_refs`, then
// `Workbook::spell_book_qualifiers`, then `parser::spell_names_for_display`.
std::string display_formula_text(const formulon::Workbook& book, std::string_view model, std::string_view own_table);

// Formula text as every getter hands it out: `text` with one leading '=',
// which the stored spelling outside a cell omits. Empty text (no formula)
// stays empty, and text that already starts with '=' is kept as it is.
inline std::string with_formula_prefix(std::string_view text) {
  if (text.empty() || text.front() == '=') {
    return std::string(text);
  }
  std::string out;
  out.reserve(text.size() + 1U);
  out += '=';
  out.append(text);
  return out;
}

// Model formula text as a getter hands it out: `model`'s own bytes when
// `display_formula_text` leaves it unchanged, else that spelling appended to
// `store`.
const char* display_formula(const formulon::Workbook& book, const std::string& model, TextStore& store,
                            std::string_view own_table);

// Returns the thread-local diagnostic message buffer (always non-null).
const char* last_error_message();

// Returns the thread-local diagnostic context buffer (always non-null).
const char* last_error_context();

// Position of a formula syntax failure as `fm_get_last_parse_error` reports
// it: an `fm_parse_error_code_t` and a UTF-16 range into the caller's text.
struct ParseErrorRecord {
  std::int32_t code = 0;
  std::uint32_t start = 0;
  std::uint32_t end = 0;
  std::uint32_t line = 1;
  std::uint32_t column = 1;
  std::uint32_t start_cp = 0;
  std::uint32_t end_cp = 0;
  std::uint32_t column_cp = 1;
};

// Preserves the calling thread's diagnostics across callbacks.
class ScopedLastErrorState {
 public:
  ScopedLastErrorState() noexcept;
  ~ScopedLastErrorState();
  ScopedLastErrorState(const ScopedLastErrorState&) = delete;
  ScopedLastErrorState& operator=(const ScopedLastErrorState&) = delete;

 private:
  std::string message_;
  std::string context_;
  ParseErrorRecord parse_error_;
  bool has_parse_error_;
};

// The thread-local parse-error record of the current call, or NULL when it
// recorded none.
const ParseErrorRecord* last_parse_error();

// Fails a formula entry point on `failure`: records its code and range, an
// offset into the caller's `text`, as the parse-error record and sets the
// status `parser/parse_status.h` maps the code to, with `failure.message` and
// `context` (`field=<name>` for a record field).
fm_status_t formula_parse_failed(std::string_view text, const formulon::parser::ParseFailure& failure,
                                 std::string context);

// Fails with `code` (context `field=<path>`) when reference `text` holds
// whitespace `eval::refused_entry_whitespace` refuses in `wb`; returns 0
// otherwise.
fm_status_t check_reference_whitespace(const fm_workbook_t* wb, std::string_view text, const std::string& path,
                                       formulon::FormulonErrorCode code);

// Code points in the first `units` UTF-16 units of `text`; a position past the
// end counts one code point per unit.
std::uint32_t utf16_units_to_code_points(std::string_view text, std::uint32_t units);

// UTF-16 units in the first `code_points` code points of `text`; a position
// past the end counts one unit per code point.
std::uint32_t code_points_to_utf16_units(std::string_view text, std::uint32_t code_points);

// Rejects a record whose caller-set `struct_size` is below `v1_size`, the
// layout this field set first shipped with, as kInvalidArgument with context
// `struct_size=<got> type=<type_name>`. A larger size is accepted; the
// library reads and writes only the fields it knows.
fm_status_t check_struct_size(std::uint32_t got, std::size_t v1_size, const char* type_name);

// Brings the workbook's values up to date before a value read
// (`Workbook::ensure_calculated` with the default registry). The handle stays
// logically const: only cached results change. Returns the recalc's status on
// failure.
fm_status_t ensure_calculated(const fm_workbook_t* wb);

// Hard cap on the number of cell ranges any single C-API call may carry.
// Validation lists and conditional-format sqrefs are unbounded on the
// wire (`size_t`), so a hostile caller can pass `SIZE_MAX` and force
// a huge `reserve()` before the loop body even runs. 16384 is several
// orders of magnitude past Excel's own usage (sheets rarely exceed a
// handful of CF sqrefs) but high enough that no legitimate caller will
// trip the cap.
// @limit: engine
constexpr std::uint32_t kMaxRangesPerCApiCall = 16384U;

// Projects an engine colour onto the C spec. A `kNone` colour with a
// nonzero `fallback_argb` (a style record's legacy ARGB field) reads as
// `FM_COLOR_KIND_RGB` carrying that value.
fm_color_t color_spec_to_c(const formulon::ColorSpec& src, std::uint32_t fallback_argb = 0U);

// Inverse of `color_spec_to_c` for a spreadsheet colour: the tint is
// quantised as Excel holds it (`quantize_tint`). When `out_argb` is non-NULL
// it receives the legacy ARGB field the record keeps beside the spec: `rgb`
// for `FM_COLOR_KIND_RGB`, otherwise 0. The kind is not range-checked here.
formulon::ColorSpec color_spec_from_c(const fm_color_t& src, std::uint32_t* out_argb = nullptr);

// Inverse of `color_spec_to_c` for a chart or shape colour, whose tint keeps
// its own precision. The kind is not range-checked here.
formulon::ColorSpec drawing_color_spec_from_c(const fm_color_t& src);

// Validates a required `const fm_cell_rect_t* ranges, size_t range_count`
// list: at least one entry (`kInvalidArgument`), `ranges` non-NULL
// (`kBindingNullPointer`), at most the per-call cap, and every rectangle
// ordered and inside the grid (`kInvalidArgument`). `path` is the C path of the
// record holding the pair, empty when they are arguments or patch members.
fm_status_t check_rect_list(const fm_cell_rect_t* ranges, std::size_t range_count, const std::string& path);

// Field-for-field conversions between the engine range and the C rectangle.
inline fm_cell_rect_t to_cell_rect(const formulon::MergeRange& r) {
  return fm_cell_rect_t{r.first_row, r.first_col, r.last_row, r.last_col};
}
inline formulon::MergeRange to_merge_range(const fm_cell_rect_t& r) {
  return formulon::MergeRange{r.first_row, r.first_col, r.last_row, r.last_col};
}

// `to_merge_range` over a `count`-long rectangle array, in order. `rects` is not read when `count` is 0.
std::vector<formulon::MergeRange> merge_ranges_from_c(const fm_cell_rect_t* rects, std::size_t count);

// Copies `ranges` into the handle's rectangle scratch (read-scratch-backed
// lifetime) and returns the published array, or NULL when it is empty.
const fm_cell_rect_t* publish_rects(const fm_workbook_t* wb, const std::vector<formulon::MergeRange>& ranges);

// A1 text of an in-grid, ordered `rect`, qualified by `sheet_name` when it is
// non-empty: one endpoint for a single cell, `B:D` for a rectangle spanning
// every row, `2:11` for one spanning every column, `$` anchors when
// `absolute`.
std::string format_rect_a1(std::string_view sheet_name, const fm_cell_rect_t& rect, bool absolute);

// Resolves a non-NULL `profile_id` to its `ExcelProfile`. Returns 0, or sets
// `kInvalidArgument` ("<path> is not a profile id", context `<path>=<id>`).
fm_status_t check_profile_id(const char* profile_id, const std::string& path, formulon::ExcelProfile* out);

// --- Input validation ------------------------------------------------
//
// Every C-ABI entry point that copies a caller-supplied aggregate into
// the model runs the matching `validate` overload below exactly once,
// before it touches any model state. That is what makes validation
// coverage a property of the argument type instead of a property of the
// call site: an entry point cannot accept `fm_cf_rule_t` without
// admitting the checks that type carries, and adding a field to a
// struct puts its check in the one place every surface picks up.
//
// The primitives below are what the overloads are built from. They are
// also called directly by the scalar entry points, which take the same
// values as loose arguments and have to reject the same domains.
//
// Each returns `0` on success and `kInvalidArgument` otherwise,
// having already populated the thread-local diagnostic; callers just
// propagate the returned code. `field` names the struct member, so the
// context string identifies the argument without the caller assembling a
// message.

// Rejects a rectangle that is inverted or reaches outside Excel's grid.
// Structured entry points that copy a caller-supplied rectangle into the
// model run this first, so downstream writers never observe a range they
// cannot encode. Mirrors the per-coordinate check the scalar coordinate
// entry points apply.
fm_status_t check_sheet_rect(const fm_cell_rect_t& rect, const std::string& path);

// `check_sheet_rect` of one cell passed as two arguments; the text names the one outside the grid.
fm_status_t check_grid_cell(std::uint32_t row, std::uint32_t col, const std::string& row_path,
                            const std::string& col_path);

// The rectangle `rows` x `cols` cells whose top-left cell is `(row, col)`;
// both extents are at least 1.
inline fm_cell_rect_t cell_rect_from_extent(std::uint32_t row, std::uint32_t col, std::uint32_t rows,
                                            std::uint32_t cols) {
  return fm_cell_rect_t{row, col, row + rows - 1U, col + cols - 1U};
}

// Rejects a column span that is inverted or reaches past Excel's last
// column. Such a span reaches the worksheet part as a `<col min="..."
// max="...">` pair outside the grid, which Excel treats as a damaged
// worksheet rather than as an entry to ignore, so the whole file is
// repaired and the layout the caller authored is lost. Out-of-grid
// columns are refused rather than clamped: clamping would move the
// override onto the last addressable column, which is a column the
// caller never named.
fm_status_t check_column_span(std::uint32_t first, std::uint32_t last);

// Rejects a row index past Excel's last row, for the same reason
// `check_column_span` rejects an out-of-grid span: `<row r="...">` past
// the grid is a repair prompt, not a discarded attribute.
fm_status_t check_row_index(std::uint32_t row);

// Column counterpart of `check_row_index`.
fm_status_t check_column_index(std::uint32_t col);

// Row counterpart of `check_column_span`: `first <= last` inside the grid.
fm_status_t check_row_span(std::uint32_t first, std::uint32_t last);

// Rejects a measurement that is not a finite, non-negative double. Row
// heights and column widths reach the file as `xsd:double` attributes,
// and the number writer renders a NaN or an infinity as an empty
// string, which is not a lexical `xsd:double` at all; a negative value
// is outside the measurement's own domain. Zero is accepted: it is the
// legitimate metric of a zero-width column or zero-height row.
fm_status_t check_finite_non_negative(double value, const char* field);

// The `path` / `member` form of each primitive below names the record member `namer(path, member)`, building
// that text only for a refusal.
fm_status_t check_finite_non_negative(double value, const std::string& path, const char* member,
                                      MemberNamer namer = member_path);

// Rejects a value that is not a finite double. A Number-kind `Value` is
// otherwise the engine's own invariant everywhere else -- every arithmetic
// result that would be NaN/Inf is converted to `#NUM!` before it can be
// observed (`eval/scalar_ops.cpp`) -- and `save()` downgrades a non-finite
// literal to `#NUM!` on write (`io/ooxml_writer_cell.cpp`), so a number
// setter that skipped this check would let ISNUMBER and arithmetic
// disagree about the cell right up until the first save.
fm_status_t check_finite(double value, const char* field);
fm_status_t check_finite(double value, const std::string& path, const char* member, MemberNamer namer = member_path);

// The amounts a top / bottom filter setter accepts. AutoFilter and pivot filters take different bounds on purpose:
// each family's are what its own Excel surface accepts, so the two are not to be unified.
struct TopAmountBounds {
  double min = 0.0;
  std::optional<double> max;
  // The amount is stored truncated toward zero, and the bounds apply to the truncated amount.
  bool truncates = false;
};

// Truncates `*amount` when `bounds.truncates`, then refuses it outside `bounds`. An amount equal to `held`, the one
// the filter stores now, passes unchanged, so a setter takes back what its getter reports. `path` names the amount in
// the message and leads the error context; `detail` follows it there. Run after `check_finite`.
fm_status_t check_top_amount(double* amount, const TopAmountBounds& bounds, std::optional<double> held,
                             const std::string& path, const std::string& detail);

// Converts a caller-supplied scalar into a `Value`, rejecting a non-finite
// number, a NULL or malformed-UTF-8 text, an out-of-range error code, and the array / reference
// / lambda kinds. A Text value aliases the caller's string, so the result is
// valid only for the duration of the call. `param` (with `index` for an array element) names the value in a
// NULL-text message.
fm_status_t value_from_fm(const fm_value_t& in, formulon::Value* out, const char* param,
                          std::optional<std::size_t> index);

// Rejects an ordinal outside `[min, max]`. `min` is `0`, or `-1` for an enum
// whose `-1` member means "absent". `max` is the last declared enumerator
// of the model enum the field mirrors, so extending that enum widens the
// domain at the same time. A value past it would otherwise be `static_cast`
// into the enum and collapse onto whichever case the consuming switch treats
// as its default, which the caller observes as a silently different rule
// rather than as a rejected one.
fm_status_t check_enum_domain(std::int64_t value, std::int64_t min, std::int64_t max, const char* field);
fm_status_t check_enum_domain(std::int64_t value, std::int64_t min, std::int64_t max, const std::string& path,
                              const char* member, MemberNamer namer = member_path);

// Rejects a colour whose `kind` names no `fm_color_kind_t` or whose `tint` is
// not finite. `path` names the colour as the caller states it, for example
// `font.color`.
fm_status_t check_color(const fm_color_t& color, const std::string& path);
fm_status_t check_color(const fm_color_t& color, const std::string& path, const char* member,
                        MemberNamer namer = member_path);

// The `tint` half of `check_color`, for a colour whose `kind` follows other rules.
fm_status_t check_color_tint(const fm_color_t& color, const std::string& path);

// A 0 / 1 flag: `check_enum_domain(value, 0, 1, field)`.
fm_status_t check_flag(std::int32_t value, const char* field);
fm_status_t check_flag(std::int32_t value, const std::string& path, const char* member,
                       MemberNamer namer = member_path);

// A tristate field: `check_enum_domain(value, FM_TRISTATE_DEFAULT, FM_TRISTATE_TRUE, field)`.
fm_status_t check_tristate(std::int32_t value, const char* field);
fm_status_t check_tristate(std::int32_t value, const std::string& path, const char* member,
                           MemberNamer namer = member_path);

// The tristate a read reports for `value`: never DEFAULT.
inline std::int32_t tristate_of(bool value) {
  return value ? FM_TRISTATE_TRUE : FM_TRISTATE_FALSE;
}

// Whether `value` is what the getter reports for the setting's held value (saturated to int32). A bounded setter
// takes its own getter's output, even a value a file stored outside the settable range, and leaves the stored
// value as it is.
bool is_held_setting(std::int32_t value, std::optional<std::uint32_t> held);

// The range check every bounded integer setter shares: kInvalidArgument "`field` must be in `min`..`max`" unless
// `value` lies in that range or `is_held_setting(value, held)`.
fm_status_t check_bounded_setting(std::int32_t value, std::int32_t min, std::int32_t max,
                                  std::optional<std::uint32_t> held, const char* field);

// Zeroes the out record `*out` while keeping the `struct_size` the caller declared.
template <typename T>
inline void reset_record(T* out) {
  const std::uint32_t struct_size = out->struct_size;
  *out = T{};
  out->struct_size = struct_size;
}

// Built-in number-format ids end here; custom ids start above it.
constexpr std::uint16_t kLastBuiltinNumFmtId = kFirstCustomNumFmtId - 1U;

// Returns whether `id` is a built-in number-format id in some locale or one
// registered in `styles.num_fmts`; an id past the 16-bit domain is never known.
bool num_fmt_id_known(const formulon::StylesTable& styles, std::uint32_t id);

// The built-in id `code` typed under `profile` selects (`builtin_num_fmt_id_for_entry`), unless a record holds it.
std::optional<std::uint16_t> builtin_num_fmt_id_for_code(const formulon::StylesTable& styles,
                                                         formulon::ExcelProfile profile, std::string_view code);

// A number format code as Excel reads it typed in a workbook's locale, in the two views entry gives it.
struct TypedNumFmtCode {
  // What the code reads back as.
  std::string entered;
  // What the code renders and saves as; differs from `entered` only where a currency sign is the locale currency.
  std::string effective;
};

// `code` as Excel reads a number format typed in the workbook's locale: its double-quote glyphs read as quotes, each
// bare literal it narrows replaced and its currency signs read as the locale currency.
TypedNumFmtCode typed_num_fmt_code(const formulon::Workbook& wb, std::string_view code);

// Whether Excel takes `code`, read as `typed_num_fmt_code` returns it, typed into a cell of `wb`'s profile.
bool entry_accepts_num_fmt(const formulon::Workbook& wb, const std::string& code);

// The id `typed` resolves to without a new record: the built-in id `typed.entered` selects, else the first held
// record whose read-back and effective codes each equal or save alike with `typed`'s. `styles` stands in for the
// workbook's own table (the batch path passes its staged copy).
std::optional<std::uint16_t> find_num_fmt_id(const formulon::Workbook& wb, const formulon::StylesTable& styles,
                                             const TypedNumFmtCode& typed);

// The `fm_workbook_add_number_format` lookup on `typed_num_fmt_code(wb, given)`: `find_num_fmt_id`, else a newly
// appended custom id. `path` is the C path of the code.
fm_status_t add_num_fmt_code(formulon::Workbook& wb, const std::string& given, const std::string& path,
                             std::uint32_t* out_id);

// A code `prepare_num_fmt_code` accepted: the id it resolves to without a new record, else the typed code
// `register_num_fmt_code` appends.
struct PreparedNumFmt {
  std::optional<std::uint16_t> id;
  TypedNumFmtCode code;
};

// Every check `add_num_fmt_code` runs on `given`, in its order, leaving `wb` untouched: for a code with no id, the
// entry check and the custom-table capacity `append_custom_num_fmt` checks.
fm_status_t prepare_num_fmt_code(const formulon::Workbook& wb, const std::string& given, const std::string& path,
                                 PreparedNumFmt* out);

// The id of `prepared`, appending its code when it has none. It fails only as `append_custom_num_fmt` does, which a
// successful prepare rules out while no number format is added in between.
fm_status_t register_num_fmt_code(formulon::Workbook& wb, const PreparedNumFmt& prepared, std::uint32_t* out_id);

// Every check `fm_workbook_add_dxf` runs on `record`, leaving `workbook` untouched: `*out` holds the format with no
// number format id yet, and `*num_fmt` the prepared code when the record names one. `path` is the record's C path;
// `held_dxf_index` is the slot being overwritten, absent for an add.
fm_status_t prepare_dxf(const formulon::Workbook& workbook, const fm_dxf_t* record, const std::string& path,
                        formulon::DifferentialFormat* out, std::optional<PreparedNumFmt>* num_fmt,
                        std::optional<std::uint32_t> held_dxf_index = std::nullopt);

// Registers the code `prepare_dxf` prepared and sets `out`'s number format id and code; nothing when there is none.
fm_status_t register_dxf_num_fmt(formulon::Workbook& workbook, const std::optional<PreparedNumFmt>& num_fmt,
                                 formulon::DifferentialFormat* out);

// Largest number-format id that a record or a referent of `wb` uses, at least `kLastBuiltinNumFmtId`. `styles`
// stands in for the workbook's own table (the batch path passes its staged copy). Referents are cell and
// cell-style xfs, dxfs that set a format, and pivot table and pivot cache fields: one of them may name a custom id
// with no record, which a new format must not take.
std::uint32_t largest_num_fmt_id_in_use(const formulon::Workbook& wb, const formulon::StylesTable& styles);

// Appends `code` to `styles` as a new custom number format whose id is `next_id + 1`, advancing `next_id` to it
// and writing it to `*out_id`; the record keeps `code.entered` only where it differs from `code.effective`. `next_id`
// is `largest_num_fmt_id_in_use` or an id advanced from it. kPreconditionFailed, with `styles`, `next_id` and `*out_id`
// untouched, when the 16-bit id space is exhausted or the table already holds `kMaxCustomNumFmts` custom formats.
fm_status_t append_custom_num_fmt(formulon::StylesTable& styles, const TypedNumFmtCode& code, std::uint32_t& next_id,
                                  std::uint16_t* out_id);

// Converts a pivot `number_format` format code into the numFmtId text the
// pivot model stores. NULL and `""` mean "no number format" and yield `""`;
// anything else resolves as `add_num_fmt_code` does.
fm_status_t pivot_num_fmt_id_text(formulon::Workbook& wb, const char* code, const std::string& path, std::string* out);

// Format code of a pivot model numFmtId text, resolved as
// `fm_workbook_get_num_fmt_string` does; NULL for none or an unregistered id.
// The view is static or styles-owned, valid until the next mutation.
const char* pivot_num_fmt_code(const formulon::Workbook& wb, std::string_view id_text);

// Code of number-format id `id` as a cell's number format reads back, in the
// workbook's profile vocabulary (`formulon::read_back_num_fmt`). Empty optional
// when the id names no format.
std::optional<std::string_view> resolve_num_fmt_code(const formulon::Workbook& wb, std::uint16_t id);

// Validates a conditional-formatting rule record: sqref shape and every
// rectangle in it, plus the `type` / `op` / `time_period` /
// `icon_set` / `data_bar_axis_position` / `fm_cfvo_t::type` / `gte` domains
// the GUID shape of `id` and the UTF-8 of `text`. Checks that need the workbook (the
// `dxf_id` bound) stay with the entry point.
fm_status_t validate(const fm_cf_rule_t& rule, const std::string& path);

// The path of a member of the rule record at `path`. An update checks the merged record with an empty `path`, and
// there the member takes its `fm_cf_rule_patch_t` path.
std::string cf_rule_member(std::string_view path, std::string_view member);

// Validates a data-validation record: range shape and rectangles, the
// `type` / `op` / `error_style` domains, and the UTF-8 of the four messages.
fm_status_t validate(const fm_data_validation_t& v, const std::string& path);

// A font record: `size_pt` finite and non-negative, `name` well-formed UTF-8,
// and `check_font_enums`.
fm_status_t validate(const fm_font_t& font, const std::string& path);

// The flag / underline / vertical-align / family / scheme / colour-kind domains of a font record alone.
fm_status_t check_font_enums(const fm_font_t& font, const std::string& path);

// The fill records whose non-finite gradient numbers (a loaded file's) a write may restate, bit for bit. With
// `whole`, one of them must equal the written fill (an add, which then dedupes onto it); otherwise every one must
// hold the same member (a slot, or the fills of a range). A null or non-gradient entry holds nothing.
struct HeldFills {
  std::vector<const formulon::FillRecord*> records;
  bool whole = false;
};

// A fill record: the pattern and gradient-type domains, the colour kinds it carries, and a gradient's stop array and
// numbers, finite unless `held` holds them. `path` is the record's C path, which every message leads with.
fm_status_t validate(const fm_fill_t& fill, const std::string& path, const HeldFills& held = {});

// A border record: every side's style domain and colour kind, and the diagonal flags.
fm_status_t validate(const fm_border_t& border, const std::string& path);

// An alignment: the `has_*` flags and the domain of each stated value; a value whose `has_*` flag is 0 is not
// checked. A text rotation outside the settable range passes when it is `held_text_rotation` (`is_held_setting`).
fm_status_t validate(const fm_alignment_t& alignment, const std::string& path,
                     std::optional<std::uint32_t> held_text_rotation);

// A protection: the `has_*` flags, and each flag they state.
fm_status_t validate(const fm_cell_protection_t& protection, const std::string& path);

// Validates a pivot data-field spec: UTF-8 strings and the
// `aggregation` / `show_as` domains.
fm_status_t validate(const fm_pivot_data_field_t& spec, const std::string& path);

// Validates a pivot filter spec: UTF-8 strings and the `axis` / `kind` domains. The
// payload-variant and data-field checks need the pivot table and stay
// with the entry point.
fm_status_t validate(const fm_pivot_filter_t& spec, const std::string& path);

// Translates a `Value` into a C-side `fm_value_t`. For text variants the
// payload is appended to `store` and the returned pointer is a stable,
// NUL-terminated `c_str()` into it. Read-path callers pass the per-handle
// `read_scratch`; after argument/model validation, each successful
// scratch-backed producer clears and refreshes that store. A
// validation-rejected call leaves it untouched, so returned pointers remain
// valid until the next successful scratch-backed read, mutation, or handle
// destruction. Intern-path callers pass long-lived storage.
void value_to_fm(const formulon::Value& v, TextStore& store, fm_value_t* out);

// Validates a `(handle, sheet_index)` pair and returns the in-bounds
// status. On failure the diagnostic is already populated; callers should
// just propagate the returned code. `sheet_index` is the `size_t`-typed
// API variant used by most pre-existing entry points.
fm_status_t check_sheet_index(const fm_workbook_t* wb, std::size_t sheet_index);

// Which sheet kinds a call serves. A chartsheet is served where it can answer from its own part
// (an empty list, its chart, its sheetPr and page records); dialog, macro and other sheets are refused.
enum class SheetUse : std::uint8_t {
  kWorksheet,              // needs worksheet content
  kWorksheetOrChartsheet,  // a chartsheet answers too
  kChartsheet              // needs a chartsheet's own part
};

// Refuses a sheet whose kind `use` does not serve with `kInvalidArgument`
// ("sheet_index is a <kind>, but this call needs ..."); the diagnostic is already populated.
// Precondition: `check_sheet_index(wb, sheet_index)` returned 0.
fm_status_t check_sheet_use(const fm_workbook_t* wb, std::size_t sheet_index, SheetUse use);

// `check_sheet_index` followed by `check_sheet_use`.
fm_status_t check_sheet(const fm_workbook_t* wb, std::size_t sheet_index, SheetUse use);

// `kInvalidArgument` ("<param> changes <what> of a sheet that is not a worksheet") for a setter that would
// change what a chartsheet's part stores and has no model to hold it.
fm_status_t refuse_opaque_change(const char* param, const char* what, std::size_t sheet_index);

// Clears the handle's read scratch and returns it. The store is logically
// internal (it never affects observable workbook state), so a const handle
// may refresh it; returned text pointers stay valid until the next read.
TextStore& fresh_read_scratch(const fm_workbook_t* wb);

// Replaces the read scratch with `text` and returns its stable `c_str()`.
const char* publish_scratch(const fm_workbook_t* wb, std::string text);

// Rejects a cell coordinate outside the sheet grid, naming the offending
// row / column in the diagnostic context.
fm_status_t check_cell_coord(std::uint32_t row, std::uint32_t col);

// `check_cell_coord` for a cell held in record members, named by their C paths.
fm_status_t check_record_coord(std::uint32_t row, std::uint32_t col, const std::string& row_path,
                               const std::string& col_path);

// Diagnostic context `row=<row> col=<col>` naming one cell.
std::string cell_context(std::uint32_t row, std::uint32_t col);

// Reads `spec` (NULL = A1, no base) into `*out` after the checks of `fm_workbook_parse_reference`: record size, the
// `r1c1` tristate, the `has_base` flag, and the base cell when `has_base` is 1. `*out` is written only on success.
fm_status_t read_notation(const fm_reference_notation_spec_t* spec, const std::string& path,
                          formulon::eval::FormulaNotation* out);

// Bounds-checks a caller-supplied element index against a collection of
// `size` entries. On failure sets `kIndexOutOfRange` with the message
// `"<field> <index> is out of range (<size> items)"` and an
// `<field>=<index> count=<size>` context, and returns the error status.
fm_status_t check_index(std::size_t index, std::size_t size, const char* field);
fm_status_t check_index(std::size_t index, std::size_t size, const std::string& path, const char* member,
                        MemberNamer namer = member_path);

// Global index (into `Workbook::tables()`) of table `table_index` among the tables of `sheet_index`,
// after checking both indices: SHEET_INDEX_OUT_OF_RANGE, then INDEX_OUT_OF_RANGE.
fm_status_t resolve_sheet_table(const fm_workbook_t* wb, std::size_t sheet_index, std::size_t table_index,
                                std::size_t* out_global);

// Position of global table `global` among the tables of its own sheet.
std::size_t local_table_index(const formulon::Workbook& book, std::size_t global);

// Bounds-checks a caller-supplied limit value (freeze counts, outline level)
// against the exclusive `bound` it must stay below. Unlike `check_index` the
// value names no element of a collection, so a failure sets
// `kInvalidArgument` with the message
// `"<field> <value> is out of range (maximum <bound - 1>)"` and a
// `<field>=<value> max=<bound - 1>` context.
fm_status_t check_limit(std::size_t value, std::size_t bound, const char* field);

// Narrows an ABI `size_t` index for an engine call taking `uint32_t`,
// saturating so the engine's own range check refuses an oversized index
// instead of a truncated one naming another element.
inline std::uint32_t saturate_index(std::size_t index) {
  return index > std::numeric_limits<std::uint32_t>::max() ? std::numeric_limits<std::uint32_t>::max()
                                                           : static_cast<std::uint32_t>(index);
}

// Narrows an engine `uint32_t` to the `int32_t` a bounded C field carries. A value a loaded file holds past
// `INT32_MAX` reads as `INT32_MAX` instead of wrapping negative.
inline std::int32_t saturate_int32(std::uint32_t value) {
  constexpr auto kMax = static_cast<std::uint32_t>(std::numeric_limits<std::int32_t>::max());
  return static_cast<std::int32_t>(value > kMax ? kMax : value);
}

// `check_sheet` followed by `check_cell_coord`.
fm_status_t check_sheet_cell(const fm_workbook_t* wb, std::size_t sheet_index, SheetUse use, std::uint32_t row,
                             std::uint32_t col);

// `check_sheet` followed by `check_sheet_rect`.
fm_status_t check_sheet_area(const fm_workbook_t* wb, std::size_t sheet_index, SheetUse use, const fm_cell_rect_t& rect,
                             const std::string& path);

// `check_index` of `xf_index` against the workbook's cell-XF table. Every
// setter storing a cell, row or column `xf_index` runs it before writing.
fm_status_t check_cell_xf_index(const fm_workbook_t* wb, std::size_t xf_index);

// Rejects hiding or removing sheet `index` when it is the workbook's only
// visible sheet: Excel repairs a file whose sheets are all hidden. Returns
// `kPreconditionFailed` ("workbook needs a visible sheet") or 0.
fm_status_t check_keeps_visible_sheet(const formulon::Workbook& workbook, std::uint32_t index);

}  // namespace parts
}  // namespace c_api
}  // namespace formulon

// Opaque handle definition (translation-unit-public so every part can
// access the workbook + per-handle text store without a getter
// indirection). Kept at the top level so the public C ABI's forward
// declaration `typedef struct fm_workbook fm_workbook_t;` matches by
// name.
//
// Holds a single `Workbook`. The workbook itself owns the text-storage
// deque that backs every `Value::text` view, so the load path no longer
// needs to keep an `OoxmlReadResult` alive beyond the call that
// produced it - the workbook is move-constructed out of the result and
// retains the storage.
struct fm_workbook {
  std::optional<formulon::Workbook> wb;

  // Loss / fallback counters captured while loading this handle's package,
  // for either container format. They stay attached to the handle so callers
  // can inspect what the load cost after `fm_workbook_load` returns
  // successfully. A workbook built in memory leaves every counter zero.
  fm_read_diagnostics_info_t read_diagnostics{};

  // Scratch storage for strings handed back to the caller on the read path.
  // After argument/model validation, each successful text-producing read
  // clears and refreshes this store; the successful CF getter also refreshes
  // it while serializing threshold value strings. Validation-rejected calls
  // leave it untouched. This bounds memory: a long-lived handle that loops
  // over reads no longer accumulates one entry per call. Returned `const
  // char*` values are valid only until the next successful scratch-backed
  // read on the same handle (or any mutation, or handle destruction) — the
  // standard C-ABI scratch contract documented in `formulon_c.h`.
  formulon::c_api::parts::TextStore read_scratch;
  // What the last refresh released from `read_scratch`, kept poisoned in builds with assertions
  // (`release_text`); empty otherwise.
  formulon::c_api::parts::TextStore read_scratch_retired;

  // The picture behind the `bytes` and `alt_text` views `fm_sheet_get_cell_picture` returns; each call that finds
  // a picture replaces it.
  mutable std::optional<formulon::CellPicture> cell_picture_scratch;

  // Per-row running counts for the `cell_count` / `cell_at` iteration pair
  // (`Sheet::cell_enumeration_rows`), so memory follows rows rather than
  // coordinates. Slot zero is the most recently used entry; keeping two
  // entries avoids rebuilding when callers alternate between two sheets. The
  // associated Sheet revision invalidates an entry after any cell, style-run,
  // spill, or structural mutation.
  struct CellEnumerationCache {
    std::size_t sheet_index = std::numeric_limits<std::size_t>::max();
    std::uint64_t revision = std::numeric_limits<std::uint64_t>::max();
    std::vector<formulon::Sheet::EnumerationRow> rows;
  };
  mutable std::array<CellEnumerationCache, 2> cell_enumeration_cache{};

  void clear_cell_enumeration_cache() noexcept { cell_enumeration_cache = {}; }

  // The first spelling of each unknown function or name the workbook has seen,
  // which an entered call or name takes (Excel decides it workbook-wide).
  mutable formulon::eval::EnteredSpellings entered_spellings;

  // Storage behind every borrowed field `fm_sheet_get_cf_rule_at` fills. They are
  // separate from `read_scratch` on purpose: only a successful
  // `fm_sheet_get_cf_rule_at` clears and refreshes them, so neither an unrelated
  // read nor a CF mutation can invalidate a rule the caller is still holding.
  // That is what makes the ABI's only edit path - get, remove, add back -
  // safe to execute as documented. Validation-rejected CF calls leave them
  // untouched.
  //
  // The getter copies the rule out of the model rather than pointing at it:
  // a model-backed view would die with the block the caller is about to
  // remove. Each payload is handed to the arenas as one finished array, whose
  // address does not move as later payloads are adopted, so a rule engaging
  // several visual payloads cannot invalidate the pointers already written
  // for the earlier ones.
  formulon::c_api::BorrowedStringArena cf_text_scratch;
  formulon::c_api::BorrowedArrayArena<fm_cell_rect_t> cf_range_scratch;
  formulon::c_api::BorrowedArrayArena<fm_cfvo_t> cfvo_scratch;
  formulon::c_api::BorrowedArrayArena<fm_color_t> cf_color_scratch;
  formulon::c_api::BorrowedArrayArena<fm_cf_icon_t> cf_icon_scratch;

  // Arrays behind the borrowed `const T*` fields of the typed AutoFilter,
  // threaded-comment, custom table-style and shape getters. They carry
  // `read_scratch`'s lifetime: each producer clears them together with
  // `read_scratch` before refilling.
  formulon::c_api::BorrowedArrayArena<fm_filter_column_t> filter_column_scratch;
  formulon::c_api::BorrowedArrayArena<const char*> filter_value_scratch;
  formulon::c_api::BorrowedArrayArena<fm_date_group_item_t> date_group_scratch;
  formulon::c_api::BorrowedArrayArena<fm_filter_condition_t> filter_condition_scratch;
  formulon::c_api::BorrowedArrayArena<fm_sort_condition_t> sort_condition_scratch;
  formulon::c_api::BorrowedArrayArena<fm_mention_t> mention_scratch;
  formulon::c_api::BorrowedArrayArena<fm_table_style_element_t> table_style_element_scratch;
  formulon::c_api::BorrowedArrayArena<fm_color_transform_t> color_transform_scratch;
  formulon::c_api::BorrowedArrayArena<fm_shape_adjust_t> shape_adjust_scratch;
  // Stops behind the `gradient_stops` view of `fm_workbook_get_fill_at` /
  // `fm_workbook_get_dxf_at`; refreshed by each of those calls.
  formulon::c_api::BorrowedArrayArena<fm_gradient_stop_t> gradient_stop_scratch;
  // Rectangles behind the `const fm_cell_rect_t*` outputs of the print-area,
  // protected-range and table getters (`publish_rects`); each call replaces
  // the previous array.
  formulon::c_api::BorrowedArrayArena<fm_cell_rect_t> rect_scratch;

  // Iterative-solver progress callback as the C caller registered it. The
  // engine's own callback type returns `bool`, which the C ABI does not use
  // in any declaration, so the engine is handed a fixed adapter with this
  // handle as its `user_data`; the adapter reads the pair below and narrows
  // the caller's `int32_t` to the engine's `bool`. Cleared by passing a NULL
  // callback to `fm_workbook_set_iterative_progress`.
  fm_iterative_progress_cb iterative_progress_cb = nullptr;
  void* iterative_progress_user_data = nullptr;

  // Every access but setting the profile first runs a load's pending refresh-on-load, so it sees the
  // refreshed caches an Excel open shows; like a read that calculates, a const access may do it.
  formulon::Workbook& workbook() {
    settle_pivot_refresh_on_load();
    return *wb;
  }
  const formulon::Workbook& workbook() const {
    const_cast<fm_workbook*>(this)->settle_pivot_refresh_on_load();
    return *wb;
  }
  // Access without the deferred pivot refresh, for the profile setter (the refresh runs under the profile
  // set), the host-result posts, the result-listener setter and the pending query.
  formulon::Workbook& workbook_before_refresh_on_load() { return *wb; }
  const formulon::Workbook& workbook_before_refresh_on_load() const { return *wb; }
  void settle_pivot_refresh_on_load();
};

namespace formulon {
namespace c_api {
namespace parts {

// Clears the handle's borrowed-array arena `member` and returns it. Like
// `fresh_read_scratch`, the arena is logically internal, so a const handle
// may refresh it.
template <typename Arena>
Arena& fresh_arena(const fm_workbook_t* wb, Arena fm_workbook_t::*member) {
  Arena& arena = const_cast<fm_workbook_t*>(wb)->*member;
  arena.clear();
  return arena;
}

}  // namespace parts
}  // namespace c_api
}  // namespace formulon

#endif  // FORMULON_C_API_PARTS_COMMON_H_
