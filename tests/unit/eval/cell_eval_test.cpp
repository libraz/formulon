//
// End-to-end tests for the CELL(info_type, [reference]) builtin. CELL
// is a lazy impl (see `eval/cell_lazy.{h,cpp}`) because the optional
// reference and multi-cell-range top-left selection both need raw AST
// access. The tests cover:
//
//   * Reference-dependent keys (address, col, row, contents, type) for
//     various AST shapes (single Ref, RangeOp, omitted reference using
//     the formula cell anchor).
//   * MVP fixed-stub keys (filename, format, color, parentheses,
//     prefix, width) - these will become live once the style subsystem
//     lands.
//   * `protect` - live: reads the referenced cell's xf `locked` flag.
//   * Case-insensitivity of the info_type key.
//   * Error-propagation rules: error info_type, error reference,
//     unknown info_type, arity violations.

#include <cstdint>
#include <string>
#include <string_view>
#include <utility>

#include "eval/eval_context.h"
#include "eval/eval_profile_scope.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/text_format/number_format.h"
#include "eval/tree_walker.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet.h"
#include "styles.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

// Parses `src` and evaluates it through the default function registry
// against a bound workbook + current sheet, with the formula cell
// anchored at `(row, col)`. Many CELL tests need the anchor so the
// 1-arg form (`=CELL("address")`) has a meaningful answer.
Value EvalSourceAt(std::string_view src, const Workbook& wb, const Sheet& current, std::uint32_t row,
                   std::uint32_t col) {
  static thread_local Arena parse_arena;
  static thread_local Arena eval_arena;
  parse_arena.reset();
  eval_arena.reset();
  parser::Parser p(src, parse_arena);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << "parse failed for: " << src;
  if (root == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  EvalState state;
  const EvalContext ctx = EvalContext(wb, current, state).with_formula_cell(row, col);
  return evaluate(*root, eval_arena, default_registry(), ctx);
}

// Convenience overload anchored at A1 (0, 0) for tests that don't care
// about the anchor location.
Value EvalSourceIn(std::string_view src, const Workbook& wb, const Sheet& current) {
  return EvalSourceAt(src, wb, current, 0U, 0U);
}

// Convenience overload with no bound workbook. Used to confirm that the
// 1-arg form surfaces #REF! when no formula cell is anchored.
Value EvalSourceNoCtx(std::string_view src) {
  static thread_local Arena parse_arena;
  static thread_local Arena eval_arena;
  parse_arena.reset();
  eval_arena.reset();
  parser::Parser p(src, parse_arena);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << "parse failed for: " << src;
  if (root == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  return evaluate(*root, eval_arena);
}

// ---------------------------------------------------------------------------
// row / col / address - reference-dependent keys
// ---------------------------------------------------------------------------

TEST(BuiltinsCellRow, RefAtA5IsFive) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=CELL(\"row\", A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 5.0);
}

TEST(BuiltinsCellCol, RefAtC5IsThree) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=CELL(\"col\", C5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsCellAddress, SingleRefIsAbsoluteA1) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=CELL(\"address\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(std::string(v.as_text()), "$A$1");
}

TEST(BuiltinsCellAddress, RangeUsesTopLeft) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=CELL(\"address\", B5:D7)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(std::string(v.as_text()), "$B$5");
}

// An intersection is the reference it denotes: its top-left cell answers every key.
TEST(BuiltinsCellAddress, IntersectionIsItsTopLeftCell) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(1, 1, Value::number(2.0));
  const Value address = EvalSourceIn("=CELL(\"address\",A1:C3 B2:D4)", wb, wb.sheet(0));
  ASSERT_TRUE(address.is_text()) << address.debug_to_string();
  EXPECT_EQ(std::string(address.as_text()), "$B$2");
  const Value row = EvalSourceIn("=CELL(\"row\",A1:C3 B2:D4)", wb, wb.sheet(0));
  ASSERT_TRUE(row.is_number()) << row.debug_to_string();
  EXPECT_EQ(row.as_number(), 2.0);
  const Value contents = EvalSourceIn("=CELL(\"contents\",A1:C3 B2:D4)", wb, wb.sheet(0));
  ASSERT_TRUE(contents.is_number()) << contents.debug_to_string();
  EXPECT_EQ(contents.as_number(), 2.0);
}

// The sheet qualifier follows the cross-workbook rule: R1C1-, cell- and
// bool-shaped names stay bare, and U+3000 quotes only in double-byte locales.
TEST(BuiltinsCellAddress, OtherSheetQuotedByCrossWorkbookRule) {
  struct Row {
    const char* sheet;
    const char* formula;
    const char* ja;
    const char* en;
  };
  constexpr Row kRows[] = {
      {"R1", "=CELL(\"address\",R1!A1)", "R1!$A$1", "R1!$A$1"},  // sheet_name_quoting.cell_address_sheet_r1
      {"TRUE", "=CELL(\"address\",'TRUE'!A1)", "TRUE!$A$1", "TRUE!$A$1"},
      {"XFD1", "=CELL(\"address\",'XFD1'!A1)", "XFD1!$A$1", "XFD1!$A$1"},
      {"1abc", "=CELL(\"address\",'1abc'!A1)", "'1abc'!$A$1", "'1abc'!$A$1"},
      {"it's", "=CELL(\"address\",'it''s'!A1)", "'it''s'!$A$1", "'it''s'!$A$1"},
      {"My Sheet", "=CELL(\"address\",'My Sheet'!A1)", "'My Sheet'!$A$1", "'My Sheet'!$A$1"},
      {"\xE5\x85\xA8\xE8\xA7\x92\xE3\x80\x80\xE7\xA9\xBA\xE7\x99\xBD",  // 全角　空白
       "=CELL(\"address\",'\xE5\x85\xA8\xE8\xA7\x92\xE3\x80\x80\xE7\xA9\xBA\xE7\x99\xBD'!A1)",
       "'\xE5\x85\xA8\xE8\xA7\x92\xE3\x80\x80\xE7\xA9\xBA\xE7\x99\xBD'!$A$1",
       "\xE5\x85\xA8\xE8\xA7\x92\xE3\x80\x80\xE7\xA9\xBA\xE7\x99\xBD!$A$1"},
  };
  for (const Row& row : kRows) {
    for (const bool ja : {true, false}) {
      const ExcelProfile profile = ja ? mac_365_ja_jp_profile() : mac_365_en_us_profile();
      Workbook wb = Workbook::create_for_profile(profile);
      wb.add_sheet(row.sheet);
      const eval::ScopedEvalProfile scope(profile);
      const Value v = EvalSourceIn(row.formula, wb, wb.sheet(0));
      ASSERT_TRUE(v.is_text()) << row.sheet;
      EXPECT_EQ(std::string(v.as_text()), ja ? row.ja : row.en) << row.sheet;
    }
  }
}

TEST(BuiltinsCellAddress, OmittedReferenceUsesFormulaCell) {
  // Formula cell at B7 (row=6, col=1 in 0-based) -> $B$7.
  Workbook wb = Workbook::create();
  const Value v = EvalSourceAt("=CELL(\"address\")", wb, wb.sheet(0), 6U, 1U);
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(std::string(v.as_text()), "$B$7");
}

// ---------------------------------------------------------------------------
// contents - reference-dependent
// ---------------------------------------------------------------------------

TEST(BuiltinsCellContents, NumberCell) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(42.0));
  const Value v = EvalSourceIn("=CELL(\"contents\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 42.0);
}

TEST(BuiltinsCellContents, BlankCellIsBlankShownAsZero) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=CELL(\"contents\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 0.0);
  const Value isblank = EvalSourceIn("=ISBLANK(CELL(\"contents\", A1))", wb, wb.sheet(0));
  ASSERT_TRUE(isblank.is_boolean());
  EXPECT_TRUE(isblank.as_boolean());
  const Value len = EvalSourceIn("=LEN(CELL(\"contents\", A1))", wb, wb.sheet(0));
  ASSERT_TRUE(len.is_number());
  EXPECT_EQ(len.as_number(), 0.0);
  const Value text = EvalSourceIn("=CELL(\"contents\", A1:A2)&\"\"", wb, wb.sheet(0));
  ASSERT_TRUE(text.is_text());
  EXPECT_EQ(std::string(text.as_text()), "");
}

TEST(BuiltinsCellContents, BlankElementOfAGridIsBlank) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(2, 0, Value::number(3.0));
  const Value len = EvalSourceIn("=SUMPRODUCT(LEN(CELL(\"contents\",OFFSET(A1:A3,{0;1;2},0))))", wb, wb.sheet(0));
  ASSERT_TRUE(len.is_number());
  EXPECT_EQ(len.as_number(), 2.0);
  const Value blanks =
      EvalSourceIn("=SUMPRODUCT(--ISBLANK(CELL(\"contents\",OFFSET(A1:A3,{0;1;2},0))))", wb, wb.sheet(0));
  ASSERT_TRUE(blanks.is_number()) << blanks.debug_to_string();
  EXPECT_EQ(blanks.as_number(), 1.0);
}

TEST(BuiltinsCellContents, TextCell) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("hello"));
  const Value v = EvalSourceIn("=CELL(\"contents\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(std::string(v.as_text()), "hello");
}

// ---------------------------------------------------------------------------
// type - reference-dependent: "b" / "l" / "v"
// ---------------------------------------------------------------------------

TEST(BuiltinsCellType, NumberCellIsV) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(42.0));
  const Value v = EvalSourceIn("=CELL(\"type\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(std::string(v.as_text()), "v");
}

TEST(BuiltinsCellType, TextCellIsL) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("x"));
  const Value v = EvalSourceIn("=CELL(\"type\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(std::string(v.as_text()), "l");
}

TEST(BuiltinsCellType, BlankCellIsB) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=CELL(\"type\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(std::string(v.as_text()), "b");
}

TEST(BuiltinsCellType, EmptyStringIsL) {
  // A zero-length string is text, so it reports "l" and not the "b" that
  // only a genuinely blank cell earns. Excel gives the same answer
  // whether the string was entered as a constant or produced by `=""`.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text(""));
  const Value v = EvalSourceIn("=CELL(\"type\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(std::string(v.as_text()), "l");
}

// ---------------------------------------------------------------------------
// MVP fixed-stub keys: filename / format / color / parentheses / prefix /
// width. (`protect` is live below, driven by the xf locked flag.)
// ---------------------------------------------------------------------------

TEST(BuiltinsCellFilename, AlwaysEmpty) {
  // Mac surfaces blank for an unsaved workbook, but Formulon returns
  // empty text so the top-level blank-as-zero rule does not collapse
  // the result to 0.
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=CELL(\"filename\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(std::string(v.as_text()), "");
}

TEST(BuiltinsCellFormat, GeneralReturnsG) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=CELL(\"format\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(std::string(v.as_text()), "G");
}

TEST(BuiltinsCellFormat, BuiltinNumberFormatCodes) {
  Workbook wb = Workbook::create();
  StylesTable styles;
  styles.cell_xfs.push_back(CellXf{});
  CellXf percent{};
  percent.num_fmt_id = 10U;
  styles.cell_xfs.push_back(percent);
  CellXf date{};
  date.num_fmt_id = 15U;
  styles.cell_xfs.push_back(date);
  wb.set_styles(std::move(styles));
  wb.sheet(0).set_cell_xf_index(0U, 0U, 1U);
  wb.sheet(0).set_cell_xf_index(1U, 0U, 2U);
  EXPECT_EQ(EvalSourceIn("=CELL(\"format\", A1)", wb, wb.sheet(0)).as_text(), "P2");
  EXPECT_EQ(EvalSourceIn("=CELL(\"format\", A2)", wb, wb.sheet(0)).as_text(), "D1");
}

TEST(BuiltinsCellStyle, InheritedColumnStyleCoversSpillPhantomAndBlank) {
  Workbook wb = Workbook::create();
  StylesTable styles;
  styles.cell_xfs.push_back(CellXf{});  // xf 0: explicit cell override/default.
  CellXf column_style{};
  column_style.num_fmt_id = 10U;  // 0.00%
  column_style.has_protection = true;
  column_style.locked = false;
  styles.cell_xfs.push_back(column_style);  // xf 1: column B style.
  wb.set_styles(std::move(styles));

  ColumnLayout column_b{};
  column_b.first = 1U;
  column_b.last = 1U;
  column_b.has_style = true;
  column_b.style_xf = 1U;
  wb.sheet(0).mutable_layout().columns.push_back(column_b);

  // B1 is a materialised spill phantom, while B2 remains a genuinely blank
  // cell. Both coordinates still inherit the column's effective style.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(1,2)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=B1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  ASSERT_NE(wb.sheet(0).spill_region_at_anchor(0U, 0U), nullptr);

  const Value spill_ref = wb.sheet(0).cell_at(0U, 2U)->cached_value;
  ASSERT_TRUE(spill_ref.is_number());
  EXPECT_EQ(spill_ref.as_number(), 2.0);

  EXPECT_EQ(EvalSourceIn("=CELL(\"format\", B1)", wb, wb.sheet(0)).as_text(), "P2");
  EXPECT_EQ(EvalSourceIn("=CELL(\"protect\", B1)", wb, wb.sheet(0)).as_number(), 0.0);
  EXPECT_EQ(EvalSourceIn("=CELL(\"format\", B2)", wb, wb.sheet(0)).as_text(), "P2");
  EXPECT_EQ(EvalSourceIn("=CELL(\"protect\", B2)", wb, wb.sheet(0)).as_number(), 0.0);

  // A coordinate-level xf, including an explicit xf 0, takes precedence
  // over the column style even when the coordinate is a spill phantom.
  wb.sheet(0).set_cell_xf_index(0U, 1U, 0U);
  EXPECT_EQ(EvalSourceIn("=CELL(\"format\", B1)", wb, wb.sheet(0)).as_text(), "G");
  EXPECT_EQ(EvalSourceIn("=CELL(\"protect\", B1)", wb, wb.sheet(0)).as_number(), 1.0);
}

TEST(BuiltinsCellColor, DefaultFormatReturnsZero) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=CELL(\"color\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsCellColor, NegativeColorDirectiveReturnsOne) {
  Workbook wb = Workbook::create();
  StylesTable styles;
  styles.cell_xfs.push_back(CellXf{});
  styles.num_fmt_strings.push_back("0;[Red]0");
  styles.num_fmts.push_back(NumFmtRecord{164U, 0U});
  CellXf colored{};
  colored.num_fmt_id = 164U;
  styles.cell_xfs.push_back(colored);
  wb.set_styles(std::move(styles));
  wb.sheet(0).set_cell_xf_index(0U, 0U, 1U);
  EXPECT_EQ(EvalSourceIn("=CELL(\"color\", A1)", wb, wb.sheet(0)).as_number(), 1.0);
}

TEST(BuiltinsCellColor, PositiveOnlyColorDirectiveReturnsZero) {
  Workbook wb = Workbook::create();
  StylesTable styles;
  styles.cell_xfs.push_back(CellXf{});
  styles.num_fmt_strings.push_back("[Red]0;0");
  styles.num_fmts.push_back(NumFmtRecord{164U, 0U});
  CellXf colored{};
  colored.num_fmt_id = 164U;
  styles.cell_xfs.push_back(colored);
  wb.set_styles(std::move(styles));
  wb.sheet(0).set_cell_xf_index(0U, 0U, 1U);
  EXPECT_EQ(EvalSourceIn("=CELL(\"color\", A1)", wb, wb.sheet(0)).as_number(), 0.0);
}

TEST(BuiltinsCellParentheses, AGeneralCellIsZero) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=CELL(\"parentheses\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsCellPrefix, AlwaysEmpty) {
  // Mac surfaces blank for a cell with no alignment prefix, but Formulon
  // returns empty text so the top-level blank-as-zero rule does not
  // collapse the result to 0.
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=CELL(\"prefix\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(std::string(v.as_text()), "");
}

TEST(BuiltinsCellPrefix, QuotePrefixReturnsApostrophe) {
  Workbook wb = Workbook::create();
  StylesTable styles;
  styles.cell_xfs.push_back(CellXf{});
  CellXf quote_prefixed{};
  quote_prefixed.quote_prefix = true;
  styles.cell_xfs.push_back(quote_prefixed);
  wb.set_styles(std::move(styles));
  wb.sheet(0).set_cell_xf_index(0U, 0U, 1U);
  const Value v = EvalSourceIn("=CELL(\"prefix\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "'");
}

TEST(BuiltinsCellPrefix, AlignmentPrefixesAreReported) {
  Workbook wb = Workbook::create();
  StylesTable styles;
  styles.cell_xfs.push_back(CellXf{});
  for (uint8_t alignment : {uint8_t{1}, uint8_t{2}, uint8_t{3}}) {
    CellXf xf{};
    xf.horizontal_align = alignment;
    styles.cell_xfs.push_back(xf);
  }
  wb.set_styles(std::move(styles));
  wb.sheet(0).set_cell_xf_index(0U, 0U, 1U);
  wb.sheet(0).set_cell_xf_index(1U, 0U, 2U);
  wb.sheet(0).set_cell_xf_index(2U, 0U, 3U);
  EXPECT_EQ(EvalSourceIn("=CELL(\"prefix\", A1)", wb, wb.sheet(0)).as_text(), "\\");
  EXPECT_EQ(EvalSourceIn("=CELL(\"prefix\", A2)", wb, wb.sheet(0)).as_text(), "^");
  EXPECT_EQ(EvalSourceIn("=CELL(\"prefix\", A3)", wb, wb.sheet(0)).as_text(), "\"");
}

TEST(BuiltinsCellProtect, DefaultCellIsLocked) {
  // A default cell (xf 0, no <protection>) is locked -> 1.
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=CELL(\"protect\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(BuiltinsCellProtect, UnlockedCellReturnsZero) {
  // A cell whose xf carries `<protection locked="0"/>` -> 0.
  Workbook wb = Workbook::create();
  StylesTable styles;
  styles.cell_xfs.push_back(CellXf{});  // xf 0: default (locked).
  CellXf unlocked{};
  unlocked.has_protection = true;
  unlocked.locked = false;
  styles.cell_xfs.push_back(unlocked);  // xf 1: unlocked.
  wb.set_styles(std::move(styles));
  wb.sheet(0).set_cell_value(0, 0, Value::number(5.0));
  wb.sheet(0).set_cell_xf_index(0, 0, 1U);  // A1 -> unlocked xf.
  const Value v = EvalSourceIn("=CELL(\"protect\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsCellProtect, ProtectionElementAbsentIsLocked) {
  // An xf whose `<protection>` element is absent defaults to locked -> 1,
  // even when the cell references that xf explicitly.
  Workbook wb = Workbook::create();
  StylesTable styles;
  styles.cell_xfs.push_back(CellXf{});  // xf 0.
  CellXf no_protection{};               // has_protection=false, locked=true.
  styles.cell_xfs.push_back(no_protection);
  wb.set_styles(std::move(styles));
  wb.sheet(0).set_cell_value(0, 0, Value::number(5.0));
  wb.sheet(0).set_cell_xf_index(0, 0, 1U);
  const Value v = EvalSourceIn("=CELL(\"protect\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(BuiltinsCellProtect, AbsentProtectionElementDefaultsLocked) {
  // The protection child is authoritative only when present. An in-memory
  // false `locked` value without that child still has the OOXML default 1.
  Workbook wb = Workbook::create();
  StylesTable styles;
  styles.cell_xfs.push_back(CellXf{});  // xf 0.
  CellXf no_protection{};
  no_protection.locked = false;
  styles.cell_xfs.push_back(no_protection);
  wb.set_styles(std::move(styles));
  wb.sheet(0).set_cell_value(0U, 0U, Value::number(5.0));
  wb.sheet(0).set_cell_xf_index(0U, 0U, 1U);
  const Value v = EvalSourceIn("=CELL(\"protect\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(BuiltinsCellProtect, AbsentCellIsLocked) {
  // A never-populated cell uses xf 0 -> locked -> 1.
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=CELL(\"protect\", Z9)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(BuiltinsCellWidth, OneByTwoArrayDefaultEightTrue) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=CELL(\"width\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_array());
  const ArrayValue* arr = v.as_array();
  ASSERT_NE(arr, nullptr);
  EXPECT_EQ(arr->rows, 1U);
  EXPECT_EQ(arr->cols, 2U);
  ASSERT_TRUE(arr->cells[0].is_number());
  EXPECT_EQ(arr->cells[0].as_number(), 8.0);
  ASSERT_TRUE(arr->cells[1].is_boolean());
  EXPECT_TRUE(arr->cells[1].as_boolean());
}

TEST(BuiltinsCellWidth, ExplicitColumnLayoutIsReported) {
  Workbook wb = Workbook::create();
  wb.sheet(0).mutable_layout().columns.push_back(ColumnLayout{0U, 0U, 12.5, false, 0U});
  const Value v = EvalSourceIn("=CELL(\"width\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_array());
  // Stored 12.5 snaps to 87 px and shows as 11.71.
  EXPECT_EQ(v.as_array()->cells[0].as_number(), 12.0);
  EXPECT_FALSE(v.as_array()->cells[1].as_boolean());
}

TEST(BuiltinsCellWidth, RoundsDisplayedWidthHalfUp) {
  // Stored Calibri 11 widths and the whole number Excel reports for each.
  struct Case {
    double stored;
    double expected;
  };
  const Case cases[] = {
      {9.140625, 8.0},      // shown as 8.43
      {2.28515625, 2.0},    // shown as 1.57
      {10.140625, 9.0},     // shown as 9.43
      {0.85546875, 1.0},    // shown as 0.5
      {255.7109375, 255.0}  // the widest column
  };
  for (const Case& c : cases) {
    Workbook wb = Workbook::create();
    wb.sheet(0).mutable_layout().columns.push_back(ColumnLayout{0U, 0U, c.stored, false, 0U});
    const Value v = EvalSourceIn("=CELL(\"width\", A1)", wb, wb.sheet(0));
    ASSERT_TRUE(v.is_array());
    EXPECT_EQ(v.as_array()->cells[0].as_number(), c.expected) << c.stored;
  }
}

TEST(BuiltinsCellWidth, DefaultFollowsBaseColumnWidth) {
  Workbook wb = Workbook::create();
  wb.sheet(0).mutable_format_defaults().base_col_width = 10.0;
  // Base 10 rounds up to 80 px, shown as 10.71.
  const Value v = EvalSourceIn("=CELL(\"width\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array()->cells[0].as_number(), 11.0);
  EXPECT_TRUE(v.as_array()->cells[1].as_boolean());
}

// Mac lays columns out in whole points: Calibri 11 has MDW 6 and padding 5, and a
// sheet with no <sheetFormatPr> derives its default from base 10 (65 pt, shown as 10).
TEST(BuiltinsCellWidth, MacDefaultComesFromBaseTenInWholePoints) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_en_us_profile());
  const Value v = EvalSourceIn("=CELL(\"width\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array()->cells[0].as_number(), 10.0);
  EXPECT_TRUE(v.as_array()->cells[1].as_boolean());
}

TEST(BuiltinsCellWidth, MacExplicitColumnSnapsToWholePoints) {
  Workbook wb = Workbook::create();
  wb.sheet(0).mutable_layout().columns.push_back(ColumnLayout{0U, 0U, 10.0, false, 0U});
  // Stored 10 is 60 pt, shown as (60 - 5) / 6 = 9.17.
  wb.set_excel_profile(mac_365_en_us_profile());
  const Value mac = EvalSourceIn("=CELL(\"width\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(mac.is_array());
  EXPECT_EQ(mac.as_array()->cells[0].as_number(), 9.0);
  EXPECT_FALSE(mac.as_array()->cells[1].as_boolean());
  // Windows snaps the same stored width to 70 px, shown as 9.29.
  wb.set_excel_profile(win_365_en_us_profile());
  const Value win = EvalSourceIn("=CELL(\"width\", A1)", wb, wb.sheet(0));
  EXPECT_EQ(win.as_array()->cells[0].as_number(), 9.0);
}

TEST(BuiltinsCellWidth, ExplicitZeroAndStyleOnlyColumnLayoutsRemainDistinct) {
  Workbook wb = Workbook::create();
  ColumnLayout explicit_zero;
  explicit_zero.first = 0U;
  explicit_zero.last = 0U;
  explicit_zero.has_width = true;
  explicit_zero.width = 0.0;
  wb.sheet(0).mutable_layout().columns.push_back(explicit_zero);
  ColumnLayout style_only;
  style_only.first = 1U;
  style_only.last = 1U;
  style_only.has_style = true;
  style_only.style_xf = 0U;
  wb.sheet(0).mutable_layout().columns.push_back(style_only);

  const Value zero = EvalSourceIn("=CELL(\"width\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(zero.is_array());
  EXPECT_EQ(zero.as_array()->cells[0].as_number(), 0.0);
  EXPECT_FALSE(zero.as_array()->cells[1].as_boolean());

  const Value style = EvalSourceIn("=CELL(\"width\", B1)", wb, wb.sheet(0));
  ASSERT_TRUE(style.is_array());
  EXPECT_EQ(style.as_array()->cells[0].as_number(), 8.0);
  EXPECT_TRUE(style.as_array()->cells[1].as_boolean());
}

// ---------------------------------------------------------------------------
// Case insensitivity of info_type
// ---------------------------------------------------------------------------

TEST(BuiltinsCellCase, UppercaseRowKey) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=CELL(\"ROW\", A5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 5.0);
}

TEST(BuiltinsCellCase, MixedCaseAddressKey) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=CELL(\"Address\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(std::string(v.as_text()), "$A$1");
}

// ---------------------------------------------------------------------------
// Error / arity rules
// ---------------------------------------------------------------------------

TEST(BuiltinsCellError, UnknownKeyIsValue) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=CELL(\"foo\", A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsCellError, ErrorInfoTypePropagates) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=CELL(#N/A, A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsCellError, ErrorReferencePropagates) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=CELL(\"row\", #REF!)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(BuiltinsCellError, ZeroArityIsValue) {
  const Value v = EvalSourceNoCtx("=CELL()");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsCellError, ThreeArityIsValue) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=CELL(\"row\", A1, B1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsCellError, OmittedRefWithoutAnchorIsRef) {
  // Without a formula cell anchor (CLI ad-hoc eval) the 1-arg form has
  // no meaningful row/col to report; surface #REF!.
  const Value v = EvalSourceNoCtx("=CELL(\"row\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(BuiltinsCellFormat, CustomCodesFollowTheirFirstSection) {
  struct Case {
    const char* code;
    const char* format;
    double parentheses;
  };
  const Case cases[] = {
      {"0.000", "F3", 0.0},
      {"#,##0.0", ",1", 0.0},
      {"0.0%", "P1", 0.0},
      {"0.0E+00", "S1", 0.0},
      {"[$\xE2\x82\xAC-407]#,##0.00", ",2", 0.0},
      {"\"\xC2\xA5\"#,##0.00", "C2", 0.0},
      {"\"\xC2\xA5\"#,##0", ",0", 0.0},
      {"\"\xC2\xA5\"#,##0.0", ",1", 0.0},
      {"0.00_);\\(0.00\\)", "F2", 0.0},
      {"0.00;[Red]\\-0.00", "F2-", 0.0},
      {"\\(#,##0\\)", ",0()", 1.0},
      {"#,##0;[Red]-#,##0", ",0-", 0.0},
      {"(0.0)", "F1()", 1.0},
      {"0;(0)", "F0", 0.0},
      {"d-mmm-yyyy", "D1", 0.0},
      {"d mmm", "D3", 0.0},
      {"mmm yyyy", "D2", 0.0},
      {"yyyy/mm/dd", "D1", 0.0},
      {"ggge\\.m\\.d", "D4", 0.0},
      {"ggge\"\xE5\xB9\xB4\"m\"\xE6\x9C\x88\"d\"\xE6\x97\xA5\"", "D4", 0.0},
      {"[$-411]yyyy/m/d", "D1", 0.0},
      {"[$-411]h:mm", "G", 0.0},
      {"AM/PM\\ h:mm", "D7", 0.0},
      {"m/d/yyyy\\ h:mm", "D1", 0.0},
      {"mm/dd", "D3", 0.0},
      {"hh:mm:ss AM/PM", "D6", 0.0},
      {"hh:mm AM/PM", "D7", 0.0},
      {"h:mm\\ A/P", "D7", 0.0},
      {"h:mm:ss\\ A/P", "D6", 0.0},
      {"\xE4\xB8\x8A\xE5\x8D\x88/\xE4\xB8\x8B\xE5\x8D\x88h:mm", "D9", 0.0},
      {"[$-411]AM/PM\\ h:mm", "G", 0.0},
      {"[h]:mm", "G", 0.0},
      {"mm:ss", "G", 0.0},
      {"hh:mm:ss", "D8", 0.0},
      {"hh:mm", "D9", 0.0},
      {"# ?/8", "G", 0.0},
      {"@", "G", 0.0},
      {"\"x\"", "G", 0.0},
  };
  for (const Case& c : cases) {
    Workbook wb = Workbook::create();
    wb.set_excel_profile({ExcelHost::kMac365, ExcelLocale::kJaJP});
    StylesTable styles;
    styles.cell_xfs.push_back(CellXf{});
    styles.num_fmt_strings.push_back(c.code);
    styles.num_fmts.push_back(NumFmtRecord{164U, 0U});
    CellXf custom{};
    custom.num_fmt_id = 164U;
    styles.cell_xfs.push_back(custom);
    wb.set_styles(std::move(styles));
    wb.sheet(0).set_cell_xf_index(0U, 0U, 1U);
    EXPECT_EQ(EvalSourceIn("=CELL(\"format\", A1)", wb, wb.sheet(0)).as_text(), c.format) << c.code;
    EXPECT_EQ(EvalSourceIn("=CELL(\"parentheses\", A1)", wb, wb.sheet(0)).as_number(), c.parentheses) << c.code;
  }
}

TEST(BuiltinsCellFormat, DatesOutsideJapaneseAreNumberedByTheOrderOfTheirParts) {
  constexpr std::pair<const char*, const char*> kCases[] = {
      {"d\\-mmm\\-yy", "D1"}, {"d\\-mmm", "D2"},         {"mmm\\-yy", "D3"},
      {"m/d/yyyy", "D4"},     {"m/d/yyyy\\ h:mm", "D4"}, {"mmmm\\ d\\,\\ yyyy", "D4"},
      {"m/d", "D5"},          {"yyyy/m/d", ""},          {"mmmm", ""}};
  for (const ExcelLocale locale : {ExcelLocale::kEnUS, ExcelLocale::kDeDE}) {
    const ScopedEvalProfile scope({ExcelHost::kMac365, locale});
    for (const auto& [format, code] : kCases) {
      EXPECT_EQ(text_format::cell_format_code(format, text_format::FormatDialect::kStored), code) << format;
    }
  }
}

TEST(BuiltinsCellFormat, DateBuiltinsAreNumberedByThePartsTheyShowInJapanese) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile({ExcelHost::kMac365, ExcelLocale::kJaJP});
  StylesTable styles;
  styles.cell_xfs.push_back(CellXf{});
  for (const std::uint16_t id : {std::uint16_t{15}, std::uint16_t{16}, std::uint16_t{17}}) {
    CellXf xf{};
    xf.num_fmt_id = id;
    styles.cell_xfs.push_back(xf);
  }
  wb.set_styles(std::move(styles));
  for (std::uint32_t r = 0; r < 3; ++r) {
    wb.sheet(0).set_cell_xf_index(r, 0U, r + 1U);
  }
  EXPECT_EQ(EvalSourceIn("=CELL(\"format\", A1)", wb, wb.sheet(0)).as_text(), "D1");
  EXPECT_EQ(EvalSourceIn("=CELL(\"format\", A2)", wb, wb.sheet(0)).as_text(), "D3");
  EXPECT_EQ(EvalSourceIn("=CELL(\"format\", A3)", wb, wb.sheet(0)).as_text(), "D2");
}

TEST(BuiltinsCellFormat, BuiltinIdsKeepTheirCodeInEveryLocale) {
  struct Case {
    std::uint16_t id;
    const char* code;
    const char* japanese;
  };
  constexpr Case kCases[] = {{1U, "F0", "F0"},  {2U, "F2", "F2"},    {3U, ",0", ",0"},  {4U, ",2", ",2"},
                             {5U, "C0", "C0"},  {6U, "C0-", "C0-"},  {7U, "C2", "C2"},  {8U, "C2-", "C2-"},
                             {9U, "P0", "P0"},  {10U, "P2", "P2"},   {11U, "S2", "S2"}, {14U, "D4", "D1"},
                             {15U, "D1", "D1"}, {16U, "D2", "D3"},   {17U, "D3", "D2"}, {18U, "D7", "D7"},
                             {19U, "D6", "D6"}, {20U, "D9", "D9"},   {21U, "D8", "D8"}, {22U, "D4", "D1"},
                             {37U, ",0", ",0"}, {38U, ",0-", ",0-"}, {39U, ",2", ",2"}, {40U, ",2-", ",2-"}};
  constexpr int kLocales = 14;
  for (int locale = 0; locale < kLocales; ++locale) {
    for (const ExcelHost host : {ExcelHost::kMac365, ExcelHost::kWin365}) {
      const ExcelProfile profile{host, static_cast<ExcelLocale>(locale)};
      Workbook wb = Workbook::create();
      wb.set_excel_profile(profile);
      StylesTable styles;
      styles.cell_xfs.push_back(CellXf{});
      for (const Case& c : kCases) {
        CellXf xf{};
        xf.num_fmt_id = c.id;
        styles.cell_xfs.push_back(xf);
      }
      wb.set_styles(std::move(styles));
      std::uint32_t xf_index = 0;
      for (const Case& c : kCases) {
        wb.sheet(0).set_cell_xf_index(0U, 0U, ++xf_index);
        EXPECT_EQ(EvalSourceIn("=CELL(\"format\", A1)", wb, wb.sheet(0)).as_text(),
                  profile.locale == ExcelLocale::kJaJP ? c.japanese : c.code)
            << "locale " << locale << " id " << c.id;
      }
    }
  }
}

TEST(BuiltinsCellFormat, AWholeColumnOfAMissingSheetIsRef) {
  Workbook wb = Workbook::create();
  for (const char* src :
       {"=CELL(\"col\",NoSheet!A:A)", "=CELL(\"address\",NoSheet!2:3)", "=CELL(\"col\",NoSheet!A1)"}) {
    const Value v = EvalSourceIn(src, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), ErrorCode::Ref) << src;
  }
  EXPECT_EQ(EvalSourceIn("=CELL(\"col\",B:C)", wb, wb.sheet(0)), Value::number(2.0));
}

TEST(BuiltinsCellFormat, ParenthesesOfAFailingReferenceIsItsError) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=CELL(\"parentheses\", OFFSET(A1,-1,0))", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(BuiltinsCellFormat, ColouredNegativeBuiltinsEndInAMinus) {
  Workbook wb = Workbook::create();
  StylesTable styles;
  for (const std::uint16_t id : {std::uint16_t{0}, std::uint16_t{38}, std::uint16_t{40}}) {
    CellXf xf{};
    xf.num_fmt_id = id;
    styles.cell_xfs.push_back(xf);
  }
  wb.set_styles(std::move(styles));
  wb.sheet(0).set_cell_xf_index(0U, 0U, 1U);
  wb.sheet(0).set_cell_xf_index(1U, 0U, 2U);
  EXPECT_EQ(EvalSourceIn("=CELL(\"format\", A1)", wb, wb.sheet(0)).as_text(), ",0-");
  EXPECT_EQ(EvalSourceIn("=CELL(\"format\", A2)", wb, wb.sheet(0)).as_text(), ",2-");
}

}  // namespace
}  // namespace eval
}  // namespace formulon
