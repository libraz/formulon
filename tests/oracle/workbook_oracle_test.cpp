//
// Parameterized gtest skeleton for the workbook oracle track.
//
// The workbook oracle covers workbook-level features that are NOT formula
// results -- pivot tables and print areas. Each parameter is a
// (suite, case_id) pair loaded via `load_workbook_oracle_cases` from
// `tests/oracle/targets/win-365-ja_JP/golden_wb/*.golden.json`. The build wires the directory
// through the compile-time define `FORMULON_WORKBOOK_ORACLE_GOLDEN_DIR`.
// When the directory is empty (the expected state before the workbook
// oracle generator has been run on a Windows host) the parameter vector
// is empty and gtest registers the suite with zero instantiations, so the
// build stays green.
//
// All three verifiers are implemented: a pivot case is rebuilt, evaluated
// and laid out, then its rendered grid is diffed against
// `expect.pivot.grid`; a print case is rebuilt and paginated, then the
// `PaginationResult` is diffed against `expect.print`; a round-trip case
// is re-authored, saved, and what the saved package states is diffed
// against what Excel read out of the same fixture
// (`tests/oracle/roundtrip_authoring.h`). With `golden_wb/` empty the
// parameter vector is empty, so the suite registers zero cases and the
// build stays green; feature-less cases are skipped.

#include <algorithm>
#include <cstdint>
#include <cstdio>
#include <filesystem>
#include <iterator>
#include <map>
#include <string>
#include <utility>
#include <vector>

#include "excel_profile.h"
#include "gtest/gtest-spi.h"
#include "gtest/gtest.h"
#include "pivot/pivot_evaluator.h"
#include "pivot/pivot_layout.h"
#include "pivot/pivot_locale.h"
#include "print/pagination.h"
#include "print/print_area.h"
#include "tests/oracle/json_reader.h"
#include "tests/oracle/roundtrip_authoring.h"
#include "tests/oracle/workbook_builder.h"
#include "tests/oracle/workbook_oracle_runner.h"
#include "value.h"

#ifndef FORMULON_WORKBOOK_ORACLE_GOLDEN_DIR
#define FORMULON_WORKBOOK_ORACLE_GOLDEN_DIR ""
#endif

#ifndef FORMULON_WORKBOOK_ORACLE_PRIMARY_PROFILE_ID
#define FORMULON_WORKBOOK_ORACLE_PRIMARY_PROFILE_ID "win-365-ja_JP"
#endif

namespace formulon {
namespace tests {
namespace oracle {
namespace {

// ---------------------------------------------------------------------------
// Parameter provider
// ---------------------------------------------------------------------------

const std::vector<WorkbookOracleCase>& workbook_oracle_cases() {
  // Loaded once at first call. An empty / absent golden_wb directory
  // yields an empty vector, so the parameterized suite registers zero
  // cases and the build stays green.
  //
  // Variant goldens (tests/oracle/targets/<tag>/golden_wb/) are appended
  // after the primary set. Each variant case inherits its tag from the
  // load call; the parameter-name printer suffixes `__<tag>` so primary
  // and variant entries never collide. The primary build configures no
  // variant dirs, so the appended sequence is empty and the parameter
  // list is identical to the primary-only flow; the variant binary
  // passes an empty primary dir and loads ONLY the variant trees.
  static const std::vector<WorkbookOracleCase> cached = []() {
    std::vector<WorkbookOracleCase> all = load_workbook_oracle_cases(FORMULON_WORKBOOK_ORACLE_GOLDEN_DIR, "");
    for (const auto& [tag, dir] : configured_workbook_variant_dirs()) {
      auto vc = load_workbook_oracle_cases(dir, tag);
      all.insert(all.end(), std::make_move_iterator(vc.begin()), std::make_move_iterator(vc.end()));
    }
    return all;
  }();
  return cached;
}

// ---------------------------------------------------------------------------
// Pivot grid comparison
// ---------------------------------------------------------------------------

// One rendered pivot cell, addressed relative to the pivot anchor.
struct GridCell {
  std::uint32_t r = 0;
  std::uint32_t c = 0;
  // Comparison is performed on the stringified value so number / text /
  // bool / blank / error cells share one normalised representation. Excel
  // goldens and the engine both render through the same display rules, so a
  // string match is the appropriate equality here.
  std::string value;
};

// Renders a `Value` into the canonical string the golden grid stores.
std::string render_value(const Value& v) {
  switch (v.kind()) {
    case ValueKind::Blank:
      return "";
    case ValueKind::Bool:
      return v.as_boolean() ? "TRUE" : "FALSE";
    case ValueKind::Text:
      return std::string(v.as_text());
    case ValueKind::Number: {
      // Integers render without a trailing ".0"; other doubles use the
      // shortest %g form, matching how the golden generator normalises
      // numeric pivot cells.
      const double n = v.as_number();
      if (n == static_cast<double>(static_cast<long long>(n))) {
        return std::to_string(static_cast<long long>(n));
      }
      char buf[32];
      std::snprintf(buf, sizeof(buf), "%g", n);
      return std::string(buf);
    }
    case ValueKind::Error:
      return display_name(v.as_error());
    default:
      return v.debug_to_string();
  }
}

// Renders a golden `{kind, value}` cell record (or a bare JSON scalar)
// into the same canonical string `render_value` produces.
std::string render_golden_cell(const JsonValue& cell) {
  if (cell.is_number()) {
    const double n = cell.as_number();
    if (n == static_cast<double>(static_cast<long long>(n))) {
      return std::to_string(static_cast<long long>(n));
    }
    char buf[32];
    std::snprintf(buf, sizeof(buf), "%g", n);
    return std::string(buf);
  }
  if (cell.is_bool()) {
    return cell.as_bool() ? "TRUE" : "FALSE";
  }
  if (cell.is_string()) {
    return cell.as_string();
  }
  if (cell.is_null()) {
    return "";
  }
  if (cell.is_object()) {
    const JsonValue* kind = cell.find("kind");
    const JsonValue* value = cell.find("value");
    if (kind != nullptr && kind->is_string()) {
      if (kind->as_string() == "blank") {
        return "";
      }
      if (kind->as_string() == "error") {
        const JsonValue* code = cell.find("code");
        return code != nullptr && code->is_string() ? code->as_string() : std::string("#ERR");
      }
    }
    if (value != nullptr) {
      return render_golden_cell(*value);
    }
  }
  return "";
}

// ---------------------------------------------------------------------------
// Print pagination comparison
// ---------------------------------------------------------------------------

// Renders a 0-based column index into Excel column letters (0 -> "A").
std::string col_letters(std::uint32_t col) {
  std::string out;
  std::uint32_t n = col + 1U;
  while (n > 0U) {
    const std::uint32_t rem = (n - 1U) % 26U;
    out.insert(out.begin(), static_cast<char>('A' + rem));
    n = (n - 1U) / 26U;
  }
  return out;
}

// Formats one `CellRange` into an A1 range string ("A1:H80"). A
// degenerate single-cell range collapses to a bare "A1".
std::string format_range(const print::CellRange& r) {
  std::string out = col_letters(r.first_col) + std::to_string(r.first_row + 1U);
  if (r.first_row != r.last_row || r.first_col != r.last_col) {
    out += ":";
    out += col_letters(r.last_col) + std::to_string(r.last_row + 1U);
  }
  return out;
}

// Formats a resolved print area (one or more rectangles) into a
// comma-separated A1 string, matching how `expect.print.print_area` is
// authored.
std::string format_print_area(const std::vector<print::CellRange>& ranges) {
  std::string out;
  for (const print::CellRange& r : ranges) {
    if (!out.empty()) {
      out += ",";
    }
    out += format_range(r);
  }
  return out;
}

// Reads a golden integer array (`expect.print.h_breaks` etc.) into a
// vector of 0-based indices.
std::vector<std::uint32_t> golden_index_array(const JsonValue* arr) {
  std::vector<std::uint32_t> out;
  if (arr == nullptr || !arr->is_array()) {
    return out;
  }
  for (const JsonValue& v : arr->as_array()) {
    if (v.is_number()) {
      out.push_back(static_cast<std::uint32_t>(v.as_number()));
    }
  }
  return out;
}

// ---------------------------------------------------------------------------
// Round-trip comparison
// ---------------------------------------------------------------------------

// Reassembles the golden's three captured sections into the single string
// Excel's formatting codes spell.
//
// The capture reads `LeftHeader` / `CenterHeader` / `RightHeader`, which is
// Excel's own split of the stored `&L...&C...&R...` string; reassembling it
// is a one-line inverse. Splitting the model's string here instead would
// mean re-implementing that parse in the verifier -- test logic elaborate
// enough to be wrong on its own, and wrong in a way that looks like a
// product bug. An empty section contributes nothing, which is how Excel
// stores one.
std::string reassemble_header_footer(const JsonValue& hf, const char* prefix) {
  static constexpr std::pair<const char*, const char*> kSections[] = {
      {"_left", "&L"}, {"_center", "&C"}, {"_right", "&R"}};
  std::string out;
  for (const auto& [suffix, code] : kSections) {
    const JsonValue* section = hf.find(std::string(prefix) + suffix);
    if (section != nullptr && section->is_string() && !section->as_string().empty()) {
      out += code;
      out += section->as_string();
    }
  }
  return out;
}

// Compares a golden boolean against an observed one, naming the field.
void expect_golden_bool(const JsonValue& block, const char* field, bool got) {
  const JsonValue* want = block.find(field);
  ASSERT_TRUE(want != nullptr && want->is_bool()) << "golden roundtrip block has no boolean '" << field << "'";
  EXPECT_EQ(got, want->as_bool()) << "roundtrip '" << field << "' differs from what Excel read";
}

void expect_golden_string(const JsonValue& block, const char* field, const std::string& got) {
  const JsonValue* want = block.find(field);
  ASSERT_TRUE(want != nullptr && want->is_string()) << "golden roundtrip block has no string '" << field << "'";
  EXPECT_EQ(got, want->as_string()) << "roundtrip '" << field << "' differs from what Excel read";
}

// True when the case's `roundtrip.page_setup` block authored `field`.
bool case_authors(const JsonValue* authored_setup, const char* field) {
  return authored_setup != nullptr && authored_setup->find(field) != nullptr;
}

// Diffs one observation against the golden's `expect.roundtrip` block.
//
// `authored` is the case's own `roundtrip` block, and it is what decides
// which page-setup fields are compared. Deriving that gate from the saved
// file instead -- from the `_stated` flags -- lets a writer that stops
// emitting an attribute switch off its own check: the file says nothing,
// so nothing is compared, and a case authoring A4 landscape passes while
// shipping a Letter portrait workbook.
//
// The `_stated` flags stay, in the one role the file can play here: a field
// the case authored but the package does not state is a failure, because
// Excel then answers from the printer's defaults (Letter paper on the
// capture host) rather than from anything we wrote. A field neither
// authored nor stated is still not compared, for that same reason.
void verify_roundtrip(const RoundtripObservation& got, const JsonValue& expect, const JsonValue& authored) {
  const JsonValue* setup = expect.find("page_setup");
  ASSERT_TRUE(setup != nullptr && setup->is_object()) << "golden roundtrip has no 'page_setup' block";
  const JsonValue* authored_setup = authored.is_object() ? authored.find("page_setup") : nullptr;
  if (authored_setup != nullptr && !authored_setup->is_object()) {
    authored_setup = nullptr;
  }

  // Compares one `<pageSetup>` integer attribute. `case_field` names it in
  // the case's authored block, `golden_field` in Excel's read.
  auto expect_page_setup_u32 = [&](const char* case_field, const char* golden_field, bool stated,
                                   std::uint32_t observed) {
    const bool authored_here = case_authors(authored_setup, case_field);
    if (!stated) {
      if (authored_here) {
        ADD_FAILURE() << "the case authors page_setup." << case_field << " but the saved package states no '"
                      << golden_field << "' for Excel to read";
      }
      return;
    }
    const JsonValue* want = setup->find(golden_field);
    ASSERT_TRUE(want != nullptr && want->is_number()) << "golden page_setup has no numeric '" << golden_field << "'";
    EXPECT_EQ(observed, static_cast<std::uint32_t>(want->as_number()))
        << "page_setup." << case_field << " differs from Excel's read";
  };

  expect_page_setup_u32("paper_size", "paper_size", got.paper_size_stated, got.paper_size);
  // The observation reads the XML as Excel's XlPageOrientation (1 = portrait,
  // 2 = landscape), so the golden needs no translation.
  expect_page_setup_u32("orientation", "orientation", got.orientation_stated, got.orientation);
  expect_page_setup_u32("fit_to_width", "fit_to_pages_wide", got.fit_to_width_stated, got.fit_to_width);
  expect_page_setup_u32("fit_to_height", "fit_to_pages_tall", got.fit_to_height_stated, got.fit_to_height);

  // Excel reports `Zoom` as False whenever fit-to-page is engaged, and as
  // the integer percent otherwise; the golden records whichever it got, so
  // the scale and the fit-to-page flag are read out of the same field.
  if (case_authors(authored_setup, "scale") && !got.scale_stated) {
    ADD_FAILURE() << "the case authors page_setup.scale but the saved package states no 'scale' for Excel to read";
  }
  if (const JsonValue* zoom = setup->find("zoom"); zoom != nullptr) {
    if (zoom->is_bool()) {
      EXPECT_FALSE(zoom->as_bool()) << "Excel reports Zoom as False or a percent, never True";
      EXPECT_TRUE(got.fit_to_page) << "Excel read the sheet as fit-to-page but the file does not say so";
    } else if (zoom->is_number()) {
      if (got.scale_stated) {
        EXPECT_EQ(got.scale, static_cast<std::uint32_t>(zoom->as_number())) << "print scale differs from Excel's read";
      }
      EXPECT_FALSE(got.fit_to_page) << "Excel reported a zoom percent, so fit-to-page must be off";
    }
  }

  // Margins are inches on both sides: the capture converts COM's points,
  // the attribute is already in inches. The tolerance absorbs that division
  // and nothing else -- 1e-6 inch is far below any margin Excel can express.
  const JsonValue* margins = expect.find("page_margins");
  ASSERT_TRUE(margins != nullptr && margins->is_object()) << "golden roundtrip has no 'page_margins' block";
  static constexpr double kMarginTolerance = 1e-6;
  const std::pair<const char*, double> margin_fields[] = {{"left", got.margin_left},     {"right", got.margin_right},
                                                          {"top", got.margin_top},       {"bottom", got.margin_bottom},
                                                          {"header", got.margin_header}, {"footer", got.margin_footer}};
  for (const auto& [field, value] : margin_fields) {
    const JsonValue* want = margins->find(field);
    ASSERT_TRUE(want != nullptr && want->is_number()) << "golden page_margins has no numeric '" << field << "'";
    EXPECT_NEAR(value, want->as_number(), kMarginTolerance) << "margin '" << field << "' differs from Excel's read";
  }

  const JsonValue* options = expect.find("print_options");
  ASSERT_TRUE(options != nullptr && options->is_object()) << "golden roundtrip has no 'print_options' block";
  expect_golden_bool(*options, "grid_lines", got.grid_lines);
  expect_golden_bool(*options, "headings", got.headings);
  expect_golden_bool(*options, "horizontal_centered", got.horizontal_centered);
  expect_golden_bool(*options, "vertical_centered", got.vertical_centered);

  const JsonValue* hf = expect.find("header_footer");
  ASSERT_TRUE(hf != nullptr && hf->is_object()) << "golden roundtrip has no 'header_footer' block";
  expect_golden_bool(*hf, "different_odd_even", got.header_footer.different_odd_even);
  expect_golden_bool(*hf, "different_first", got.header_footer.different_first);
  expect_golden_bool(*hf, "scale_with_doc", got.header_footer.scale_with_doc);
  expect_golden_bool(*hf, "align_with_margins", got.header_footer.align_with_margins);
  const std::pair<const char*, const std::string*> sections[] = {
      {"odd_header", &got.header_footer.odd_header},     {"odd_footer", &got.header_footer.odd_footer},
      {"even_header", &got.header_footer.even_header},   {"even_footer", &got.header_footer.even_footer},
      {"first_header", &got.header_footer.first_header}, {"first_footer", &got.header_footer.first_footer}};
  for (const auto& [name, value] : sections) {
    EXPECT_EQ(*value, reassemble_header_footer(*hf, name))
        << "header/footer section '" << name << "' differs from what Excel read";
  }

  expect_golden_string(expect, "print_area", got.print_area);
  expect_golden_string(expect, "print_title_rows", got.print_title_rows);
  expect_golden_string(expect, "print_title_cols", got.print_title_cols);

  // Manual breaks are the one field where a symmetric reader/writer error
  // cancels out inside Formulon, so Excel's column is the only witness.
  EXPECT_EQ(got.manual_row_breaks, golden_index_array(expect.find("manual_row_breaks")))
      << "manual row breaks differ from the ones Excel read out of our file";
  EXPECT_EQ(got.manual_col_breaks, golden_index_array(expect.find("manual_col_breaks")))
      << "manual column breaks differ from the ones Excel read out of our file";

  // The golden names the artefact Excel opened by length and digest. The
  // digest is not reproducible here -- the zip stamps every entry with the
  // wall clock -- but the length is content-determined, so a mismatch means
  // either the writer no longer emits the file this golden describes (the
  // suite needs re-capturing on an Excel host) or the two producers that
  // feed this comparison have drifted apart: the golden's `xlsx_bytes` was
  // authored by the Python/wasmtime capture path (`_c.py` loads only
  // `_wasm/formulon_capi.wasm`), while `got.xlsx_bytes` here comes from this
  // test binary's native writer. A length mismatch that also reproduces
  // against a freshly built `formulon_capi.wasm` package for the same case
  // is a stale golden; one that reproduces only here is a native-vs-wasm
  // divergence in the writer itself and re-capturing Excel will not fix it.
  if (const JsonValue* bytes = expect.find("xlsx_bytes"); bytes != nullptr && bytes->is_number()) {
    EXPECT_EQ(got.xlsx_bytes, static_cast<std::size_t>(bytes->as_number()))
        << "the natively-authored xlsx is no longer the size of the one Excel read (sha256 "
        << (expect.find("xlsx_sha256") != nullptr && expect.find("xlsx_sha256")->is_string()
                ? expect.find("xlsx_sha256")->as_string()
                : std::string("unknown"))
        << "); before re-capturing the suite, compare against a wasm-built package for the same "
           "case -- if wasm still matches this golden, the writers have diverged and re-capturing "
           "will not help";
  }
}

// ---------------------------------------------------------------------------
// Fixture
// ---------------------------------------------------------------------------

class WorkbookOracleTest : public ::testing::TestWithParam<WorkbookOracleCase> {};

TEST_P(WorkbookOracleTest, Matches) {
  const WorkbookOracleCase& param = GetParam();
  if (param.case_id == "<load-error>") {
    const JsonValue* detail = param.spec.find("error");
    FAIL() << "failed to load " << param.source_file << ": "
           << (detail != nullptr && detail->is_string() ? detail->as_string() : std::string("unknown"));
    return;
  }

  // Divergence-skipped cases land here with a non-empty reason; the
  // golden carries a `"skipped"` field in place of `"expect"`. Mirror
  // the formula track's pattern (tests/oracle/oracle_test.cpp): surface
  // as gtest-skipped so the pass-rate math still reflects them and the
  // intentional gap is visible.
  if (!param.skipped_reason.empty()) {
    GTEST_SKIP() << "divergence.yaml skip-oracle: " << param.skipped_reason;
    return;
  }

  const bool has_pivot = param.spec.find("pivot") != nullptr;
  const bool has_print = param.spec.find("print") != nullptr;
  const bool has_roundtrip = param.spec.find("roundtrip") != nullptr;

  // A case with no feature block is nothing this verifier can pin.
  if (!has_pivot && !has_print && !has_roundtrip) {
    GTEST_SKIP() << "case carries no pivot/print/roundtrip block to verify";
    return;
  }

  ExcelProfile profile;
  if (param.variant.empty()) {
    ASSERT_TRUE(parse_excel_profile_id(FORMULON_WORKBOOK_ORACLE_PRIMARY_PROFILE_ID, &profile))
        << "invalid workbook oracle primary profile: " << FORMULON_WORKBOOK_ORACLE_PRIMARY_PROFILE_ID;
  } else {
    ASSERT_TRUE(parse_excel_profile_id(param.variant, &profile))
        << "invalid workbook oracle variant profile: " << param.variant;
  }

  // --- round-trip path -----------------------------------------------------
  // Author the same fixture the capture authored, save it, read those bytes
  // back, and diff what Formulon resolved them to against what Excel
  // resolved the same file to.
  if (has_roundtrip) {
    const JsonValue* expect = param.expect.find("roundtrip");
    ASSERT_NE(expect, nullptr) << "golden 'expect' has no 'roundtrip' block";
    const JsonValue* authored = param.spec.find("roundtrip");
    ASSERT_NE(authored, nullptr) << "case spec has no 'roundtrip' block";
    auto observed_or = observe_roundtrip_from_spec(param.spec);
    ASSERT_TRUE(static_cast<bool>(observed_or))
        << "observe_roundtrip_from_spec failed: " << observed_or.error().message;
    verify_roundtrip(observed_or.value(), *expect, *authored);

    if (!has_pivot && !has_print) {
      return;
    }
  }

  // --- print path ----------------------------------------------------------
  // Rebuild the workbook from the declarative spec, paginate the named
  // sheet, and diff the `PaginationResult` against `expect.print`.
  if (has_print) {
    auto built_or = build_print_from_spec(param.spec, profile);
    ASSERT_TRUE(static_cast<bool>(built_or)) << "build_print_from_spec failed: " << built_or.error().message;
    const BuiltPrint& built = built_or.value();

    auto pag_or = print::paginate(*built.workbook, built.sheet_index);
    ASSERT_TRUE(static_cast<bool>(pag_or)) << "print::paginate failed: " << pag_or.error().message;
    const print::PaginationResult& pag = pag_or.value();

    const JsonValue* print_expect = param.expect.find("print");
    ASSERT_NE(print_expect, nullptr) << "golden 'expect' has no 'print' block";

    // print_area: exact A1-string equality.
    if (const JsonValue* area_v = print_expect->find("print_area"); area_v != nullptr && area_v->is_string()) {
      EXPECT_EQ(format_print_area(pag.print_area), area_v->as_string()) << "resolved print area mismatch";
    }

    // h_breaks / v_breaks: font-metric rounding may shift a break by one
    // track, so each break may differ by +/-1 from Excel's; the break counts
    // (and therefore the page count) must match exactly.
    const std::vector<std::uint32_t> exp_h = golden_index_array(print_expect->find("h_breaks"));
    const std::vector<std::uint32_t> exp_v = golden_index_array(print_expect->find("v_breaks"));

    auto breaks_within_tolerance = [](const std::vector<std::uint32_t>& got,
                                      const std::vector<std::uint32_t>& want) -> bool {
      if (got.size() != want.size()) {
        return false;
      }
      for (std::size_t i = 0; i < got.size(); ++i) {
        const std::int64_t delta = static_cast<std::int64_t>(got[i]) - static_cast<std::int64_t>(want[i]);
        if (delta < -1 || delta > 1) {
          return false;
        }
      }
      return true;
    };

    auto format_vec = [](const std::vector<std::uint32_t>& vec) -> std::string {
      std::string out = "[";
      for (std::size_t i = 0; i < vec.size(); ++i) {
        if (i > 0) {
          out += ",";
        }
        out += std::to_string(vec[i]);
      }
      out += "]";
      return out;
    };
    const bool h_ok = breaks_within_tolerance(pag.h_breaks, exp_h);
    const bool v_ok = breaks_within_tolerance(pag.v_breaks, exp_v);
    EXPECT_TRUE(h_ok) << "h_breaks differ beyond the +/-1 pagination tolerance: got=" << format_vec(pag.h_breaks)
                      << " want=" << format_vec(exp_h);
    EXPECT_TRUE(v_ok) << "v_breaks differ beyond the +/-1 pagination tolerance: got=" << format_vec(pag.v_breaks)
                      << " want=" << format_vec(exp_v);

    if (const JsonValue* pages_v = print_expect->find("pages"); pages_v != nullptr && pages_v->is_number()) {
      const auto expected_pages = static_cast<std::uint32_t>(pages_v->as_number());
      EXPECT_EQ(pag.page_count, expected_pages) << "page count mismatch";
    }

    if (!has_pivot) {
      return;
    }
  }

  // --- pivot path ----------------------------------------------------------
  // Rebuild the pivot from the declarative spec, evaluate + layout it, and
  // diff the rendered grid (anchor-relative) against `expect.pivot.grid`.
  auto built_or = build_pivot_from_spec(param.spec, profile);
  ASSERT_TRUE(static_cast<bool>(built_or)) << "build_pivot_from_spec failed: " << built_or.error().message;
  BuiltPivot built = std::move(built_or.value());

  // `blank_item_label` names an axis item, so it has to reach `evaluate`,
  // which bakes node labels into the result; passing the options only to
  // `layout` leaves a blank group spelled in English under a ja-JP profile
  // while every other label is localized. Both production call sites
  // (getpivotdata_lazy.cpp, c_api/parts/pivot_layout.cpp) pass them here.
  const pivot::PivotLayoutOptions layout_options = pivot::pivot_layout_options_for(built.workbook->excel_profile());
  auto result_or = pivot::evaluate(built.table, built.cache, layout_options);
  ASSERT_TRUE(static_cast<bool>(result_or)) << "pivot::evaluate failed: " << result_or.error().message;

  auto cells_or = pivot::layout(built.table, result_or.value(), layout_options);
  ASSERT_TRUE(static_cast<bool>(cells_or)) << "pivot::layout failed: " << cells_or.error().message;
  const pivot::PivotCells& cells = cells_or.value();

  // Flatten the projected cells into an anchor-relative {(r,c) -> value}
  // map. PivotCells coordinates are absolute sheet coords; subtract the
  // anchor to match the golden grid's relative addressing.
  const std::uint32_t anchor_row = built.table.anchor_row();
  const std::uint32_t anchor_col = built.table.anchor_col();
  std::map<std::pair<std::uint32_t, std::uint32_t>, std::string> actual;
  for (const pivot::PivotCell& cell : cells.cells) {
    if (cell.row < anchor_row || cell.col < anchor_col) {
      continue;
    }
    const auto [it, inserted] =
        actual.emplace(std::make_pair(cell.row - anchor_row, cell.col - anchor_col), render_value(cell.value));
    ASSERT_TRUE(inserted) << "duplicate rendered pivot cell at (" << it->first.first << ',' << it->first.second << ')';
  }

  // Extract the golden grid.
  const JsonValue* pivot_expect = param.expect.find("pivot");
  ASSERT_NE(pivot_expect, nullptr) << "golden 'expect' has no 'pivot' block";
  const JsonValue* grid_v = pivot_expect->find("grid");
  ASSERT_NE(grid_v, nullptr) << "golden 'expect.pivot' has no 'grid'";
  ASSERT_TRUE(grid_v->is_array()) << "golden 'expect.pivot.grid' is not an array";

  std::map<std::pair<std::uint32_t, std::uint32_t>, std::string> expected;
  for (const JsonValue& entry : grid_v->as_array()) {
    ASSERT_TRUE(entry.is_object()) << "grid entry is not an object";
    const JsonValue* r_v = entry.find("r");
    const JsonValue* c_v = entry.find("c");
    const JsonValue* val_v = entry.find("value");
    ASSERT_TRUE(r_v != nullptr && r_v->is_number()) << "grid entry missing numeric 'r'";
    ASSERT_TRUE(c_v != nullptr && c_v->is_number()) << "grid entry missing numeric 'c'";
    ASSERT_NE(val_v, nullptr) << "grid entry missing 'value'";

    const auto r = static_cast<std::uint32_t>(r_v->as_number());
    const auto c = static_cast<std::uint32_t>(c_v->as_number());
    const auto [it, inserted] = expected.emplace(std::make_pair(r, c), render_golden_cell(*val_v));
    ASSERT_TRUE(inserted) << "duplicate golden pivot cell at (" << it->first.first << ',' << it->first.second << ')';
  }
  EXPECT_EQ(actual, expected) << "rendered pivot grid differs from the golden grid";

  // A formula probe is evaluated only after the pivot has been attached to
  // the workbook. This is the native counterpart of the Windows driver's
  // post-build GETPIVOTDATA readback and is what pins page/data-axis routing
  // once an external Excel golden is available.
  const JsonValue* pivot_spec = param.spec.find("pivot");
  const JsonValue* probes_v =
      pivot_spec != nullptr && pivot_spec->is_object() ? pivot_spec->find("formula_probes") : nullptr;
  if (probes_v != nullptr) {
    auto probe_results_or = evaluate_pivot_formula_probes(&built, param.spec);
    ASSERT_TRUE(static_cast<bool>(probe_results_or))
        << "evaluate_pivot_formula_probes failed: " << probe_results_or.error().message;
    const JsonValue* expected_probes = param.expect.find("formula_probes");
    ASSERT_NE(expected_probes, nullptr) << "golden 'expect' has no 'formula_probes' block";
    ASSERT_TRUE(expected_probes->is_array()) << "golden 'expect.formula_probes' is not an array";
    ASSERT_EQ(probe_results_or.value().size(), expected_probes->as_array().size())
        << "formula probe result count differs from the golden";
    for (std::size_t i = 0; i < probe_results_or.value().size(); ++i) {
      const FormulaProbeResult& got = probe_results_or.value()[i];
      const JsonValue& want = expected_probes->as_array()[i];
      ASSERT_TRUE(want.is_object()) << "formula probe golden entry is not an object";
      const JsonValue* id_v = want.find("id");
      const JsonValue* result_v = want.find("result");
      ASSERT_NE(id_v, nullptr) << "formula probe golden entry missing 'id'";
      ASSERT_NE(result_v, nullptr) << "formula probe golden entry missing 'result'";
      ASSERT_TRUE(id_v->is_string()) << "formula probe golden id is not a string";
      EXPECT_EQ(got.id, id_v->as_string()) << "formula probe id differs from the golden";
      EXPECT_EQ(render_value(got.value), render_golden_cell(*result_v))
          << "formula probe result differs for " << got.id;
    }
  }
}

// Human-readable gtest parameter names so failures show up as
// `WorkbookOracleTest.Matches/<suite>_<case_id>` instead of a numeric index.
std::string PrintParamName(const ::testing::TestParamInfo<WorkbookOracleCase>& info) {
  std::string name = info.param.suite + "_" + info.param.case_id;
  if (!info.param.variant.empty()) {
    name += "__" + info.param.variant;
  }
  // gtest requires [A-Za-z0-9_]; fold everything else to '_'.
  for (char& c : name) {
    if ((c < 'A' || c > 'Z') && (c < 'a' || c > 'z') && (c < '0' || c > '9') && c != '_') {
      c = '_';
    }
  }
  return name;
}

INSTANTIATE_TEST_SUITE_P(WorkbookOracle, WorkbookOracleTest, ::testing::ValuesIn(workbook_oracle_cases()),
                         PrintParamName);

// With no goldens generated yet the parameter vector is empty and the
// instantiation above expands to nothing. Allow the uninstantiated state
// explicitly so an empty golden_wb tree builds and runs cleanly.
GTEST_ALLOW_UNINSTANTIATED_PARAMETERIZED_TEST(WorkbookOracleTest);

// The allowance above is suite-wide, so a blank or moved
// FORMULON_WORKBOOK_ORACLE_GOLDEN_DIR would register zero WorkbookOracleTest
// cases and exit 0 with nothing asserting the goldens loaded. These plain,
// non-parameterized TESTs close that gap the way OracleGoldenDirectory does
// for the formula track.
TEST(WorkbookOracleGoldenDirectory, NonEmptyConfiguredDirYieldsCases) {
  const std::string dir = FORMULON_WORKBOOK_ORACLE_GOLDEN_DIR;
  if (dir.empty()) {
    GTEST_SKIP() << "no workbook golden directory configured (the variant build)";
  }
  EXPECT_FALSE(load_workbook_oracle_cases(dir, "").empty())
      << "configured workbook golden directory " << dir << " loaded zero oracle cases";
}

// A blank configured directory is only legitimate while the primary target's
// golden_wb holds no goldens; otherwise the workbook track is silently off.
TEST(WorkbookOracleGoldenDirectory, BlankConfiguredDirMeansNoGoldensOnDisk) {
#ifdef FORMULON_WORKBOOK_ORACLE_VARIANT_DIRS_DEFAULT
  GTEST_SKIP() << "variant build loads only variant directories";
#else
  if (!std::string(FORMULON_WORKBOOK_ORACLE_GOLDEN_DIR).empty()) {
    GTEST_SKIP() << "golden directory is configured";
  }
  const std::filesystem::path golden_wb = std::filesystem::path(FORMULON_FIXTURES_DIR).parent_path() / "oracle" /
                                          "targets" / FORMULON_WORKBOOK_ORACLE_PRIMARY_PROFILE_ID / "golden_wb";
  std::error_code ec;
  if (!std::filesystem::is_directory(golden_wb, ec)) {
    GTEST_SKIP() << "no golden_wb directory at " << golden_wb.string();
  }
  std::size_t golden_count = 0;
  for (const auto& entry : std::filesystem::directory_iterator(golden_wb, ec)) {
    if (entry.path().filename().string().find(".golden.json") != std::string::npos) {
      ++golden_count;
    }
  }
  EXPECT_EQ(golden_count, 0U) << golden_wb.string() << " holds " << golden_count
                              << " golden(s) but FORMULON_WORKBOOK_ORACLE_GOLDEN_DIR is blank: the workbook "
                                 "oracle is switched off (stale PROVENANCE.json?)";
#endif
}

// ---------------------------------------------------------------------------
// Sheet indices
// ---------------------------------------------------------------------------

JsonValue parse_or_empty(const char* json) {
  auto parsed = parse_json(json);
  EXPECT_TRUE(parsed.has_value()) << "test fixture is not valid JSON: "
                                  << (parsed.has_value() ? "" : parsed.error().message);
  return parsed.has_value() ? parsed.value() : JsonValue::make_object({});
}

// The reader keeps the order a document states its members in, which is
// what makes a positional block like `sheets` mean the same thing here as
// it does to the Python capture half's `json.loads`.
TEST(JsonObjectOrder, MemberNamesFollowTheDocumentNotTheAlphabet) {
  const JsonValue doc = parse_or_empty(R"json({"Report": 1, "Data": 2})json");
  ASSERT_TRUE(doc.is_object());
  EXPECT_EQ(doc.object_keys(), (std::vector<std::string>{"Report", "Data"}));
  // Lookup is unaffected: `as_object()` remains the name-keyed view.
  ASSERT_NE(doc.find("Data"), nullptr);
  EXPECT_EQ(doc.as_object().size(), 2U);
}

// Both halves of the round trip have to land on the same name -> index map
// or they author and inspect different sheets -- and a comparison against a
// field that happens to match the printer default then passes anyway. The
// capture half pins the same contract in
// tools/oracle/print_roundtrip_test.py.
TEST(RoundtripSheetIndices, FollowDeclarationOrderNotSheetName) {
  auto indices = roundtrip_sheet_indices(parse_or_empty(R"json({"sheets": {"Report": {}, "Data": {}}})json"));
  ASSERT_TRUE(static_cast<bool>(indices)) << indices.error().message;
  EXPECT_EQ(indices.value(), (std::map<std::string, std::uint32_t>{{"Report", 0}, {"Data", 1}}));
}

TEST(RoundtripSheetIndices, ReverseDeclarationOrderIsHonouredToo) {
  // The same two names the other way round: an implementation that sorts by
  // name returns the same map for both, and only this pair tells them apart.
  auto indices = roundtrip_sheet_indices(parse_or_empty(R"json({"sheets": {"Data": {}, "Report": {}}})json"));
  ASSERT_TRUE(static_cast<bool>(indices)) << indices.error().message;
  EXPECT_EQ(indices.value(), (std::map<std::string, std::uint32_t>{{"Data", 0}, {"Report", 1}}));
}

TEST(RoundtripSheetIndices, EmptySheetsBlockFallsBackToTheDefaultSheet) {
  auto indices = roundtrip_sheet_indices(parse_or_empty(R"json({"sheets": {}})json"));
  ASSERT_TRUE(static_cast<bool>(indices)) << indices.error().message;
  EXPECT_EQ(indices.value(), (std::map<std::string, std::uint32_t>{{"Sheet1", 0}}));
}

TEST(RoundtripSheetIndices, AbsentSheetsBlockFallsBackToTheDefaultSheet) {
  auto indices = roundtrip_sheet_indices(parse_or_empty(R"json({})json"));
  ASSERT_TRUE(static_cast<bool>(indices)) << indices.error().message;
  EXPECT_EQ(indices.value(), (std::map<std::string, std::uint32_t>{{"Sheet1", 0}}));
}

// ---------------------------------------------------------------------------
// Round-trip comparison gate
// ---------------------------------------------------------------------------

// What Excel read out of a fixture whose page setup is A4 landscape, fit to
// one page wide and tall. Everything outside `page_setup` is the OOXML
// default, so a test can vary one page-setup field and read the single
// failure that follows.
JsonValue golden_roundtrip() {
  return parse_or_empty(R"json({
    "page_setup": {"paper_size": 9, "orientation": 2, "zoom": 100,
                   "fit_to_pages_wide": 1, "fit_to_pages_tall": 1},
    "page_margins": {"left": 0.7, "right": 0.7, "top": 0.75, "bottom": 0.75,
                     "header": 0.3, "footer": 0.3},
    "print_options": {"grid_lines": false, "headings": false,
                      "horizontal_centered": false, "vertical_centered": false},
    "header_footer": {"different_odd_even": false, "different_first": false,
                      "scale_with_doc": true, "align_with_margins": true},
    "print_area": "", "print_title_rows": "", "print_title_cols": "",
    "manual_row_breaks": [], "manual_col_breaks": []
  })json");
}

// The case that authored it: every field the golden above reports.
JsonValue authored_roundtrip() {
  return parse_or_empty(R"json({
    "sheet": "Sheet1",
    "page_setup": {"paper_size": 9, "orientation": 2, "scale": 100,
                   "fit_to_width": 1, "fit_to_height": 1}
  })json");
}

// The saved package stating exactly what the case authored.
RoundtripObservation stated_observation() {
  RoundtripObservation got;
  got.paper_size_stated = true;
  got.paper_size = 9;
  got.orientation_stated = true;
  got.orientation = 2;
  got.scale_stated = true;
  got.scale = 100;
  got.fit_to_width_stated = true;
  got.fit_to_width = 1;
  got.fit_to_height_stated = true;
  got.fit_to_height = 1;
  got.margin_left = 0.7;
  got.margin_right = 0.7;
  got.margin_top = 0.75;
  got.margin_bottom = 0.75;
  got.margin_header = 0.3;
  got.margin_footer = 0.3;
  return got;
}

TEST(RoundtripGate, AgreesWhenThePackageStatesWhatTheCaseAuthored) {
  verify_roundtrip(stated_observation(), golden_roundtrip(), authored_roundtrip());
}

// The finding this pins: with the gate derived from the saved file, a writer
// that stops emitting `paperSize` silently switches off its own check.
TEST(RoundtripGate, AnAuthoredFieldTheSavedPackageDropsIsAFailure) {
  RoundtripObservation got = stated_observation();
  got.paper_size_stated = false;
  got.paper_size = 0;
  EXPECT_NONFATAL_FAILURE(verify_roundtrip(got, golden_roundtrip(), authored_roundtrip()), "page_setup.paper_size");
}

TEST(RoundtripGate, AnAuthoredFieldExcelReadDifferentlyIsAFailure) {
  RoundtripObservation got = stated_observation();
  got.paper_size = 1;  // Letter, where the case asked for A4
  EXPECT_NONFATAL_FAILURE(verify_roundtrip(got, golden_roundtrip(), authored_roundtrip()), "page_setup.paper_size");
}

}  // namespace
}  // namespace oracle
}  // namespace tests
}  // namespace formulon
