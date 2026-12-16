// `formulon_cli` end-to-end tests grouped by command surface.
#include "cli/cli.h"
#include "cli_test_support.h"

using namespace formulon::cli_test;

namespace {

std::string cycle_load_fixture_path(std::string_view name) {
  return std::string(FORMULON_FIXTURES_DIR) + "/excel/cycle_load/" + std::string(name);
}

struct CliWorkbookGuard {
  fm_workbook_t* handle = nullptr;
  ~CliWorkbookGuard() {
    if (handle != nullptr) {
      fm_workbook_destroy(handle);
    }
  }
};

::testing::AssertionResult cached_number_is(const std::string& path, std::uint32_t row, std::uint32_t col,
                                            double expected) {
  std::ifstream input(path, std::ios::binary);
  if (!input) {
    return ::testing::AssertionFailure() << "could not open saved workbook: " << path;
  }
  const std::vector<std::uint8_t> bytes((std::istreambuf_iterator<char>(input)), std::istreambuf_iterator<char>());
  if (bytes.empty()) {
    return ::testing::AssertionFailure() << "saved workbook is empty: " << path;
  }

  CliWorkbookGuard workbook;
  if (const fm_status_t status = fm_workbook_load(bytes.data(), bytes.size(), nullptr, &workbook.handle); status != 0) {
    return ::testing::AssertionFailure() << "could not load saved workbook: " << fm_get_last_error_message();
  }
  if (const fm_status_t status = fm_workbook_set_calc_mode(workbook.handle, FM_CALC_MODE_MANUAL); status != 0) {
    return ::testing::AssertionFailure() << "could not preserve saved values: " << fm_get_last_error_message();
  }
  fm_value_t value{};
  if (const fm_status_t status = fm_sheet_get_value(workbook.handle, 0, row, col, &value); status != 0) {
    return ::testing::AssertionFailure() << "could not read saved cell: " << fm_get_last_error_message();
  }
  if (value.kind != FM_VALUE_KIND_NUMBER) {
    return ::testing::AssertionFailure() << "saved cell is not numeric; kind=" << value.kind;
  }
  if (value.u.number != expected) {
    return ::testing::AssertionFailure() << "saved cell value=" << value.u.number << ", expected=" << expected;
  }
  return ::testing::AssertionSuccess();
}

}  // namespace

TEST(FormulonCli, RecalcRoundTripsFormulae) {
  // Build a fixture in /tmp.
  std::string in = temp_path("in.xlsx");
  std::string out_path = temp_path("out.xlsx");
  PathGuard g_in(in);
  PathGuard g_out(out_path);
  ASSERT_TRUE(write_fixture_workbook(in));

  CliRun r = run_cli({"recalc", in, "-o", out_path, "--quiet"});
  EXPECT_EQ(r.exit_code, 0) << "stderr=" << r.stderr_text;

  // Load the output back through the C ABI and assert B1 still
  // recalculates correctly.
  std::ifstream f(out_path, std::ios::binary);
  ASSERT_TRUE(f);
  f.seekg(0, std::ios::end);
  const std::streamsize size = f.tellg();
  ASSERT_GT(size, 0);
  f.seekg(0, std::ios::beg);
  std::vector<std::uint8_t> bytes(static_cast<std::size_t>(size));
  f.read(reinterpret_cast<char*>(bytes.data()), size);
  ASSERT_TRUE(f);

  fm_workbook_t* wb = nullptr;
  ASSERT_EQ(fm_workbook_load(bytes.data(), bytes.size(), nullptr, &wb), 0);
  ASSERT_EQ(fm_workbook_recalc(wb), 0);

  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(wb, 0, 0, 1, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_DOUBLE_EQ(v.u.number, 8.0);
  fm_workbook_destroy(wb);
}

TEST(FormulonCli, RecalcWithoutThreadsKeepsSerialStatusShape) {
  const std::string input = temp_path("default_recalc_input.xlsx");
  const std::string output = temp_path("default_recalc_output.xlsx");
  PathGuard input_guard(input);
  PathGuard output_guard(output);
  ASSERT_TRUE(write_fixture_workbook(input));

  const CliRun result = run_cli({"recalc", input, "-o", output});
  ASSERT_EQ(result.exit_code, 0) << result.stderr_text;
  EXPECT_EQ(result.stderr_text.find("threads="), std::string::npos);
  EXPECT_NE(result.stderr_text.find("formulon: recalc: ok, wrote "), std::string::npos);
  EXPECT_NE(result.stderr_text.find(" bytes to '" + output + "'"), std::string::npos);
}

TEST(FormulonCli, RecalcThreadsUsesParallelSchedulerAndSavesWideDag) {
  const std::string input = temp_path("parallel_recalc_input.xlsx");
  const std::string output = temp_path("parallel_recalc_output.xlsx");
  PathGuard input_guard(input);
  PathGuard output_guard(output);
  ASSERT_TRUE(write_wide_recalc_fixture(input));

  const CliRun result = run_cli({"recalc", "--threads", "4", input, "-o", output});
  ASSERT_EQ(result.exit_code, 0) << result.stderr_text;
  EXPECT_TRUE(result.stdout_text.empty());
  EXPECT_NE(result.stderr_text.find("threads=4"), std::string::npos);
  EXPECT_NE(result.stderr_text.find("cells_evaluated=48"), std::string::npos);
  EXPECT_NE(result.stderr_text.find("sccs_processed="), std::string::npos);
  EXPECT_NE(result.stderr_text.find("parallel_steps="), std::string::npos);
  EXPECT_NE(result.stderr_text.find("worker_threads_started="), std::string::npos);
  EXPECT_NE(result.stderr_text.find("worker_threads_used="), std::string::npos);

  std::ifstream in(output, std::ios::binary);
  ASSERT_TRUE(in);
  const std::vector<std::uint8_t> bytes((std::istreambuf_iterator<char>(in)), std::istreambuf_iterator<char>());
  ASSERT_FALSE(bytes.empty());
  fm_workbook_t* wb = nullptr;
  ASSERT_EQ(fm_workbook_load(bytes.data(), bytes.size(), nullptr, &wb), 0);
  fm_value_t value{};
  ASSERT_EQ(fm_sheet_get_value(wb, 0U, 47U, 1U, &value), 0);
  EXPECT_EQ(value.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_DOUBLE_EQ(value.u.number, 97.0);
  fm_workbook_destroy(wb);
}

TEST(FormulonCli, RecalcThreadsOneStartsNoWorkers) {
  const std::string input = temp_path("serial_threads_input.xlsx");
  const std::string output = temp_path("serial_threads_output.xlsx");
  PathGuard input_guard(input);
  PathGuard output_guard(output);
  ASSERT_TRUE(write_fixture_workbook(input));

  const CliRun result = run_cli({"recalc", "--threads", "1", input, "-o", output});
  ASSERT_EQ(result.exit_code, 0) << result.stderr_text;
  EXPECT_NE(result.stderr_text.find("threads=1"), std::string::npos);
  EXPECT_NE(result.stderr_text.find("worker_threads_started=0"), std::string::npos);
  EXPECT_NE(result.stderr_text.find("worker_threads_used=0"), std::string::npos);
}

TEST(FormulonCli, RecalcThreadsRejectsInvalidValuesBeforeWriting) {
  const std::string input = temp_path("invalid_threads_input.xlsx");
  const std::string output = temp_path("invalid_threads_output.xlsx");
  PathGuard input_guard(input);
  PathGuard output_guard(output);
  ASSERT_TRUE(write_fixture_workbook(input));
  std::remove(output.c_str());

  for (const char* value : {"9", "-1", "abc", "4294967296", "--"}) {
    const CliRun result = run_cli({"recalc", "--threads", value, input, "-o", output});
    EXPECT_EQ(result.exit_code, 64) << value << " stderr=" << result.stderr_text;
    EXPECT_NE(result.stderr_text.find("--threads"), std::string::npos);
    EXPECT_NE(result.stderr_text.find(std::string(", not '") + value + "'"), std::string::npos) << value;
    std::ifstream absent(output, std::ios::binary);
    EXPECT_FALSE(absent.good()) << "invalid value wrote output: " << value;
  }
}

TEST(FormulonCli, RecalcLossWarningsAreNonfatalAndNotSuppressedByQuiet) {
  const std::string input = temp_path("lossy_input.xlsx");
  const std::string output = temp_path("lossy_output.xlsb");
  PathGuard input_guard(input);
  PathGuard output_guard(output);
  ASSERT_TRUE(write_lossy_xlsx_fixture(input));

  CliRun r = run_cli({"recalc", "--quiet", input, "-o", output});
  EXPECT_EQ(r.exit_code, 0) << "stderr=" << r.stderr_text;
  EXPECT_TRUE(r.stdout_text.empty());
  EXPECT_NE(r.stderr_text.find("warning: XLSB write diagnostics"), std::string::npos);
  EXPECT_NE(r.stderr_text.find("downgraded_formula_count=1"), std::string::npos);
  // Only the top-ten filter, which has no threshold, is deferred; the data validation is written to .xlsb.
  EXPECT_NE(r.stderr_text.find("deferred_feature_count=1"), std::string::npos);
}

TEST(FormulonCli, RecalcReportsOoxmlReadDiagnosticsSeparatelyFromXlsbOnes) {
  const std::string input = temp_path("lossy_ooxml_input.xlsx");
  const std::string output = temp_path("lossy_ooxml_output.xlsx");
  PathGuard input_guard(input);
  PathGuard output_guard(output);
  ASSERT_TRUE(write_lossy_ooxml_fixture(input));

  CliRun r = run_cli({"recalc", "--quiet", input, "-o", output});
  EXPECT_EQ(r.exit_code, 0) << "stderr=" << r.stderr_text;
  EXPECT_NE(r.stderr_text.find("warning: OOXML read diagnostics"), std::string::npos) << r.stderr_text;
  // One unparseable merge ref plus one conditional-formatting block with no
  // `sqref`; the unrecognised workbook content type is reported separately.
  EXPECT_NE(r.stderr_text.find("skipped_feature_count=2"), std::string::npos) << r.stderr_text;
  EXPECT_NE(r.stderr_text.find("unknown_content_type_count=1"), std::string::npos) << r.stderr_text;
  // The XLSB line must not appear: an `.xlsx` load produces none of its
  // counters, and a zero counter is never printed.
  EXPECT_EQ(r.stderr_text.find("XLSB read diagnostics"), std::string::npos) << r.stderr_text;
}

TEST(FormulonCli, RecalcDroppedPartWarningIsNonfatalAndQuietStillReportsIt) {
  const std::string input = temp_path("dropped_input.xlsb");
  const std::string output = temp_path("dropped_output.xlsx");
  PathGuard input_guard(input);
  PathGuard output_guard(output);
  ASSERT_TRUE(write_dropped_xlsb_fixture(input));

  CliRun r = run_cli({"recalc", "--quiet", input, "-o", output});
  EXPECT_EQ(r.exit_code, 0) << "stderr=" << r.stderr_text;
  EXPECT_NE(r.stderr_text.find("undecoded_part_count=1"), std::string::npos);
  EXPECT_NE(r.stderr_text.find("warning: XLSB read diagnostics"), std::string::npos);
}

TEST(FormulonCli, RecalcIterativePreservesExistingIterationSettings) {
  std::string in = temp_path("iterative_in.xlsx");
  std::string out_path = temp_path("iterative_out.xlsx");
  PathGuard g_in(in);
  PathGuard g_out(out_path);
  ASSERT_TRUE(write_fixture_workbook(in, {}, /*iterative=*/true, /*max_iterations=*/500, /*max_change=*/0.01));

  CliRun r = run_cli({"recalc", "--iterative", in, "-o", out_path, "--quiet"});
  ASSERT_EQ(r.exit_code, 0) << "stderr=" << r.stderr_text;

  std::ifstream f(out_path, std::ios::binary);
  ASSERT_TRUE(f);
  f.seekg(0, std::ios::end);
  const std::streamsize size = f.tellg();
  ASSERT_GT(size, 0);
  f.seekg(0, std::ios::beg);
  std::vector<std::uint8_t> bytes(static_cast<std::size_t>(size));
  ASSERT_TRUE(f.read(reinterpret_cast<char*>(bytes.data()), size));

  fm_workbook_t* wb = nullptr;
  ASSERT_EQ(fm_workbook_load(bytes.data(), bytes.size(), nullptr, &wb), 0);
  fm_iterative_settings_info_t settings = FM_STRUCT_INIT(fm_iterative_settings_info_t);
  ASSERT_EQ(fm_workbook_get_iterative(wb, &settings), 0);
  EXPECT_EQ(settings.enabled, 1);
  EXPECT_EQ(settings.max_iterations, 500U);
  EXPECT_DOUBLE_EQ(settings.max_change, 0.01);
  fm_workbook_destroy(wb);
}

TEST(FormulonCli, RecalcXlsbOutputExtensionWritesXlsbContainer) {
  // `-o out.xlsb` must select the MS-XLSB writer, not silently emit an
  // OOXML package under an `.xlsb` name.
  std::string in = temp_path("in_for_xlsb.xlsx");
  std::string out_path = temp_path("out.xlsb");
  PathGuard g_in(in);
  PathGuard g_out(out_path);
  ASSERT_TRUE(write_fixture_workbook(in));

  CliRun r = run_cli({"recalc", in, "-o", out_path, "--quiet"});
  EXPECT_EQ(r.exit_code, 0) << "stderr=" << r.stderr_text;

  std::ifstream f(out_path, std::ios::binary);
  ASSERT_TRUE(f);
  f.seekg(0, std::ios::end);
  const std::streamsize size = f.tellg();
  ASSERT_GT(size, 0);
  f.seekg(0, std::ios::beg);
  std::vector<std::uint8_t> bytes(static_cast<std::size_t>(size));
  f.read(reinterpret_cast<char*>(bytes.data()), size);
  ASSERT_TRUE(f);

  // The written package must declare `xl/workbook.bin` (xlsb), not
  // `xl/workbook.xml` (ooxml).
  formulon::io::ByteSpan span{bytes.data(), bytes.size()};
  EXPECT_EQ(formulon::io::detect_workbook_format(span), formulon::WorkbookFormat::Xlsb);

  fm_workbook_t* wb = nullptr;
  ASSERT_EQ(fm_workbook_load(bytes.data(), bytes.size(), nullptr, &wb), 0);
  ASSERT_EQ(fm_workbook_recalc(wb), 0);
  fm_value_t v{};
  ASSERT_EQ(fm_sheet_get_value(wb, 0, 0, 1, &v), 0);
  EXPECT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
  EXPECT_DOUBLE_EQ(v.u.number, 8.0);
  fm_workbook_destroy(wb);
}

TEST(FormulonCli, RecalcUnknownExtensionNeedsAnExplicitFormat) {
  const std::string in = temp_path("format_rule_in.xlsx");
  const std::string out_path = temp_path("format_rule_out.dat");
  PathGuard g_in(in);
  PathGuard g_out(out_path);
  ASSERT_TRUE(write_fixture_workbook(in));
  std::remove(out_path.c_str());

  const CliRun missing = run_cli({"recalc", "--quiet", in, "-o", out_path});
  EXPECT_EQ(missing.exit_code, 64);
  EXPECT_NE(missing.stderr_text.find("--format xlsx|xlsb"), std::string::npos) << missing.stderr_text;
  EXPECT_FALSE(std::ifstream(out_path, std::ios::binary).good());

  const CliRun xlsb = run_cli({"recalc", "--quiet", "--format", "xlsb", in, "-o", out_path});
  ASSERT_EQ(xlsb.exit_code, 0) << xlsb.stderr_text;
  std::ifstream f(out_path, std::ios::binary);
  std::vector<std::uint8_t> bytes((std::istreambuf_iterator<char>(f)), std::istreambuf_iterator<char>());
  formulon::io::ByteSpan span{bytes.data(), bytes.size()};
  EXPECT_EQ(formulon::io::detect_workbook_format(span), formulon::WorkbookFormat::Xlsb);
}

TEST(FormulonCli, RecalcFormatMustAgreeWithAKnownExtension) {
  const std::string in = temp_path("format_clash_in.xlsx");
  const std::string out_path = temp_path("format_clash_out.xlsb");
  PathGuard g_in(in);
  PathGuard g_out(out_path);
  ASSERT_TRUE(write_fixture_workbook(in));
  std::remove(out_path.c_str());

  const CliRun clash = run_cli({"recalc", "--quiet", "--format", "xlsx", in, "-o", out_path});
  EXPECT_EQ(clash.exit_code, 64);
  EXPECT_NE(clash.stderr_text.find("contradicts the extension"), std::string::npos) << clash.stderr_text;
  EXPECT_FALSE(std::ifstream(out_path, std::ios::binary).good());

  EXPECT_EQ(run_cli({"recalc", "--quiet", "--format", "pdf", in, "-o", out_path}).exit_code, 64);
  EXPECT_EQ(run_cli({"recalc", "--quiet", "--format", "xlsb", in, "-o", out_path}).exit_code, 0);
}

TEST(FormulonCli, RecalcRecomputesTheValuesABookStores) {
  // An automatic book with the current calcId opens with its cache: B1 = A1+1 stores 99.
  std::string workbook(formulon::test::kOneSheetWorkbookXml);
  workbook.insert(workbook.find("</workbook>"), "<calcPr calcId=\"191029\"/>");
  const std::vector<std::uint8_t> package = formulon::test::BuildOoxmlPackage(
      formulon::test::OoxmlContentTypes(formulon::test::kXlsxWorkbookContentType),
      "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData><row r=\"1\">"
      "<c r=\"A1\"><v>1</v></c><c r=\"B1\"><f>A1+1</f><v>99</v></c></row></sheetData></worksheet>",
      workbook, formulon::test::kOneSheetWorkbookRels);
  for (const bool threads : {false, true}) {
    SCOPED_TRACE(threads ? "threads" : "serial");
    const std::string in = temp_path("stale_cache_in.xlsx");
    const std::string out = temp_path("stale_cache_out.xlsx");
    PathGuard in_guard(in);
    PathGuard out_guard(out);
    ASSERT_TRUE(write_bytes(in, std::string_view(reinterpret_cast<const char*>(package.data()), package.size())));
    std::vector<std::string> args = {"recalc", "--quiet", in, "-o", out};
    if (threads) {
      args.insert(args.begin() + 1, {"--threads", "2"});
    }
    const CliRun r = run_cli(args);
    ASSERT_EQ(r.exit_code, 0) << r.stderr_text;

    std::ifstream f(out, std::ios::binary);
    const std::vector<std::uint8_t> bytes((std::istreambuf_iterator<char>(f)), std::istreambuf_iterator<char>());
    fm_workbook_t* wb = nullptr;
    ASSERT_EQ(fm_workbook_load(bytes.data(), bytes.size(), nullptr, &wb), 0);
    // Manual mode reads the value the output file stores.
    ASSERT_EQ(fm_workbook_set_calc_mode(wb, FM_CALC_MODE_MANUAL), 0);
    fm_value_t v{};
    ASSERT_EQ(fm_sheet_get_value(wb, 0, 0, 1, &v), 0);
    EXPECT_EQ(v.kind, FM_VALUE_KIND_NUMBER);
    EXPECT_EQ(v.u.number, 2.0);
    fm_workbook_destroy(wb);
  }
}

TEST(FormulonCliEditCalc, RecalcSettlesLoadedCycleBeforeTheExplicitPass) {
  const std::string input = cycle_load_fixture_path("on_ca_c191029.xlsx");
  const std::string output = temp_path("edit_calc_recalc_output.xlsx");
  PathGuard output_guard(output);

  const CliRun result = run_cli({"recalc", "--quiet", input, "-o", output});
  ASSERT_EQ(result.exit_code, 0) << result.stderr_text;
  EXPECT_TRUE(cached_number_is(output, 0, 0, 23.0));
}

TEST(FormulonCliEditCalc, RecalcIterativeCountsTheSettingPass) {
  const std::string input = cycle_load_fixture_path("on_ca_c191029.xlsx");
  const std::string output = temp_path("edit_calc_recalc_iterative_output.xlsx");
  PathGuard output_guard(output);

  const CliRun result = run_cli({"recalc", "--iterative", "--quiet", input, "-o", output});
  ASSERT_EQ(result.exit_code, 0) << result.stderr_text;
  EXPECT_TRUE(cached_number_is(output, 0, 0, 25.0));
}
