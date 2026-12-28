#include <array>
#include <fstream>
#include <string>
#include <string_view>

#include "cli_test_support.h"

namespace {

struct ProfileCase {
  const char* id;
  const char* expected;
};

constexpr std::array<ProfileCase, 4> kProfiles = {{
    {"win-365-ja_JP", "¥1,235"},
    {"mac-365-ja_JP", "¥1,235"},
    {"win-365-en_US", "$1,234.50"},
    {"mac-365-en_US", "$1,234.50"},
}};

bool write_formula_fixture(const std::string& path, const char* formula, bool manual = false) {
  fm_workbook_t* workbook = nullptr;
  if (fm_workbook_create_default(&workbook) != 0) {
    return false;
  }
  const bool formula_set = (!manual || fm_workbook_set_calc_mode(workbook, FM_CALC_MODE_MANUAL) == 0) &&
                           fm_sheet_set_formula(workbook, 0, 0, 0, formula) == 0;
  std::uint8_t* bytes = nullptr;
  std::size_t length = 0;
  const bool saved = formula_set && fm_workbook_save(workbook, FM_WORKBOOK_FORMAT_XLSX, &bytes, &length) == 0;
  bool wrote = false;
  if (saved) {
    std::ofstream output(path, std::ios::binary | std::ios::trunc);
    if (output) {
      output.write(reinterpret_cast<const char*>(bytes), static_cast<std::streamsize>(length));
      wrote = output.good();
    }
  }
  fm_buffer_destroy(bytes);
  fm_workbook_destroy(workbook);
  return saved && wrote;
}

std::string first_cell_text(const std::string& path) {
  std::ifstream input(path, std::ios::binary);
  if (!input) {
    return {};
  }
  const std::vector<std::uint8_t> bytes((std::istreambuf_iterator<char>(input)), std::istreambuf_iterator<char>());
  fm_workbook_t* workbook = nullptr;
  if (fm_workbook_load(bytes.data(), bytes.size(), nullptr, &workbook) != 0) {
    return {};
  }
  // Stored values only: an automatic read would recalculate under the default profile and clock.
  if (fm_workbook_set_calc_mode(workbook, FM_CALC_MODE_MANUAL) != 0) {
    fm_workbook_destroy(workbook);
    return {};
  }
  std::size_t cell_count = 0;
  std::uint32_t row = 0;
  std::uint32_t col = 0;
  fm_value_t value{};
  const bool read = fm_sheet_get_cell_count(workbook, 0, &cell_count) == 0 && cell_count != 0 &&
                    fm_sheet_get_cell_at(workbook, 0, 0, &row, &col, nullptr, &value) == 0;
  const std::string text =
      read && value.kind == FM_VALUE_KIND_TEXT && value.u.text != nullptr ? value.u.text : std::string{};
  fm_workbook_destroy(workbook);
  return text;
}

}  // namespace

using namespace formulon::cli_test;

TEST(FormulonCli, ProfileFlagSelectsCurrencyForEval) {
  for (const ProfileCase& profile : kProfiles) {
    const CliRun result = run_cli({"eval", "--profile", profile.id, "=DOLLAR(1234.5)"});
    EXPECT_EQ(result.exit_code, 0) << profile.id << " stderr=" << result.stderr_text;
    EXPECT_EQ(result.stdout_text, std::string(profile.expected) + '\n') << profile.id;
  }
}

TEST(FormulonCli, ProfileFlagOmittedUsesEnglishDefault) {
  const CliRun result = run_cli({"eval", "=DOLLAR(1234.5)"});
  ASSERT_EQ(result.exit_code, 0) << result.stderr_text;
  EXPECT_EQ(result.stdout_text, "$1,234.50\n");
}

TEST(FormulonCli, ProfileFlagAppliesAfterRecalcLoad) {
  const std::string input = temp_path("profile_recalc_input.xlsx");
  PathGuard input_guard(input);
  ASSERT_TRUE(write_formula_fixture(input, "=DOLLAR(1234.5)"));

  for (const ProfileCase& profile : kProfiles) {
    const std::string output = temp_path(std::string("profile_recalc_output_") + profile.id + ".xlsx");
    PathGuard output_guard(output);
    const CliRun result = run_cli({"recalc", "--profile", profile.id, input, "-o", output, "--quiet"});
    ASSERT_EQ(result.exit_code, 0) << profile.id << " stderr=" << result.stderr_text;
    EXPECT_EQ(first_cell_text(output), profile.expected) << profile.id;
  }
}

// --profile is applied at load, so a manual-calculation book keeps the file's cached values: its formula is not
// stale, and the values view shows what the file stores.
TEST(FormulonCli, ProfileFlagKeepsAManualBookCached) {
  const std::string input = temp_path("profile_manual_input.xlsx");
  PathGuard input_guard(input);
  ASSERT_TRUE(write_formula_fixture(input, "=DOLLAR(1234.5)", /*manual=*/true));

  for (const ProfileCase& profile : kProfiles) {
    const CliRun result = run_cli({"dump", "--profile", profile.id, "--view", "values", input});
    ASSERT_EQ(result.exit_code, 0) << profile.id << " stderr=" << result.stderr_text;
    EXPECT_NE(result.stdout_text.find("$1,234.50"), std::string::npos) << profile.id;
  }
}

// recalc recomputes every formula, so a manual-calculation book is computed under the profile.
TEST(FormulonCli, ProfileFlagRecalcComputesAManualBookUnderTheProfile) {
  const std::string input = temp_path("profile_manual_recalc_input.xlsx");
  PathGuard input_guard(input);
  ASSERT_TRUE(write_formula_fixture(input, "=DOLLAR(1234.5)", /*manual=*/true));

  for (const ProfileCase& profile : kProfiles) {
    const std::string output = temp_path(std::string("profile_manual_output_") + profile.id + ".xlsx");
    PathGuard output_guard(output);
    const CliRun result = run_cli({"recalc", "--profile", profile.id, input, "-o", output, "--quiet"});
    ASSERT_EQ(result.exit_code, 0) << profile.id << " stderr=" << result.stderr_text;
    EXPECT_EQ(first_cell_text(output), profile.expected) << profile.id;
  }
}

// --profile is applied at load, so a book saved with the current calcId keeps
// the file's cached values in the values view under every profile.
TEST(FormulonCli, ProfileFlagKeepsAnAutomaticBookCached) {
  const std::string input = temp_path("profile_dump_input.xlsx");
  PathGuard input_guard(input);
  ASSERT_TRUE(write_formula_fixture(input, "=DOLLAR(1234.5)"));

  for (const ProfileCase& profile : kProfiles) {
    const CliRun result = run_cli({"dump", "--profile", profile.id, "--view", "values", input});
    ASSERT_EQ(result.exit_code, 0) << profile.id << " stderr=" << result.stderr_text;
    EXPECT_NE(result.stdout_text.find("$1,234.50"), std::string::npos) << profile.id;
  }
}

TEST(FormulonCli, ProfileFlagIsAcceptedByPaginate) {
  const std::string input = temp_path("profile_paginate_input.xlsx");
  PathGuard input_guard(input);
  ASSERT_TRUE(write_fixture_workbook(input));

  for (const ProfileCase& profile : kProfiles) {
    const CliRun result = run_cli({"paginate", "--profile", profile.id, input});
    EXPECT_EQ(result.exit_code, 0) << profile.id << " stderr=" << result.stderr_text;
  }
}

TEST(FormulonCli, ProfileFlagRejectsInvalidAndMissingValue) {
  for (const char* command : {"eval", "recalc", "dump", "paginate"}) {
    const CliRun missing = run_cli({command, "--profile"});
    EXPECT_EQ(missing.exit_code, 64) << command << " stderr=" << missing.stderr_text;
    EXPECT_NE(missing.stderr_text.find("--profile requires a profile id"), std::string::npos) << command;

    const CliRun invalid = run_cli({command, "--profile", "unknown-profile"});
    EXPECT_EQ(invalid.exit_code, 64) << command << " stderr=" << invalid.stderr_text;
    EXPECT_NE(invalid.stderr_text.find("invalid Excel profile id"), std::string::npos) << command;
  }
}

TEST(FormulonCli, ProfileFlagStopsAtTerminator) {
  const CliRun result = run_cli({"eval", "--", "--profile"});
  EXPECT_EQ(result.exit_code, 0) << result.stderr_text;
  EXPECT_FALSE(result.stdout_text.empty());
}

TEST(FormulonCli, LastProfileFlagWins) {
  const CliRun result =
      run_cli({"eval", "--profile", "win-365-en_US", "--profile", "win-365-ja_JP", "=DOLLAR(1234.5)"});
  ASSERT_EQ(result.exit_code, 0) << result.stderr_text;
  EXPECT_EQ(result.stdout_text, "¥1,235\n");
}

TEST(FormulonCli, ProfileFlagAppearsInTopAndSubcommandHelp) {
  const std::array<const char*, 4> commands = {"eval", "recalc", "dump", "paginate"};

  const CliRun top = run_cli({"--help"});
  ASSERT_EQ(top.exit_code, 0) << top.stderr_text;
  EXPECT_NE(top.stdout_text.find("--profile <id>"), std::string::npos);
  EXPECT_NE(top.stdout_text.find("Profiles: see 'formulon profiles'"), std::string::npos);

  for (const char* command : commands) {
    const CliRun help = run_cli({command, "--help"});
    ASSERT_EQ(help.exit_code, 0) << command << " stderr=" << help.stderr_text;
    EXPECT_NE(help.stdout_text.find("--profile <id>"), std::string::npos) << command;
    EXPECT_NE(help.stdout_text.find("Profiles: see 'formulon profiles'"), std::string::npos) << command;
  }
}

TEST(FormulonCli, NowFlagPinsTheClockForEval) {
  const CliRun stamped = run_cli({"eval", "--now", "2026-10-09T09:30:00", "=TEXT(NOW(),\"yyyy-mm-dd hh:mm:ss\")"});
  ASSERT_EQ(stamped.exit_code, 0) << stamped.stderr_text;
  EXPECT_EQ(stamped.stdout_text, "2026-10-09 09:30:00\n");

  const CliRun bare_date = run_cli({"eval", "--now", "2026-10-09", "=NOW()-TODAY()"});
  ASSERT_EQ(bare_date.exit_code, 0) << bare_date.stderr_text;
  EXPECT_EQ(bare_date.stdout_text, "0\n");
}

TEST(FormulonCli, NowFlagRejectsValuesOutsideTheCalendar) {
  for (const char* value : {"2026-13-01", "2026-02-30", "1899-12-31", "2026-10-09 09:30:00", "2026-10-09T24:00:00",
                            "26-10-09", "2026-10-09T09:30"}) {
    const CliRun result = run_cli({"eval", "--now", value, "=NOW()"});
    EXPECT_EQ(result.exit_code, 64) << value;
    EXPECT_NE(result.stderr_text.find("--now requires"), std::string::npos) << value;
  }
  const CliRun missing = run_cli({"eval", "=NOW()", "--now"});
  EXPECT_EQ(missing.exit_code, 64);
}

TEST(FormulonCli, NowFlagPinsTheClockForRecalc) {
  const std::string input = temp_path("now_recalc_input.xlsx");
  const std::string output = temp_path("now_recalc_output.xlsx");
  ASSERT_TRUE(write_formula_fixture(input, "=TEXT(TODAY(),\"yyyy-mm-dd\")"));
  const CliRun result = run_cli({"recalc", "--now", "2031-02-28", input, "-o", output, "--quiet"});
  ASSERT_EQ(result.exit_code, 0) << result.stderr_text;
  EXPECT_EQ(first_cell_text(output), "2031-02-28");
}
