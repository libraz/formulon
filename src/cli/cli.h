//
// `formulon_cli` shared command surface.
//
// The CLI is a single-binary tool that drives the engine through the
// stable C ABI declared in `c_api/formulon_c.h`. Each subcommand lives
// in its own translation unit (`eval_cmd.cpp`, `recalc_cmd.cpp`,
// `dump_cmd.cpp`, `paginate_cmd.cpp`); `main.cpp` parses `argv[1]`, dispatches to one of
// the handlers below, and translates the returned `fm_status_t` into a
// process exit code.
//
// All handlers accept the post-subcommand argument list (i.e.
// `argv[2..argc]` packaged as `string_view`s) and a pair of output
// streams so tests can inject in-memory streams. Stdout carries the
// command's primary output; stderr carries diagnostics and progress
// chatter.
//
// Error contract:
//   * `0` on success.
//   * Any value mirrored from `fm_status_t`: bound by `set_last_error`
//     in the C API, so the CLI surfaces the diagnostic by reading
//     `fm_get_last_error_message()` and prefixing with the subcommand name.
//   * `64` on a usage error (mirrors sysexits(3) `EX_USAGE`).
//   * `65` when the input text is malformed: a formula that does not parse.
//   * `66` when an input file is missing, unreadable or a directory.
//   * `73` when an output file cannot be created.
//   * `74` on an I/O error while reading or writing a stream, including a
//     closed pipe on stdout.
//   * Any other engine / binding failure, including an empty or corrupt
//     input workbook, maps to the stable generic-failure exit code `1`. The
//     detailed `fm_status_t` remains available in the diagnostic text; it is
//     never encoded in the process status, where it could collide after
//     POSIX truncation.
//
// An input path of `-` reads stdin to the end; `-o -` writes the workbook
// to stdout. `./-` names a file called `-`.

#ifndef FORMULON_CLI_CLI_H_
#define FORMULON_CLI_CLI_H_

#include <charconv>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <ostream>
#include <string>
#include <string_view>
#include <vector>

#include "c_api/formulon_c.h"
#include "cli/exit_codes.h"
#include "excel_profile.h"
#include "utils/date_time.h"
#include "utils/error.h"

namespace formulon {
namespace cli {

/// Argument list as packaged by `main`. The vector lifetime is bounded
/// by the call frame in `main`; handlers must not retain the views
/// across function boundaries.
using ArgList = std::vector<std::string_view>;

/// Writes the supported profile ids, comma-separated, from the engine's table.
inline void print_profile_ids(std::ostream& out) {
  const char* separator = "";
  for (const detail::ExcelProfileIdEntry& entry : detail::kExcelProfileIds) {
    out << separator << entry.id;
    separator = ", ";
  }
}

/// Writes the help lines of the value-taking shared options.
inline void print_shared_options(std::ostream& out) {
  out << "  --profile <id>        Excel profile for evaluation semantics\n"
      << "                        (default: " << excel_profile_id(default_excel_profile()) << ").\n"
      << "                        Profiles: see 'formulon profiles'\n"
      << "  --now <date[Thh:mm:ss]>\n"
      << "                        Pin the clock NOW, TODAY and relative date filters\n"
      << "                        read, as local wall time (e.g. 2026-10-09T09:30:00;\n"
      << "                        a bare date is midnight). Default: the host clock.\n";
}

/// The value-taking options every subcommand shares.
struct SharedOptions {
  std::optional<std::string_view> profile_id;
  std::optional<fm_civil_time_t> now;
};

/// Parses `YYYY-MM-DD` or `YYYY-MM-DDThh:mm:ss` into a wall-clock reading in
/// the range `fm_workbook_set_pinned_now` accepts.
inline bool parse_pinned_now(std::string_view text, fm_civil_time_t* out) {
  const auto field = [&](std::size_t pos, std::size_t len, std::int32_t* value) {
    if (pos + len > text.size()) {
      return false;
    }
    std::int32_t v = 0;
    for (std::size_t i = pos; i < pos + len; ++i) {
      if (text[i] < '0' || text[i] > '9') {
        return false;
      }
      v = v * 10 + (text[i] - '0');
    }
    *value = v;
    return true;
  };
  fm_civil_time_t t{};
  if (text.size() != 10 && text.size() != 19) {
    return false;
  }
  if (!field(0, 4, &t.year) || text[4] != '-' || !field(5, 2, &t.month) || text[7] != '-' || !field(8, 2, &t.day)) {
    return false;
  }
  if (text.size() == 19 && (text[10] != 'T' || !field(11, 2, &t.hour) || text[13] != ':' || !field(14, 2, &t.minute) ||
                            text[16] != ':' || !field(17, 2, &t.second))) {
    return false;
  }
  if (t.year < 1900 || t.month < 1 || t.month > 12 || t.day < 1 ||
      t.day > static_cast<std::int32_t>(date_time::days_in_month(t.year, static_cast<unsigned>(t.month))) ||
      t.hour > 23 || t.minute > 59 || t.second > 59) {
    return false;
  }
  *out = t;
  return true;
}

/// Parses `text` as a whole-string non-negative decimal integer: digits only,
/// no sign or whitespace, no overflow of `T`. `*out` is written on success only.
template <typename T>
bool parse_unsigned(std::string_view text, T* out) {
  T value{};
  const auto [end, ec] = std::from_chars(text.data(), text.data() + text.size(), value);
  if (ec != std::errc{} || end != text.data() + text.size()) {
    return false;
  }
  *out = value;
  return true;
}

/// Applies the shared clock option (`--now`) to a workbook.
inline fm_status_t apply_shared_clock(fm_workbook_t* workbook, const SharedOptions& options) {
  if (options.now.has_value()) {
    return fm_workbook_set_pinned_now(workbook, &*options.now);
  }
  return 0;
}

/// Applies the shared options to a freshly created workbook. A load takes the profile through its load options
/// instead, so no formula is dirtied by it.
inline fm_status_t apply_shared_options(fm_workbook_t* workbook, const SharedOptions& options) {
  if (options.profile_id.has_value()) {
    const std::string id(*options.profile_id);
    if (const fm_status_t rc = fm_workbook_set_profile_id(workbook, id.c_str()); rc != 0) {
      return rc;
    }
  }
  return apply_shared_clock(workbook, options);
}

/// Flushes a command's primary output and turns a stream failure into
/// `kExitIoError`. Commands must call this after emitting their
/// main result so exit status 0 means the complete result reached `out`.
inline int flush_output(std::ostream& out, std::ostream& err, std::string_view subcommand) {
  out.flush();
  if (out) {
    return 0;
  }
  err << "formulon: " << subcommand << ": failed to write output\n";
  return kExitIoError;
}

/// Prints the engine version line to `out`. The usage banner lists
/// `--version` alongside `-h | --help` as a common option, so every handler
/// short-circuits on it through this helper and the flag means the same
/// thing wherever it appears.
///
/// The version line is this invocation's primary output, so it goes through
/// `flush_output` like any other: a script reading `$(formulon --version)`
/// must not receive an empty string together with a success status.
inline int print_version(std::ostream& out, std::ostream& err) {
  const char* version = fm_get_version();
  out << "formulon " << (version != nullptr ? version : "") << '\n';
  return flush_output(out, err, "version");
}

/// Rewrites every `--opt=value` token as the two tokens `--opt`, `value`, so
/// the handlers parse one spelling. Tokens after `--` and the value slot of a
/// value-taking option are left verbatim. `=value` on a flag that takes no
/// value is a usage error; an unrecognized `--name=...` is left for the
/// handler to reject as an unknown flag. Returns false after writing the
/// diagnostic when the invocation is a usage error.
inline bool split_option_values(const ArgList& raw, std::string_view subcommand, std::vector<std::string>& storage,
                                ArgList& expanded, std::ostream& err) {
  constexpr std::string_view kValueOptions[] = {"--profile", "--now", "--repeat", "--threads", "--output",
                                                "--sheet",   "--in",  "--range",  "--format",  "--view"};
  constexpr std::string_view kFlagOptions[] = {"--json", "--iterative", "--quiet", "--local", "--help", "--version"};
  const auto contains = [](const auto& names, std::string_view name) {
    for (const std::string_view candidate : names) {
      if (candidate == name) {
        return true;
      }
    }
    return false;
  };
  storage.clear();
  storage.reserve(raw.size() * 2);
  for (std::size_t i = 0; i < raw.size(); ++i) {
    const std::string_view arg = raw[i];
    if (arg == "--") {
      for (; i < raw.size(); ++i) {
        storage.emplace_back(raw[i]);
      }
      break;
    }
    if (contains(kValueOptions, arg) || arg == "-o") {
      storage.emplace_back(arg);
      if (i + 1 < raw.size()) {
        storage.emplace_back(raw[++i]);
      }
      continue;
    }
    const std::size_t equals = arg.find('=');
    if (arg.substr(0, 2) == "--" && equals != std::string_view::npos) {
      const std::string_view name = arg.substr(0, equals);
      if (contains(kFlagOptions, name)) {
        err << "formulon: " << subcommand << ": " << name << " does not take a value\n";
        return false;
      }
      if (contains(kValueOptions, name)) {
        storage.emplace_back(name);
        storage.emplace_back(arg.substr(equals + 1));
        continue;
      }
    }
    storage.emplace_back(arg);
  }
  expanded.assign(storage.begin(), storage.end());
  return true;
}

/// Returns the value following the option at `index` and advances `index` over it. When the option is the last
/// argument, writes `formulon: <subcommand>: <flag> requires <what>` to `err` and returns nullopt; the caller
/// returns `kExitUsage`.
inline std::optional<std::string_view> take_option_value(const ArgList& args, std::size_t& index,
                                                         std::string_view subcommand, std::string_view flag,
                                                         std::string_view what, std::ostream& err) {
  if (index + 1 >= args.size()) {
    err << "formulon: " << subcommand << ": " << flag << " requires " << what << "\n";
    return std::nullopt;
  }
  return args[++index];
}

/// Outcome of `handle_common_option`.
enum class CommonOption {
  kNotCommon,  ///< The argument is not a shared option; the handler keeps parsing it.
  kConsumed,   ///< The argument was a shared option (`--`, or `--profile` / `--now` and its value).
  kExit,       ///< The invocation is finished; return `exit_code`.
};

/// Handles the options every subcommand shares: `--` (ends option parsing,
/// recorded in `options_ended`), `-h | --help` (prints `print_usage_fn` to
/// `out`), `--version`, `--profile <id>` and `--now <date[Thh:mm:ss]>`. A
/// value-taking option is validated, stored in `shared`, and advances `index`
/// over its value; repeating it replaces the previous value. Once
/// `options_ended` is set nothing is shared.
inline CommonOption handle_common_option(const ArgList& args, std::size_t& index, bool& options_ended,
                                         SharedOptions& shared, void (*print_usage_fn)(std::ostream&),
                                         std::string_view subcommand, std::ostream& out, std::ostream& err,
                                         int& exit_code) {
  const std::string_view arg = args[index];
  if (options_ended) {
    return CommonOption::kNotCommon;
  }
  if (arg == "--") {
    options_ended = true;
    return CommonOption::kConsumed;
  }
  if (arg == "-h" || arg == "--help") {
    print_usage_fn(out);
    exit_code = flush_output(out, err, subcommand);
    return CommonOption::kExit;
  }
  if (arg == "--version") {
    exit_code = print_version(out, err);
    return CommonOption::kExit;
  }
  if (arg == "--profile") {
    const std::optional<std::string_view> taken =
        take_option_value(args, index, subcommand, "--profile", "a value", err);
    if (!taken.has_value()) {
      exit_code = kExitUsage;
      return CommonOption::kExit;
    }
    const std::string_view value = *taken;
    ExcelProfile parsed{};
    if (!parse_excel_profile_id(value, &parsed)) {
      err << "formulon: " << subcommand << ": invalid Excel profile id '" << value << "'\n"
          << "formulon: " << subcommand << ": supported ids: ";
      print_profile_ids(err);
      err << "\n";
      exit_code = kExitUsage;
      return CommonOption::kExit;
    }
    shared.profile_id = value;
    return CommonOption::kConsumed;
  }
  if (arg == "--now") {
    fm_civil_time_t now{};
    if (index + 1 >= args.size() || !parse_pinned_now(args[index + 1], &now)) {
      err << "formulon: " << subcommand << ": --now requires a date YYYY-MM-DD or YYYY-MM-DDThh:mm:ss"
          << " from 1900-01-01 to 9999-12-31\n";
      exit_code = kExitUsage;
      return CommonOption::kExit;
    }
    shared.now = now;
    ++index;
    return CommonOption::kConsumed;
  }
  return CommonOption::kNotCommon;
}

/// Vets a non-option argument for a command taking exactly one positional
/// operand named `noun`. Returns true when `arg` may be stored; otherwise
/// writes the diagnostic and returns false, and the caller returns `kExitUsage`.
/// A lone `-` is an operand only when `allow_dash` is set (an input path that
/// stands for stdin).
inline bool accept_positional(std::string_view arg, bool options_ended, bool already_seen, std::string_view subcommand,
                              std::string_view noun, std::ostream& err, bool allow_dash = false) {
  if (!options_ended && !arg.empty() && arg[0] == '-' && !(allow_dash && arg == "-")) {
    err << "formulon: " << subcommand << ": unknown flag '" << arg << "'\n";
    return false;
  }
  if (already_seen) {
    err << "formulon: " << subcommand << ": only one " << noun << " may be supplied\n";
    return false;
  }
  return true;
}

/// `accept_positional`, then stores `arg` in `slot`. Returns false after writing the diagnostic.
inline bool take_positional(std::optional<std::string>& slot, std::string_view arg, bool options_ended,
                            std::string_view subcommand, std::string_view noun, std::ostream& err,
                            bool allow_dash = false) {
  if (!accept_positional(arg, options_ended, slot.has_value(), subcommand, noun, err, allow_dash)) {
    return false;
  }
  slot.emplace(arg);
  return true;
}

/// Reports the missing positional operand, prints the usage text, and returns `kExitUsage`.
inline int missing_positional(std::string_view subcommand, std::string_view noun, void (*print_usage_fn)(std::ostream&),
                              std::ostream& err) {
  err << "formulon: " << subcommand << ": missing " << noun << "\n";
  print_usage_fn(err);
  return kExitUsage;
}

/// Walks `args`, handling the shared options through `handle_common_option` and passing every other argument to
/// `handle(arg, index, options_ended)`. The callback consumes the argument (advancing `index` over a value it takes)
/// and returns false after writing a usage diagnostic. Returns the exit code that ends the invocation early, or
/// nullopt when every argument was parsed.
template <typename ArgHandler>
std::optional<int> parse_arguments(const ArgList& args, SharedOptions& shared, void (*print_usage_fn)(std::ostream&),
                                   std::string_view subcommand, std::ostream& out, std::ostream& err,
                                   ArgHandler&& handle) {
  bool options_ended = false;
  int exit_code = 0;
  for (std::size_t i = 0; i < args.size(); ++i) {
    switch (handle_common_option(args, i, options_ended, shared, print_usage_fn, subcommand, out, err, exit_code)) {
      case CommonOption::kConsumed:
        continue;
      case CommonOption::kExit:
        return exit_code;
      case CommonOption::kNotCommon:
        break;
    }
    if (!handle(args[i], i, options_ended)) {
      return kExitUsage;
    }
  }
  return std::nullopt;
}

/// `eval` handler: evaluate a single formula on a fresh empty workbook.
///
/// `args` carries the post-`eval` arguments. The first non-flag argument
/// is the formula text (with or without a leading `=`); a lone `-` reads it
/// from stdin.
///
/// Supported flags: the common options above, `--json`, `--repeat N` (re-evaluate `N` times and
/// report timing on stderr for every `N` the flag accepts, including 1),
/// `--local` (the formula is spelled in the profile's locale), `--in FILE`
/// (evaluate at A1 of a sheet of that workbook, `-` for stdin) with `--sheet
/// NAME|INDEX`, `-h | --help`, and `--` to end option parsing before a
/// formula beginning with `-`.
///
/// A formula that does not parse exits `65` with `formulon: eval: <message>
/// at <line>:<column>` on stderr and nothing on stdout. A cell-level Excel
/// error such as `#DIV/0!` is a result and exits `0`.
///
/// Plain output is a TAB-separated grid of exactly `rows` lines with
/// `cols` fields each, so cell payloads are escaped the way `dump`
/// escapes them and an embedded newline or TAB cannot forge a record.
///
/// `--json` prints `{"format":1,"rows":[[cell,...],...]}`: a row-major array
/// of arrays of `{"kind": ..., "value": ...}` objects, one inner array per
/// row. A scalar result is a single 1x1 grid.
int run_eval(const ArgList& args, std::ostream& out, std::ostream& err);

/// `recalc` handler: load `.xlsx`, recalc, save to `--output`.
///
/// `args` carries the post-`recalc` arguments. The first non-flag
/// argument is the input path.
///
/// Supported flags: the common options above, `-o | --output PATH` (required; `-` writes to stdout),
/// `--format xlsx|xlsb` (required unless the extension is `.xlsx` or `.xlsb`), `--iterative`
/// (enable iterative calc), `--threads N` (opt in to parallel recalc with
/// an inclusive 0..8 worker setting), `--quiet`, `-h | --help`, and `--` to
/// end option parsing before the input path. All options, including `-o`,
/// must precede `--`; omitting `--threads` preserves the serial recalc
/// contract.
int run_recalc(const ArgList& args, std::ostream& out, std::ostream& err);

/// `dump` handler: print workbook contents in a diff-friendly form.
///
/// `args` carries the post-`dump` arguments. The first non-flag argument
/// is the input path.
///
/// Supported flags: the common options above, `--view formulas|values|sheets|metadata`
/// (default `formulas`), `-h | --help`, and `--` to end
/// option parsing before an input path. `--sheet NAME|INDEX` and `--range
/// A1:B2` narrow the `formulas` and `values` views. The workbook opens with manual
/// calculation, so only the `values` view recalculates. `--json` prints the selected view as
/// one JSON object with a top-level `"format":1`.
int run_dump(const ArgList& args, std::ostream& out, std::ostream& err);

/// `paginate` handler: resolve the print geometry of one worksheet.
///
/// Supported flags: the common options above, `--sheet NAME|INDEX` (a name or
/// a 0-based index, default 0), `--json` (one JSON object with the sheet's page ranges),
/// and `--` to end option parsing before an input path.
int run_paginate(const ArgList& args, std::ostream& out, std::ostream& err);

/// `profiles` handler: print every supported Excel profile id, one per line
/// (or as one JSON object with `--json`).
int run_profiles(const ArgList& args, std::ostream& out, std::ostream& err);

/// Prints the top-level usage banner to `out`. Requested help is a
/// primary output too, so the banner is flushed through `flush_output`
/// and a closed stdout fails the invocation instead of exiting `0`.
int print_usage(std::ostream& out, std::ostream& err);

}  // namespace cli
}  // namespace formulon

#endif  // FORMULON_CLI_CLI_H_
