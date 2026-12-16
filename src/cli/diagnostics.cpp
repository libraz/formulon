
#include "cli/diagnostics.h"

#include <cstdint>
#include <initializer_list>
#include <ostream>
#include <string_view>
#include <vector>

#include "c_api/formulon_c.h"

namespace formulon {
namespace cli {

namespace {

// The non-zero entries of `all`, in order. A zero counter is the normal case
// and listing it would bury the one number the user needs to act on.
std::vector<LossCounter> nonzero(std::initializer_list<LossCounter> all) {
  std::vector<LossCounter> counters;
  for (const LossCounter& c : all) {
    if (c.count != 0U) {
      counters.push_back(c);
    }
  }
  return counters;
}

// The XLSB half of the load counters: lossy Ptg recovery and parts the
// reader could not decode. Zero for every `.xlsx` load.
std::vector<LossCounter> xlsb_read_counters(const fm_read_diagnostics_info_t& d) {
  return nonzero({
      {"undecoded_formula_count", d.undecoded_formula_count},
      {"undecoded_defined_name_count", d.undecoded_defined_name_count},
      {"undecoded_part_count", d.undecoded_part_count},
  });
}

// The OOXML half of the same load counters: presentation-overlay entries
// dropped for an unusable reference, and an unrecognised workbook content
// type. Zero for every `.xlsb` load.
std::vector<LossCounter> ooxml_read_counters(const fm_read_diagnostics_info_t& d) {
  return nonzero({
      {"skipped_feature_count", d.skipped_feature_count},
      {"unknown_content_type_count", d.unknown_content_type_count},
  });
}

// Writes `; name=value` for each counter.
void emit_counters(std::ostream& err, const std::vector<LossCounter>& counters) {
  for (const LossCounter& c : counters) {
    err << "; " << c.name << '=' << c.count;
  }
}

void emit_read_warning(std::ostream& err, std::string_view subcommand, const char* format,
                       const std::vector<LossCounter>& counters) {
  if (counters.empty()) {
    return;
  }
  err << "formulon: " << subcommand << ": warning: " << format << " read diagnostics";
  emit_counters(err, counters);
  err << '\n';
}

// Writes the most recent `fm_*` diagnostic, with its context when present, as one line.
void emit_last_error(std::ostream& err, std::string_view subcommand) {
  err << "formulon: " << subcommand << ": " << fm_get_last_error_message();
  const char* ctx = fm_get_last_error_context();
  if (ctx != nullptr && ctx[0] != '\0') {
    err << " (" << ctx << ')';
  }
  err << '\n';
}

}  // namespace

fm_status_t emit_read_diagnostics(const fm_workbook_t* wb, std::ostream& err, std::string_view subcommand) {
  fm_read_diagnostics_info_t diagnostics = FM_STRUCT_INIT(fm_read_diagnostics_info_t);
  if (auto rc = fm_workbook_get_diagnostics(wb, &diagnostics); rc != 0) {
    return rc;
  }
  emit_read_warning(err, subcommand, "XLSB", xlsb_read_counters(diagnostics));
  emit_read_warning(err, subcommand, "OOXML", ooxml_read_counters(diagnostics));
  return 0;
}

void emit_write_diagnostics(std::ostream& err, std::string_view subcommand, fm_workbook_format_t format,
                            const fm_save_diagnostics_info_t& d) {
  const std::vector<LossCounter> counters = write_loss_counters(d);
  if (counters.empty()) {
    return;
  }
  err << "formulon: " << subcommand << ": warning: " << (format == FM_WORKBOOK_FORMAT_XLSB ? "XLSB" : "OOXML")
      << " write diagnostics";
  emit_counters(err, counters);
  // A dropped part also drops the relationship pointing at it, so the two
  // numbers above can describe one loss twice. Say so rather than leaving
  // the reader to add them up.
  if (d.dropped_part_count != 0U && d.dropped_relationship_count != 0U) {
    err << " (a dropped part also drops its relationship; these may describe the same loss)";
  }
  err << '\n';
}

std::vector<LossCounter> read_loss_counters(const fm_read_diagnostics_info_t& d) {
  std::vector<LossCounter> counters = xlsb_read_counters(d);
  const std::vector<LossCounter> ooxml = ooxml_read_counters(d);
  counters.insert(counters.end(), ooxml.begin(), ooxml.end());
  return counters;
}

std::vector<LossCounter> write_loss_counters(const fm_save_diagnostics_info_t& d) {
  return nonzero({
      {"downgraded_formula_count", d.downgraded_formula_count},
      {"deferred_feature_count", d.deferred_feature_count},
      {"dropped_part_count", d.dropped_part_count},
      {"dropped_relationship_count", d.dropped_relationship_count},
      {"renumbered_part_count", d.renumbered_part_count},
  });
}

int fail_with_last_error(std::ostream& err, std::string_view subcommand, int exit_code) {
  emit_last_error(err, subcommand);
  return exit_code;
}

}  // namespace cli
}  // namespace formulon
