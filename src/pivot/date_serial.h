// Shared validation for Excel date serials used by pivot grouping and filters.

#ifndef FORMULON_PIVOT_DATE_SERIAL_H_
#define FORMULON_PIVOT_DATE_SERIAL_H_

#include <array>
#include <cmath>
#include <string>

#include "utils/date_time.h"
#include "utils/number_text.h"

namespace formulon::pivot {

/// Excel's maximum supported date serial (9999-12-31). Fractions on that day
/// remain valid.
inline constexpr double last_valid_date_serial(bool date1904) noexcept {
  return date_time::max_date_serial(date1904);
}

using date_time::is_valid_date_serial;

/// Days before each month in a leap year, with the year length as the last entry: a days group numbers 2/29
/// as day 60 in every year, so 3/1 is day 61 whether or not the year has a 2/29.
inline constexpr std::array<unsigned, 13> kLeapDaysBefore{0U,   31U,  60U,  91U,  121U, 152U, 182U,
                                                          213U, 244U, 274U, 305U, 335U, 366U};

/// Appends `ymd` and the seconds into its day as `YYYY-MM-DDTHH:MM:SS`.
inline void append_iso_datetime(std::string& out, const date_time::YMD& ymd, long long seconds) {
  append_padded(out, ymd.y, 4);
  out.push_back('-');
  append_padded(out, ymd.m, 2);
  out.push_back('-');
  append_padded(out, ymd.d, 2);
  out.push_back('T');
  append_padded(out, seconds / 3600, 2);
  out.push_back(':');
  append_padded(out, seconds / 60 % 60, 2);
  out.push_back(':');
  append_padded(out, seconds % 60, 2);
}

}  // namespace formulon::pivot

#endif  // FORMULON_PIVOT_DATE_SERIAL_H_
