#ifndef FORMULON_TESTS_ORACLE_CAPTURE_CLOCK_H_
#define FORMULON_TESTS_ORACLE_CAPTURE_CLOCK_H_

#include <cstdio>
#include <string>

#include "tests/oracle/json_reader.h"
#include "utils/date_time.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon::tests::oracle {

/// The capture time a golden's `record` states as `generated_at` ("2026-10-10T13:23:35Z"). A comparison runs under
/// this clock, since a date text without a year takes the current one. A missing or malformed time is an error: the
/// host clock would let the comparison pass or fail with the date of the run.
inline Expected<date_time::CivilTime, Error> capture_clock(const JsonValue& record) {
  const JsonValue* stamp = record.find("generated_at");
  if (stamp == nullptr || !stamp->is_string()) {
    return make_error(FormulonErrorCode::kInvalidArgument, "the golden states no 'generated_at' time");
  }
  date_time::CivilTime out{};
  if (std::sscanf(stamp->as_string().c_str(), "%d-%u-%uT%u:%u:%u", &out.date.y, &out.date.m, &out.date.d, &out.time.h,
                  &out.time.m, &out.time.s) != 6) {
    return make_error(FormulonErrorCode::kInvalidArgument, "malformed 'generated_at' time: " + stamp->as_string());
  }
  return out;
}

}  // namespace formulon::tests::oracle

#endif  // FORMULON_TESTS_ORACLE_CAPTURE_CLOCK_H_
