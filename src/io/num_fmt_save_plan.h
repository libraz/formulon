//
// Save-time plan for the number-format records a styles part declares
// (`<numFmts>` / BrtFmt) and the ids cell and named-style xfs are written
// with. The model is never touched.
//
// Excel's save declares, before the custom codes, the locale's code-carrying
// built-in ids that a cell xf uses, in its own table order: 5 6 7 8 42 41 44 43,
// then 23-26 under ja-JP, ko-KR, zh-CN and zh-TW and 63-66 under th-TH, each
// with the code the locale renders it with. Under ja-JP a cell xf on id 63 is
// saved on id 5.
//
// A record read from a file is rewritten as Excel's load and save rewrite it:
// a code equal to the locale's rendering of a built-in moves its xfs to that
// id; a built-in id with another code becomes a custom; customs are renumbered
// from the locale's base in load order, equal codes sharing one id, literals
// escaped, and one no xf uses takes its id but is not saved. Cell and
// named-style xfs follow the moved ids alike. A dxf's number format read from
// a file takes the next id after the customs.
// A record the API added and a built-in id a named style uses keep their id
// and code, and a book whose pivots or retained parts may name a format id
// keeps every record.

#ifndef FORMULON_IO_NUM_FMT_SAVE_PLAN_H_
#define FORMULON_IO_NUM_FMT_SAVE_PLAN_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <vector>

#include "excel_profile.h"

namespace formulon {

class CellStyleSavePlan;
class Workbook;
struct DifferentialFormat;
struct StylesTable;

namespace io {

/// `code` with each literal Excel's save escapes prefixed with `\`: `-`, space,
/// `(` and `)` in any section and `.` in a date or time section, outside quoted
/// text, brackets and the character after `\`, `!`, `_` or `*`. An escaped code
/// is returned unchanged.
std::string escape_num_fmt_literals(std::string_view code);

class NumFmtSavePlan {
 public:
  /// One declared record: the id and the code it is written with.
  struct Record {
    std::uint16_t id = 0;
    std::string code;
  };

  /// The plan Excel's save under the workbook's profile writes, whose cell xfs
  /// written are `style_plan`'s (null: every model cell xf).
  NumFmtSavePlan(const Workbook& workbook, const CellStyleSavePlan* style_plan);

  /// The loaded records only, in load order: a styles part rebuilt from the
  /// model alone, with no profile to complete it.
  static NumFmtSavePlan loaded(const StylesTable& table);

  const std::vector<Record>& records() const noexcept { return records_; }

  /// The id a cell or named-style xf on `id` is written with.
  std::uint16_t xf_num_fmt_id(std::uint16_t id) const noexcept;

  /// The id and code the number format of `dxf`, the model dxf at `index`, is written with.
  Record dxf_num_fmt(std::size_t index, const DifferentialFormat& dxf) const;

 private:
  NumFmtSavePlan() = default;

  std::vector<Record> records_;
  std::unordered_map<std::uint16_t, std::uint16_t> moved_;
  std::unordered_map<std::size_t, Record> dxf_num_fmts_;
  std::optional<ExcelProfile> profile_;
};

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_NUM_FMT_SAVE_PLAN_H_
