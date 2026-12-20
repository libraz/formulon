//
// Save-time plan for the number-format records a styles part declares
// (`<numFmts>` / BrtFmt). The model is never touched.
//
// Excel's save declares, before the custom codes, the locale's code-carrying
// built-in ids that a cell xf uses, in its own table order: 5 6 7 8 42 41 44 43,
// then 23-26 under ja-JP, ko-KR, zh-CN and zh-TW and 63-66 under th-TH. A
// record the workbook loaded for a built-in id keeps its code; a used id
// without one takes the code the locale renders it with. Under ja-JP a cell xf
// on id 63 is saved on id 5.

#ifndef FORMULON_IO_NUM_FMT_SAVE_PLAN_H_
#define FORMULON_IO_NUM_FMT_SAVE_PLAN_H_

#include <cstdint>
#include <optional>
#include <string_view>
#include <vector>

#include "excel_profile.h"

namespace formulon {

class CellStyleSavePlan;
struct StylesTable;

namespace io {

class NumFmtSavePlan {
 public:
  /// One declared record: the id and the code it is written with.
  struct Record {
    std::uint16_t id = 0;
    std::string_view code;
  };

  /// The plan Excel's save under `profile` writes for `table`, whose cell xfs
  /// written are `style_plan`'s (null: every model cell xf).
  NumFmtSavePlan(const StylesTable& table, ExcelProfile profile, const CellStyleSavePlan* style_plan);

  /// The loaded records only, in load order: a styles part rebuilt from the
  /// model alone, with no profile to complete it.
  static NumFmtSavePlan loaded(const StylesTable& table);

  const std::vector<Record>& records() const noexcept { return records_; }

  /// The id a cell xf on `id` is written with.
  std::uint16_t cell_xf_id(std::uint16_t id) const noexcept;

 private:
  NumFmtSavePlan() = default;

  std::vector<Record> records_;
  std::optional<ExcelProfile> profile_;
};

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_NUM_FMT_SAVE_PLAN_H_
