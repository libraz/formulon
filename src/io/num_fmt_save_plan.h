//
// Save-time plan for the number-format records a styles part declares
// (`<numFmts>` / BrtFmt) and the ids cell and named-style xfs are written
// with. The model is never touched.
//
// Excel's save declares, before the custom codes, the locale's code-carrying
// built-in ids that a cell xf uses, in its own table order: 5 6 7 8 42 41 44 43,
// then 23-26 under ja-JP, ko-KR, zh-CN and zh-TW and 63-66 under th-TH, each
// with the code the locale renders it with. A cell xf on a built-in id no
// record names is saved on the id Excel writes for it in the locale (under
// ja-JP 27 on 57 and 63 on 5, under en-US 23 on 0 and 27 on 14).
//
// A record read from a file is rewritten as Excel's load and save rewrite it:
// a code equal to the locale's rendering of built-ins moves its xfs to one
// such id (under ja-JP the highest it shows as its own, elsewhere the lowest); a built-in id with another code becomes
// a custom; customs are renumbered from the locale's base in load order, equal codes sharing one id, literals escaped,
// and one no xf uses takes its id but is not saved. Cell and named-style xfs follow the moved ids alike, and cell xfs
// that then write alike merge (`moved_ids` feeds the cell-style plan). A dxf's number format read from a file joins the
// same table: a code equal to an entry of the locale's format list (ja-JP, en-US) is written on that entry's position
// with its own code, a custom's code takes its id, any other code the next id after the customs. A custom the API added
// is renumbered with them, after the loaded ones, without folding, and saved even when no xf uses it; a built-in id the
// API added keeps its id, and a book whose pivots or retained parts may name a format id keeps every record's id; a
// custom code kept on its id, a dxf's included, is written with its literals escaped.
//
// The ids are planned on construction; `declare_records` then lists the
// records the written xfs use.

#ifndef FORMULON_IO_NUM_FMT_SAVE_PLAN_H_
#define FORMULON_IO_NUM_FMT_SAVE_PLAN_H_

#include <cstddef>
#include <cstdint>
#include <map>
#include <optional>
#include <set>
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

/// `code` with each literal Excel's save escapes prefixed with `\`, outside
/// quoted text, brackets and the character after `\`, `_` or `*`: `-`, `+`
/// (not after an exponent's `E`), space, `(`, `)`, `$`, `~` and `!` in any
/// section, `.` in a date or time section other than the point before
/// fractional seconds (`ss.0`), and a letter other than `E` / `e`
/// or a currency sign (`¢ £ ¥ ₩ € ₹ ＄ ￥`) in a number section; also `,` in a
/// date, time or text section, `:` leading a date section before its token or
/// in the text section, `%` after General, `x` after `!` in a date section
/// (not under it-IT), and a digit 1-9 after a `0` in a number section of bare
/// characters holding no `.`, `/` or exponent. A text section of General alone is dropped. Other bare
/// non-ASCII characters (any non-ASCII in a date or time section), except Thai
/// letters (not the baht sign) and the CJK AM/PM tokens, take the form `locale`'s save gives each
/// one, quoted or escaped on its own or left bare, as measured per locale; a
/// character not measured there is quoted under ja-JP, escaped under en-US and
/// left bare elsewhere. th-TH also keeps `t` bare in a number section. An
/// escaped code is returned unchanged.
std::string escape_num_fmt_literals(std::string_view code, ExcelLocale locale);

/// Whether one section of a code holds a date or time token outside quoted text, brackets and escaped pairs; `A/P`
/// and the weekday `aaa` count.
bool num_fmt_section_is_date_time(std::string_view section);

class NumFmtSavePlan {
 public:
  /// One declared record: the id and the code it is written with.
  struct Record {
    std::uint16_t id = 0;
    std::string code;
  };

  /// The ids Excel's save under the workbook's profile gives the workbook's
  /// number formats; no record is declared until `declare_records`.
  explicit NumFmtSavePlan(const Workbook& workbook);

  /// Declares the records the cell and named-style xfs `style_plan` writes use
  /// (null: every model xf). `workbook` is the one the plan was built from.
  void declare_records(const Workbook& workbook, const CellStyleSavePlan* style_plan);

  /// The loaded records only, in load order: a styles part rebuilt from the
  /// model alone, with no profile to complete it.
  static NumFmtSavePlan loaded(const StylesTable& table);

  const std::vector<Record>& records() const noexcept { return records_; }

  /// The id a cell or named-style xf on `id` is written with.
  std::uint16_t xf_num_fmt_id(std::uint16_t id) const noexcept;

  /// Every xf id the save writes as another id, mapped to that id.
  const std::unordered_map<std::uint32_t, std::uint32_t>& moved_ids() const noexcept { return moved_; }

  /// The id and code the number format of `dxf`, the model dxf at `index`, is written with.
  Record dxf_num_fmt(std::size_t index, const DifferentialFormat& dxf) const;

 private:
  NumFmtSavePlan() = default;

  std::vector<Record> records_;
  std::unordered_map<std::uint32_t, std::uint32_t> moved_;
  // By model dxf index; empty: the dxf's own id and code.
  std::vector<std::optional<Record>> dxf_num_fmts_;
  // Renumbered customs by saved id, used or not.
  std::map<std::uint32_t, std::string> renumbered_;
  // Saved ids of customs the API added, declared whether or not an xf uses them.
  std::set<std::uint32_t> added_;
  bool keep_all_ = false;
  std::optional<ExcelProfile> profile_;
};

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_NUM_FMT_SAVE_PLAN_H_
