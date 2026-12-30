#include "io/xlsb/auto_filter_records.h"

#include <algorithm>
#include <array>
#include <cstddef>
#include <optional>
#include <string>
#include <string_view>
#include <utility>

#include "io/auto_filter_xml.h"
#include "io/xlsb/dxf_props.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/guid_text.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"
#include "sheet.h"
#include "sheet_passthrough.h"
#include "utils/double_format.h"
#include "utils/double_parse.h"
#include "utils/status_macros.h"
#include "utils/strings.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

// BrtCustomFilter vts values.
constexpr std::uint8_t kVtsNumber = 0x04;
constexpr std::uint8_t kVtsString = 0x06;
// The blank criterion: `equal ""`, kept as a custom filter only as the second of a pair.
constexpr std::uint8_t kVtsBlank = 0x0C;
// The non-blank criterion, which Excel's `.xlsx` spells as notEqual to a single space.
constexpr std::uint8_t kVtsNonBlank = 0x0E;
constexpr std::string_view kNonBlankText = " ";

constexpr std::uint32_t kKpiNil = 0xFFFFFFFFU;
// The rich-data filters begin payload and the value and date-group item framing, as Excel writes them: a zero
// word, then a text value's zero byte and nil word before its string, or a date group's body before its nil word.
constexpr std::size_t kRichFiltersBeginSize = 12;
constexpr std::size_t kDateGroupBodySize = 24;
// A `BrtDynamicFilter`'s cft, flag byte and two doubles.
constexpr std::size_t kDynamicFilterSize = 21;
constexpr std::uint32_t kRichItemNil = 0xFFFFFFFFU;
// A rich text value's zero word, zero byte and nil word, before its string.
constexpr std::size_t kRichValueHeadSize = 9;
// A `BrtBeginSortCond`'s flags word, RfX and two u32 operands, before its list string.
constexpr std::size_t kSortCondHeadSize = 26;
// BrtBeginFilters calendarType: the ST_CalendarType values in schema order; index 0 is `none`.
constexpr std::string_view kCalendarNames[] = {"",
                                               "gregorian",
                                               "gregorianUs",
                                               "japan",
                                               "taiwan",
                                               "korea",
                                               "hijri",
                                               "thai",
                                               "hebrew",
                                               "gregorianMeFrench",
                                               "gregorianArabic",
                                               "gregorianXlitEnglish",
                                               "gregorianXlitFrench"};
constexpr std::uint32_t kCalendarCount = sizeof(kCalendarNames) / sizeof(kCalendarNames[0]);
// BrtBeginSortState fAltMethod: Excel sets it for either alternate method and reads it back as stroke.
constexpr std::uint16_t kSortAltMethod = 0x0004U;
// BrtDynamicFilter cft: CFTNIL..CFTBELOWAVERAGE are 0..2, CFTTOMORROW.. start at 8.
constexpr std::uint32_t kCftDateBase = 8U;
constexpr std::uint32_t kCftLast = 0x27U;
constexpr std::uint32_t kCftFirstPeriod = 0x18U;

Error Unsupported(std::uint16_t type) {
  return make_error(FormulonErrorCode::kIoXlsbUnknownRecord, "xlsb AutoFilter carries a record outside the model",
                    "context=xlsb_auto_filter record_id=" + std::to_string(type));
}

Error Corrupt(const char* message) {
  return make_error(FormulonErrorCode::kIoXlsbRecordCorrupt, message, "context=xlsb_auto_filter");
}

// grbitSgn 1..6 in [MS-XLSB] 2.4.348 order.
std::optional<FilterOperator> OperatorFromSgn(std::uint8_t sgn) {
  switch (sgn) {
    case 1:
      return FilterOperator::kLessThan;
    case 2:
      return FilterOperator::kEqual;
    case 3:
      return FilterOperator::kLessThanOrEqual;
    case 4:
      return FilterOperator::kGreaterThan;
    case 5:
      return FilterOperator::kNotEqual;
    case 6:
      return FilterOperator::kGreaterThanOrEqual;
    default:
      return std::nullopt;
  }
}

/// The calendarType code for its schema name; nullopt for a name outside ST_CalendarType.
std::optional<std::uint32_t> CalendarCode(std::string_view name) {
  if (name == "none") {
    return 0U;
  }
  for (std::uint32_t i = 0; i < kCalendarCount; ++i) {
    if (kCalendarNames[i] == name) {
      return i;
    }
  }
  return std::nullopt;
}

std::uint8_t SgnFromOperator(FilterOperator op) {
  switch (op) {
    case FilterOperator::kLessThan:
      return 1;
    case FilterOperator::kEqual:
      return 2;
    case FilterOperator::kLessThanOrEqual:
      return 3;
    case FilterOperator::kGreaterThan:
      return 4;
    case FilterOperator::kNotEqual:
      return 5;
    case FilterOperator::kGreaterThanOrEqual:
      return 6;
  }
  return 2;
}

Expected<void, Error> ReadCustomFilter(ByteSpan payload, CustomFilter* out) {
  ASSIGN_OR_RETURN(const std::uint8_t vts, read_u8(payload));
  ASSIGN_OR_RETURN(const std::uint8_t sgn, read_u8(payload));
  const std::optional<FilterOperator> op = OperatorFromSgn(sgn);
  if (!op || payload.size < 8U) {
    return Corrupt("xlsb BrtCustomFilter has an unknown operator or a short union");
  }
  ByteSpan value = payload;
  payload.data += 8;
  payload.size -= 8;
  out->op = *op;
  switch (vts) {
    case kVtsNumber: {
      ASSIGN_OR_RETURN(const double number, read_finite_double(value));
      out->val.clear();
      format_formula_number(out->val, number);
      return Expected<void, Error>::Ok();
    }
    case kVtsString: {
      ASSIGN_OR_RETURN(const std::uint8_t literal, read_u8(value));
      ASSIGN_OR_RETURN(auto text, read_xlwidestring(payload));
      out->val = std::move(text);
      out->literal = literal != 0U;
      return Expected<void, Error>::Ok();
    }
    case kVtsBlank:
    case kVtsNonBlank: {
      // The union tail after the operator holds no value and is ignored.
      const bool blank = vts == kVtsBlank;
      if (*op != (blank ? FilterOperator::kEqual : FilterOperator::kNotEqual)) {
        return Unsupported(kBrtCustomFilter);
      }
      out->val = blank ? std::string() : std::string(kNonBlankText);
      return Expected<void, Error>::Ok();
    }
    default:
      // Booleans (0x08) have no OOXML spelling the model keeps apart from a string criterion.
      return Unsupported(kBrtCustomFilter);
  }
}

/// Reads the date-group body: year, month, the u32 day, hour, minute, second, two unused fields, then the grouping.
Expected<void, Error> ReadDateGroup(ByteSpan payload, DateGroupItem* out) {
  if (payload.size < kDateGroupBodySize) {
    // The error is the read error of the first field the record cuts.
    const std::size_t at = payload.size;
    return read_out_of_range(at < 4U ? 2U : at < 8U ? 4U : at < 16U ? 2U : 4U);
  }
  const std::uint8_t* const p = payload.data;
  // Fields finer than the grouping are kept as stored: Excel's own year items carry month 1 and day 1 there.
  if (make_date_group_item(
          load_u32(p + 20),
          {load_u16(p), load_u16(p + 2), load_u32(p + 4), load_u16(p + 8), load_u16(p + 10), load_u16(p + 12)},
          out) != nullptr) {
    return Corrupt("xlsb BrtAFilterDateGroupItem is out of range");
  }
  return Expected<void, Error>::Ok();
}

bool IsRichFilterFrt(ByteSpan payload) {
  const auto version = read_u32(payload);
  return version && version.value() == kRichFilterFrt && payload.size == 0U;
}

bool IsZeroFilled(ByteSpan payload, std::size_t size) {
  if (payload.size != size) {
    return false;
  }
  for (std::size_t i = 0; i < size; ++i) {
    if (payload.data[i] != 0U) {
      return false;
    }
  }
  return true;
}

/// Reads a rich-data date-group column after its first FRT begin: text values and date groups. Only the shape Excel
/// writes is in the model; any other is reported unsupported, which keeps the AutoFilter opaque.
Expected<void, Error> ReadRichFilters(ByteSpan& cursor, ByteSpan frt, ValueFilters* out) {
  ASSIGN_OR_RETURN(const XlsbRecord column, read_record(cursor));
  ASSIGN_OR_RETURN(const XlsbRecord inner, read_record(cursor));
  ASSIGN_OR_RETURN(const XlsbRecord filters, read_record(cursor));
  if (!IsRichFilterFrt(frt) || column.type != kRichFilterColumnBegin || column.payload.size != 0U ||
      inner.type != kFrtBegin || !IsRichFilterFrt(inner.payload) || filters.type != kRichFiltersBegin ||
      !IsZeroFilled(filters.payload, kRichFiltersBeginSize)) {
    return Unsupported(kRichFilterColumnBegin);
  }
  for (;;) {
    ASSIGN_OR_RETURN(const XlsbRecord rec, read_record(cursor));
    if (rec.type == kRichFiltersEnd && rec.payload.size == 0U) {
      break;
    }
    ByteSpan payload = rec.payload;
    if (rec.type == kRichFilterValue) {
      if (payload.size < kRichValueHeadSize || load_u32(payload.data) != 0U || payload.data[4] != 0U ||
          load_u32(payload.data + 5) != kRichItemNil) {
        return Unsupported(rec.type);
      }
      payload.data += kRichValueHeadSize;
      payload.size -= kRichValueHeadSize;
      ASSIGN_OR_RETURN(auto text, read_xlwidestring(payload));
      if (payload.size != 0U) {
        return Unsupported(rec.type);
      }
      out->values.push_back(std::move(text));
      continue;
    }
    if (rec.type != kRichFilterDateGroup || payload.size != 4U + kDateGroupBodySize + 4U) {
      return Unsupported(rec.type);
    }
    ASSIGN_OR_RETURN(const std::uint32_t lead, read_u32(payload));
    ByteSpan trail{payload.data + kDateGroupBodySize, 4U};
    ASSIGN_OR_RETURN(const std::uint32_t trail_word, read_u32(trail));
    if (lead != 0U || trail_word != kRichItemNil) {
      return Unsupported(rec.type);
    }
    DateGroupItem item;
    RETURN_IF_ERROR(ReadDateGroup(ByteSpan{payload.data, kDateGroupBodySize}, &item));
    out->date_groups.push_back(item);
  }
  for (const std::uint16_t type : {kFrtEnd, kRichFilterColumnEnd, kFrtEnd}) {
    ASSIGN_OR_RETURN(const XlsbRecord rec, read_record(cursor));
    if (rec.type != type || rec.payload.size != 0U) {
      return Unsupported(rec.type);
    }
  }
  if (out->date_groups.empty()) {
    return Unsupported(kRichFiltersBegin);
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> ReadTop10(ByteSpan payload, Top10Filter* out) {
  ASSIGN_OR_RETURN(const std::uint8_t flags, read_u8(payload));
  ASSIGN_OR_RETURN(const double value, read_finite_double(payload));
  ASSIGN_OR_RETURN(const double filter, read_double(payload));
  out->top = (flags & 0x01U) != 0U;
  out->percent = (flags & 0x02U) != 0U;
  out->val = value;
  out->filter_val = std::nullopt;
  if ((flags & 0x04U) != 0U) {
    ASSIGN_OR_RETURN(out->filter_val, require_finite(filter));
  }
  return Expected<void, Error>::Ok();
}

/// Reads a `BrtDynamicFilter`: the u32 cft, a flag byte, then the value and maximum doubles.
Expected<void, Error> ReadDynamic(ByteSpan payload, DynamicFilter* out) {
  if (payload.size < kDynamicFilterSize) {
    // The error is the read error of the first field the record cuts.
    return read_out_of_range(payload.size < 4U ? 4U : payload.size == 4U ? 1U : sizeof(double));
  }
  const std::uint32_t cft = load_u32(payload.data);
  const std::uint8_t flags = payload.data[4];
  const double value = load_f64(payload.data + 5);
  const double value_max = load_f64(payload.data + 13);
  std::uint32_t index = 0;
  if (cft <= 2U) {
    index = cft;
  } else if (cft >= kCftDateBase && cft <= kCftLast) {
    index = cft - kCftDateBase + 3U;
  } else {
    return Corrupt("xlsb BrtDynamicFilter has an unknown cft");
  }
  out->type = static_cast<DynamicFilterType>(index);
  if ((flags & 0x01U) != 0U && cft != 0U && cft < kCftFirstPeriod) {
    ASSIGN_OR_RETURN(out->val, require_finite(value));
    if (cft >= kCftDateBase) {
      ASSIGN_OR_RETURN(out->max_val, require_finite(value_max));
    }
  }
  return Expected<void, Error>::Ok();
}

/// Reads one FILTERCOLUMN after its BrtBeginFilterColumn.
Expected<FilterColumn, Error> ReadFilterColumn(ByteSpan& cursor, ByteSpan begin) {
  FilterColumn col;
  ASSIGN_OR_RETURN(const std::uint32_t dw_col, read_u32(begin));
  ASSIGN_OR_RETURN(const std::uint16_t flags, read_u16(begin));
  col.col_id = dw_col;
  col.hidden_button = (flags & 0x0001U) != 0U;
  col.show_button = (flags & 0x0002U) == 0U;
  bool in_filters = false;
  bool in_custom = false;
  for (;;) {
    ASSIGN_OR_RETURN(const XlsbRecord rec, read_record(cursor));
    const bool criterion = rec.type == kBrtBeginFilters || rec.type == kFrtBegin ||
                           rec.type == kBrtBeginCustomFilters || rec.type == kBrtTop10Filter ||
                           rec.type == kBrtDynamicFilter || rec.type == kBrtColorFilter || rec.type == kBrtIconFilter;
    if (criterion && col.kind != FilterKind::kNone) {
      return Corrupt("xlsb filter column carries two criteria");
    }
    switch (rec.type) {
      case kBrtEndFilterColumn:
        if (in_filters || in_custom) {
          return Corrupt("xlsb filter column ends inside a criterion block");
        }
        return col;
      case kBrtBeginFilters: {
        ByteSpan payload = rec.payload;
        ASSIGN_OR_RETURN(const std::uint32_t blank, read_u32(payload));
        ASSIGN_OR_RETURN(const std::uint32_t calendar, read_u32(payload));
        if (calendar >= kCalendarCount) {
          return Unsupported(kBrtBeginFilters);
        }
        col.kind = FilterKind::kValues;
        col.values.blank = blank != 0U;
        col.values.calendar_type = std::string(kCalendarNames[calendar]);
        in_filters = true;
        break;
      }
      case kBrtFilter: {
        if (!in_filters) {
          return Corrupt("xlsb BrtFilter outside a filter list");
        }
        ByteSpan payload = rec.payload;
        ASSIGN_OR_RETURN(auto text, read_xlwidestring(payload));
        col.values.values.push_back(std::move(text));
        break;
      }
      case kBrtAFilterDateGroupItem: {
        if (!in_filters) {
          return Corrupt("xlsb date group item outside a filter list");
        }
        DateGroupItem item;
        RETURN_IF_ERROR(ReadDateGroup(rec.payload, &item));
        col.values.date_groups.push_back(item);
        col.values.plain_date_groups = true;
        break;
      }
      case kBrtEndFilters:
        in_filters = false;
        break;
      case kFrtBegin:
        col.kind = FilterKind::kValues;
        RETURN_IF_ERROR(ReadRichFilters(cursor, rec.payload, &col.values));
        break;
      case kBrtBeginCustomFilters: {
        ByteSpan payload = rec.payload;
        ASSIGN_OR_RETURN(const std::uint32_t f_and, read_u32(payload));
        col.kind = FilterKind::kCustom;
        // Set for the AND join. The value table of [MS-XLSB] 2.4.40 reads the
        // other way round; Excel writes 0 where its `.xlsx` twin omits `and`.
        col.custom.and_join = f_and != 0U;
        in_custom = true;
        break;
      }
      case kBrtCustomFilter: {
        if (!in_custom || col.custom.filters.size() >= 2U) {
          return Corrupt("xlsb BrtCustomFilter outside its block or past two conditions");
        }
        CustomFilter filter;
        RETURN_IF_ERROR(ReadCustomFilter(rec.payload, &filter));
        col.custom.filters.push_back(std::move(filter));
        break;
      }
      case kBrtEndCustomFilters:
        in_custom = false;
        break;
      case kBrtTop10Filter:
        col.kind = FilterKind::kTop10;
        RETURN_IF_ERROR(ReadTop10(rec.payload, &col.top10));
        break;
      case kBrtDynamicFilter:
        col.kind = FilterKind::kDynamic;
        RETURN_IF_ERROR(ReadDynamic(rec.payload, &col.dynamic));
        break;
      case kBrtColorFilter: {
        ByteSpan payload = rec.payload;
        ASSIGN_OR_RETURN(const std::uint32_t dxf, read_u32(payload));
        ASSIGN_OR_RETURN(const std::uint32_t cell_color, read_u32(payload));
        col.kind = FilterKind::kColor;
        col.color.dxf_id = dxf == kNoDxf ? std::nullopt : std::optional<std::uint32_t>(dxf);
        col.color.cell_color = cell_color != 0U;
        break;
      }
      case kBrtIconFilter: {
        ByteSpan payload = rec.payload;
        ASSIGN_OR_RETURN(const std::uint32_t set, read_u32(payload));
        ASSIGN_OR_RETURN(const std::uint32_t icon, read_u32(payload));
        // A filter with no icon has no set: Excel writes both nil, and reads any set with a nil icon as that filter,
        // which keeps the default set.
        const bool no_icon = icon == kKpiNil;
        if (!(no_icon && set == kKpiNil) && set > static_cast<std::uint32_t>(cf::IconSetName::Five_Quarters)) {
          return Unsupported(kBrtIconFilter);
        }
        col.kind = FilterKind::kIcon;
        if (!no_icon) {
          col.icon.icon_set = static_cast<cf::IconSetName>(set);
          col.icon.icon_id = icon;
        }
        break;
      }
      default:
        return Unsupported(rec.type);
    }
  }
}

void EmitCustomFilter(std::vector<std::uint8_t>& out, const CustomFilter& filter) {
  std::vector<std::uint8_t> payload;
  const bool non_blank = filter.op == FilterOperator::kNotEqual && filter.val == kNonBlankText;
  const bool blank = filter.op == FilterOperator::kEqual && filter.val.empty();
  const std::optional<double> number = parse_full_double(filter.val);
  emit_u8(payload, blank ? kVtsBlank : non_blank ? kVtsNonBlank : number ? kVtsNumber : kVtsString);
  emit_u8(payload, SgnFromOperator(filter.op));
  if (!number && !non_blank && !blank) {
    // The union starts with the literal-comparison state; Excel leaves the rest unset, zero here.
    emit_u8(payload, filter.literal ? 1U : 0U);
    for (int i = 0; i < 7; ++i) {
      emit_u8(payload, 0U);
    }
    emit_xlwidestring(payload, filter.val);
  } else {
    // Excel's bytes after a blank or non-blank operator look like unset memory; zero is our choice.
    emit_double(payload, number.value_or(0.0));
  }
  emit_record(out, kBrtCustomFilter, payload);
}

/// Appends the BrtAFilterDateGroupItem body of `item`.
void AppendDateGroupBody(std::vector<std::uint8_t>& payload, const DateGroupItem& item) {
  // An unstated month or day (0, only possible finer than the grouping) takes Excel's placeholder 1.
  emit_u16(payload, item.year);
  emit_u16(payload, item.month == 0U ? std::uint16_t{1} : item.month);
  emit_u32(payload, item.day == 0U ? 1U : item.day);
  emit_u16(payload, item.hour);
  emit_u16(payload, item.minute);
  emit_u16(payload, item.second);
  emit_u16(payload, 0U);
  emit_u32(payload, 0U);
  emit_u32(payload, static_cast<std::uint32_t>(item.grouping));
}

void EmitDateGroup(std::vector<std::uint8_t>& out, const DateGroupItem& item) {
  std::vector<std::uint8_t> payload;
  AppendDateGroupBody(payload, item);
  emit_record(out, kBrtAFilterDateGroupItem, payload);
}

/// Text values and date groups in the rich-data form, the column and filters blocks each in an FRT block. A blank or
/// calendar beside them is not written, as Excel's saves drop both.
void EmitRichFilters(std::vector<std::uint8_t>& out, const ValueFilters& values) {
  std::vector<std::uint8_t> frt;
  emit_u32(frt, kRichFilterFrt);
  emit_record(out, kFrtBegin, frt);
  emit_empty_record(out, kRichFilterColumnBegin);
  emit_record(out, kFrtBegin, frt);
  emit_record(out, kRichFiltersBegin, std::vector<std::uint8_t>(kRichFiltersBeginSize, 0U));
  for (const std::string& value : values.values) {
    std::vector<std::uint8_t> payload;
    emit_u32(payload, 0U);
    emit_u8(payload, 0U);
    emit_u32(payload, kRichItemNil);
    emit_xlwidestring(payload, value);
    emit_record(out, kRichFilterValue, payload);
  }
  for (const DateGroupItem& item : values.date_groups) {
    std::vector<std::uint8_t> payload;
    emit_u32(payload, 0U);
    AppendDateGroupBody(payload, item);
    emit_u32(payload, kRichItemNil);
    emit_record(out, kRichFilterDateGroup, payload);
  }
  emit_empty_record(out, kRichFiltersEnd);
  emit_empty_record(out, kFrtEnd);
  emit_empty_record(out, kRichFilterColumnEnd);
  emit_empty_record(out, kFrtEnd);
}

/// Whether `values` holds date groups in the rich-data form.
bool IsRichDateGroups(const ValueFilters& values) {
  return !values.date_groups.empty() && !values.plain_date_groups;
}

std::uint32_t DynamicCft(DynamicFilterType type) {
  const auto index = static_cast<std::uint32_t>(type);
  return index <= 2U ? index : index - 3U + kCftDateBase;
}

/// Above / below average and the relative date ranges carry the bounds Excel computed when it applied them.
bool DynamicNeedsBounds(std::uint32_t cft) {
  return cft != 0U && cft < kCftFirstPeriod;
}

enum class ColumnFate : std::uint8_t { kWritten, kDropped, kDeferred };

/// 1 when `attrs` holds an attribute the records have no field for. Namespace declarations carry nothing, and the
/// revision uid is written as its own wrapper.
std::uint32_t UnwrittenAttrs(const RawAttributes& attrs) {
  return std::any_of(
             attrs.begin(), attrs.end(),
             [](const auto& attr) { return attr.first != "xr:uid" && !strings::starts_with(attr.first, "xmlns"); })
             ? 1U
             : 0U;
}

/// Whether a column is written, left out as Excel leaves it out, or left out and reported.
ColumnFate FateOf(const FilterColumn& col) {
  switch (col.kind) {
    case FilterKind::kColor:
      // Excel saves no column for a colour criterion without a format.
      return col.color.dxf_id ? ColumnFate::kWritten : ColumnFate::kDropped;
    case FilterKind::kTop10:
      // Excel writes the threshold it computed from the data; the model has none until a save that applied it.
      return col.top10.filter_val ? ColumnFate::kWritten : ColumnFate::kDeferred;
    case FilterKind::kDynamic: {
      const std::uint32_t cft = DynamicCft(col.dynamic.type);
      const bool bounded = col.dynamic.val && (cft < kCftDateBase || col.dynamic.max_val);
      return !DynamicNeedsBounds(cft) || bounded ? ColumnFate::kWritten : ColumnFate::kDeferred;
    }
    default:
      return ColumnFate::kWritten;
  }
}

/// Emits one column's criterion; returns the settings it could not hold.
std::uint32_t EmitCriterion(std::vector<std::uint8_t>& out, const FilterColumn& col) {
  std::vector<std::uint8_t> payload;
  switch (col.kind) {
    case FilterKind::kNone:
      return 0U;
    case FilterKind::kValues: {
      if (IsRichDateGroups(col.values)) {
        EmitRichFilters(out, col.values);
        return 0U;
      }
      const std::optional<std::uint32_t> calendar = CalendarCode(col.values.calendar_type);
      emit_u32(payload, col.values.blank ? 1U : 0U);
      emit_u32(payload, calendar.value_or(0U));
      emit_record(out, kBrtBeginFilters, payload);
      for (const std::string& value : col.values.values) {
        payload.clear();
        emit_xlwidestring(payload, value);
        emit_record(out, kBrtFilter, payload);
      }
      for (const DateGroupItem& item : col.values.date_groups) {
        EmitDateGroup(out, item);
      }
      emit_empty_record(out, kBrtEndFilters);
      return col.values.calendar_type.empty() || calendar ? 0U : 1U;
    }
    case FilterKind::kCustom:
      if (col.custom.filters.size() == 1U && col.custom.filters[0].op == FilterOperator::kEqual &&
          col.custom.filters[0].val.empty()) {
        // Excel converts a lone `equal ""` into the blank value filter.
        emit_u32(payload, 1U);
        emit_u32(payload, 0U);
        emit_record(out, kBrtBeginFilters, payload);
        emit_empty_record(out, kBrtEndFilters);
        return 0U;
      }
      emit_u32(payload, col.custom.and_join ? 1U : 0U);
      emit_record(out, kBrtBeginCustomFilters, payload);
      for (std::size_t i = 0; i < col.custom.filters.size() && i < 2U; ++i) {
        EmitCustomFilter(out, col.custom.filters[i]);
      }
      emit_empty_record(out, kBrtEndCustomFilters);
      return col.custom.filters.size() > 2U ? 1U : 0U;
    case FilterKind::kTop10: {
      std::uint32_t flags = 0;
      flags |= col.top10.top ? 0x01U : 0U;
      flags |= col.top10.percent ? 0x02U : 0U;
      flags |= 0x04U;
      emit_u8(payload, static_cast<std::uint8_t>(flags));
      emit_double(payload, col.top10.val);
      emit_double(payload, *col.top10.filter_val);
      emit_record(out, kBrtTop10Filter, payload);
      return 0U;
    }
    case FilterKind::kDynamic: {
      const std::uint32_t cft = DynamicCft(col.dynamic.type);
      const bool applied = DynamicNeedsBounds(cft);
      emit_u32(payload, cft);
      emit_u8(payload, applied ? 0x01U : 0U);
      emit_double(payload, applied ? *col.dynamic.val : 0.0);
      emit_double(payload, applied && cft >= kCftDateBase ? *col.dynamic.max_val : 0.0);
      emit_record(out, kBrtDynamicFilter, payload);
      return 0U;
    }
    case FilterKind::kColor:
      emit_u32(payload, col.color.dxf_id.value_or(0U));
      emit_u32(payload, col.color.cell_color ? 1U : 0U);
      emit_record(out, kBrtColorFilter, payload);
      return 0U;
    case FilterKind::kIcon:
      // A filter with no icon is written with no set.
      emit_u32(payload, col.icon.icon_id ? static_cast<std::uint32_t>(col.icon.icon_set) : kKpiNil);
      emit_u32(payload, col.icon.icon_id.value_or(kKpiNil));
      emit_record(out, kBrtIconFilter, payload);
      return 0U;
  }
  return 0U;
}

Expected<SortCondition, Error> ReadSortCond(ByteSpan payload) {
  SortCondition cond;
  if (payload.size < kSortCondHeadSize) {
    // The error is the read error of the first field the record cuts.
    return read_out_of_range(payload.size < 2U ? 2U : 4U);
  }
  const std::uint8_t* const p = payload.data;
  payload.data += kSortCondHeadSize;
  payload.size -= kSortCondHeadSize;
  const std::uint16_t flags = load_u16(p);
  // RfX stores rwFirst, rwLast, colFirst, colLast.
  const MergeRange rfx{load_u32(p + 2), load_u32(p + 10), load_u32(p + 6), load_u32(p + 14)};
  const std::uint32_t first = load_u32(p + 18);
  const std::uint32_t second = load_u32(p + 22);
  ASSIGN_OR_RETURN(auto list, read_xlnullablewidestring(payload));
  const std::uint32_t sort_on = (flags >> 1U) & 0x0FU;
  if (sort_on > static_cast<std::uint32_t>(SortBy::kIcon) || !in_grid(rfx)) {
    return Corrupt("xlsb BrtBeginSortCond has an unknown sortOn or range");
  }
  cond.ref = rfx;
  cond.descending = (flags & 0x0001U) != 0U;
  cond.sort_by = static_cast<SortBy>(sort_on);
  if (cond.sort_by == SortBy::kValue) {
    cond.custom_list = std::move(list);
  } else if (cond.sort_by == SortBy::kIcon) {
    if (first == kKpiNil || first > static_cast<std::uint32_t>(cf::IconSetName::Five_Quarters)) {
      return Unsupported(kBrtBeginSortCond);
    }
    cond.icon_set = static_cast<cf::IconSetName>(first);
    cond.icon_id = second == kKpiNil ? std::nullopt : std::optional<std::uint32_t>(second);
  } else {
    cond.dxf_id = first == kNoDxf ? std::nullopt : std::optional<std::uint32_t>(first);
  }
  return cond;
}

}  // namespace

Expected<SortState, Error> read_sort_state_block(ByteSpan& cursor, ByteSpan begin) {
  SortState sort;
  ASSIGN_OR_RETURN(const std::uint16_t flags, read_u16(begin));
  ASSIGN_OR_RETURN(const MergeRange rfx, read_rfx(begin));
  if (!in_grid(rfx)) {
    return Corrupt("xlsb BrtBeginSortState range is inverted or outside the grid");
  }
  sort.ref = rfx;
  sort.column_sort = (flags & 0x0001U) != 0U;
  sort.case_sensitive = (flags & 0x0002U) != 0U;
  sort.sort_method = (flags & kSortAltMethod) != 0U ? SortMethod::kStroke : SortMethod::kNone;
  for (;;) {
    ASSIGN_OR_RETURN(const XlsbRecord rec, read_record(cursor));
    if (rec.type == kBrtEndSortState) {
      return sort;
    }
    if (rec.type != kBrtBeginSortCond) {
      return Unsupported(rec.type);
    }
    ASSIGN_OR_RETURN(SortCondition cond, ReadSortCond(rec.payload));
    ASSIGN_OR_RETURN(const XlsbRecord end, read_record(cursor));
    if (end.type != kBrtEndSortCond) {
      return Unsupported(end.type);
    }
    sort.conditions.push_back(std::move(cond));
  }
}

std::uint32_t emit_sort_state_block(std::vector<std::uint8_t>& out, const SortState& sort) {
  std::vector<std::uint8_t> payload;
  std::uint16_t flags = 0;
  flags |= sort.column_sort ? 0x0001U : 0U;
  flags |= sort.case_sensitive ? 0x0002U : 0U;
  flags |= sort.sort_method != SortMethod::kNone ? kSortAltMethod : 0U;
  emit_u16(payload, flags);
  emit_rfx(payload, sort.ref);
  emit_record(out, kBrtBeginSortState, payload);
  for (const SortCondition& cond : sort.conditions) {
    payload.clear();
    std::uint16_t cond_flags = cond.descending ? 0x0001U : 0U;
    cond_flags |= static_cast<std::uint16_t>(static_cast<std::uint16_t>(cond.sort_by) << 1U);
    emit_u16(payload, cond_flags);
    emit_rfx(payload, cond.ref);
    if (cond.sort_by == SortBy::kIcon) {
      emit_u32(payload, static_cast<std::uint32_t>(cond.icon_set));
      emit_u32(payload, cond.icon_id.value_or(kKpiNil));
    } else {
      emit_u32(payload, cond.sort_by == SortBy::kValue ? 0U : cond.dxf_id.value_or(kNoDxf));
      emit_u32(payload, 0U);
    }
    emit_xlnullablewidestring(payload, cond.sort_by == SortBy::kValue && !cond.custom_list.empty()
                                           ? std::optional<std::string_view>(cond.custom_list)
                                           : std::nullopt);
    emit_record(out, kBrtBeginSortCond, payload);
    emit_empty_record(out, kBrtEndSortCond);
  }
  emit_empty_record(out, kBrtEndSortState);
  return (sort.ext_lst_xml.empty() ? 0U : 1U) + UnwrittenAttrs(sort.extra_attrs);
}

Expected<AutoFilter, Error> read_auto_filter_block(ByteSpan& cursor, ByteSpan begin) {
  AutoFilter filter;
  ASSIGN_OR_RETURN(const MergeRange range, read_rfx(begin));
  if (!in_grid(range)) {
    return Corrupt("xlsb BrtBeginAFilter range is inverted or outside the grid");
  }
  filter.range = range;
  for (;;) {
    ASSIGN_OR_RETURN(const XlsbRecord rec, read_record(cursor));
    if (rec.type == kBrtEndAFilter) {
      return filter;
    }
    if (rec.type == kBrtBeginSortState && !filter.sort) {
      ASSIGN_OR_RETURN(SortState sort, read_sort_state_block(cursor, rec.payload));
      filter.sort = std::move(sort);
      continue;
    }
    if (rec.type != kBrtBeginFilterColumn || filter.sort) {
      return Unsupported(rec.type);
    }
    // A column past the range is kept as the xlsx reader keeps a colId past its ref.
    ASSIGN_OR_RETURN(FilterColumn col, ReadFilterColumn(cursor, rec.payload));
    filter.columns.push_back(std::move(col));
  }
}

bool auto_filter_block_has_criteria(const AutoFilter& filter) noexcept {
  if (filter.is_opaque()) {
    return false;
  }
  for (const FilterColumn& col : filter.columns) {
    if (col.kind != FilterKind::kNone && FateOf(col) == ColumnFate::kWritten) {
      return true;
    }
  }
  return false;
}

std::uint32_t emit_auto_filter_block(std::vector<std::uint8_t>& out, const AutoFilter& filter) {
  if (filter.is_opaque()) {
    return 1U;
  }
  std::uint32_t lost = UnwrittenAttrs(filter.extra_attrs);
  std::vector<std::uint8_t> payload;
  emit_rfx(payload, filter.range);
  emit_record(out, kBeginAFilter, payload);
  for (const FilterColumn& col : filter.columns) {
    const ColumnFate fate = FateOf(col);
    if (fate != ColumnFate::kWritten) {
      lost += fate == ColumnFate::kDeferred ? 1U : 0U;
      continue;
    }
    payload.clear();
    emit_u32(payload, col.col_id);
    std::uint16_t flags = 0;
    flags |= col.hidden_button ? 0x0001U : 0U;
    flags |= col.show_button ? 0U : 0x0002U;
    emit_u16(payload, flags);
    emit_record(out, kBrtBeginFilterColumn, payload);
    lost += EmitCriterion(out, col);
    lost += (col.extra_xml.empty() ? 0U : 1U) + (col.ext_xml.empty() ? 0U : 1U) + UnwrittenAttrs(col.extra_attrs);
    emit_empty_record(out, kBrtEndFilterColumn);
  }
  if (filter.sort) {
    lost += emit_sort_state_block(out, *filter.sort);
  }
  // The filter's own extLst has no record; Excel drops it from its xlsb save too.
  emit_empty_record(out, kBrtEndAFilter);
  return lost;
}

namespace {

/// The worksheet-level `<sortState>` kept from an `.xlsx` source, if any.
const std::string* SheetSortStateXml(const Sheet& sheet) {
  const std::string* sort_xml = nullptr;
  for (const WorksheetRawChild& child : sheet.raw_extensions()) {
    if (is_raw_child(child, "sortState")) {
      sort_xml = &child.xml;
    }
  }
  return sort_xml;
}

/// Appends the revision-uid wrapper Excel puts right before a filter that has one.
void EmitFilterUid(std::vector<std::uint8_t>& out, const AutoFilter& filter) {
  for (const auto& [name, value] : filter.extra_attrs) {
    std::array<std::uint8_t, kGuidBytes> guid{};
    if (name == "xr:uid" && ParseGuid(value, guid)) {
      emit_acuid(out, kAcUidBeginPayload, guid);
      return;
    }
  }
}

/// Appends the sheet's AutoFilter and sort-state blocks; returns the settings they cannot hold.
std::uint32_t EmitSheetFilterBlocks(std::vector<std::uint8_t>& out, const Sheet& sheet) {
  std::uint32_t lost = 0;
  if (const AutoFilter* filter = sheet.auto_filter(); filter != nullptr) {
    if (!filter->is_opaque()) {
      EmitFilterUid(out, *filter);
    }
    lost += emit_auto_filter_block(out, *filter);
  }
  if (const std::string* sort_xml = SheetSortStateXml(sheet); sort_xml != nullptr) {
    if (auto sort = parse_sort_state_xml(*sort_xml)) {
      lost += emit_sort_state_block(out, sort.value());
    } else {
      ++lost;
    }
  }
  return lost;
}

}  // namespace

std::uint32_t unwritten_auto_filter_settings(const Sheet& sheet) {
  std::vector<std::uint8_t> scratch;
  return EmitSheetFilterBlocks(scratch, sheet);
}

void splice_auto_filter(std::vector<std::uint8_t>& before_merges, const Sheet& sheet) {
  const AutoFilter* filter = sheet.auto_filter();
  if (filter == nullptr && SheetSortStateXml(sheet) == nullptr) {
    return;
  }
  std::vector<std::uint8_t> block;
  EmitSheetFilterBlocks(block, sheet);
  const std::vector<FramedRecord> recs = split_records(before_merges);
  std::vector<std::uint8_t> out;
  std::size_t insert_at = 0;
  bool in_filter = false;
  bool in_views = false;
  for (std::size_t i = 0; i < recs.size(); ++i) {
    const FramedRecord& rec = recs[i];
    // A custom view's filter is the view's own.
    in_views = (in_views || rec.type == kBrtBeginUserShViews) && rec.type != kBrtEndUserShViews;
    const bool wrapper = rec.type == kAcBegin && i + 3U < recs.size() && recs[i + 3U].type == kBeginAFilter;
    const bool retained_filter = filter != nullptr && !in_views && (in_filter || wrapper || rec.type == kBeginAFilter);
    in_filter = retained_filter && rec.type != kBrtEndAFilter;
    if (retained_filter) {
      continue;
    }
    out.insert(out.end(), before_merges.begin() + static_cast<std::ptrdiff_t>(rec.begin),
               before_merges.begin() + static_cast<std::ptrdiff_t>(rec.end));
    if (rec.type == kBrtEndScenMan) {
      insert_at = out.size();
    }
  }
  out.insert(out.begin() + static_cast<std::ptrdiff_t>(insert_at), block.begin(), block.end());
  before_merges = std::move(out);
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
