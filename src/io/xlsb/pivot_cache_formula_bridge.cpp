// The calculated-field and calculated-item formula records of the XLSB pivot cache bridge.

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/future_functions.h"
#include "io/xlsb/pivot_area_records.h"
#include "io/xlsb/pivot_cache_bridge.h"
#include "io/xlsb/pivot_cache_bridge_internal.h"
#include "io/xlsb/pivot_cache_definition_records.h"
#include "io/xlsb/pivot_calc_item_records.h"
#include "io/xlsb/pivot_records_common.h"
#include "io/xlsb/ptg_reader.h"
#include "io/xlsb/ptg_targets.h"
#include "io/xlsb/ptg_writer.h"
#include "io/xlsb/record.h"
#include "parser/ast.h"
#include "parser/ast_format.h"
#include "parser/formula_prefix.h"
#include "pivot/pivot_formula_names.h"
#include "utils/arena.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "utils/xsd_bool.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

using namespace pivot_cache_bridge_detail;

/// BrtBeginPName and BrtBeginPNPair constants of every Excel-saved calculated item and calculated field.
constexpr std::uint16_t kPNameFlags = 0x0001U;
/// BrtBeginPNPair byte 0: the item is named by its cache index, by its 0-based position among the field's items in
/// their shown order (`Field[n]` stores n - 1), or by its position relative to the calculated item (`Field[-n]`,
/// `Field[+n]`); the value is the pair's item word.
constexpr std::uint8_t kPNPairByIndex = 0U;
constexpr std::uint8_t kPNPairAbsolute = 1U;
constexpr std::uint8_t kPNPairRelative = 3U;

// ---------------------------------------------------------------------------
// Calculated-field and calculated-item formulas: the engine's pivot formula parse lowered to Ptg tokens whose
// names are PtgSxName operands indexing the PNames list.

bool IsNameByte(unsigned char c) {
  const char ch = static_cast<char>(c);
  return c >= 0x80U || strings::is_ascii_alpha(ch) || strings::is_ascii_digit(ch) || c == '_' || c == '.';
}

bool IsPlainItem(std::string_view text) {
  if (text.empty()) {
    return false;
  }
  for (const char c : text) {
    if (!IsNameByte(static_cast<unsigned char>(c))) {
      return false;
    }
  }
  return true;
}

/// The PNPair kind and value of a positional item reference (`n`, `+n`, `-n`), or nullopt for any other text.
std::optional<std::pair<std::uint8_t, std::uint32_t>> PositionOf(std::string_view text) {
  if (text.empty()) {
    return std::nullopt;
  }
  const bool signed_text = text.front() == '+' || text.front() == '-';
  const std::optional<std::uint32_t> n =
      ParseUnsigned(signed_text ? text.substr(1) : text, static_cast<std::uint32_t>(INT32_MAX));
  if (!n) {
    return std::nullopt;
  }
  if (!signed_text) {
    return std::make_pair(kPNPairAbsolute, *n - 1U);
  }
  if (*n == 0U) {
    return std::nullopt;
  }
  return std::make_pair(kPNPairRelative, text.front() == '-' ? 0U - *n : *n);
}

/// The text of a positional item reference; the inverse of PositionOf.
std::string PositionText(std::uint8_t kind, std::uint32_t value) {
  const auto v = static_cast<std::int32_t>(value);
  if (kind == kPNPairAbsolute) {
    return std::to_string(static_cast<std::int64_t>(v) + 1);
  }
  return (v < 0 ? "-" : "+") + std::to_string(v < 0 ? -static_cast<std::int64_t>(v) : static_cast<std::int64_t>(v));
}

const parser::AstNode* MoveLiteralSigns(Arena& arena, const parser::AstNode& node, bool fold,
                                        parser::FormulaWhitespace* whitespace = nullptr);

/// Infix text of an rgce whose PtgSxName operands are the entries of `names` (the text of each PNames entry), each
/// listed once, in order of first use, and whose later functions are named by `book_names`; they are spelled as shown.
Expected<std::string, Error> RenderFormula(const std::vector<std::uint8_t>& rgce, const std::vector<std::uint8_t>& rgcb,
                                           const std::vector<std::string>& names,
                                           const std::vector<XlsbName>& book_names, const std::string& what) {
  Arena arena;
  parser::FormulaWhitespace whitespace;
  std::size_t next_new = 0;
  const auto name_operand = [&](std::uint32_t index, Arena& a) -> Expected<parser::AstNode*, Error> {
    if (index >= names.size()) {
      return Corrupt(what + " names an entry past its names table");
    }
    if (index >= next_new) {
      if (index != next_new) {
        return Unmeasured(what + " names table out of first-use order");
      }
      ++next_new;
    }
    return parser::make_name_ref(a, a.intern(names[index]));
  };
  const std::vector<std::string> no_sheets;
  const std::vector<XlsbSheetRange> no_ranges;
  const XlsbExternalBooks no_books;
  ASSIGN_OR_RETURN(parser::AstNode * root,
                   decode_ptgs(ByteSpan{rgce.data(), rgce.size()}, ByteSpan{rgcb.data(), rgcb.size()}, arena, no_sheets,
                               book_names, no_ranges, no_books, -1, std::nullopt, &whitespace, nullptr, name_operand));
  if (next_new != names.size()) {
    return Unmeasured(what + " names table with an unused entry");
  }
  const parser::AstNode* printed = MoveLiteralSigns(arena, *root, /*fold=*/false, &whitespace);
  if (printed == nullptr) {
    return Corrupt(what + " is too large");
  }
  return parser::strip_storage_prefixes(parser::format_formula(*printed, &whitespace), &stored_prefix_strips_on_read,
                                        &stored_call_is_builtin);
}

parser::AstNode* Mutable(const parser::AstNode* node) {
  // Every node lives in the formula's own arena, which the caller owns.
  return const_cast<parser::AstNode*>(node);
}

/// `node` with the sign of number literals moved between the two spellings: `fold` turns a `-` written against a
/// number into a negative literal, the form a calculated formula stores; otherwise a negative literal becomes a `-`
/// over its magnitude, the form the formula text uses. Untouched subtrees are shared; a rewritten node keeps its range
/// and takes over its runs in `whitespace`. Null when the arena is exhausted.
const parser::AstNode* MoveLiteralSigns(Arena& arena, const parser::AstNode& node, bool fold,
                                        parser::FormulaWhitespace* whitespace) {
  const auto rewrite_all = [&arena, fold, whitespace](std::uint32_t arity, auto operand_at,
                                                      std::vector<const parser::AstNode*>* out) {
    bool changed = false;
    for (std::uint32_t i = 0; i < arity; ++i) {
      const parser::AstNode& operand = operand_at(i);
      const parser::AstNode* moved = MoveLiteralSigns(arena, operand, fold, whitespace);
      if (moved == nullptr) {
        return std::optional<bool>();
      }
      changed = changed || moved != &operand;
      out->push_back(moved);
    }
    return std::optional<bool>(changed);
  };
  parser::AstNode* copy = nullptr;
  switch (node.kind()) {
    case parser::NodeKind::Literal: {
      if (fold || !node.as_literal().is_number() || !(node.as_literal().as_number() < 0.0)) {
        return &node;
      }
      parser::AstNode* magnitude = parser::make_literal(arena, Value::number(-node.as_literal().as_number()));
      copy = magnitude == nullptr ? nullptr : parser::make_unary_op(arena, parser::UnaryOp::Minus, magnitude);
      break;
    }
    case parser::NodeKind::UnaryOp: {
      const parser::AstNode& operand = node.as_unary_operand();
      if (fold && node.as_unary_op() == parser::UnaryOp::Minus && operand.kind() == parser::NodeKind::Literal &&
          operand.as_literal().is_number() && operand.paren_depth() == 0U) {
        copy = parser::make_literal(arena, Value::number(-operand.as_literal().as_number()));
        break;
      }
      const parser::AstNode* moved = MoveLiteralSigns(arena, operand, fold, whitespace);
      if (moved == &operand) {
        return &node;
      }
      copy = moved == nullptr ? nullptr : parser::make_unary_op(arena, node.as_unary_op(), Mutable(moved));
      break;
    }
    case parser::NodeKind::ImplicitIntersection: {
      const parser::AstNode& operand = node.as_implicit_intersection_operand();
      const parser::AstNode* moved = MoveLiteralSigns(arena, operand, fold, whitespace);
      if (moved == &operand) {
        return &node;
      }
      copy = moved == nullptr ? nullptr : parser::make_implicit_intersection(arena, Mutable(moved));
      break;
    }
    case parser::NodeKind::BinaryOp: {
      std::vector<const parser::AstNode*> operands;
      const std::optional<bool> changed = rewrite_all(
          node.as_binary_arity(),
          [&node](std::uint32_t i) -> const parser::AstNode& { return node.as_binary_operand(i); }, &operands);
      if (changed && !*changed) {
        return &node;
      }
      copy = changed ? parser::make_chain_with_operands(arena, node, operands.data()) : nullptr;
      break;
    }
    case parser::NodeKind::Call: {
      std::vector<const parser::AstNode*> args;
      const std::optional<bool> changed = rewrite_all(
          node.as_call_arity(), [&node](std::uint32_t i) -> const parser::AstNode& { return node.as_call_arg(i); },
          &args);
      if (changed && !*changed) {
        return &node;
      }
      copy = changed ? parser::make_call(arena, node.as_call_name(), args.data(), node.as_call_arity()) : nullptr;
      break;
    }
    default:
      return &node;
  }
  if (copy != nullptr) {
    copy->set_paren_depth(node.paren_depth());
    copy->set_range(node.range());
    if (whitespace != nullptr) {
      for (parser::WhitespaceRun& run : *whitespace) {
        run.node = run.node == &node ? copy : run.node;
      }
    }
  }
  return copy;
}

Expected<pivot::PivotArea, Error> ReadArea(const pivot_area::PivotArea& in, const pivot::PivotCache& cache) {
  constexpr std::uint32_t kKnown = pivot_area::kAreaDataOnly | pivot_area::kAreaCacheIndex;
  if (in.field != pivot_area::kNoField || in.type != pivot_area::kAreaTypeNormal || (in.flags & ~kKnown) != 0U) {
    return Unmeasured("calculated item pivot area shape");
  }
  pivot::PivotArea area;
  if ((in.flags & pivot_area::kAreaCacheIndex) != 0U) {
    area.cache_index = true;
  }
  // Both Excel-saved pivot rules carry outline="0" fieldPosition="0" with no bit for either.
  area.outline = false;
  area.field_position = 0U;
  if ((in.flags & pivot_area::kAreaDataOnly) == 0U) {
    area.extra_attrs.emplace_back("dataOnly", "0");
  }
  if (in.filters) {
    if (in.filters->empty()) {
      return Unmeasured("pivot area with an empty references list");
    }
    for (const pivot_area::PivotAreaFilter& filter : *in.filters) {
      if ((filter.flags & pivot_area::kFilterAlways) == 0U ||
          (filter.flags & ~(pivot_area::kFilterAlways | pivot_area::kFilterSelected)) != 0U) {
        return Unmeasured("pivot area reference flags");
      }
      if (filter.field >= cache.fields().size()) {
        return Corrupt("calculated item pivot area names a field past the cache");
      }
      for (const std::uint32_t index : filter.items) {
        if (index >= cache.fields()[filter.field].shared_items.size()) {
          return Corrupt("calculated item pivot area names an item past its field");
        }
      }
      pivot::PivotAreaReference ref;
      ref.field = filter.field;
      ref.items = filter.items;
      if ((filter.flags & pivot_area::kFilterSelected) == 0U) {
        ref.extra_attrs.emplace_back("selected", "0");
      }
      area.references.push_back(std::move(ref));
    }
  }
  return area;
}

bool HasTextItem(const pivot::PivotCache& cache, std::size_t field, std::string_view text) {
  for (const Value& item : cache.fields()[field].shared_items) {
    if (item.is_text() && item.as_text() == text) {
      return true;
    }
  }
  return false;
}

/// Lowers a calculated field's or calculated item's formula, as `parsed_slot` holds it (null or empty when it does not
/// parse), to rgce and its PNames entries; false when the tokens cannot hold it. Spaces and line feeds between tokens
/// are kept; letter case, quotes around a name and the spelling of a number are not. A later function is a token naming
/// its record in `book_names`.
bool LowerFormula(std::optional<pivot::ParsedFormula>* parsed_slot, const pivot::PivotCache& cache, ExcelHost host,
                  const NameTable& book_names, std::vector<std::uint8_t>* rgce, std::vector<pivot_calc::PName>* names) {
  if (parsed_slot == nullptr || !parsed_slot->has_value()) {
    return false;
  }
  pivot::ParsedFormula& parsed = **parsed_slot;
  for (const pivot::FormulaRef& ref : parsed.refs) {
    pivot_calc::PName name;
    name.flags = kPNameFlags;
    if (ref.kind == pivot::FormulaRef::Kind::Field) {
      name.field = static_cast<std::uint32_t>(ref.field);
    } else {
      pivot_calc::PNPair pair{kPNPairByIndex, static_cast<std::uint32_t>(ref.field), 0U};
      if (ref.kind == pivot::FormulaRef::Kind::Item) {
        pair.item = static_cast<std::uint32_t>(ref.item);
      } else {
        if (ref.kind == pivot::FormulaRef::Kind::ItemAt) {
          pair.flags = kPNPairAbsolute;
          pair.item = static_cast<std::uint32_t>(ref.position) - 1U;
        } else if (ref.position != 0) {
          pair.flags = kPNPairRelative;
          pair.item = static_cast<std::uint32_t>(ref.position);
        } else {
          return false;
        }
        // A position spelled the same as an item has no Excel-saved sample.
        if (HasTextItem(cache, ref.field, PositionText(pair.flags, pair.item))) {
          return false;
        }
      }
      name.field = pivot_calc::kNoField;
      name.pairs = std::vector<pivot_calc::PNPair>{pair};
    }
    names->push_back(std::move(name));
  }
  const parser::AstNode* root = MoveLiteralSigns(parsed.arena, *parsed.root, /*fold=*/true);
  if (root == nullptr) {
    return false;
  }
  const auto name_operand = [&parsed](const parser::AstNode& node) -> std::optional<std::uint32_t> {
    const std::optional<std::size_t> slot = pivot::formula_ref_slot(node.as_name(), parsed.refs.size());
    return slot ? std::optional<std::uint32_t>(static_cast<std::uint32_t>(*slot)) : std::nullopt;
  };
  const std::vector<std::string> no_sheets;
  const SheetRangeTable no_ranges;
  auto encoded = encode_ptgs(*root, no_sheets, no_ranges, book_names, PtgRootClass::kValue, host, std::nullopt,
                             PtgEvaluation::kDynamicArray, NameShapes(), parsed.source, name_operand);
  if (!encoded || !encoded.value().rgcb.empty()) {
    return false;
  }
  *rgce = std::move(encoded.value().rgce);
  return true;
}

bool WriteArea(const pivot::PivotArea& in, pivot_area::PivotArea* out) {
  const bool measured_shape = in.outline.has_value() && !*in.outline && in.field_position.has_value() &&
                              *in.field_position == 0U && !(in.cache_index.has_value() && !*in.cache_index);
  if (!in.extra_children_xml.empty() || !measured_shape) {
    return false;
  }
  std::uint32_t flags = pivot_area::kAreaDataOnly;
  for (const auto& [name, value] : in.extra_attrs) {
    if (name != "dataOnly" || parse_xsd_bool(value, true) || (flags & pivot_area::kAreaDataOnly) == 0U) {
      return false;
    }
    flags &= ~pivot_area::kAreaDataOnly;
  }
  if (in.cache_index) {
    flags |= pivot_area::kAreaCacheIndex;
  }
  out->field = pivot_area::kNoField;
  out->type = pivot_area::kAreaTypeNormal;
  out->flags = flags;
  if (in.references.empty()) {
    return true;
  }
  std::vector<pivot_area::PivotAreaFilter> filters;
  for (const pivot::PivotAreaReference& ref : in.references) {
    if (!ref.field || !ref.extra_children_xml.empty()) {
      return false;
    }
    pivot_area::PivotAreaFilter filter;
    filter.field = *ref.field;
    filter.flags = pivot_area::kFilterAlways | pivot_area::kFilterSelected;
    for (const auto& [name, value] : ref.extra_attrs) {
      if (name != "selected" || parse_xsd_bool(value, true) || (filter.flags & pivot_area::kFilterSelected) == 0U) {
        return false;
      }
      filter.flags &= ~pivot_area::kFilterSelected;
    }
    filter.items = ref.items;
    filters.push_back(std::move(filter));
  }
  out->filters = std::move(filters);
  return true;
}

}  // namespace

namespace pivot_cache_bridge_detail {

Expected<pivot::PivotCalculatedItem, Error> ReadCalcItem(const pivot_calc::CalcItem& in, const pivot::PivotCache& cache,
                                                         const std::vector<XlsbName>& book_names) {
  if (in.field != pivot_calc::kNoField || !in.rgcb.empty()) {
    return Unmeasured("calculated item with a field index or formula extra data");
  }
  const std::vector<pivot_calc::PName> empty;
  const std::vector<pivot_calc::PName>& names = in.names ? *in.names : empty;
  std::vector<std::string> texts;
  for (std::size_t i = 0; i < names.size(); ++i) {
    const pivot_calc::PName& name = names[i];
    if (name.field != pivot_calc::kNoField || name.flags != kPNameFlags || !name.pairs || name.pairs->size() != 1U) {
      return Unmeasured("calculated item name shape");
    }
    const pivot_calc::PNPair& pair = name.pairs->front();
    const bool positional = pair.flags == kPNPairAbsolute || pair.flags == kPNPairRelative;
    if ((pair.flags != kPNPairByIndex && !positional) || (pair.flags == kPNPairRelative && pair.item == 0U)) {
      return Unmeasured("calculated item name kind");
    }
    if (pair.field >= cache.fields().size() ||
        (!positional && pair.item >= cache.fields()[pair.field].shared_items.size())) {
      return Corrupt("calculated item name points past the cache");
    }
    for (std::size_t j = 0; j < i; ++j) {
      const pivot_calc::PNPair& prior = names[j].pairs->front();
      if (prior.field == pair.field && prior.item == pair.item && prior.flags == pair.flags) {
        return Unmeasured("calculated item names table with a repeated entry");
      }
    }
    const pivot::PivotCacheField& field = cache.fields()[pair.field];
    std::string item_text;
    if (positional) {
      item_text = PositionText(pair.flags, pair.item);
    } else {
      const Value& item = field.shared_items[pair.item];
      if (!item.is_text() || item.as_text().empty()) {
        return Unmeasured("calculated item name over an item that is not text");
      }
      // Quotes keep a word with other characters whole, and a number from reading as a position.
      if (IsPlainItem(item.as_text()) && !PositionOf(item.as_text())) {
        item_text = std::string(item.as_text());
      } else {
        pivot::append_quoted_formula_name(item_text, item.as_text());
      }
    }
    std::string text;
    pivot::append_formula_name(text, field.name);
    text.append("[").append(item_text).append("]");
    texts.push_back(std::move(text));
  }
  pivot::PivotCalculatedItem item;
  ASSIGN_OR_RETURN(item.formula, RenderFormula(in.rgce, in.rgcb, texts, book_names, "calculated item"));
  item.has_area = in.area.has_value();
  if (in.area) {
    ASSIGN_OR_RETURN(item.area, ReadArea(*in.area, cache));
    if (!item.area.references.empty() && item.area.references.front().field.has_value()) {
      item.cache_field_index = *item.area.references.front().field;
    }
  }
  return item;
}

/// A calculated field's formula text: its PNames name cache fields (any field, a calculated one included) by
/// index, each spelled as the formula spells a field name.
Expected<std::string, Error> ReadFieldFormula(const pcd::Field& in, const pivot::PivotCache& cache,
                                              const std::vector<XlsbName>& book_names) {
  if (!in.formula_rgcb.empty()) {
    return Unmeasured("calculated field formula extra data");
  }
  std::vector<pivot_calc::PName> names;
  if (!in.names.empty()) {
    ASSIGN_OR_RETURN(names, pivot_calc::decode_names(in.names));
  }
  std::vector<std::string> texts;
  for (std::size_t i = 0; i < names.size(); ++i) {
    const pivot_calc::PName& name = names[i];
    if (name.flags != kPNameFlags || name.pairs) {
      return Unmeasured("calculated field name shape");
    }
    if (name.field >= cache.fields().size()) {
      return Corrupt("calculated field name points past the cache");
    }
    for (std::size_t j = 0; j < i; ++j) {
      if (names[j].field == name.field) {
        return Unmeasured("calculated field names table with a repeated entry");
      }
    }
    std::string text;
    pivot::append_formula_name(text, cache.fields()[name.field].name);
    texts.push_back(std::move(text));
  }
  return RenderFormula(*in.formula_rgce, in.formula_rgcb, texts, book_names, "calculated field");
}

bool WriteFieldFormula(std::optional<pivot::ParsedFormula>* parsed, const pivot::PivotCache& cache, ExcelHost host,
                       const NameTable& book_names, pcd::Field* out) {
  std::vector<pivot_calc::PName> names;
  std::vector<std::uint8_t> rgce;
  if (!LowerFormula(parsed, cache, host, book_names, &rgce, &names)) {
    return false;
  }
  out->formula_rgce = std::move(rgce);
  // A formula naming no field has no names table.
  if (!names.empty()) {
    pivot_calc::encode_names(names, &out->names);
  }
  return true;
}

bool WriteCalcItem(const pivot::PivotCalculatedItem& in, std::optional<pivot::ParsedFormula>* parsed,
                   const pivot::PivotCache& cache, ExcelHost host, const NameTable& book_names,
                   pivot_calc::CalcItem* out) {
  if (in.has_field_attr || !in.extra_children_xml.empty()) {
    return false;
  }
  if (in.cache_field_index >= cache.fields().size()) {
    return false;
  }
  std::vector<pivot_calc::PName> names;
  std::vector<std::uint8_t> rgce;
  if (!LowerFormula(parsed, cache, host, book_names, &rgce, &names)) {
    return false;
  }
  out->field = pivot_calc::kNoField;
  out->rgce = std::move(rgce);
  if (!names.empty()) {
    out->names = std::move(names);
  }
  if (in.has_area) {
    pivot_area::PivotArea area;
    if (!WriteArea(in.area, &area)) {
      return false;
    }
    out->area = std::move(area);
  }
  return true;
}

}  // namespace pivot_cache_bridge_detail

std::vector<XlsbName> later_function_names(std::vector<XlsbName> names) {
  for (XlsbName& name : names) {
    if (!strings::case_insensitive_starts_with(name.name, parser::kFnPrefix)) {
      name.name.clear();
    }
  }
  return names;
}

bool names_workbook_records(const std::vector<std::uint8_t>& definition) {
  constexpr std::size_t kFieldNameAt = 20;
  const auto take_counted = [](ByteSpan& p, ByteSpan* out) {
    const auto size = read_u32(p);
    if (!size || p.size < size.value()) {
      return false;
    }
    *out = ByteSpan{p.data, size.value()};
    p = ByteSpan{p.data + size.value(), p.size - size.value()};
    return true;
  };
  const auto any_operand = [](std::uint32_t, Arena& a) -> Expected<parser::AstNode*, Error> {
    return parser::make_name_ref(a, "x");
  };
  for (const FramedRecord& record : split_records(definition)) {
    ByteSpan p = record.payload;
    if (record.type == pivot_records::kBeginPCDField) {
      if (p.size < kFieldNameAt || (p.data[1] & pcd::kFieldFormula) == 0U) {
        continue;
      }
      const bool captioned = (p.data[0] & pcd::kFieldCaption) != 0U;
      p = ByteSpan{p.data + kFieldNameAt, p.size - kFieldNameAt};
      if (!read_xlwidestring(p) || (captioned && !read_xlwidestring(p))) {
        return true;
      }
    } else if (record.type != pivot_records::kBeginPCDCalcItem) {
      continue;
    } else if (!read_u32(p)) {
      return true;
    }
    ByteSpan rgce;
    ByteSpan rgcb;
    Arena arena;
    if (!take_counted(p, &rgce) || !take_counted(p, &rgcb) ||
        !decode_ptgs(rgce, rgcb, arena, {}, {}, {}, {}, -1, std::nullopt, nullptr, nullptr, any_operand)) {
      return true;
    }
  }
  return false;
}

void collect_calculated_formula_names(const pivot::PivotCache& cache, std::vector<std::string>& names, NameSet& seen,
                                      PlaceholderMarks& marks) {
  pivot::ParsedCacheFormulas formulas;
  Workbook::parse_pivot_cache_formulas(cache, &formulas);
  for (const auto* parsed_formulas : {&formulas.fields, &formulas.items}) {
    for (const std::optional<pivot::ParsedFormula>& parsed : *parsed_formulas) {
      if (!parsed) {
        continue;
      }
      std::vector<std::string> found;
      std::vector<std::string> user_functions;
      NameSet found_seen;
      collect_ptg_names(*parsed->root, found, found_seen, nullptr, user_functions, marks);
      for (std::string& name : found) {
        // The others stand for the formula's fields and items; IFERROR is called by its id, and its record is not
        // needed.
        if (strings::case_insensitive_starts_with(name, parser::kFnPrefix) &&
            !DeclaresHiddenNameOnly(std::string_view(name).substr(parser::kFnPrefix.size())) &&
            seen.insert(name).second) {
          names.push_back(std::move(name));
        }
      }
    }
  }
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
