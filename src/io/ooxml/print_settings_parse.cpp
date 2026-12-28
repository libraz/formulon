
#include "io/ooxml/print_settings_parse.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "io/color_spec_xml.h"
#include "io/ooxml/package_validator.h"
#include "io/xml_utils.h"
#include "io/xsd_double.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "utils/index_sort.h"
#include "utils/resource_budget.h"
#include "utils/xsd_bool.h"

namespace formulon {
namespace io {
namespace ooxml {

void apply_structured_page_setup(const pugi::xml_node& page_setup, PageSetup& out) {
  if (pugi::xml_attribute attr = page_setup.attribute("orientation"); attr) {
    const std::string_view value = attr.value();
    if (value == "portrait") {
      out.orientation = Orientation::kPortrait;
    } else if (value == "landscape") {
      out.orientation = Orientation::kLandscape;
    } else {
      out.orientation = Orientation::kDefault;
    }
  }
  if (pugi::xml_attribute attr = page_setup.attribute("paperSize"); attr) {
    out.paper_size = parse_xml_u32_attr(attr, out.paper_size);
  }
  if (pugi::xml_attribute attr = page_setup.attribute("scale"); attr) {
    out.scale = parse_xml_u32_attr(attr, out.scale);
  }
  if (pugi::xml_attribute attr = page_setup.attribute("fitToWidth"); attr) {
    out.fit_to_width = parse_xml_u32_attr(attr, out.fit_to_width);
  }
  if (pugi::xml_attribute attr = page_setup.attribute("fitToHeight"); attr) {
    out.fit_to_height = parse_xml_u32_attr(attr, out.fit_to_height);
  }
  if (pugi::xml_attribute attr = page_setup.attribute("pageOrder"); attr) {
    out.page_order =
        std::string_view(attr.value()) == "overThenDown" ? PageOrder::kOverThenDown : PageOrder::kDownThenOver;
  }
}

void apply_structured_page_margins(const pugi::xml_node& page_margins, PageMargins& out) {
  const auto margin = [&page_margins](const char* name, double& field) {
    double value = 0.0;
    if (parse_xsd_nonneg_double(attr_str(page_margins, name), &value)) {
      field = value;
    }
  };
  margin("left", out.left);
  margin("right", out.right);
  margin("top", out.top);
  margin("bottom", out.bottom);
  margin("header", out.header);
  margin("footer", out.footer);
}

std::size_t read_manual_breaks(const pugi::xml_node& breaks_node, std::vector<ManualBreak>& out) {
  if (!breaks_node) {
    return 0U;
  }
  const std::size_t before = out.size();
  std::size_t stated = 0U;
  for (pugi::xml_node brk = breaks_node.child("brk"); brk; brk = brk.next_sibling("brk")) {
    ++stated;
    // Excel drops a break whose stated `id` is not an unsigned integer.
    const pugi::xml_attribute id = brk.attribute("id");
    const std::optional<std::uint32_t> index = id ? parse_xml_u32_attr_strict(id) : std::optional<std::uint32_t>(0U);
    if (!index) {
      continue;
    }
    ManualBreak entry;
    // `id` is already the 0-based index the break precedes: Excel writes
    // `<brk id="20"/>` for a break placed before row 21, i.e. the count of
    // rows on the page the break ends. Subtracting one here moved every
    // manual break in an Excel-authored file one track early, and the
    // writer's matching increment put it back on save -- so a Formulon
    // read/write cycle looked clean while Formulon and Excel disagreed
    // about where the page ended. Excel 365 authors a
    // manual break before row 21 / column D produces `id="20"` / `id="3"`.
    entry.id = *index;
    entry.min = attr_u32(brk, "min", 0U);
    entry.max = attr_u32(brk, "max", 0U);
    // `man` defaults to false (ECMA-376 §18.3.1.1): a break without it is
    // automatic and must not be re-emitted as a user break.
    entry.manual = read_xsd_bool(brk, "man", false);
    entry.pivot = read_xsd_bool(brk, "pt", false);
    out.push_back(entry);
  }
  // Every other producer of these vectors - the C ABI's upsert / erase
  // pair, and the break shifting that follows a structural edit - keeps
  // them strictly increasing by `id`, and the consumers rely on it: the
  // mutators binary-search, the paginator scans forward, and the
  // enumeration API documents ascending order. A file is under no such
  // obligation, and a third-party writer emitting `<brk>` in authoring
  // order rather than sheet order would leave a loaded workbook where
  // `fm_sheet_remove_column_break` silently matches nothing and an upsert
  // appends a duplicate index. Normalising here makes the invariant hold
  // for the load path too, at the cost of the document order of a list
  // whose order carries no meaning.
  // Stable, so a repeated `id` keeps the span the document stated first
  // rather than an arbitrary one of the duplicates.
  normalize_manual_breaks(out);
  return before + stated - out.size();
}

void normalize_manual_breaks(std::vector<ManualBreak>& breaks) {
  sort_by_index(breaks, [](const ManualBreak& lhs, const ManualBreak& rhs) { return lhs.id < rhs.id; });
  breaks.erase(std::unique(breaks.begin(), breaks.end(),
                           [](const ManualBreak& a, const ManualBreak& b) { return a.id == b.id; }),
               breaks.end());
  // The loader must not accept more breaks than the authoring API does,
  // or reading a file and adding one break to it would fail where the
  // same edit on a freshly built sheet succeeds.
  if (breaks.size() > kMaxManualBreaksPerAxis) {
    breaks.resize(kMaxManualBreaksPerAxis);
  }
}

bool read_fit_to_page(const pugi::xml_node& sheet_pr) {
  const pugi::xml_node page_setup_pr = sheet_pr.child("pageSetUpPr");
  if (!page_setup_pr) {
    return false;
  }
  return read_xsd_bool(page_setup_pr, "fitToPage", false);
}

void set_chartsheet_orientation(pugi::xml_node page_setup, std::string_view value) {
  pugi::xml_attribute attr = page_setup.attribute("orientation");
  if (!attr) {
    pugi::xml_attribute before;
    for (const char* name : {"paperSize", "paperHeight", "paperWidth", "firstPageNumber"}) {
      if (const pugi::xml_attribute leading = page_setup.attribute(name)) {
        before = leading;
      }
    }
    attr =
        before ? page_setup.insert_attribute_after("orientation", before) : page_setup.prepend_attribute("orientation");
  }
  attr.set_value(std::string(value).c_str());
}

void read_print_settings(const pugi::xml_node& root, SheetPrintSettings& print) {
  if (pugi::xml_node sheet_pr = root.child("sheetPr"); sheet_pr) {
    // Capture the whole `<sheetPr>` verbatim whenever it exists — it may
    // carry only `tabColor` / `codeName` (VBA binding) with no
    // `<pageSetUpPr>` child, and gating on that child dropped such sheets'
    // `<sheetPr>` entirely on save. The structured `fit_to_page` view is
    // populated additionally when `<pageSetUpPr>` is present.
    print.sheet_pr_xml = raw_xml(sheet_pr);
    print.page_setup.fit_to_page = read_fit_to_page(sheet_pr);
    print.tab_color = read_tab_color(sheet_pr);
  }
  if (pugi::xml_node page_margins = root.child("pageMargins")) {
    print.page_margins_xml = raw_xml(page_margins);
    apply_structured_page_margins(page_margins, print.page_margins);
  }
  if (pugi::xml_node page_setup = root.child("pageSetup")) {
    print.page_setup_xml = raw_xml(page_setup);
    print.printer_settings_rid = relationship_ref_id(page_setup);
    apply_structured_page_setup(page_setup, print.page_setup);
  }
  if (pugi::xml_node print_options = root.child("printOptions")) {
    print.print_options_xml = raw_xml(print_options);
  }
  if (pugi::xml_node header_footer = root.child("headerFooter")) {
    print.header_footer_xml = raw_xml(header_footer);
  }
}

ColorSpec read_tab_color(const pugi::xml_node& sheet_pr) {
  const pugi::xml_node tab = child_local(sheet_pr, "tabColor");
  ColorSpec color = read_color_spec(tab);
  if (color.kind == ColorSpec::Kind::kAuto && !read_xsd_bool(tab, "auto", false)) {
    color = ColorSpec{};
  }
  return color;
}

void refresh_structured_views(std::string_view element_name, std::string_view fragment, SheetPrintSettings& settings) {
  // `printOptions` and `headerFooter` have no structured projection; their
  // raw fragment is the whole model, so there is nothing to re-derive.
  const bool is_page_setup = element_name == "pageSetup";
  const bool is_page_margins = element_name == "pageMargins";
  const bool is_sheet_pr = element_name == "sheetPr";
  if (!is_page_setup && !is_page_margins && !is_sheet_pr) {
    return;
  }

  // Reset first so an attribute the new fragment omits reverts to the
  // ECMA-376 default rather than lingering from the previous fragment.
  // `fit_to_page` is owned by `<sheetPr>`, so each branch resets only the
  // fields its own element can state.
  const PageSetup defaults;
  if (is_page_setup) {
    settings.page_setup.orientation = defaults.orientation;
    settings.page_setup.paper_size = defaults.paper_size;
    settings.page_setup.scale = defaults.scale;
    settings.page_setup.fit_to_width = defaults.fit_to_width;
    settings.page_setup.fit_to_height = defaults.fit_to_height;
    settings.page_setup.page_order = defaults.page_order;
  } else if (is_page_margins) {
    settings.page_margins = PageMargins{};
  } else {
    settings.page_setup.fit_to_page = defaults.fit_to_page;
    settings.tab_color = ColorSpec{};
  }

  if (fragment.empty()) {
    return;
  }

  pugi::xml_document doc;
  if (!doc.load_buffer(fragment.data(), fragment.size(), pugi::parse_default, pugi::encoding_utf8)) {
    return;
  }
  const pugi::xml_node root = doc.first_child();
  if (!root) {
    return;
  }
  if (is_page_setup) {
    apply_structured_page_setup(root, settings.page_setup);
  } else if (is_page_margins) {
    apply_structured_page_margins(root, settings.page_margins);
  } else {
    settings.page_setup.fit_to_page = read_fit_to_page(root);
    settings.tab_color = read_tab_color(root);
  }
}

std::string build_page_breaks_xml(std::string_view element, const std::vector<ManualBreak>& breaks) {
  const auto manual_count = static_cast<std::size_t>(
      std::count_if(breaks.begin(), breaks.end(), [](const ManualBreak& brk) { return brk.manual; }));
  if (manual_count == 0U) {
    return {};
  }
  // Rough size estimate so the buffer rarely reallocates: a fixed
  // allowance for the wrapper element plus one allowance per `<brk>`.
  constexpr std::size_t kBreaksWrapperReserveBytes = 48U;
  constexpr std::size_t kPerBreakReserveBytes = 48U;
  std::string out;
  out.reserve(kBreaksWrapperReserveBytes + manual_count * kPerBreakReserveBytes);
  out.push_back('<');
  out.append(element);
  append_xml_attr_uint(out, "count", manual_count);
  append_xml_attr_uint(out, "manualBreakCount", manual_count);
  out.append(">");
  for (const ManualBreak& brk : breaks) {
    if (!brk.manual) {
      continue;
    }
    out.append("<brk");
    append_xml_attr_uint(out, "id", brk.id);
    if (brk.min != 0U) {
      append_xml_attr_uint(out, "min", brk.min);
    }
    append_xml_attr_uint(out, "max", brk.max);
    emit_xsd_bool_attr(out, "man", true);
    if (brk.pivot) {
      emit_xsd_bool_attr(out, "pt", true);
    }
    out.append("/>");
  }
  out.append("</");
  out.append(element);
  out.push_back('>');
  return out;
}

}  // namespace ooxml
}  // namespace io
}  // namespace formulon
