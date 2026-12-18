#include "io/color_spec_xml.h"

#include "io/xml_utils.h"
#include "utils/number_text.h"
#include "utils/xsd_bool.h"

namespace formulon {
namespace io {

ColorSpec read_color_spec(const pugi::xml_node& node) {
  ColorSpec spec;
  if (!node) {
    return spec;
  }
  if (pugi::xml_attribute rgb = node.attribute("rgb"); rgb) {
    spec.kind = ColorSpec::Kind::kRgb;
    spec.rgb = parse_argb_hex(rgb.value(), 0xFF000000U);
  } else if (pugi::xml_attribute theme = node.attribute("theme"); theme) {
    spec.kind = ColorSpec::Kind::kTheme;
    spec.theme = parse_xml_u32_attr(theme, 0U);
  } else if (pugi::xml_attribute indexed = node.attribute("indexed"); indexed) {
    spec.kind = ColorSpec::Kind::kIndexed;
    spec.indexed = parse_xml_u32_attr(indexed, 0U);
  } else if (read_xsd_bool(node.attribute("auto"), false)) {
    spec.kind = ColorSpec::Kind::kAuto;
  } else {
    return spec;
  }
  // Signed by design (ECMA-376 bounds it to [-1.0, 1.0]); attr_f64 rejects NaN and infinity.
  spec.tint = quantize_tint(attr_f64(node, "tint", 0.0));
  return spec;
}

namespace {

// Calls `emit(name, value)` for each attribute `spec` writes, in Excel's order: the selector, then a non-zero tint.
template <typename Emit>
void for_each_color_attr(const ColorSpec& spec, std::uint32_t fallback_argb, Emit&& emit) {
  char buf[24];
  switch (spec.kind) {
    case ColorSpec::Kind::kTheme:
      format_unsigned(buf, sizeof(buf), spec.theme);
      emit("theme", buf);
      break;
    case ColorSpec::Kind::kIndexed:
      format_unsigned(buf, sizeof(buf), spec.indexed);
      emit("indexed", buf);
      break;
    case ColorSpec::Kind::kAuto:
      emit("auto", "1");
      break;
    case ColorSpec::Kind::kRgb:
    case ColorSpec::Kind::kNone:
      format_hex(buf, sizeof(buf), spec.kind == ColorSpec::Kind::kRgb ? spec.rgb : fallback_argb, 8, true);
      emit("rgb", buf);
      break;
  }
  if (spec.kind != ColorSpec::Kind::kNone && spec.tint != 0.0) {
    std::string tint;
    append_xml_number(tint, spec.tint);
    emit("tint", tint.c_str());
  }
}

}  // namespace

void append_color_spec_attrs(std::string& out, const ColorSpec& spec, std::uint32_t fallback_argb) {
  for_each_color_attr(spec, fallback_argb,
                      [&out](const char* name, const char* value) { append_xml_attr(out, name, value); });
}

void set_color_spec_attrs(pugi::xml_node node, const ColorSpec& spec) {
  while (node.first_attribute()) {
    node.remove_attribute(node.first_attribute());
  }
  for_each_color_attr(spec, 0U,
                      [&node](const char* name, const char* value) { node.append_attribute(name).set_value(value); });
}

}  // namespace io
}  // namespace formulon
