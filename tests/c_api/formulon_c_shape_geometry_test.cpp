//
// C ABI tests for the geometry fields of a shape: connector glue, preset
// adjust values, the text direction and the text keys.

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <fstream>
#include <iterator>
#include <limits>
#include <string>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "formulon_c_test_helpers.h"
#include "gtest/gtest.h"
#include "passthrough_part.h"
#include "sheet.h"
#include "workbook.h"

namespace {

using Bytes = std::vector<std::uint8_t>;

constexpr const char* kDrawingPath = "xl/drawings/drawing1.xml";

std::string Marker(const char* tag, std::uint32_t row) {
  return std::string("<xdr:") + tag + "><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>" + std::to_string(row) +
         "</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:" + tag + ">";
}

std::string Anchor(std::uint32_t row, const std::string& content) {
  return "<xdr:twoCellAnchor>" + Marker("from", row) + Marker("to", row + 3) + content +
         "<xdr:clientData/></xdr:twoCellAnchor>";
}

std::string Rect(std::uint32_t id) {
  return "<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"" + std::to_string(id) + "\" name=\"Rectangle " +
         std::to_string(id) +
         "\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/>"
         "<a:ext cx=\"914400\" cy=\"457200\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr>"
         "</xdr:sp>";
}

std::string Connector(std::uint32_t id, const std::string& glue) {
  return "<xdr:cxnSp macro=\"\"><xdr:nvCxnSpPr><xdr:cNvPr id=\"" + std::to_string(id) + "\" name=\"Connector " +
         std::to_string(id) + "\"/><xdr:cNvCxnSpPr>" + glue +
         "</xdr:cNvCxnSpPr></xdr:nvCxnSpPr><xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"914400\" "
         "cy=\"457200\"/></a:xfrm><a:prstGeom prst=\"straightConnector1\"><a:avLst/></a:prstGeom></xdr:spPr>"
         "</xdr:cxnSp>";
}

// Rectangles 2 and 3; connector 4 glued at both ends, connector 5 at its start only.
void AddConnectorDrawing(fm_workbook_t* wb) {
  const std::string drawing =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
      "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
      "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
      "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
      Anchor(0, Rect(2)) + Anchor(5, Rect(3)) +
      Anchor(10, Connector(4, "<a:stCxn id=\"2\" idx=\"3\"/><a:endCxn id=\"3\" idx=\"1\"/>")) +
      Anchor(15, Connector(5, "<a:stCxn id=\"2\" idx=\"0\"/>")) + "</xdr:wsDr>";
  formulon::Workbook& model = wb->workbook();
  ASSERT_TRUE(static_cast<bool>(model.add_passthrough_part(
      formulon::PassthroughPart(kDrawingPath, "application/vnd.openxmlformats-officedocument.drawing+xml",
                                Bytes(drawing.begin(), drawing.end())))));
  model.sheet(0).set_drawing_rel_target(kDrawingPath);
}

fm_shape_spec_t ShapeSpec(const char* prst) {
  fm_shape_spec_t s = FM_STRUCT_INIT(fm_shape_spec_t);
  s.placement = FM_STRUCT_INIT(fm_drawing_placement_spec_t);
  s.placement.anchor.kind = FM_ANCHOR_KIND_TWO_CELL;
  s.placement.anchor.from_row = 1;
  s.placement.anchor.from_col = 1;
  s.placement.anchor.to_row = 5;
  s.placement.anchor.to_col = 4;
  s.preset_geometry = prst;
  return s;
}

uint32_t AddShape(fm_workbook_t* wb, const fm_shape_spec_t& spec) {
  uint32_t id = 0;
  EXPECT_EQ(fm_sheet_add_shape(wb, 0, &spec, &id), FM_STATUS_OK) << fm_get_last_error_message();
  return id;
}

fm_shape_info_t ReadShape(const fm_workbook_t* wb, uint32_t id) {
  fm_shape_info_t out = FM_STRUCT_INIT(fm_shape_info_t);
  int32_t present = 0;
  EXPECT_EQ(fm_sheet_get_shape(wb, 0, id, &present, &out), FM_STATUS_OK) << fm_get_last_error_message();
  EXPECT_EQ(present, 1);
  return out;
}

fm_status_t Patch(fm_workbook_t* wb, uint32_t id, const fm_shape_patch_t& patch) {
  return fm_sheet_update_shape(wb, 0, id, nullptr, &patch);
}

void SaveAndReload(const WorkbookGuard& source, WorkbookGuard* out) {
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(source.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), FM_STATUS_OK)
      << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &out->handle), FM_STATUS_OK)
      << fm_get_last_error_message();
}

// The adjust value named `name`, or -1 when the shape lists none by that name.
int64_t AdjustValue(const fm_shape_info_t& info, const char* name) {
  for (uint32_t i = 0; i < info.adjust_values_count; ++i) {
    if (std::string(info.adjust_values[i].name) == name) {
      return info.adjust_values[i].value;
    }
  }
  return -1;
}

TEST(FormulonCApiShapeGeometry, EnumOrdinals) {
  EXPECT_EQ(FM_SHAPE_TEXT_VERT_ABSENT, -1);
  EXPECT_EQ(FM_SHAPE_TEXT_VERT_HORZ, 0);
  EXPECT_EQ(FM_SHAPE_TEXT_VERT_VERT270, 2);
  EXPECT_EQ(FM_SHAPE_TEXT_VERT_EA_VERT, 3);
  EXPECT_EQ(FM_SHAPE_TEXT_VERT_MONGOLIAN_VERT, 6);
}

// A glued connector reports both ends; a free end and a plain shape report none.
TEST(FormulonCApiShapeGeometry, ConnectorGlueReads) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  AddConnectorDrawing(wb.handle);

  WorkbookGuard again;
  SaveAndReload(wb, &again);
  for (const fm_workbook_t* book :
       {static_cast<const fm_workbook_t*>(wb.handle), static_cast<const fm_workbook_t*>(again.handle)}) {
    const fm_shape_info_t both = ReadShape(book, 4);
    ASSERT_EQ(both.has_start_connection, 1);
    EXPECT_EQ(both.start_connection.object_id, 2U);
    EXPECT_EQ(both.start_connection.site_index, 3U);
    ASSERT_EQ(both.has_end_connection, 1);
    EXPECT_EQ(both.end_connection.object_id, 3U);
    EXPECT_EQ(both.end_connection.site_index, 1U);

    const fm_shape_info_t start_only = ReadShape(book, 5);
    EXPECT_EQ(start_only.has_start_connection, 1);
    EXPECT_EQ(start_only.start_connection.site_index, 0U);
    EXPECT_EQ(start_only.has_end_connection, 0);
    EXPECT_EQ(start_only.end_connection.object_id, 0U);

    const fm_shape_info_t rect = ReadShape(book, 2);
    EXPECT_EQ(rect.has_start_connection, 0);
    EXPECT_EQ(rect.has_end_connection, 0);
  }
}

// Flipping a glued connector unglues both of its ends.
TEST(FormulonCApiShapeGeometry, FlipUngluesAConnector) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  AddConnectorDrawing(wb.handle);
  fm_shape_patch_t flip = FM_STRUCT_INIT(fm_shape_patch_t);
  flip.flip_h_op = FM_PATCH_OP_SET;
  flip.flip_h = 1;
  ASSERT_EQ(Patch(wb.handle, 4, flip), FM_STATUS_OK) << fm_get_last_error_message();
  const fm_shape_info_t out = ReadShape(wb.handle, 4);
  EXPECT_EQ(out.flip_h, 1);
  EXPECT_EQ(out.has_start_connection, 0);
  EXPECT_EQ(out.has_end_connection, 0);
}

// Adjust values are written on add, merged by name on update, and removed by CLEAR.
TEST(FormulonCApiShapeGeometry, AdjustValuesSetMergeAndClear) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  const uint32_t plain = AddShape(wb.handle, ShapeSpec("wedgeRectCallout"));
  const fm_shape_info_t none = ReadShape(wb.handle, plain);
  EXPECT_EQ(none.adjust_values_count, 0U);
  EXPECT_EQ(none.adjust_values, nullptr);

  const fm_shape_adjust_t values[] = {{"adj1", -20000}, {"adj2", 60000}};
  fm_shape_spec_t spec = ShapeSpec("wedgeRectCallout");
  spec.adjust_values = values;
  spec.adjust_values_count = 2;
  const uint32_t id = AddShape(wb.handle, spec);

  WorkbookGuard again;
  SaveAndReload(wb, &again);
  fm_shape_info_t out = ReadShape(again.handle, id);
  ASSERT_EQ(out.adjust_values_count, 2U);
  EXPECT_STREQ(out.adjust_values[0].name, "adj1");
  EXPECT_EQ(out.adjust_values[0].value, -20000);
  EXPECT_STREQ(out.adjust_values[1].name, "adj2");
  EXPECT_EQ(out.adjust_values[1].value, 60000);

  const fm_shape_adjust_patch_t edits[] = {{"adj1", FM_PATCH_OP_CLEAR, 0}, {"adj2", FM_PATCH_OP_SET, 10000}};
  fm_shape_patch_t patch = FM_STRUCT_INIT(fm_shape_patch_t);
  patch.adjust_values = edits;
  patch.adjust_values_count = 2;
  ASSERT_EQ(Patch(again.handle, id, patch), FM_STATUS_OK) << fm_get_last_error_message();
  out = ReadShape(again.handle, id);
  EXPECT_EQ(out.adjust_values_count, 1U);
  EXPECT_EQ(AdjustValue(out, "adj1"), -1);
  EXPECT_EQ(AdjustValue(out, "adj2"), 10000);

  // A patch without entries keeps every guide.
  const fm_shape_patch_t keep = FM_STRUCT_INIT(fm_shape_patch_t);
  ASSERT_EQ(Patch(again.handle, id, keep), FM_STATUS_OK) << fm_get_last_error_message();
  EXPECT_EQ(AdjustValue(ReadShape(again.handle, id), "adj2"), 10000);
}

// Malformed adjust-value edits are refused and change nothing.
TEST(FormulonCApiShapeGeometry, AdjustValueRefusals) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  const fm_shape_adjust_t start[] = {{"adj1", 5000}};
  fm_shape_spec_t spec = ShapeSpec("wedgeRectCallout");
  spec.adjust_values = start;
  spec.adjust_values_count = 1;
  const uint32_t id = AddShape(wb.handle, spec);

  const auto patch_with = [&](const fm_shape_adjust_patch_t* edits, uint32_t count) {
    fm_shape_patch_t p = FM_STRUCT_INIT(fm_shape_patch_t);
    p.adjust_values = edits;
    p.adjust_values_count = count;
    return Patch(wb.handle, id, p);
  };
  const fm_shape_adjust_patch_t keep[] = {{"adj1", FM_PATCH_OP_KEEP, 1}};
  EXPECT_EQ(patch_with(keep, 1), FM_STATUS_INVALID_ARGUMENT);
  const fm_shape_adjust_patch_t bad_op[] = {{"adj1", static_cast<fm_patch_op_t>(3), 1}};
  EXPECT_EQ(patch_with(bad_op, 1), FM_STATUS_INVALID_ARGUMENT);
  const fm_shape_adjust_patch_t unnamed[] = {{nullptr, FM_PATCH_OP_SET, 1}};
  EXPECT_EQ(patch_with(unnamed, 1), FM_STATUS_INVALID_ARGUMENT);
  const fm_shape_adjust_patch_t empty[] = {{"", FM_PATCH_OP_SET, 1}};
  EXPECT_EQ(patch_with(empty, 1), FM_STATUS_INVALID_ARGUMENT);
  const fm_shape_adjust_patch_t repeated[] = {{"adj1", FM_PATCH_OP_SET, 1}, {"adj1", FM_PATCH_OP_CLEAR, 0}};
  const fm_shape_adjust_patch_t undefined[] = {{"adj3", FM_PATCH_OP_SET, 1}};
  EXPECT_EQ(patch_with(repeated, 2), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(patch_with(undefined, 1), FM_STATUS_INVALID_ARGUMENT);
  const fm_shape_adjust_patch_t bad_utf8[] = {{"adj\xC3", FM_PATCH_OP_SET, 1}};
  EXPECT_EQ(patch_with(bad_utf8, 1), FM_STATUS_BINDING_UTF8ENCODING_ERROR);
  EXPECT_EQ(patch_with(nullptr, 1), FM_STATUS_INVALID_ARGUMENT);
  const std::vector<fm_shape_adjust_patch_t> many(65, fm_shape_adjust_patch_t{"adj1", FM_PATCH_OP_SET, 1});
  EXPECT_EQ(patch_with(many.data(), 65), FM_STATUS_SECURITY_RESOURCE_LIMIT);
  EXPECT_EQ(AdjustValue(ReadShape(wb.handle, id), "adj1"), 5000);

  uint32_t ignored = 0;
  fm_shape_spec_t null_array = ShapeSpec("wedgeRectCallout");
  null_array.adjust_values_count = 1;
  EXPECT_EQ(fm_sheet_add_shape(wb.handle, 0, &null_array, &ignored), FM_STATUS_INVALID_ARGUMENT);
  const std::vector<fm_shape_adjust_t> too_many(65, fm_shape_adjust_t{"adj1", 1});
  fm_shape_spec_t over = ShapeSpec("wedgeRectCallout");
  over.adjust_values = too_many.data();
  over.adjust_values_count = 65;
  EXPECT_EQ(fm_sheet_add_shape(wb.handle, 0, &over, &ignored), FM_STATUS_SECURITY_RESOURCE_LIMIT);
  const fm_shape_adjust_t twice[] = {{"adj1", 1}, {"adj1", 2}};
  fm_shape_spec_t dup = ShapeSpec("wedgeRectCallout");
  dup.adjust_values = twice;
  dup.adjust_values_count = 2;
  EXPECT_EQ(fm_sheet_add_shape(wb.handle, 0, &dup, &ignored), FM_STATUS_INVALID_ARGUMENT);
}

// The text direction is unstated by default, set by add and update, and removed by CLEAR.
TEST(FormulonCApiShapeGeometry, TextDirectionSetAndClear) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  fm_shape_spec_t plain = ShapeSpec("rect");
  plain.text = "Text";
  const uint32_t unstated = AddShape(wb.handle, plain);
  EXPECT_EQ(ReadShape(wb.handle, unstated).text_vert, FM_SHAPE_TEXT_VERT_ABSENT);

  fm_shape_spec_t spec = ShapeSpec("rect");
  spec.text = "Text";
  spec.has_text_vert = 1;
  spec.text_vert = FM_SHAPE_TEXT_VERT_VERT270;
  const uint32_t id = AddShape(wb.handle, spec);
  WorkbookGuard again;
  SaveAndReload(wb, &again);
  EXPECT_EQ(ReadShape(again.handle, id).text_vert, FM_SHAPE_TEXT_VERT_VERT270);
  // Horizontal is a stated value, distinct from none.
  fm_shape_patch_t horz = FM_STRUCT_INIT(fm_shape_patch_t);
  horz.text_vert_op = FM_PATCH_OP_SET;
  horz.text_vert = FM_SHAPE_TEXT_VERT_HORZ;
  ASSERT_EQ(Patch(again.handle, id, horz), FM_STATUS_OK) << fm_get_last_error_message();
  EXPECT_EQ(ReadShape(again.handle, id).text_vert, FM_SHAPE_TEXT_VERT_HORZ);

  fm_shape_patch_t clear = FM_STRUCT_INIT(fm_shape_patch_t);
  clear.text_vert_op = FM_PATCH_OP_CLEAR;
  ASSERT_EQ(Patch(again.handle, id, clear), FM_STATUS_OK) << fm_get_last_error_message();
  EXPECT_EQ(ReadShape(again.handle, id).text_vert, FM_SHAPE_TEXT_VERT_ABSENT);
}

// A text direction outside the enumeration, or on a connector, is refused.
TEST(FormulonCApiShapeGeometry, TextDirectionRefusals) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  const uint32_t id = AddShape(wb.handle, ShapeSpec("rect"));
  for (const int32_t value : {-1, 7}) {
    fm_shape_patch_t p = FM_STRUCT_INIT(fm_shape_patch_t);
    p.text_vert_op = FM_PATCH_OP_SET;
    p.text_vert = value;
    EXPECT_EQ(Patch(wb.handle, id, p), FM_STATUS_INVALID_ARGUMENT) << value;
    fm_shape_spec_t s = ShapeSpec("rect");
    s.has_text_vert = 1;
    s.text_vert = value;
    uint32_t ignored = 0;
    EXPECT_EQ(fm_sheet_add_shape(wb.handle, 0, &s, &ignored), FM_STATUS_INVALID_ARGUMENT) << value;
  }
  fm_shape_patch_t bad_op = FM_STRUCT_INIT(fm_shape_patch_t);
  bad_op.text_vert_op = static_cast<fm_patch_op_t>(3);
  EXPECT_EQ(Patch(wb.handle, id, bad_op), FM_STATUS_INVALID_ARGUMENT);
  fm_shape_spec_t flag = ShapeSpec("rect");
  flag.has_text_vert = 2;
  uint32_t ignored = 0;
  EXPECT_EQ(fm_sheet_add_shape(wb.handle, 0, &flag, &ignored), FM_STATUS_INVALID_ARGUMENT);

  const uint32_t connector = AddShape(wb.handle, ShapeSpec("straightConnector1"));
  fm_shape_patch_t vert = FM_STRUCT_INIT(fm_shape_patch_t);
  vert.text_vert_op = FM_PATCH_OP_SET;
  vert.text_vert = FM_SHAPE_TEXT_VERT_VERT;
  EXPECT_EQ(Patch(wb.handle, connector, vert), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(ReadShape(wb.handle, connector).text_vert, FM_SHAPE_TEXT_VERT_ABSENT);
  EXPECT_EQ(ReadShape(wb.handle, id).text_vert, FM_SHAPE_TEXT_VERT_ABSENT);
}

// ---- Text keys: vertical anchor, paragraph alignment, insets, font size and colour ----

fm_drawing_color_t RgbColor(std::uint32_t argb) {
  fm_drawing_color_t c{};
  c.base.kind = FM_COLOR_KIND_RGB;
  c.base.argb = argb;
  return c;
}

fm_drawing_color_t ThemeColor(std::uint32_t theme) {
  fm_drawing_color_t c{};
  c.base.kind = FM_COLOR_KIND_THEME;
  c.base.theme = theme;
  return c;
}

// A spec that states all eight text keys.
fm_shape_spec_t TextKeysSpec() {
  fm_shape_spec_t s = ShapeSpec("rect");
  s.text = "Text";
  s.has_text_anchor = 1;
  s.text_anchor = FM_SHAPE_TEXT_ANCHOR_CENTER;
  s.has_text_align = 1;
  s.text_align = FM_SHAPE_TEXT_ALIGN_RIGHT;
  s.has_text_inset_left_pt = 1;
  s.text_inset_left_pt = 1.5;
  s.has_text_inset_top_pt = 1;
  s.text_inset_top_pt = 2.5;
  s.has_text_inset_right_pt = 1;
  s.text_inset_right_pt = 3.5;
  s.has_text_inset_bottom_pt = 1;
  s.text_inset_bottom_pt = 4.5;
  s.has_font_size_pt = 1;
  s.font_size_pt = 14;
  s.font_color = RgbColor(0xFF112233U);
  return s;
}

// A patch that sets all eight text keys.
fm_shape_patch_t TextKeysSetPatch() {
  fm_shape_patch_t p = FM_STRUCT_INIT(fm_shape_patch_t);
  p.text_anchor_op = FM_PATCH_OP_SET;
  p.text_anchor = FM_SHAPE_TEXT_ANCHOR_BOTTOM;
  p.text_align_op = FM_PATCH_OP_SET;
  p.text_align = FM_SHAPE_TEXT_ALIGN_CENTER;
  p.text_inset_left_pt_op = FM_PATCH_OP_SET;
  p.text_inset_left_pt = 5;
  p.text_inset_top_pt_op = FM_PATCH_OP_SET;
  p.text_inset_top_pt = 6;
  p.text_inset_right_pt_op = FM_PATCH_OP_SET;
  p.text_inset_right_pt = 7;
  p.text_inset_bottom_pt_op = FM_PATCH_OP_SET;
  p.text_inset_bottom_pt = 8;
  p.font_size_pt_op = FM_PATCH_OP_SET;
  p.font_size_pt = 20;
  p.font_color_op = FM_PATCH_OP_SET;
  p.font_color = ThemeColor(4);
  return p;
}

// A patch that clears all eight text keys.
fm_shape_patch_t TextKeysClearPatch() {
  fm_shape_patch_t p = FM_STRUCT_INIT(fm_shape_patch_t);
  p.text_anchor_op = FM_PATCH_OP_CLEAR;
  p.text_align_op = FM_PATCH_OP_CLEAR;
  p.text_inset_left_pt_op = FM_PATCH_OP_CLEAR;
  p.text_inset_top_pt_op = FM_PATCH_OP_CLEAR;
  p.text_inset_right_pt_op = FM_PATCH_OP_CLEAR;
  p.text_inset_bottom_pt_op = FM_PATCH_OP_CLEAR;
  p.font_size_pt_op = FM_PATCH_OP_CLEAR;
  p.font_color_op = FM_PATCH_OP_CLEAR;
  return p;
}

// The patch that writes back what `info` reads: SET for a stated key, CLEAR for an unstated one.
fm_shape_patch_t EchoPatch(const fm_shape_info_t& info) {
  fm_shape_patch_t p = FM_STRUCT_INIT(fm_shape_patch_t);
  const auto op = [](bool stated) { return stated ? FM_PATCH_OP_SET : FM_PATCH_OP_CLEAR; };
  p.text_anchor_op = op(info.text_anchor != FM_SHAPE_TEXT_ANCHOR_ABSENT);
  p.text_anchor = info.text_anchor;
  p.text_align_op = op(info.text_align != FM_SHAPE_TEXT_ALIGN_ABSENT);
  p.text_align = info.text_align;
  p.text_inset_left_pt_op = op(info.has_text_inset_left_pt != 0);
  p.text_inset_left_pt = info.text_inset_left_pt;
  p.text_inset_top_pt_op = op(info.has_text_inset_top_pt != 0);
  p.text_inset_top_pt = info.text_inset_top_pt;
  p.text_inset_right_pt_op = op(info.has_text_inset_right_pt != 0);
  p.text_inset_right_pt = info.text_inset_right_pt;
  p.text_inset_bottom_pt_op = op(info.has_text_inset_bottom_pt != 0);
  p.text_inset_bottom_pt = info.text_inset_bottom_pt;
  p.font_size_pt_op = op(info.has_font_size_pt != 0);
  p.font_size_pt = info.font_size_pt;
  p.font_color_op = op(info.font_color.base.kind != FM_COLOR_KIND_NONE);
  p.font_color = info.font_color;
  return p;
}

void ExpectNoTextKeys(const fm_shape_info_t& info) {
  EXPECT_EQ(info.text_anchor, FM_SHAPE_TEXT_ANCHOR_ABSENT);
  EXPECT_EQ(info.text_align, FM_SHAPE_TEXT_ALIGN_ABSENT);
  EXPECT_EQ(info.has_text_inset_left_pt, 0);
  EXPECT_EQ(info.has_text_inset_top_pt, 0);
  EXPECT_EQ(info.has_text_inset_right_pt, 0);
  EXPECT_EQ(info.has_text_inset_bottom_pt, 0);
  EXPECT_EQ(info.has_font_size_pt, 0);
  EXPECT_EQ(info.font_color.base.kind, FM_COLOR_KIND_NONE);
}

void ExpectSameTextKeys(const fm_shape_info_t& before, const fm_shape_info_t& after) {
  EXPECT_EQ(after.text_anchor, before.text_anchor);
  EXPECT_EQ(after.text_align, before.text_align);
  EXPECT_EQ(after.has_text_inset_left_pt, before.has_text_inset_left_pt);
  EXPECT_EQ(after.has_text_inset_top_pt, before.has_text_inset_top_pt);
  EXPECT_EQ(after.has_text_inset_right_pt, before.has_text_inset_right_pt);
  EXPECT_EQ(after.has_text_inset_bottom_pt, before.has_text_inset_bottom_pt);
  EXPECT_EQ(after.has_font_size_pt, before.has_font_size_pt);
  EXPECT_DOUBLE_EQ(after.font_size_pt, before.font_size_pt);
  EXPECT_EQ(after.font_color.base.kind, before.font_color.base.kind);
}

std::vector<std::uint8_t> ReadShapeFixture(const std::string& name) {
  std::ifstream in(std::string(FORMULON_FIXTURES_DIR) + "/excel/shapes/" + name, std::ios::binary);
  return std::vector<std::uint8_t>(std::istreambuf_iterator<char>(in), std::istreambuf_iterator<char>());
}

TEST(FormulonCApiShapeTextKeys, EnumOrdinals) {
  EXPECT_EQ(FM_SHAPE_TEXT_ANCHOR_ABSENT, -1);
  EXPECT_EQ(FM_SHAPE_TEXT_ANCHOR_TOP, 0);
  EXPECT_EQ(FM_SHAPE_TEXT_ANCHOR_DISTRIBUTED, 4);
  EXPECT_EQ(FM_SHAPE_TEXT_ALIGN_ABSENT, -1);
  EXPECT_EQ(FM_SHAPE_TEXT_ALIGN_LEFT, 0);
  EXPECT_EQ(FM_SHAPE_TEXT_ALIGN_THAI_DISTRIBUTED, 6);
}

TEST(FormulonCApiShapeTextKeys, AddStatesAllKeysAndReadsThemBack) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  const uint32_t id = AddShape(wb.handle, TextKeysSpec());
  WorkbookGuard again;
  SaveAndReload(wb, &again);
  for (fm_workbook_t* handle : {wb.handle, again.handle}) {
    const fm_shape_info_t info = ReadShape(handle, id);
    EXPECT_EQ(info.text_anchor, FM_SHAPE_TEXT_ANCHOR_CENTER);
    EXPECT_EQ(info.text_align, FM_SHAPE_TEXT_ALIGN_RIGHT);
    EXPECT_EQ(info.has_text_inset_left_pt, 1);
    EXPECT_DOUBLE_EQ(info.text_inset_left_pt, 1.5);
    EXPECT_EQ(info.has_text_inset_top_pt, 1);
    EXPECT_DOUBLE_EQ(info.text_inset_top_pt, 2.5);
    EXPECT_EQ(info.has_text_inset_right_pt, 1);
    EXPECT_DOUBLE_EQ(info.text_inset_right_pt, 3.5);
    EXPECT_EQ(info.has_text_inset_bottom_pt, 1);
    EXPECT_DOUBLE_EQ(info.text_inset_bottom_pt, 4.5);
    EXPECT_EQ(info.has_font_size_pt, 1);
    EXPECT_DOUBLE_EQ(info.font_size_pt, 14.0);
    EXPECT_EQ(info.font_color.base.kind, FM_COLOR_KIND_RGB);
    EXPECT_EQ(info.font_color.base.argb & 0xFFFFFFU, 0x112233U);
  }
}

TEST(FormulonCApiShapeTextKeys, UpdateSetsEachKeyAndClearRemovesIt) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  fm_shape_spec_t plain = ShapeSpec("rect");
  plain.text = "Text";
  const uint32_t id = AddShape(wb.handle, plain);

  const fm_shape_patch_t set = TextKeysSetPatch();
  ASSERT_EQ(Patch(wb.handle, id, set), FM_STATUS_OK) << fm_get_last_error_message();
  fm_shape_info_t info = ReadShape(wb.handle, id);
  EXPECT_EQ(info.text_anchor, FM_SHAPE_TEXT_ANCHOR_BOTTOM);
  EXPECT_EQ(info.text_align, FM_SHAPE_TEXT_ALIGN_CENTER);
  EXPECT_DOUBLE_EQ(info.text_inset_left_pt, 5.0);
  EXPECT_DOUBLE_EQ(info.text_inset_top_pt, 6.0);
  EXPECT_DOUBLE_EQ(info.text_inset_right_pt, 7.0);
  EXPECT_DOUBLE_EQ(info.text_inset_bottom_pt, 8.0);
  EXPECT_EQ(info.has_text_inset_left_pt + info.has_text_inset_top_pt + info.has_text_inset_right_pt +
                info.has_text_inset_bottom_pt,
            4);
  EXPECT_EQ(info.has_font_size_pt, 1);
  EXPECT_DOUBLE_EQ(info.font_size_pt, 20.0);
  EXPECT_EQ(info.font_color.base.kind, FM_COLOR_KIND_THEME);
  EXPECT_EQ(info.font_color.base.theme, 4U);

  // Each key on its own: the others stay as they were.
  fm_shape_patch_t only_anchor = FM_STRUCT_INIT(fm_shape_patch_t);
  only_anchor.text_anchor_op = FM_PATCH_OP_SET;
  only_anchor.text_anchor = FM_SHAPE_TEXT_ANCHOR_JUSTIFY;
  ASSERT_EQ(Patch(wb.handle, id, only_anchor), FM_STATUS_OK) << fm_get_last_error_message();
  info = ReadShape(wb.handle, id);
  EXPECT_EQ(info.text_anchor, FM_SHAPE_TEXT_ANCHOR_JUSTIFY);
  EXPECT_EQ(info.text_align, FM_SHAPE_TEXT_ALIGN_CENTER);
  EXPECT_DOUBLE_EQ(info.font_size_pt, 20.0);

  const fm_shape_patch_t clear = TextKeysClearPatch();
  ASSERT_EQ(Patch(wb.handle, id, clear), FM_STATUS_OK) << fm_get_last_error_message();
  ExpectNoTextKeys(ReadShape(wb.handle, id));
}

TEST(FormulonCApiShapeTextKeys, EnumValuesOutsideTheDomainAreRefused) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  const uint32_t id = AddShape(wb.handle, ShapeSpec("rect"));
  const fm_shape_info_t before = ReadShape(wb.handle, id);
  const int32_t kMax = std::numeric_limits<int32_t>::max();
  for (const int32_t value : {-1, 5, kMax}) {
    fm_shape_patch_t p = FM_STRUCT_INIT(fm_shape_patch_t);
    p.text_anchor_op = FM_PATCH_OP_SET;
    p.text_anchor = value;
    EXPECT_EQ(Patch(wb.handle, id, p), FM_STATUS_INVALID_ARGUMENT) << value;
    fm_shape_spec_t s = ShapeSpec("rect");
    s.has_text_anchor = 1;
    s.text_anchor = value;
    uint32_t ignored = 0;
    EXPECT_EQ(fm_sheet_add_shape(wb.handle, 0, &s, &ignored), FM_STATUS_INVALID_ARGUMENT) << value;
  }
  for (const int32_t value : {-1, 7, kMax}) {
    fm_shape_patch_t p = FM_STRUCT_INIT(fm_shape_patch_t);
    p.text_align_op = FM_PATCH_OP_SET;
    p.text_align = value;
    EXPECT_EQ(Patch(wb.handle, id, p), FM_STATUS_INVALID_ARGUMENT) << value;
    fm_shape_spec_t s = ShapeSpec("rect");
    s.has_text_align = 1;
    s.text_align = value;
    uint32_t ignored = 0;
    EXPECT_EQ(fm_sheet_add_shape(wb.handle, 0, &s, &ignored), FM_STATUS_INVALID_ARGUMENT) << value;
  }
  ExpectSameTextKeys(before, ReadShape(wb.handle, id));
}

TEST(FormulonCApiShapeTextKeys, OpAndFlagDomains) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  const uint32_t id = AddShape(wb.handle, ShapeSpec("rect"));
  fm_shape_patch_t p = FM_STRUCT_INIT(fm_shape_patch_t);
  p.font_size_pt_op = static_cast<fm_patch_op_t>(3);
  EXPECT_EQ(Patch(wb.handle, id, p), FM_STATUS_INVALID_ARGUMENT);
  fm_shape_patch_t color = FM_STRUCT_INIT(fm_shape_patch_t);
  color.font_color_op = static_cast<fm_patch_op_t>(3);
  EXPECT_EQ(Patch(wb.handle, id, color), FM_STATUS_INVALID_ARGUMENT);
  fm_shape_spec_t s = ShapeSpec("rect");
  s.has_text_inset_top_pt = 2;
  uint32_t ignored = 0;
  EXPECT_EQ(fm_sheet_add_shape(wb.handle, 0, &s, &ignored), FM_STATUS_INVALID_ARGUMENT);
}

TEST(FormulonCApiShapeTextKeys, NumbersAreCheckedByTheEngine) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  fm_shape_spec_t plain = ShapeSpec("rect");
  plain.text = "Text";
  const uint32_t id = AddShape(wb.handle, plain);

  for (const double size : {0.0, 4000.004, std::nan("")}) {
    fm_shape_patch_t p = FM_STRUCT_INIT(fm_shape_patch_t);
    p.font_size_pt_op = FM_PATCH_OP_SET;
    p.font_size_pt = size;
    EXPECT_EQ(Patch(wb.handle, id, p), FM_STATUS_INVALID_ARGUMENT) << size;
    fm_shape_spec_t s = ShapeSpec("rect");
    s.has_font_size_pt = 1;
    s.font_size_pt = size;
    uint32_t ignored = 0;
    EXPECT_EQ(fm_sheet_add_shape(wb.handle, 0, &s, &ignored), FM_STATUS_INVALID_ARGUMENT) << size;
  }
  fm_shape_patch_t size = FM_STRUCT_INIT(fm_shape_patch_t);
  size.font_size_pt_op = FM_PATCH_OP_SET;
  size.font_size_pt = 10.557;
  ASSERT_EQ(Patch(wb.handle, id, size), FM_STATUS_OK) << fm_get_last_error_message();
  EXPECT_DOUBLE_EQ(ReadShape(wb.handle, id).font_size_pt, 10.56);

  fm_shape_patch_t negative = FM_STRUCT_INIT(fm_shape_patch_t);
  negative.text_inset_left_pt_op = FM_PATCH_OP_SET;
  negative.text_inset_left_pt = -1;
  ASSERT_EQ(Patch(wb.handle, id, negative), FM_STATUS_OK) << fm_get_last_error_message();
  const fm_shape_info_t info = ReadShape(wb.handle, id);
  EXPECT_EQ(info.has_text_inset_left_pt, 1);
  EXPECT_DOUBLE_EQ(info.text_inset_left_pt, -1.0);

  fm_shape_patch_t nan = FM_STRUCT_INIT(fm_shape_patch_t);
  nan.text_inset_bottom_pt_op = FM_PATCH_OP_SET;
  nan.text_inset_bottom_pt = std::nan("");
  EXPECT_EQ(Patch(wb.handle, id, nan), FM_STATUS_INVALID_ARGUMENT);
  EXPECT_EQ(ReadShape(wb.handle, id).has_text_inset_bottom_pt, 0);
}

TEST(FormulonCApiShapeTextKeys, ColourWithTooManyTransformsIsAResourceLimit) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  fm_shape_spec_t plain = ShapeSpec("rect");
  plain.text = "Text";
  const uint32_t id = AddShape(wb.handle, plain);
  const std::vector<fm_color_transform_t> transforms(65, fm_color_transform_t{"lumMod", 1, 50000});
  fm_drawing_color_t color = RgbColor(0xFF112233U);
  color.transforms = transforms.data();
  color.transform_count = static_cast<std::uint32_t>(transforms.size());

  fm_shape_patch_t p = FM_STRUCT_INIT(fm_shape_patch_t);
  p.font_color_op = FM_PATCH_OP_SET;
  p.font_color = color;
  EXPECT_EQ(Patch(wb.handle, id, p), FM_STATUS_SECURITY_RESOURCE_LIMIT);
  fm_shape_spec_t s = ShapeSpec("rect");
  s.font_color = color;
  uint32_t ignored = 0;
  EXPECT_EQ(fm_sheet_add_shape(wb.handle, 0, &s, &ignored), FM_STATUS_SECURITY_RESOURCE_LIMIT);
  EXPECT_EQ(ReadShape(wb.handle, id).font_color.base.kind, FM_COLOR_KIND_NONE);
}

TEST(FormulonCApiShapeTextKeys, ColourReadFromAShapeIsAcceptedBack) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  fm_shape_spec_t spec = ShapeSpec("rect");
  spec.text = "Text";
  spec.font_color = ThemeColor(4);
  const uint32_t first = AddShape(wb.handle, spec);
  const fm_shape_info_t read = ReadShape(wb.handle, first);
  ASSERT_EQ(read.font_color.base.kind, FM_COLOR_KIND_THEME);
  fm_shape_spec_t copy = ShapeSpec("rect");
  copy.text = "Text";
  copy.font_color = read.font_color;
  const uint32_t second = AddShape(wb.handle, copy);
  EXPECT_EQ(ReadShape(wb.handle, second).font_color.base.theme, 4U);
}

TEST(FormulonCApiShapeTextKeys, TextBoxReadsHorzAndNoAlignment) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  fm_shape_spec_t spec = ShapeSpec("rect");
  spec.text_box = 1;
  const uint32_t id = AddShape(wb.handle, spec);
  const fm_shape_info_t info = ReadShape(wb.handle, id);
  EXPECT_EQ(info.text_vert, FM_SHAPE_TEXT_VERT_HORZ);
  EXPECT_EQ(info.text_align, FM_SHAPE_TEXT_ALIGN_ABSENT);
}

TEST(FormulonCApiShapeTextKeys, ConnectorTakesOnlyWhatItReads) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
  const uint32_t id = AddShape(wb.handle, ShapeSpec("straightConnector1"));
  const fm_shape_info_t info = ReadShape(wb.handle, id);
  ExpectNoTextKeys(info);

  const fm_shape_patch_t echo = EchoPatch(info);
  EXPECT_EQ(Patch(wb.handle, id, echo), FM_STATUS_OK) << fm_get_last_error_message();
  ExpectNoTextKeys(ReadShape(wb.handle, id));

  const fm_shape_patch_t set = TextKeysSetPatch();
  EXPECT_EQ(Patch(wb.handle, id, set), FM_STATUS_INVALID_ARGUMENT);
  ExpectNoTextKeys(ReadShape(wb.handle, id));
}

TEST(FormulonCApiShapeTextKeys, ExcelSavedValuesRead) {
  const std::vector<std::uint8_t> bytes = ReadShapeFixture("text_properties.xlsx");
  ASSERT_FALSE(bytes.empty());
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_load(bytes.data(), bytes.size(), nullptr, &wb.handle), FM_STATUS_OK)
      << fm_get_last_error_message();

  fm_shape_info_t info = ReadShape(wb.handle, 2);  // D_rect: empty body, left aligned
  EXPECT_EQ(info.text_anchor, FM_SHAPE_TEXT_ANCHOR_TOP);
  EXPECT_EQ(info.text_align, FM_SHAPE_TEXT_ALIGN_LEFT);
  EXPECT_EQ(info.has_font_size_pt, 1);
  EXPECT_DOUBLE_EQ(info.font_size_pt, 11.0);
  EXPECT_EQ(info.font_color.base.kind, FM_COLOR_KIND_NONE);
  EXPECT_EQ(info.has_text_inset_left_pt, 0);

  info = ReadShape(wb.handle, 3);  // D_textbox: no paragraph properties
  EXPECT_EQ(info.text_vert, FM_SHAPE_TEXT_VERT_HORZ);
  EXPECT_EQ(info.text_align, FM_SHAPE_TEXT_ALIGN_ABSENT);

  EXPECT_EQ(ReadShape(wb.handle, 5).text_anchor, FM_SHAPE_TEXT_ANCHOR_CENTER);  // T_vmiddle
  EXPECT_EQ(ReadShape(wb.handle, 6).text_anchor, FM_SHAPE_TEXT_ANCHOR_BOTTOM);  // T_vbottom
  EXPECT_EQ(ReadShape(wb.handle, 7).text_align, FM_SHAPE_TEXT_ALIGN_CENTER);    // T_hcenter
  EXPECT_EQ(ReadShape(wb.handle, 8).text_align, FM_SHAPE_TEXT_ALIGN_RIGHT);     // T_hright
  EXPECT_DOUBLE_EQ(ReadShape(wb.handle, 9).font_size_pt, 14.0);                 // T_size14

  info = ReadShape(wb.handle, 10);  // T_red
  EXPECT_EQ(info.font_color.base.kind, FM_COLOR_KIND_RGB);
  EXPECT_EQ(info.font_color.base.argb & 0xFFFFFFU, 0xFF0000U);
  info = ReadShape(wb.handle, 11);  // T_theme_accent1
  EXPECT_EQ(info.font_color.base.kind, FM_COLOR_KIND_THEME);
  EXPECT_EQ(info.font_color.base.theme, 4U);

  info = ReadShape(wb.handle, 12);  // T_mleft10
  EXPECT_EQ(info.has_text_inset_left_pt, 1);
  EXPECT_DOUBLE_EQ(info.text_inset_left_pt, 10.0);
  EXPECT_EQ(info.has_text_inset_top_pt, 0);
  info = ReadShape(wb.handle, 13);  // T_mright11
  EXPECT_EQ(info.has_text_inset_right_pt, 1);
  EXPECT_DOUBLE_EQ(info.text_inset_right_pt, 11.0);
  info = ReadShape(wb.handle, 14);  // T_mtop12
  EXPECT_EQ(info.has_text_inset_top_pt, 1);
  EXPECT_DOUBLE_EQ(info.text_inset_top_pt, 12.0);
  info = ReadShape(wb.handle, 15);  // T_mbottom13
  EXPECT_EQ(info.has_text_inset_bottom_pt, 1);
  EXPECT_DOUBLE_EQ(info.text_inset_bottom_pt, 13.0);
}

}  // namespace
