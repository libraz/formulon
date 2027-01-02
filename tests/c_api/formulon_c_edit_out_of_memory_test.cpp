//
// An edit whose XML library gets no memory for a node reports it and leaves
// the part it was rebuilding as it was.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <functional>
#include <iterator>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "cf/cf_types.h"
#include "drawing/slicer_edit.h"
#include "formulon_c_test_helpers.h"
#include "gtest/gtest.h"
#include "io/sparkline_groups.h"
#include "io/xml_utils.h"
#include "passthrough_part.h"
#include "sheet.h"
#include "styles.h"
#include "support/refused_xml_allocation.h"
#include "table.h"
#include "unknown_relationship.h"
#include "workbook.h"

namespace {

using formulon::test::RefusedXmlAllocation;
/// An edit of the book `MakeBook` makes, given the id of its chart.
using Edit = std::function<fm_status_t(fm_workbook_t*, std::uint32_t)>;

fm_chart_spec_t ColumnChart() {
  fm_chart_spec_t spec = FM_STRUCT_INIT(fm_chart_spec_t);
  spec.type = FM_CHART_PLOT_TYPE_BAR;
  spec.bar_direction = FM_CHART_BAR_DIRECTION_COLUMN;
  spec.source = "Sheet1!$A$1:$B$3";
  spec.placement = FM_STRUCT_INIT(fm_drawing_placement_spec_t);
  spec.placement.anchor.kind = FM_ANCHOR_KIND_TWO_CELL;
  spec.placement.anchor.edit_as = FM_ANCHOR_EDIT_AS_TWO_CELL;
  spec.placement.anchor.from_row = 6;
  return spec;
}

/// A book of two sheets that holds a fragment of every kind the edits below rebuild.
void MakeBook(WorkbookGuard* wb, std::uint32_t* chart) {
  ASSERT_EQ(fm_workbook_create_default(&wb->handle), FM_STATUS_OK);
  std::size_t second = 0;
  ASSERT_EQ(fm_workbook_add_sheet(wb->handle, "Second", 1, &second), FM_STATUS_OK) << fm_get_last_error_message();
  for (std::uint32_t row = 0; row < 3; ++row) {
    ASSERT_EQ(fm_sheet_set_number(wb->handle, 0, row, 0, 1.0 + row), FM_STATUS_OK);
    ASSERT_EQ(fm_sheet_set_number(wb->handle, 0, row, 1, 4.0 + row), FM_STATUS_OK);
  }
  const fm_chart_spec_t spec = ColumnChart();
  ASSERT_EQ(fm_sheet_add_chart(wb->handle, 0, &spec, chart), FM_STATUS_OK) << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_set_active_sheet(wb->handle, 1), FM_STATUS_OK);
  ASSERT_EQ(fm_workbook_set_active_sheet(wb->handle, 0), FM_STATUS_OK);
  ASSERT_EQ(fm_sheet_set_header_footer_xml(wb->handle, 0, "<headerFooter><oddHeader>a</oddHeader></headerFooter>"),
            FM_STATUS_OK);
}

std::vector<std::uint8_t> Saved(fm_workbook_t* wb) {
  BufferGuard out;
  EXPECT_EQ(fm_workbook_save(wb, FM_WORKBOOK_FORMAT_XLSX, &out.data, &out.len), FM_STATUS_OK)
      << fm_get_last_error_message();
  return std::vector<std::uint8_t>(out.data, out.data + out.len);
}

fm_status_t SetTitle(fm_workbook_t* wb, std::uint32_t chart) {
  fm_chart_title_t title{};
  title.kind = FM_CHART_TITLE_KIND_TEXT;
  title.text = "a title";
  return fm_sheet_set_chart_title(wb, 0, chart, &title);
}

/// Runs `edit` on a fresh book with each of its XML allocations refused in turn. `whole` edits rebuild one part, so a
/// refused one leaves the saved file as it was.
void ExpectEveryRefusalReported(const Edit& edit, bool whole) {
  for (std::int64_t at = 0;; ++at) {
    SCOPED_TRACE(at);
    WorkbookGuard wb;
    std::uint32_t chart = 0;
    ASSERT_NO_FATAL_FAILURE(MakeBook(&wb, &chart));
    const std::vector<std::uint8_t> before = Saved(wb.handle);
    {
      const RefusedXmlAllocation refused(at);
      const fm_status_t status = edit(wb.handle, chart);
      if (!refused.reached()) {
        EXPECT_EQ(status, FM_STATUS_OK) << fm_get_last_error_message();
        EXPECT_GT(at, 0);
        return;
      }
      EXPECT_EQ(status, FM_STATUS_OUT_OF_MEMORY);
    }
    // The XML library's own refusal keeps the part it was parsing.
    const std::string context = fm_get_last_error_context();
    EXPECT_TRUE(context.find("part=xml") != std::string::npos ||
                context.find("desc=Could not allocate memory") != std::string::npos)
        << context;
    if (whole) {
      EXPECT_TRUE(Saved(wb.handle) == before);
    }
  }
}

TEST(EditOutOfMemoryCApi, APrintSettingIsRefusedWhole) {
  ExpectEveryRefusalReported(
      [](fm_workbook_t* wb, std::uint32_t) {
        fm_print_options_patch_t patch = FM_STRUCT_INIT(fm_print_options_patch_t);
        patch.grid_lines_op = FM_PATCH_OP_SET;
        patch.grid_lines = 1;
        return fm_sheet_update_print_options(wb, 0, &patch);
      },
      true);
  ExpectEveryRefusalReported(
      [](fm_workbook_t* wb, std::uint32_t) {
        fm_page_margins_patch_t patch = FM_STRUCT_INIT(fm_page_margins_patch_t);
        patch.left_in_op = FM_PATCH_OP_SET;
        patch.left_in = 1.5;
        return fm_sheet_update_page_margins(wb, 0, &patch);
      },
      true);
  ExpectEveryRefusalReported(
      [](fm_workbook_t* wb, std::uint32_t) {
        fm_page_setup_patch_t patch = FM_STRUCT_INIT(fm_page_setup_patch_t);
        patch.orientation_op = FM_PATCH_OP_SET;
        patch.orientation = FM_PAGE_ORIENTATION_LANDSCAPE;
        patch.fit_to_page_op = FM_PATCH_OP_SET;
        patch.fit_to_page = 1;
        return fm_sheet_update_page_setup(wb, 0, &patch);
      },
      true);
  ExpectEveryRefusalReported(
      [](fm_workbook_t* wb, std::uint32_t) {
        fm_header_footer_patch_t patch = FM_STRUCT_INIT(fm_header_footer_patch_t);
        patch.odd_footer_op = FM_PATCH_OP_SET;
        patch.odd_footer = "b";
        return fm_sheet_update_header_footer(wb, 0, &patch);
      },
      true);
  ExpectEveryRefusalReported(
      [](fm_workbook_t* wb, std::uint32_t) {
        return fm_sheet_set_page_margins_xml(
            wb, 0, "<pageMargins left=\"1\" right=\"1\" top=\"1\" bottom=\"1\" header=\"1\" footer=\"1\"/>");
      },
      true);
}

TEST(EditOutOfMemoryCApi, ATabColourIsRefusedWhole) {
  ExpectEveryRefusalReported(
      [](fm_workbook_t* wb, std::uint32_t) {
        fm_color_t red{};
        red.kind = FM_COLOR_KIND_RGB;
        red.argb = 0xFFFF0000U;
        return fm_sheet_set_tab_color(wb, 0, &red);
      },
      true);
}

TEST(EditOutOfMemoryCApi, AChartEditIsRefusedWhole) {
  ExpectEveryRefusalReported([](fm_workbook_t* wb, std::uint32_t chart) { return SetTitle(wb, chart); }, true);
}

TEST(EditOutOfMemoryCApi, ADrawingEditIsRefusedWhole) {
  ExpectEveryRefusalReported(
      [](fm_workbook_t* wb, std::uint32_t chart) {
        fm_drawing_patch_t patch = FM_STRUCT_INIT(fm_drawing_patch_t);
        patch.name_op = FM_PATCH_OP_SET;
        patch.name = "renamed";
        return fm_sheet_update_drawing(wb, 0, chart, &patch);
      },
      true);
}

TEST(EditOutOfMemoryCApi, ASparklineGroupIsRefusedWhole) {
  ExpectEveryRefusalReported(
      [](fm_workbook_t* wb, std::uint32_t) {
        fm_sparkline_group_t group = FM_STRUCT_INIT(fm_sparkline_group_t);
        group.type = FM_SPARKLINE_TYPE_LINE;
        const fm_sparkline_t item = {"Sheet1!A1:B1", "D1"};
        const char* id = nullptr;
        return fm_sheet_add_sparkline_group(wb, 0, &group, &item, 1, &id);
      },
      true);
}

TEST(EditOutOfMemoryCApi, AWorkbookProtectionIsRefusedWhole) {
  ExpectEveryRefusalReported(
      [](fm_workbook_t* wb, std::uint32_t) {
        fm_workbook_protection_t protection = FM_STRUCT_INIT(fm_workbook_protection_t);
        protection.lock_structure = 1;
        return fm_workbook_set_workbook_protection(wb, &protection);
      },
      true);
}

TEST(EditOutOfMemoryCApi, AnActiveSheetIsRefusedWhole) {
  ExpectEveryRefusalReported([](fm_workbook_t* wb, std::uint32_t) { return fm_workbook_set_active_sheet(wb, 1); },
                             true);
}

TEST(EditOutOfMemoryCApi, AStructuralEditReportsThePartItCouldNotRebuild) {
  ExpectEveryRefusalReported([](fm_workbook_t* wb, std::uint32_t) { return fm_sheet_insert_rows(wb, 0, 0, 0); }, false);
  ExpectEveryRefusalReported([](fm_workbook_t* wb, std::uint32_t) { return fm_workbook_remove_sheet(wb, 1); }, false);
}

TEST(EditOutOfMemoryCApi, AnAutoFilterIsRefusedWhole) {
  // The second one is kept as text, for content the model does not hold.
  for (const char* const xml : {"<autoFilter ref=\"A1:B3\"><filterColumn colId=\"0\"><filters><filter val=\"1\"/>"
                                "</filters></filterColumn></autoFilter>",
                                "<autoFilter ref=\"A1:B3\"><unknown a=\"1\"/></autoFilter>"}) {
    SCOPED_TRACE(xml);
    ExpectEveryRefusalReported(
        [xml](fm_workbook_t* wb, std::uint32_t) { return fm_sheet_set_auto_filter_xml(wb, 0, xml); }, true);
  }
}

TEST(EditOutOfMemoryCApi, AnAddedChartIsReported) {
  ExpectEveryRefusalReported(
      [](fm_workbook_t* wb, std::uint32_t) {
        const fm_chart_spec_t spec = ColumnChart();
        std::uint32_t id = 0;
        // The second sheet has no drawing yet.
        return fm_sheet_add_chart(wb, 1, &spec, &id);
      },
      false);
}

/// Runs `edit` on a fresh book from `make` with each of its XML allocations refused in turn; `check` sees the book
/// after each refusal.
void WalkRefusals(const std::function<void(fm_workbook_t*)>& make,
                  const std::function<fm_status_t(fm_workbook_t*)>& edit,
                  const std::function<void(const formulon::Workbook&)>& check) {
  for (std::int64_t at = 0;; ++at) {
    SCOPED_TRACE(at);
    WorkbookGuard wb;
    ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
    ASSERT_NO_FATAL_FAILURE(make(wb.handle));
    fm_status_t status = FM_STATUS_OK;
    {
      const RefusedXmlAllocation refused(at);
      status = edit(wb.handle);
      if (!refused.reached()) {
        EXPECT_EQ(status, FM_STATUS_OK) << fm_get_last_error_message();
        EXPECT_GT(at, 0);
        return;
      }
    }
    EXPECT_EQ(status, FM_STATUS_OUT_OF_MEMORY);
    check(wb.handle->workbook());
  }
}

/// The book views with the name, visibility and selection of every sheet.
std::string SheetList(const formulon::Workbook& wb) {
  std::string out = wb.book_views_xml();
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    const formulon::SheetView& view = wb.sheet(i).view();
    out += "|" + wb.sheet(i).name() +
           (view.visibility() == formulon::SheetVisibility::kVisible ? " shown" : " hidden") +
           (view.tab_selected ? " selected" : "");
  }
  return out;
}

// A list changed in part would leave the active tab past the last sheet, or on a hidden or another one.
TEST(EditOutOfMemoryCApi, ASheetListEditIsWholeOrRefused) {
  const auto make = [](fm_workbook_t* wb) {
    std::size_t index = 0;
    for (const char* name : {"Second", "Third"}) {
      ASSERT_EQ(fm_workbook_add_sheet(wb, name, wb->workbook().sheet_count(), &index), FM_STATUS_OK);
    }
    ASSERT_EQ(fm_workbook_set_active_sheet(wb, 2), FM_STATUS_OK);
  };
  const std::vector<std::pair<const char*, std::function<fm_status_t(fm_workbook_t*)>>> edits = {
      {"remove the active sheet", [](fm_workbook_t* wb) { return fm_workbook_remove_sheet(wb, 2); }},
      {"remove another sheet", [](fm_workbook_t* wb) { return fm_workbook_remove_sheet(wb, 0); }},
      {"move", [](fm_workbook_t* wb) { return fm_workbook_move_sheet(wb, 2, 0); }},
      {"add",
       [](fm_workbook_t* wb) {
         std::size_t index = 0;
         return fm_workbook_add_sheet(wb, "New", 0, &index);
       }},
      {"copy",
       [](fm_workbook_t* wb) {
         std::size_t index = 0;
         return fm_workbook_copy_sheet(wb, 0, 0, "Copy", &index);
       }},
      {"hide", [](fm_workbook_t* wb) { return fm_sheet_set_visibility(wb, 2, FM_SHEET_VISIBILITY_HIDDEN); }},
  };
  for (const auto& [what, edit] : edits) {
    SCOPED_TRACE(what);
    std::string before;
    std::string after;
    {
      WorkbookGuard wb;
      ASSERT_EQ(fm_workbook_create_default(&wb.handle), FM_STATUS_OK);
      ASSERT_NO_FATAL_FAILURE(make(wb.handle));
      before = SheetList(wb.handle->workbook());
      ASSERT_EQ(edit(wb.handle), FM_STATUS_OK) << fm_get_last_error_message();
      after = SheetList(wb.handle->workbook());
    }
    EXPECT_NE(before, after);
    WalkRefusals(make, edit, [&](const formulon::Workbook& wb) {
      const std::string list = SheetList(wb);
      EXPECT_TRUE(list == before || list == after) << list;
    });
  }
}

TEST(EditOutOfMemoryCApi, APivotCacheTakesNoIdItCouldNotCheck) {
  WalkRefusals(
      [](fm_workbook_t* wb) {
        wb->workbook().set_workbook_ext_lst_xml(
            "<extLst><ext uri=\"{876F7934-8845-4945-9796-88D515C7AA90}\" "
            "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:pivotCaches>"
            "<pivotCache cacheId=\"9\" r:id=\"rId3\"/></x14:pivotCaches></ext></extLst>");
      },
      [](fm_workbook_t* wb) {
        std::uint32_t id = 0;
        return fm_workbook_add_pivot_cache(wb, 0U, &id);
      },
      [](const formulon::Workbook& wb) { EXPECT_TRUE(wb.pivot_caches().empty()); });
}

TEST(EditOutOfMemoryCApi, AThemeFontEditNamesNoOtherFont) {
  const auto set_fonts = [](fm_workbook_t* wb, const char* name) {
    fm_theme_fonts_t fonts = FM_STRUCT_INIT(fm_theme_fonts_t);
    fonts.major_latin = fonts.minor_latin = fonts.major_east_asian = fonts.minor_east_asian = name;
    return fm_workbook_set_theme_fonts(wb, &fonts);
  };
  WalkRefusals(
      [&](fm_workbook_t* wb) {
        formulon::FontRecord linked;
        linked.scheme = 2;
        wb->workbook().mutable_styles().fonts.push_back(linked);
        ASSERT_EQ(set_fonts(wb, "Face One"), FM_STATUS_OK) << fm_get_last_error_message();
        ASSERT_EQ(wb->workbook().styles().fonts.back().name, "Face One");
      },
      [&](fm_workbook_t* wb) { return set_fonts(wb, "Face Two"); },
      [](const formulon::Workbook& wb) {
        const std::string& name = wb.styles().fonts.back().name;
        EXPECT_TRUE(name == "Face One" || name == "Face Two") << name;
      });
}

/// Every slicer relationship has its entry in `ext_lst`, and every entry its relationship.
void ExpectSlicerLinks(const std::vector<formulon::UnknownRelationship>& rels, const std::string& ext_lst) {
  std::vector<std::string> linked;
  for (const formulon::UnknownRelationship& rel : rels) {
    if (rel.type.find("/slicer") != std::string::npos) {
      linked.push_back(rel.id);
    }
  }
  std::vector<std::string> named;
  constexpr std::string_view kId = "r:id=\"";
  for (std::size_t at = ext_lst.find(kId); at != std::string::npos; at = ext_lst.find(kId, at + 1U)) {
    const std::size_t begin = at + kId.size();
    named.push_back(ext_lst.substr(begin, ext_lst.find('"', begin) - begin));
  }
  std::sort(linked.begin(), linked.end());
  std::sort(named.begin(), named.end());
  EXPECT_EQ(linked, named) << ext_lst;
}

void AddProductTable(fm_workbook_t* wb) {
  formulon::TableMetadata table;
  table.sheet_index = 0;
  table.name = "Sales";
  table.display_name = "Sales";
  table.ref = "A1:B3";
  for (const char* name : {"Product", "Amount"}) {
    formulon::TableColumn column;
    column.name = name;
    table.columns.push_back(std::move(column));
  }
  ASSERT_TRUE(static_cast<bool>(wb->workbook().add_table(std::move(table))));
}

/// The status an entry ending in `edit` would report.
fm_status_t StatusOf(bool edit) {
  return edit && formulon::io::check_xml_memory() ? FM_STATUS_OK : FM_STATUS_OUT_OF_MEMORY;
}

fm_status_t AddSlicer(fm_workbook_t* wb, std::size_t column) {
  formulon::SlicerSpec spec;
  spec.fields = formulon::slicer_field::kAnchor;
  spec.from = formulon::AnchorPoint{3, 4, 0, 0};
  spec.to = formulon::AnchorPoint{13, 6, 0, 0};
  formulon::io::begin_xml_call();
  return StatusOf(formulon::add_slicer(wb->workbook(), 0, 0, column, spec).has_value());
}

void ExpectSlicersLinked(const formulon::Workbook& wb) {
  ExpectSlicerLinks(wb.sheet(0).unknown_relationships(), wb.sheet(0).ext_lst_xml());
  ExpectSlicerLinks(wb.unknown_workbook_rels(), wb.workbook_ext_lst_xml());
}

TEST(EditOutOfMemoryCApi, AnAddedSlicerKeepsItsLinks) {
  WalkRefusals(AddProductTable, [](fm_workbook_t* wb) { return AddSlicer(wb, 0); }, ExpectSlicersLinked);
}

TEST(EditOutOfMemoryCApi, ARemovedSlicerKeepsTheCacheAnotherOneUses) {
  const auto part_with = [](const formulon::Workbook& wb, std::string_view dir, std::string_view text) {
    return std::any_of(
        wb.passthrough_parts().begin(), wb.passthrough_parts().end(), [&](const formulon::PassthroughPart& part) {
          return part.path.rfind(dir, 0) == 0 &&
                 std::string_view(reinterpret_cast<const char*>(part.bytes.data()), part.bytes.size()).find(text) !=
                     std::string_view::npos;
        });
  };
  WalkRefusals(
      [](fm_workbook_t* wb) {
        ASSERT_NO_FATAL_FAILURE(AddProductTable(wb));
        ASSERT_EQ(AddSlicer(wb, 0), FM_STATUS_OK) << fm_get_last_error_message();
        ASSERT_EQ(AddSlicer(wb, 1), FM_STATUS_OK) << fm_get_last_error_message();
        // The second slicer moves to the cache of the first.
        for (const formulon::PassthroughPart& part : wb->workbook().passthrough_parts()) {
          if (part.path.rfind("xl/slicers/", 0) == 0) {
            std::string xml(part.bytes.begin(), part.bytes.end());
            const std::size_t at = xml.find("cache=\"Slicer_Amount\"");
            ASSERT_NE(at, std::string::npos) << xml;
            xml.replace(at, std::string("cache=\"Slicer_Amount\"").size(), "cache=\"Slicer_Product\"");
            const std::string path = part.path;
            ASSERT_TRUE(static_cast<bool>(
                wb->workbook().replace_passthrough_part(path, std::vector<std::uint8_t>(xml.begin(), xml.end()))));
            break;
          }
        }
      },
      [](fm_workbook_t* wb) {
        formulon::io::begin_xml_call();
        return StatusOf(formulon::remove_slicer(wb->workbook(), 0, 0).has_value());
      },
      [&](const formulon::Workbook& wb) {
        ExpectSlicersLinked(wb);
        EXPECT_TRUE(part_with(wb, "xl/slicerCaches/", "name=\"Slicer_Product\""));
        EXPECT_TRUE(std::any_of(wb.defined_names().begin(), wb.defined_names().end(),
                                [](const formulon::DefinedName& name) { return name.name == "Slicer_Product"; }));
      });
}

// A group that stays because the list could not be rebuilt keeps its session id.
TEST(EditOutOfMemoryCApi, ADeletedColumnKeepsSparklineGroupIdsInStep) {
  WalkRefusals(
      [](fm_workbook_t* wb) {
        for (const char* cell : {"D1", "E1"}) {
          fm_sparkline_group_t group = FM_STRUCT_INIT(fm_sparkline_group_t);
          group.type = FM_SPARKLINE_TYPE_LINE;
          const fm_sparkline_t item = {"Sheet1!A1:B1", cell};
          const char* id = nullptr;
          ASSERT_EQ(fm_sheet_add_sparkline_group(wb, 0, &group, &item, 1, &id), FM_STATUS_OK)
              << fm_get_last_error_message();
        }
      },
      [](fm_workbook_t* wb) { return fm_sheet_delete_columns(wb, 0, 3, 3); },
      [](const formulon::Workbook& wb) {
        EXPECT_EQ(wb.sheet(0).sparkline_group_ids().size(),
                  formulon::io::read_sparkline_groups(wb.sheet(0).ext_lst_xml()).size());
      });
}

// A rule gone from the list with its extension entry left behind would leave that entry without a rule.
TEST(EditOutOfMemoryCApi, ARemovedRuleGoesWithItsExtensionEntryOrStays) {
  constexpr std::string_view kIds[] = {"{00000000-0000-0000-0000-0000000000A1}",
                                       "{00000000-0000-0000-0000-0000000000A2}"};
  const auto make = [&](fm_workbook_t* wb) {
    formulon::Sheet& sheet = wb->workbook().sheet(0);
    std::string overlay =
        "<extLst><ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\" "
        "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:conditionalFormattings>";
    for (const std::string_view id : kIds) {
      formulon::cf::ConditionalFormat block;
      block.rules.emplace_back();
      block.rules.back().id = std::string(id);
      sheet.mutable_conditional_formats().push_back(std::move(block));
      overlay += "<x14:conditionalFormatting><x14:cfRule type=\"dataBar\" id=\"" + std::string(id) +
                 "\"/></x14:conditionalFormatting>";
    }
    sheet.set_ext_lst_xml(overlay + "</x14:conditionalFormattings></ext></extLst>");
  };
  WalkRefusals(
      make, [](fm_workbook_t* wb) { return fm_sheet_remove_cf_rule_at(wb, 0, 0); },
      [&](const formulon::Workbook& wb) {
        const formulon::Sheet& sheet = wb.sheet(0);
        const bool kept = sheet.conditional_formats().size() == std::size(kIds);
        EXPECT_EQ(sheet.ext_lst_xml().find(kIds[0]) != std::string::npos, kept);
        EXPECT_NE(sheet.ext_lst_xml().find(kIds[1]), std::string::npos);
      });
}

TEST(EditOutOfMemoryCApi, ALaterEditSucceeds) {
  WorkbookGuard wb;
  std::uint32_t chart = 0;
  ASSERT_NO_FATAL_FAILURE(MakeBook(&wb, &chart));
  {
    const RefusedXmlAllocation refused(0);
    ASSERT_EQ(SetTitle(wb.handle, chart), FM_STATUS_OUT_OF_MEMORY);
  }
  EXPECT_EQ(SetTitle(wb.handle, chart), FM_STATUS_OK) << fm_get_last_error_message();
}

}  // namespace
