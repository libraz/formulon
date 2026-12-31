#pragma once

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <string>
#include <string_view>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "formulon_c_count_of.h"
#include "formulon_c_out_index.h"
#include "formulon_c_setters.h"
#include "gtest/gtest.h"
#include "miniz.h"
#include "passthrough_part.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_table.h"
#include "unknown_relationship.h"
#include "utils/error.h"
#include "workbook.h"

namespace {

struct WorkbookGuard {
  fm_workbook_t* handle = nullptr;
  ~WorkbookGuard() { fm_workbook_destroy(handle); }
  WorkbookGuard() = default;
  WorkbookGuard(const WorkbookGuard&) = delete;
  WorkbookGuard& operator=(const WorkbookGuard&) = delete;
};

struct PivotCellsGuard {
  fm_pivot_report_t* handle = nullptr;
  ~PivotCellsGuard() { fm_pivot_report_destroy(handle); }
  PivotCellsGuard() = default;
  PivotCellsGuard(const PivotCellsGuard&) = delete;
  PivotCellsGuard& operator=(const PivotCellsGuard&) = delete;
};

struct BufferGuard {
  std::uint8_t* data = nullptr;
  std::size_t len = 0;
  ~BufferGuard() { fm_buffer_destroy(data); }
  BufferGuard() = default;
  BufferGuard(const BufferGuard&) = delete;
  BufferGuard& operator=(const BufferGuard&) = delete;
};

struct PartFile {
  const char* path;
  std::string_view body;
};

// A foreign-ABI caller can put any int-sized value into an enum field, which is
// exactly what the C surface has to reject. Writing the bytes into the field
// reproduces that without a constant conversion (GCC rejects one under
// -Wconversion) and without loading the value as `Enum`, which is undefined
// outside the enum's value range.
template <typename Enum>
[[maybe_unused]] inline void SetRawEnum(Enum* field, std::uint32_t raw) {
  static_assert(sizeof(Enum) == sizeof(std::uint32_t), "C ABI enums are int-sized");
  std::memcpy(field, &raw, sizeof(raw));
}

[[maybe_unused]] inline std::vector<std::uint8_t> BuildZip(const std::vector<PartFile>& parts) {
  mz_zip_archive writer{};
  EXPECT_NE(mz_zip_writer_init_heap(&writer, 0, 4096), MZ_FALSE);
  for (const auto& p : parts) {
    EXPECT_NE(mz_zip_writer_add_mem(&writer, p.path, p.body.data(), p.body.size(),
                                    static_cast<mz_uint>(MZ_DEFAULT_COMPRESSION)),
              MZ_FALSE)
        << "miniz add failed for " << p.path;
  }
  void* archive_ptr = nullptr;
  std::size_t archive_size = 0;
  EXPECT_NE(mz_zip_writer_finalize_heap_archive(&writer, &archive_ptr, &archive_size), MZ_FALSE);
  EXPECT_NE(mz_zip_writer_end(&writer), MZ_FALSE);
  std::vector<std::uint8_t> out(static_cast<const std::uint8_t*>(archive_ptr),
                                static_cast<const std::uint8_t*>(archive_ptr) + archive_size);
  mz_free(archive_ptr);
  return out;
}

[[maybe_unused]] inline std::string ExtractZipEntry(const std::vector<std::uint8_t>& archive_bytes,
                                                    std::string_view path) {
  mz_zip_archive reader{};
  if (mz_zip_reader_init_mem(&reader, archive_bytes.data(), archive_bytes.size(), 0) == MZ_FALSE) {
    ADD_FAILURE() << "mz_zip_reader_init_mem failed";
    return {};
  }
  const int index = mz_zip_reader_locate_file(&reader, std::string(path).c_str(), nullptr, 0);
  if (index < 0) {
    ADD_FAILURE() << "entry not found: " << path;
    mz_zip_reader_end(&reader);
    return {};
  }
  std::size_t extracted_size = 0;
  void* extracted = mz_zip_reader_extract_to_heap(&reader, static_cast<mz_uint>(index), &extracted_size, 0);
  if (extracted == nullptr) {
    ADD_FAILURE() << "extract_to_heap failed for: " << path;
    mz_zip_reader_end(&reader);
    return {};
  }
  std::string body(static_cast<const char*>(extracted), extracted_size);
  mz_free(extracted);
  mz_zip_reader_end(&reader);
  return body;
}

[[maybe_unused]] inline std::vector<fm_pivot_cell_info_t> CollectCells(fm_pivot_report_t* handle) {
  const std::size_t n = count_of(fm_pivot_report_get_cell_count, handle);
  std::vector<fm_pivot_cell_info_t> out(n, FM_STRUCT_INIT(fm_pivot_cell_info_t));
  for (std::size_t i = 0; i < n; ++i) {
    EXPECT_EQ(fm_pivot_report_get_cell_at(handle, i, &out[i]), 0);
  }
  return out;
}

/// The layout's `(top, left, rows, cols)` extent read through `fm_pivot_report_get_bounds`; an empty
/// layout reads as all zeros.
[[maybe_unused]] inline fm_status_t PivotLayoutExtent(const fm_pivot_report_t* cells, std::uint32_t* top,
                                                      std::uint32_t* left, std::uint32_t* rows, std::uint32_t* cols) {
  std::int32_t present = 0;
  fm_cell_rect_t rect{};
  const fm_status_t rc = fm_pivot_report_get_bounds(cells, &present, &rect);
  *top = rect.first_row;
  *left = rect.first_col;
  *rows = present != 0 ? rect.last_row - rect.first_row + 1U : 0U;
  *cols = present != 0 ? rect.last_col - rect.first_col + 1U : 0U;
  return rc;
}

[[maybe_unused]] inline std::size_t CountOccurrences(const std::string& haystack, std::string_view needle) {
  std::size_t count = 0;
  for (std::size_t at = haystack.find(needle); at != std::string::npos; at = haystack.find(needle, at + 1U)) {
    ++count;
  }
  return count;
}

[[maybe_unused]] inline std::string SavedPivotXml(fm_workbook_t* wb) {
  BufferGuard saved;
  EXPECT_EQ(fm_workbook_save(wb, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0) << fm_get_last_error_message();
  return ExtractZipEntry(std::vector<std::uint8_t>(saved.data, saved.data + saved.len),
                         "xl/pivotTables/pivotTable1.xml");
}

// True when the projected layout holds a text cell spelling `text`.
[[maybe_unused]] inline bool LayoutHasText(fm_workbook_t* wb, std::size_t pivot_index, std::string_view text) {
  PivotCellsGuard projected;
  EXPECT_EQ(fm_sheet_get_pivot_layout(wb, 0, pivot_index, &projected.handle), 0) << fm_get_last_error_message();
  for (const fm_pivot_cell_info_t& cell : CollectCells(projected.handle)) {
    if (cell.value.kind == FM_VALUE_KIND_TEXT && cell.value.u.text != nullptr && text == cell.value.u.text) {
      return true;
    }
  }
  return false;
}

// Writes `BuildScratchPivot`'s records into its declared source, Sheet1!A1:B5, so a refresh
// (a reload's included) reads the same cache.
[[maybe_unused]] inline void FillScratchSource(fm_workbook_t* wb) {
  ASSERT_EQ(fm_sheet_set_text(wb, 0U, 0U, 0U, "Region"), 0);
  ASSERT_EQ(fm_sheet_set_text(wb, 0U, 0U, 1U, "Amount"), 0);
  const char* const regions[] = {"North", "South", "North", "South"};
  const double amounts[] = {100.0, 200.0, 300.0, 400.0};
  for (std::uint32_t i = 0; i < 4U; ++i) {
    ASSERT_EQ(fm_sheet_set_text(wb, 0U, i + 1U, 0U, regions[i]), 0);
    ASSERT_EQ(fm_sheet_set_number(wb, 0U, i + 1U, 1U, amounts[i]), 0);
  }
}

// Builds a pivot cache + table from scratch via the C ABI:
//   * 2 fields: "Region" (text) and "Amount" (numeric).
//   * 4 records: (North, 100), (South, 200), (North, 300), (South, 400).
//   * Pivot table on sheet 0, name "PT", anchor (0, 3), with Region as the
//     row field and Amount aggregated as Sum.
[[maybe_unused]] inline fm_status_t BuildScratchPivot(fm_workbook_t* wb, std::uint32_t* out_cache_id,
                                                      std::size_t* out_pivot_index) {
  std::uint32_t cache_id = 0;
  fm_status_t st = fm_workbook_add_pivot_cache(wb, 0, &cache_id);
  if (st != 0) {
    return st;
  }
  // Excel refuses a package whose cache declares no source, so a cache
  // that is going to be saved needs one. The cells stay empty unless
  // `FillScratchSource` fills them: a reload refreshes from them.
  st = SetPivotCacheWorksheetSource(wb, cache_id, /*present=*/1, "A1:B5", "Sheet1", nullptr);
  if (st != 0) {
    return st;
  }
  std::size_t region_index = 99;
  st = fm_workbook_add_pivot_cache_field(wb, cache_id, "Region", &region_index);
  if (st != 0) {
    return st;
  }
  std::size_t amount_index = 99;
  st = fm_workbook_add_pivot_cache_field(wb, cache_id, "Amount", &amount_index);
  if (st != 0) {
    return st;
  }
  // Shared items for "Region": index 0 = "North", index 1 = "South".
  st = fm_workbook_add_pivot_cache_field_shared_item_text(wb, cache_id, region_index, "North", ignored_index());
  if (st != 0) {
    return st;
  }
  st = fm_workbook_add_pivot_cache_field_shared_item_text(wb, cache_id, region_index, "South", ignored_index());
  if (st != 0) {
    return st;
  }
  // 4 records.
  const struct {
    double region_index;
    double amount;
  } rows[] = {{0.0, 100.0}, {1.0, 200.0}, {0.0, 300.0}, {1.0, 400.0}};
  for (const auto& row : rows) {
    std::size_t rec_index = 99;
    st = fm_workbook_add_pivot_cache_record(wb, cache_id, &rec_index);
    if (st != 0) {
      return st;
    }
    st = fm_workbook_set_pivot_cache_record_number(wb, cache_id, rec_index, region_index, row.region_index);
    if (st != 0) {
      return st;
    }
    st = fm_workbook_set_pivot_cache_record_number(wb, cache_id, rec_index, amount_index, row.amount);
    if (st != 0) {
      return st;
    }
  }
  // Pivot table.
  std::size_t pivot_index = 99;
  st = AddPivot(wb, 0, "PT", cache_id, /*anchor_row=*/0U, /*anchor_col=*/3U, &pivot_index);
  if (st != 0) {
    return st;
  }
  // The pivot carries one field per cache field. Region goes on rows (joining lists
  // its items 0 and 1) with bottom subtotals; Amount is the value-axis source.
  const std::size_t region_field = region_index;
  st = fm_sheet_set_pivot_field_axis(wb, 0, pivot_index, region_field, FM_PIVOT_AXIS_ROW);
  if (st != 0) {
    return st;
  }
  fm_pivot_field_patch_t region_patch = FM_STRUCT_INIT(fm_pivot_field_patch_t);
  region_patch.subtotal_top_op = FM_PATCH_OP_SET;
  region_patch.subtotal_top = 0;
  st = fm_sheet_update_pivot_field(wb, 0, pivot_index, region_field, &region_patch);
  if (st != 0) {
    return st;
  }
  const std::size_t amount_field = amount_index;
  st = fm_sheet_set_pivot_field_axis(wb, 0, pivot_index, amount_field, FM_PIVOT_AXIS_VALUE);
  if (st != 0) {
    return st;
  }
  // Row-field order.
  const std::uint32_t row_order[] = {static_cast<std::uint32_t>(region_field)};
  st = fm_sheet_set_pivot_row_field_order(wb, 0, pivot_index, row_order, 1U);
  if (st != 0) {
    return st;
  }
  // Data field: Sum of Amount.
  fm_pivot_data_field_t df_spec = FM_STRUCT_INIT(fm_pivot_data_field_t);
  df_spec.name = "Sum of Amount";
  df_spec.field_index = static_cast<std::uint32_t>(amount_field);
  df_spec.aggregation = FM_PIVOT_AGGREGATION_SUM;
  df_spec.number_format = "";
  df_spec.show_as = FM_PIVOT_SHOW_VALUES_AS_NORMAL;
  std::size_t df_index = 99;
  st = fm_sheet_add_pivot_data_field(wb, 0, pivot_index, &df_spec, &df_index);
  if (st != 0) {
    return st;
  }
  if (out_cache_id != nullptr) {
    *out_cache_id = cache_id;
  }
  if (out_pivot_index != nullptr) {
    *out_pivot_index = pivot_index;
  }
  return 0;
}

// Adds one slicer on sheet 0 over each named field of pivot cache `cache_id`, as the parts of a loaded book: the
// slicers part, a slicer cache "Slicer_<field>" per field and its defined name.
[[maybe_unused]] inline void AddPivotSlicers(formulon::Workbook& book, std::uint32_t cache_id,
                                             const std::vector<std::string>& fields) {
  for (const auto& cache : book.mutable_pivot_caches()) {
    if (cache->cache_id() == cache_id) {
      cache->mutable_trailing_children_after_calculated_xml() =
          "<extLst><ext uri=\"{725AE2AE-9491-48be-B2B4-4EB974FC3084}\" "
          "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">"
          "<x14:pivotCacheDefinition pivotCacheId=\"77\"/></ext></extLst>";
    }
  }
  const std::string relationships = "http://schemas.microsoft.com/office/2007/relationships/";
  const auto add_part = [&book](const std::string& path, const std::string& xml) {
    ASSERT_TRUE(book.add_passthrough_part(
        formulon::PassthroughPart(path, "application/xml", std::vector<std::uint8_t>(xml.begin(), xml.end()))));
  };
  book.sheet(0).set_source_sheet_id(1U);
  std::string slicers = "<slicers>";
  std::vector<formulon::UnknownRelationship> rels;
  for (const std::string& field : fields) {
    const std::string number = std::to_string(rels.size() + 1U);
    const std::string path = "xl/slicerCaches/slicerCache" + number + ".xml";
    std::string cache_name = "Slicer_" + field;
    std::replace_if(cache_name.begin(), cache_name.end(), [](char c) { return c == ' ' || c == '(' || c == ')'; }, '_');
    add_part(path, "<slicerCacheDefinition name=\"" + cache_name + "\" sourceName=\"" + field +
                       "\"><pivotTables><pivotTable tabId=\"1\" name=\"PT\"/></pivotTables><data><tabular "
                       "pivotCacheId=\"77\"/></data></slicerCacheDefinition>");
    rels.push_back({"rId9" + number, relationships + "slicerCache", path, false});
    slicers += "<slicer name=\"" + field + "\" cache=\"" + cache_name + "\"/>";
    ASSERT_TRUE(static_cast<bool>(book.set_defined_name(cache_name, "#N/A")));
  }
  book.set_unknown_workbook_rels(rels);
  add_part("xl/slicers/slicer1.xml", slicers + "</slicers>");
  book.sheet(0).set_unknown_relationships({{"rId90", relationships + "slicer", "xl/slicers/slicer1.xml", false}});
}

// The slicer caches the slicers of `book` name, in slicer order. Each must have its part, its relationship and its
// defined name, and nothing else may.
[[maybe_unused]] inline std::vector<std::string> PivotSlicerCaches(const formulon::Workbook& book) {
  std::vector<std::string> names;
  std::size_t cache_parts = 0;
  std::size_t slicer_parts = 0;
  for (const formulon::PassthroughPart& part : book.passthrough_parts()) {
    cache_parts += part.path.rfind("xl/slicerCaches/", 0) == 0U ? 1U : 0U;
    if (part.path.rfind("xl/slicers/", 0) != 0U) {
      continue;
    }
    ++slicer_parts;
    const std::string xml(part.bytes.begin(), part.bytes.end());
    const std::string tag = "cache=\"";
    for (std::size_t at = xml.find(tag); at != std::string::npos; at = xml.find(tag, at + 1U)) {
      const std::size_t begin = at + tag.size();
      names.push_back(xml.substr(begin, xml.find('"', begin) - begin));
    }
  }
  EXPECT_EQ(cache_parts, names.size());
  EXPECT_EQ(book.unknown_workbook_rels().size(), names.size());
  EXPECT_EQ(book.sheet(0).unknown_relationships().size(), slicer_parts);
  EXPECT_EQ(slicer_parts, names.empty() ? 0U : 1U);
  std::vector<std::string> defined;
  for (const formulon::DefinedName& name : book.defined_names()) {
    if (name.name.rfind("Slicer_", 0) == 0U) {
      defined.push_back(name.name);
    }
  }
  std::vector<std::string> sorted_names = names;
  std::sort(sorted_names.begin(), sorted_names.end());
  std::sort(defined.begin(), defined.end());
  EXPECT_EQ(defined, sorted_names);
  return names;
}

// `BuildScratchPivot` saved and loaded again, so its table starts layout-clean: Region (row field,
// items North and South) and Amount summed as "Sum of Amount". The cache is refreshed from its
// source before the save, as a book Excel saved is, so the reload has no refresh to run.
[[maybe_unused]] inline void LoadScratchPivot(WorkbookGuard& out) {
  WorkbookGuard built;
  ASSERT_EQ(fm_workbook_create_default(&built.handle), 0);
  std::uint32_t cache_id = 0;
  ASSERT_EQ(BuildScratchPivot(built.handle, &cache_id, nullptr), 0) << fm_get_last_error_message();
  FillScratchSource(built.handle);
  ASSERT_EQ(fm_workbook_refresh_pivot_cache(built.handle, cache_id), 0) << fm_get_last_error_message();
  BufferGuard saved;
  ASSERT_EQ(fm_workbook_save(built.handle, FM_WORKBOOK_FORMAT_XLSX, &saved.data, &saved.len), 0)
      << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &out.handle), 0) << fm_get_last_error_message();
}

}  // namespace
