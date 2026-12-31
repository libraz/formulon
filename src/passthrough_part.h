//
// `PassthroughPart`: one OOXML part the reader did not model, captured
// raw so the writer can re-emit it verbatim.
//
// Lives in its own header so both the OOXML reader (which produces
// these) and `Workbook` (which carries them through the round-trip)
// can include the type without dragging the rest of the reader/writer
// surface in. The writer (`io::write_ooxml`) consumes the same type
// off the workbook.
//
// Both `<Override>`-listed parts (theme, calcChain, custom XML, ...)
// and Default-typed binary/media parts (vbaProject.bin, xl/media/*
// images, drawings, VML companions, and their rels) round-trip through
// this type. Override-listed parts carry a non-empty `content_type` so
// the writer replicates the `<Override>`; Default-typed parts carry an
// empty `content_type` and rely on the round-tripped `<Default>`
// registration (see `DefaultContentType`).
//
// `retained_origin` marks a part as the writer's own copy of modelled
// state rather than a passthrough. `model_fingerprint` is XLSB-only: the
// XLSB writer re-emits pivot and styles parts verbatim, so each carries a
// fingerprint of its model state at load and `write_xlsb` refuses a stale
// one (see `io/xlsb/retained_part_fingerprint.h`).

#ifndef FORMULON_PASSTHROUGH_PART_H_
#define FORMULON_PASSTHROUGH_PART_H_

#include <cstddef>
#include <cstdint>
#include <map>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "phonetic.h"
#include "text_run.h"
#include "utils/index_sort.h"

namespace formulon {

/// A `t="s"` index a verbatim sheet part stores, with the shared-string item it named in the source table.
struct PassthroughSharedString {
  std::uint32_t index = 0;
  /// The cells of the part that store this index.
  std::uint32_t references = 0;
  /// False for an index past the source table, which read as blank.
  bool resolved = false;
  std::string text;
  std::vector<PhoneticRun> phonetic;
  PhoneticProperties phonetic_props;
  /// The item stored its phonetic properties (`<phoneticPr>`, or the xlsb phonetic flag).
  bool phonetic_present = false;
  /// The item's formatted runs, as `Cell::format_runs`.
  std::vector<TextRun> format;
};

/// Collects the `PassthroughSharedString` list of one verbatim sheet part from the indices its cells store, each
/// resolved against the source table the reader loaded (`texts`, with its parallel phonetic and run tables).
class PassthroughSharedStringRecorder {
 public:
  PassthroughSharedStringRecorder(const std::vector<std::string_view>& texts,
                                  const std::vector<std::vector<PhoneticRun>>& phonetic,
                                  const std::vector<PhoneticProperties>& phonetic_props,
                                  const std::vector<bool>& phonetic_present,
                                  const std::vector<std::vector<TextRun>>& format)
      : texts_(texts),
        phonetic_(phonetic),
        phonetic_props_(phonetic_props),
        phonetic_present_(phonetic_present),
        format_(format) {}

  /// Counts one cell storing `index`.
  void note(std::uint32_t index) {
    const auto [it, added] = named_.try_emplace(index);
    PassthroughSharedString& entry = it->second;
    ++entry.references;
    if (!added) {
      return;
    }
    entry.index = index;
    if (index < texts_.size()) {
      entry.resolved = true;
      entry.text = std::string(texts_[index]);
      if (index < phonetic_.size()) {
        entry.phonetic = phonetic_[index];
      }
      if (index < phonetic_props_.size()) {
        entry.phonetic_props = phonetic_props_[index];
      }
      if (index < phonetic_present_.size()) {
        entry.phonetic_present = phonetic_present_[index];
      }
      if (index < format_.size()) {
        entry.format = format_[index];
      }
    }
  }

  /// The noted indices, ascending.
  std::vector<PassthroughSharedString> take() {
    std::vector<PassthroughSharedString> out;
    out.reserve(named_.size());
    for (auto& kv : named_) {
      out.push_back(std::move(kv.second));
    }
    named_.clear();
    return out;
  }

 private:
  const std::vector<std::string_view>& texts_;
  const std::vector<std::vector<PhoneticRun>>& phonetic_;
  const std::vector<PhoneticProperties>& phonetic_props_;
  const std::vector<bool>& phonetic_present_;
  const std::vector<std::vector<TextRun>>& format_;
  std::map<std::uint32_t, PassthroughSharedString> named_;
};

/// One Override-listed part the reader did not consume.
///
///   * `path`         — package-relative path with no leading slash
///                      (e.g. `"xl/theme/theme1.xml"`).
///   * `content_type` — value of the `ContentType=` attribute on the
///                      `[Content_Types].xml` `<Override>` entry. Empty
///                      when the source archive carried the part under
///                      a Default extension (in which case the writer
///                      must NOT emit a per-part Override).
///   * `bytes`        — raw decompressed bytes from the source archive.
///                      The writer copies these straight into the
///                      output package.
struct PassthroughPart {
  PassthroughPart() = default;
  /// A part that carries no duplicated model state.
  PassthroughPart(std::string part_path, std::string part_content_type, std::vector<std::uint8_t> part_bytes)
      : path(std::move(part_path)), content_type(std::move(part_content_type)), bytes(std::move(part_bytes)) {}

  std::string path;
  std::string content_type;
  std::vector<std::uint8_t> bytes;

  /// Which piece of duplicated model state (if any) this part's bytes were
  /// derived from at load time.
  enum class RetainedOrigin : std::uint8_t {
    kNone,
    kPivotTable,
    kPivotCacheDefinition,
    kPivotCacheRecords,
    kStyles,
    /// A part derived from content the reader modelled: the legacy drawing
    /// of a sheet's notes and form controls, the binary index over its cell
    /// records, or an external-book link and its relationships. The writer
    /// regenerates it or leaves it out; neither loses anything.
    kDerivedFromModel,
    /// A part of a pivot group the reader could not model (cache definition,
    /// records, the tables drawing from the cache, and their relationships).
    /// Published as a passthrough and written verbatim until a reference edit
    /// (`Workbook::reference_epoch()`) makes its stored references stale, or not
    /// at all with `names_workbook_records`; the writers then leave the whole
    /// group out.
    kUnmodelledPivot,
  };
  RetainedOrigin retained_origin = RetainedOrigin::kNone;
  /// `origin_sheet_index` of a pivot table part whose sheet was removed: no sheet
  /// added later can take it over.
  static constexpr std::size_t kRemovedSheet = static_cast<std::size_t>(-1);
  /// Sheet index of the owning pivot table. Valid only for `kPivotTable`.
  std::size_t origin_sheet_index = 0;
  /// `origin_pivot_index` of a pivot table part whose table was removed: no pivot
  /// added later can take it over.
  static constexpr std::size_t kRemovedPivot = static_cast<std::size_t>(-1);
  /// Index into that sheet's `pivot_tables()` at load time. Valid only for
  /// `kPivotTable`.
  std::size_t origin_pivot_index = 0;
  /// `PivotCache::cache_id()` of the owning cache. Valid only for
  /// `kPivotCacheDefinition` / `kPivotCacheRecords`.
  std::uint32_t origin_cache_id = 0;
  /// The group's calculated formulas name workbook records by number, which a save may renumber: the writers leave the
  /// group out at once. Valid only for `kUnmodelledPivot`.
  bool names_workbook_records = false;
  /// FNV-1a 64-bit fingerprint of the model state named by `retained_origin`
  /// as it stood right after load. `nullopt` when `retained_origin` is
  /// `kNone` or `kUnmodelledPivot`.
  std::optional<std::uint64_t> model_fingerprint;
  /// For a retained styles part only: `current_dxf_reference_fingerprint` right
  /// after load. A save whose dxf references differ renumbers the part's dxf
  /// list in place; an equal one leaves the part untouched.
  std::optional<std::uint64_t> dxf_reference_fingerprint;
  /// For an opaque sheet's part: each shared-string index its cells store, ascending, once each.
  std::vector<PassthroughSharedString> shared_strings;

  /// Whether the part is published as a passthrough: one the reader kept
  /// without modelling it. A retained original of modelled state is the
  /// writer's own copy and is not.
  bool is_unmodelled() const {
    return retained_origin == RetainedOrigin::kNone || retained_origin == RetainedOrigin::kUnmodelledPivot;
  }
};

/// Orders captured parts by package path, giving both readers a stable
/// emission order callers and tests can compare against.
///
/// Routed through the shared index sort rather than `std::sort`: the element
/// owns two strings and a byte vector, so a direct sort inlines the whole
/// move-and-destroy machinery into a private copy of the sort body.
inline void sort_passthrough_parts(std::vector<PassthroughPart>& parts) {
  sort_by_index(parts, [](const PassthroughPart& lhs, const PassthroughPart& rhs) { return lhs.path < rhs.path; });
}

}  // namespace formulon

#endif  // FORMULON_PASSTHROUGH_PART_H_
