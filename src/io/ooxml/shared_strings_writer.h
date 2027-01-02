//
// OOXML shared-string table builder and writer.

#ifndef FORMULON_IO_OOXML_SHARED_STRINGS_WRITER_H_
#define FORMULON_IO_OOXML_SHARED_STRINGS_WRITER_H_

#include <cstddef>
#include <cstdint>
#include <set>
#include <string>
#include <string_view>
#include <unordered_map>
#include <vector>

#include "phonetic.h"
#include "text_run.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {
class Sheet;
class Workbook;
namespace io {

struct SharedStringEntry {
  std::string text;
  /// One `<rPh>` block per run, each covering the surface-text span it
  /// names. Empty for an unannotated entry.
  std::vector<PhoneticRun> phonetic;
  /// The `<phoneticPr>` block emitted beside those runs, or alone when
  /// `phonetic_present` is set.
  PhoneticProperties phonetic_props;
  /// The source stored `phonetic_props` as an element; written even with no runs.
  bool phonetic_present = false;
  /// The formatted runs, written as `<r>` elements in place of the `<t>`. Empty for a text in one font.
  std::vector<TextRun> format;
};

class SharedStrings {
 public:
  std::uint32_t intern(std::string_view text, const std::vector<PhoneticRun>& phonetic,
                       PhoneticProperties phonetic_props, bool phonetic_present,
                       const std::vector<TextRun>& format = {});
  std::uint32_t index_of(std::string_view text, const std::vector<PhoneticRun>& phonetic,
                         PhoneticProperties phonetic_props, bool phonetic_present,
                         const std::vector<TextRun>& format = {}) const;
  /// Places an entry at `index`, a slot a part written back verbatim already names; slots below it no entry holds
  /// yet become empty strings. Called before any `intern`.
  void pin(std::uint32_t index, std::string_view text, const std::vector<PhoneticRun>& phonetic,
           PhoneticProperties phonetic_props, bool phonetic_present, const std::vector<TextRun>& format = {});
  /// Counts a `t="s"` reference a verbatim part holds past the source table, which read as blank. The slot stays
  /// empty: an append that would take it writes an empty entry there first. Called before any `intern`.
  void reserve(std::uint32_t index);
  /// Refuses with `kOutOfMemory` when the heap cannot hold the lists at `more` further entries.
  Expected<void, Error> check_room_for(std::size_t more) const;

  bool empty() const noexcept { return entries_.empty(); }
  std::uint32_t total_count() const noexcept { return total_count_; }
  const std::vector<SharedStringEntry>& entries() const noexcept { return entries_; }

 private:
  std::uint32_t total_count_ = 0;
  std::vector<SharedStringEntry> entries_;
  std::set<std::uint32_t> reserved_;
  std::unordered_map<std::string, std::uint32_t> index_;
};

/// Pins the strings an opaque sheet's verbatim part names at the indices it stores, each with the source table's text
/// as its reader recorded it, so the part still resolves against the rebuilt table. An index past the source table is
/// reserved: the table never grows to it. Called for each sheet whose part a save keeps, before any `intern`.
void PinOpaqueSheetStrings(const Workbook& workbook, const Sheet& sheet, SharedStrings& table);

/// Interning key shared by the OOXML and XLSB string tables. Two cells
/// share an entry only when both their surface text and their full run
/// list agree, so the spans are part of the key: `東京都` annotated over
/// `[0,2)` and the same text annotated over `[0,3)` are different string
/// items. The `<phoneticPr>` block joins the key for the same reason: one
/// reading rendered as hiragana and the other as katakana are two items,
/// and so are an item with the element and the same text without it, or
/// two items whose formatted runs differ.
std::string SharedStringKey(std::string_view text, const std::vector<PhoneticRun>& phonetic,
                            PhoneticProperties phonetic_props, bool phonetic_present,
                            const std::vector<TextRun>& format = {});

/// Appends the children of an `<si>` or `<is>`: the `<t>`, or the `<r>` runs, then the phonetic guide.
void AppendStringItemBody(std::string& out, std::string_view text, const std::vector<PhoneticRun>& phonetic,
                          PhoneticProperties phonetic_props, bool phonetic_present, const std::vector<TextRun>& format);

/// Both fail with `kOutOfMemory` when the heap cannot hold their result.
Expected<SharedStrings, Error> BuildSharedStrings(const Workbook& workbook);
Expected<std::string, Error> WriteSharedStrings(const SharedStrings& strings);

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_OOXML_SHARED_STRINGS_WRITER_H_
