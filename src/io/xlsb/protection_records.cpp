// @size-budget: 56 KB

#include "io/xlsb/protection_records.h"

#include <algorithm>
#include <array>
#include <optional>
#include <string>
#include <string_view>
#include <utility>

#include "io/protection_xml.h"
#include "io/sqref_text.h"
#include "io/xlsb/cf_x14_link.h"
#include "io/xlsb/frt_formula.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"
#include "utils/number_text.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "utils/utf8_length.h"
#include "utils/xsd_bool.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

constexpr std::size_t kFlagCount = 16;
// @limit: format
constexpr std::uint32_t kMaxBlobBytes = 1024;

/// The fifteen action flags after fLocked, in record order. XLSB stores
/// each as the inverse of the OOXML attribute.
constexpr std::array<bool SheetProtection::*, kFlagCount - 1> kActionFlags = {
    &SheetProtection::objects,        &SheetProtection::scenarios,           &SheetProtection::format_cells,
    &SheetProtection::format_columns, &SheetProtection::format_rows,         &SheetProtection::insert_columns,
    &SheetProtection::insert_rows,    &SheetProtection::insert_hyperlinks,   &SheetProtection::delete_columns,
    &SheetProtection::delete_rows,    &SheetProtection::select_locked_cells, &SheetProtection::sort,
    &SheetProtection::auto_filter,    &SheetProtection::pivot_tables,        &SheetProtection::select_unlocked_cells,
};

/// Reads the 16 u32 booleans; false on a value other than 0 or 1.
bool ReadFlags(ByteSpan& p, std::array<bool, kFlagCount>& flags) {
  for (bool& flag : flags) {
    auto v = read_u32(p);
    if (!v || v.value() > 1U) {
      return false;
    }
    flag = v.value() != 0U;
  }
  return true;
}

/// True for the record Excel writes for every unprotected sheet: fLocked clear
/// and each action flag at its `<sheetProtection>` default.
bool IsUnprotectedDefault(const std::array<bool, kFlagCount>& flags) {
  const SheetProtection defaults;
  for (std::size_t i = 0; i < kActionFlags.size(); ++i) {
    if (flags[i + 1] == defaults.*kActionFlags[i]) {
      return false;
    }
  }
  return !flags[0];
}

void ApplyFlags(const std::array<bool, kFlagCount>& flags, SheetProtection& out) {
  out.enabled = true;
  out.sheet = flags[0];
  for (std::size_t i = 0; i < kActionFlags.size(); ++i) {
    out.*kActionFlags[i] = !flags[i + 1];
  }
}

void EmitFlags(std::vector<std::uint8_t>& dst, const SheetProtection& p) {
  emit_u32(dst, p.sheet ? 1U : 0U);
  for (bool SheetProtection::*member : kActionFlags) {
    emit_u32(dst, p.*member ? 0U : 1U);
  }
}

constexpr char kBase64Alphabet[] = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";

int Base64Value(char c) {
  for (int i = 0; i < 64; ++i) {
    if (kBase64Alphabet[i] == c) {
      return i;
    }
  }
  return -1;
}

/// Decodes a base64 hash and salt for `emit_blob`; false when either is not base64 or exceeds `kMaxBlobBytes`.
bool DecodeHashAndSalt(const std::string& hash_text, const std::string& salt_text, std::vector<std::uint8_t>& hash,
                       std::vector<std::uint8_t>& salt) {
  return base64_decode(hash_text, hash) && base64_decode(salt_text, salt) && hash.size() <= kMaxBlobBytes &&
         salt.size() <= kMaxBlobBytes;
}

}  // namespace

bool read_blob(ByteSpan& p, std::vector<std::uint8_t>& out) {
  ByteSpan blob;
  if (!take_counted_span(p, &blob) || blob.size > kMaxBlobBytes) {
    return false;
  }
  out.assign(blob.data, blob.data + blob.size);
  return true;
}

void emit_blob(std::vector<std::uint8_t>& dst, const std::vector<std::uint8_t>& blob) {
  emit_u32(dst, static_cast<std::uint32_t>(blob.size()));
  dst.insert(dst.end(), blob.begin(), blob.end());
}

std::string legacy_hex(std::uint16_t pwd) {
  char buf[5];
  format_hex(buf, sizeof(buf), pwd, 4, true);
  return buf;
}

std::string base64_encode(const std::uint8_t* data, std::size_t size) {
  std::string out;
  out.reserve((size + 2U) / 3U * 4U);
  for (std::size_t i = 0; i < size; i += 3U) {
    const std::size_t n = size - i < 3U ? size - i : 3U;
    std::uint32_t chunk = static_cast<std::uint32_t>(data[i]) << 16U;
    if (n > 1U) {
      chunk |= static_cast<std::uint32_t>(data[i + 1U]) << 8U;
    }
    if (n > 2U) {
      chunk |= data[i + 2U];
    }
    for (std::size_t k = 0; k < 4U; ++k) {
      out.push_back(k <= n ? kBase64Alphabet[(chunk >> (18U - 6U * k)) & 0x3FU] : '=');
    }
  }
  return out;
}

bool base64_decode(const std::string& text, std::vector<std::uint8_t>& out) {
  out.clear();
  if (text.size() % 4U != 0U) {
    return false;
  }
  for (std::size_t i = 0; i < text.size(); i += 4U) {
    std::uint32_t chunk = 0;
    std::size_t pad = 0;
    for (std::size_t k = 0; k < 4U; ++k) {
      const char c = text[i + k];
      if (c == '=' && i + 4U == text.size() && k >= 2U) {
        ++pad;
        chunk <<= 6U;
        continue;
      }
      const int v = Base64Value(c);
      if (v < 0 || pad != 0U) {
        return false;
      }
      chunk = (chunk << 6U) | static_cast<std::uint32_t>(v);
    }
    if ((pad == 2U && (chunk & 0xFFFFU) != 0U) || (pad == 1U && (chunk & 0xFFU) != 0U)) {
      return false;
    }
    out.push_back(static_cast<std::uint8_t>(chunk >> 16U));
    if (pad < 2U) {
      out.push_back(static_cast<std::uint8_t>(chunk >> 8U));
    }
    if (pad < 1U) {
      out.push_back(static_cast<std::uint8_t>(chunk));
    }
  }
  return true;
}

bool decode_sheet_protection(ByteSpan payload, SheetProtection& out) {
  ByteSpan p = payload;
  auto pwd = read_u16(p);
  std::array<bool, kFlagCount> flags{};
  if (!pwd || !ReadFlags(p, flags) || p.size != 0U) {
    return false;
  }
  if (pwd.value() == 0U && IsUnprotectedDefault(flags) && out.algorithm_name.empty()) {
    out = SheetProtection{};
    return true;
  }
  ApplyFlags(flags, out);
  out.legacy_password = pwd.value() != 0U ? legacy_hex(pwd.value()) : std::string();
  return true;
}

bool decode_sheet_protection_iso(ByteSpan payload, SheetProtection& out) {
  ByteSpan p = payload;
  auto spin = read_u32(p);
  std::array<bool, kFlagCount> flags{};
  std::vector<std::uint8_t> hash;
  std::vector<std::uint8_t> salt;
  if (!spin || !ReadFlags(p, flags) || !read_blob(p, hash) || !read_blob(p, salt)) {
    return false;
  }
  auto algorithm = read_xlwidestring(p);
  if (!algorithm || p.size != 0U) {
    return false;
  }
  out.enabled = true;
  out.spin_count = spin.value();
  out.hash_value = base64_encode(hash.data(), hash.size());
  out.salt_value = base64_encode(salt.data(), salt.size());
  out.algorithm_name = std::move(algorithm).value();
  return true;
}

std::uint32_t unwritten_sheet_protection(const SheetProtection& protection) {
  if (!protection.enabled || protection.sheet || !protection.legacy_password.empty() ||
      !protection.algorithm_name.empty()) {
    return 0U;
  }
  const SheetProtection defaults;
  for (bool SheetProtection::*member : kActionFlags) {
    if (protection.*member != defaults.*member) {
      return 0U;
    }
  }
  return 1U;
}

Expected<void, Error> emit_sheet_protection(std::vector<std::uint8_t>& dst, const SheetProtection& protection) {
  if (!protection.enabled) {
    return Expected<void, Error>::Ok();
  }
  const std::uint16_t pwd = legacy_password_verifier(protection.legacy_password);
  std::vector<std::uint8_t> payload;
  if (!protection.algorithm_name.empty()) {
    std::vector<std::uint8_t> hash;
    std::vector<std::uint8_t> salt;
    if (!DecodeHashAndSalt(protection.hash_value, protection.salt_value, hash, salt)) {
      return make_error(FormulonErrorCode::kInvalidArgument, "sheet protection hash or salt is not base64",
                        kWriteXlsbContext);
    }
    emit_u32(payload, protection.spin_count);
    EmitFlags(payload, protection);
    emit_blob(payload, hash);
    emit_blob(payload, salt);
    emit_xlwidestring(payload, protection.algorithm_name);
    emit_record(dst, kBrtSheetProtectionIso, payload);
    payload.clear();
  }
  emit_u16(payload, pwd);
  EmitFlags(payload, protection);
  emit_record(dst, kBrtSheetProtection, payload);
  return Expected<void, Error>::Ok();
}

namespace {

/// IsoPasswordData ([MS-XLSB] 2.5.80): hash, salt, nullable algorithm name.
bool ReadIsoPassword(ByteSpan& p, std::string& algorithm, std::string& hash, std::string& salt) {
  std::vector<std::uint8_t> hash_bytes;
  std::vector<std::uint8_t> salt_bytes;
  if (!read_blob(p, hash_bytes) || !read_blob(p, salt_bytes)) {
    return false;
  }
  auto name = read_xlnullablewidestring(p);
  if (!name) {
    return false;
  }
  algorithm = std::move(name).value();
  if (!algorithm.empty()) {
    hash = base64_encode(hash_bytes.data(), hash_bytes.size());
    salt = base64_encode(salt_bytes.data(), salt_bytes.size());
  }
  return true;
}

bool EncodeIsoPassword(std::vector<std::uint8_t>& dst, const std::string& algorithm, const std::string& hash_text,
                       const std::string& salt_text) {
  std::vector<std::uint8_t> hash;
  std::vector<std::uint8_t> salt;
  if (!algorithm.empty() && !DecodeHashAndSalt(hash_text, salt_text, hash, salt)) {
    return false;
  }
  emit_blob(dst, hash);
  emit_blob(dst, salt);
  emit_xlnullablewidestring(dst, algorithm.empty() ? std::nullopt : std::make_optional<std::string_view>(algorithm));
  return true;
}

// BookProtectionFlags ([MS-XLSB] 2.5.7); the reserved bits are ignored.
constexpr std::uint16_t kLockStructure = 1U << 0U;
constexpr std::uint16_t kLockWindows = 1U << 1U;
constexpr std::uint16_t kLockRevision = 1U << 2U;

// Reads BrtBookProtectionIso's hashes into `out` and its lock flags into `flags`.
bool ReadBookProtectionIso(ByteSpan iso, std::uint16_t& flags, WorkbookProtection& out) {
  ByteSpan q = iso;
  auto book_spin = read_u32(q);
  auto rev_spin = read_u32(q);
  auto iso_flags = read_u16(q);
  if (!book_spin || !rev_spin || !iso_flags ||
      !ReadIsoPassword(q, out.workbook_algorithm_name, out.workbook_hash_value, out.workbook_salt_value) ||
      !ReadIsoPassword(q, out.revisions_algorithm_name, out.revisions_hash_value, out.revisions_salt_value) ||
      q.size != 0U) {
    return false;
  }
  flags = iso_flags.value();
  if (!out.workbook_algorithm_name.empty()) {
    out.workbook_spin_count = book_spin.value();
  }
  if (!out.revisions_algorithm_name.empty()) {
    out.revisions_spin_count = rev_spin.value();
  }
  return true;
}

void SetLockFlags(std::uint16_t flags, WorkbookProtection& out) {
  out.lock_structure = (flags & kLockStructure) != 0U;
  out.lock_windows = (flags & kLockWindows) != 0U;
  out.lock_revision = (flags & kLockRevision) != 0U;
}

}  // namespace

bool decode_book_protection(ByteSpan payload, ByteSpan iso, std::string& xml) {
  ByteSpan p = payload;
  auto book_pwd = read_u16(p);
  auto rev_pwd = read_u16(p);
  auto flags = read_u16(p);
  if (!book_pwd || !rev_pwd || !flags || p.size != 0U) {
    return false;
  }
  WorkbookProtection out;
  const std::uint16_t f = flags.value();
  SetLockFlags(f, out);
  if (book_pwd.value() != 0U) {
    out.workbook_password = legacy_hex(book_pwd.value());
  }
  if (rev_pwd.value() != 0U) {
    out.revisions_password = legacy_hex(rev_pwd.value());
  }
  std::uint16_t iso_flags = f;
  if (iso.size != 0U && (!ReadBookProtectionIso(iso, iso_flags, out) || iso_flags != f)) {
    return false;
  }
  xml = apply_workbook_protection({}, out);
  return true;
}

bool decode_book_protection_iso(ByteSpan iso, std::string& xml) {
  WorkbookProtection out;
  std::uint16_t flags = 0U;
  if (!ReadBookProtectionIso(iso, flags, out)) {
    return false;
  }
  SetLockFlags(flags, out);
  xml = apply_workbook_protection({}, out);
  return true;
}

namespace {

// The `<workbookProtection>` attributes the two records carry; the password character sets have no field.
constexpr std::array<std::string_view, 13> kBookProtectionAttrs = {
    "workbookPassword",       "revisionsPassword",  "lockStructure",      "lockWindows",        "lockRevision",
    "revisionsAlgorithmName", "revisionsHashValue", "revisionsSaltValue", "revisionsSpinCount", "workbookAlgorithmName",
    "workbookHashValue",      "workbookSaltValue",  "workbookSpinCount",
};

// The `<fileSharing>` attributes BrtFileSharing and BrtFileSharingIso carry.
constexpr std::array<std::string_view, 7> kFileSharingAttrs = {
    "readOnlyRecommended", "userName", "reservationPassword", "algorithmName", "hashValue", "saltValue", "spinCount",
};

template <std::size_t N>
bool CarriesEveryAttribute(const pugi::xml_node& element, const std::array<std::string_view, N>& carried) {
  for (const pugi::xml_attribute& attr : element.attributes()) {
    const std::string_view name = attr.name();
    const bool declaration = name == "xmlns" || name.substr(0, 6) == "xmlns:";
    if (!declaration && std::find(carried.begin(), carried.end(), name) == carried.end()) {
      return false;
    }
  }
  return true;
}

}  // namespace

Expected<bool, Error> emit_book_protection(std::vector<std::uint8_t>& dst, const std::string& xml) {
  if (xml.empty()) {
    return true;
  }
  pugi::xml_document doc;
  if (!doc.load_string(xml.c_str()) || !doc.child("workbookProtection")) {
    return make_error(FormulonErrorCode::kInvalidArgument, "Workbook protection is not a <workbookProtection> element",
                      kWriteXlsbContext);
  }
  const WorkbookProtection prot = parse_workbook_protection(xml);
  std::uint16_t book_pwd = legacy_password_verifier(prot.workbook_password);
  std::uint16_t rev_pwd = legacy_password_verifier(prot.revisions_password);
  std::uint16_t flags = 0U;
  flags |= prot.lock_structure ? kLockStructure : 0U;
  flags |= prot.lock_windows ? kLockWindows : 0U;
  flags |= prot.lock_revision ? kLockRevision : 0U;
  const bool has_iso = !prot.workbook_algorithm_name.empty() || !prot.revisions_algorithm_name.empty();
  bool carried = CarriesEveryAttribute(doc.child("workbookProtection"), kBookProtectionAttrs);
  if (has_iso) {
    std::vector<std::uint8_t> iso;
    emit_u32(iso, prot.workbook_spin_count);
    emit_u32(iso, prot.revisions_spin_count);
    emit_u16(iso, flags);
    if (!EncodeIsoPassword(iso, prot.workbook_algorithm_name, prot.workbook_hash_value, prot.workbook_salt_value) ||
        !EncodeIsoPassword(iso, prot.revisions_algorithm_name, prot.revisions_hash_value, prot.revisions_salt_value)) {
      return make_error(FormulonErrorCode::kInvalidArgument, "Workbook protection hash or salt is not base64",
                        kWriteXlsbContext);
    }
    emit_record(dst, kBrtBookProtectionIso, iso);
    // BrtBookProtection after the Iso record must carry zero verifiers.
    carried = carried && book_pwd == 0U && rev_pwd == 0U;
    book_pwd = 0U;
    rev_pwd = 0U;
  }
  if (book_pwd != 0U || rev_pwd != 0U || flags != 0U || has_iso) {
    std::vector<std::uint8_t> payload;
    emit_u16(payload, book_pwd);
    emit_u16(payload, rev_pwd);
    emit_u16(payload, flags);
    emit_record(dst, kBrtBookProtection, payload);
  }
  return carried;
}

namespace {

// The BrtFileSharingIso fields.
struct FileSharingIso {
  std::uint16_t read_only = 0U;
  std::string user;
  std::string algorithm;
  std::string hash;
  std::string salt;
  std::uint32_t spin_count = 0U;
};

bool ReadFileSharingIso(ByteSpan iso, FileSharingIso& out) {
  ByteSpan q = iso;
  auto spin = read_u32(q);
  auto read_only = read_u16(q);
  auto user = read_xlnullablewidestring(q);
  if (!spin || !read_only || read_only.value() > 1U || !user ||
      !ReadIsoPassword(q, out.algorithm, out.hash, out.salt) || q.size != 0U) {
    return false;
  }
  out.read_only = read_only.value();
  out.user = std::move(user.value());
  if (!out.algorithm.empty()) {
    out.spin_count = spin.value();
  }
  return true;
}

std::string FileSharingXml(std::uint16_t reservation, const FileSharingIso& fields) {
  std::string xml = "<fileSharing";
  if (fields.read_only != 0U) {
    append_xml_attr(xml, "readOnlyRecommended", "1");
  }
  if (!fields.user.empty()) {
    append_xml_attr(xml, "userName", fields.user);
  }
  if (reservation != 0U) {
    append_xml_attr(xml, "reservationPassword", legacy_hex(reservation));
  }
  append_password_hash_attrs(xml, fields.algorithm, fields.hash, fields.salt, fields.spin_count);
  xml += "/>";
  return xml;
}

}  // namespace

bool decode_file_sharing(ByteSpan payload, ByteSpan iso, std::string& xml) {
  ByteSpan p = payload;
  auto read_only = read_u16(p);
  auto reservation = read_u16(p);
  auto user = read_xlnullablewidestring(p);
  if (!read_only || !reservation || !user || read_only.value() > 1U || p.size != 0U) {
    return false;
  }
  FileSharingIso fields;
  fields.read_only = read_only.value();
  fields.user = user.value();
  if (iso.size != 0U) {
    FileSharingIso modern;
    if (!ReadFileSharingIso(iso, modern) || modern.read_only != fields.read_only || modern.user != fields.user) {
      return false;
    }
    fields = std::move(modern);
  }
  xml = FileSharingXml(reservation.value(), fields);
  return true;
}

bool decode_file_sharing_iso(ByteSpan iso, std::string& xml) {
  FileSharingIso fields;
  if (!ReadFileSharingIso(iso, fields)) {
    return false;
  }
  xml = FileSharingXml(0U, fields);
  return true;
}

Expected<bool, Error> emit_file_sharing(std::vector<std::uint8_t>& dst, const std::string& xml) {
  if (xml.empty()) {
    return true;
  }
  pugi::xml_document doc;
  const pugi::xml_node node = doc.load_string(xml.c_str()) ? doc.child("fileSharing") : pugi::xml_node();
  if (!node) {
    return make_error(FormulonErrorCode::kInvalidArgument, "File sharing is not a <fileSharing> element",
                      kWriteXlsbContext);
  }
  const std::uint16_t read_only = read_xsd_bool(node, "readOnlyRecommended", false) ? 1U : 0U;
  std::uint16_t reservation = legacy_password_verifier(attr_str(node, "reservationPassword"));
  const std::string algorithm(attr_str(node, "algorithmName"));
  // Excel saves the user name only beside a reservation.
  const std::string_view user = file_sharing_reserved(algorithm, attr_str(node, "reservationPassword"))
                                    ? attr_str(node, "userName")
                                    : std::string_view{};
  const std::string hash(attr_str(node, "hashValue"));
  const std::string salt(attr_str(node, "saltValue"));
  const std::uint32_t spin_count = attr_u32(node, "spinCount", 0U);
  bool carried = CarriesEveryAttribute(node, kFileSharingAttrs);
  if (algorithm.empty()) {
    carried = carried && hash.empty() && salt.empty() && spin_count == 0U;
  } else {
    std::vector<std::uint8_t> iso;
    emit_u32(iso, spin_count);
    emit_u16(iso, read_only);
    emit_xlwidestring(iso, user);
    if (!EncodeIsoPassword(iso, algorithm, hash, salt)) {
      return make_error(FormulonErrorCode::kInvalidArgument, "File sharing hash or salt is not base64",
                        kWriteXlsbContext);
    }
    emit_record(dst, kBrtFileSharingIso, iso);
    // BrtFileSharing after the Iso record must carry a zero verifier.
    carried = carried && reservation == 0U;
    reservation = 0U;
  }
  std::vector<std::uint8_t> payload;
  emit_u16(payload, read_only);
  emit_u16(payload, reservation);
  emit_xlnullablewidestring(payload, user.empty() ? std::nullopt : std::make_optional(user));
  emit_record(dst, kBrtFileSharing, payload);
  return carried;
}

namespace {

bool ReadSqRfx(ByteSpan& p, std::vector<MergeRange>& out, std::size_t max_count) {
  auto count = read_u32(p);
  if (!count || count.value() == 0U || count.value() > max_count || p.size / 16U < count.value()) {
    return false;
  }
  for (std::uint32_t i = 0; i < count.value(); ++i) {
    auto rfx = read_rfx(p);
    if (!rfx) {
      return false;
    }
    const MergeRange& r = rfx.value();
    if (r.first_row > r.last_row || r.first_col > r.last_col || !Sheet::coord_in_grid(r.last_row, r.last_col)) {
      return false;
    }
    out.push_back(r);
  }
  return true;
}

/// Reads RangeProtectionTitleSDRel; `descriptor` receives the dwsdRel bytes.
bool ReadTitle(ByteSpan& p, std::string& title, ByteSpan& descriptor) {
  auto name = read_xlwidestring(p);
  auto sd_size = read_u32(p);
  if (!name || name.value().empty() || utf16_units_in(name.value()) > kMaxProtectedRangeNameUnits || !sd_size ||
      !take_span(p, sd_size.value(), &descriptor)) {
    return false;
  }
  title = std::move(name).value();
  return true;
}

/// Reads sqRfX and RangeProtectionTitleSDRel.
bool ReadRangeAndTitle(ByteSpan& p, std::vector<MergeRange>& ranges, std::string& title, ByteSpan& descriptor) {
  return ReadSqRfx(p, ranges, kMaxProtectedRangeRects) && ReadTitle(p, title, descriptor);
}

void EmitRects(std::vector<std::uint8_t>& dst, const std::vector<MergeRange>& ranges) {
  emit_u32(dst, static_cast<std::uint32_t>(ranges.size()));
  for (const MergeRange& range : ranges) {
    emit_rfx(dst, range);
  }
}

void EmitTitle(std::vector<std::uint8_t>& dst, const std::string& title, const std::vector<std::uint8_t>& descriptor) {
  emit_xlwidestring(dst, title);
  emit_u32(dst, static_cast<std::uint32_t>(descriptor.size()));
  dst.insert(dst.end(), descriptor.begin(), descriptor.end());
}

void EmitRangeAndTitle(std::vector<std::uint8_t>& dst, const std::vector<MergeRange>& ranges, const std::string& title,
                       const std::vector<std::uint8_t>& descriptor) {
  EmitRects(dst, ranges);
  EmitTitle(dst, title, descriptor);
}

/// Sets `out` to the SDDL text of `descriptor`; false when it does not decode.
bool ReadDescriptor(ByteSpan descriptor, std::string& out) {
  return descriptor.size == 0U || decode_security_descriptor(descriptor, out);
}

Error RangeNotWritable(const char* kind, std::size_t sheet_index) {
  return not_writable(kind, sheet_index);
}

RangeProtectionRead DecodeRangeProtection14(ByteSpan payload, ProtectedRange& out) {
  ByteSpan p = payload;
  auto flags = read_u32(p);
  auto sqrefs = read_u32(p);
  auto sqref_flags = read_u32(p);
  if (!flags || flags.value() != kFrtHeaderSqrefs || !sqrefs || sqrefs.value() != 1U || !sqref_flags ||
      sqref_flags.value() != kFrtItemFlags) {
    return RangeProtectionRead::kUndecodable;
  }
  std::vector<MergeRange> ranges;
  std::string title;
  ByteSpan descriptor{};
  if (!ReadSqRfx(p, ranges, p.size / 16U)) {
    return RangeProtectionRead::kUndecodable;
  }
  auto pwd = read_u16(p);
  if (!pwd || !ReadTitle(p, title, descriptor) || p.size != 0U) {
    return RangeProtectionRead::kUndecodable;
  }
  ProtectedRange range;
  if (!ReadDescriptor(descriptor, range.security_descriptor)) {
    return RangeProtectionRead::kSecurityDescriptor;
  }
  if (pwd.value() != 0U) {
    range.password = legacy_hex(pwd.value());
  }
  range.name = std::move(title);
  range.sqref = format_sqref_text(ranges);
  out = std::move(range);
  return RangeProtectionRead::kDecoded;
}

/// A writable range's areas and legacy verifier.
struct RangeFields {
  std::vector<MergeRange> rects;
  std::uint16_t pwd = 0;
  std::vector<std::uint8_t> descriptor;
};

Expected<RangeFields, Error> CheckRange(const ProtectedRange& range, std::size_t sheet_index) {
  RangeFields fields;
  // Excel drops a descriptor naming an unknown SID alias.
  if (!range.security_descriptor.empty() &&
      encode_security_descriptor(range.security_descriptor, fields.descriptor) == SddlEncode::kUnsupported) {
    return RangeNotWritable("protected_range_descriptor", sheet_index);
  }
  const std::size_t units = utf16_units_in(range.name);
  if (units == 0U || units > kMaxProtectedRangeNameUnits) {
    return RangeNotWritable("protected_range_title", sheet_index);
  }
  if (!parse_sqref_text(range.sqref, fields.rects) || fields.rects.empty()) {
    return RangeNotWritable("protected_range_sqref", sheet_index);
  }
  // BrtRangeProtection14 has no Iso companion to carry a modern hash.
  if (fields.rects.size() > kMaxProtectedRangeRects && !range.hash_value.empty()) {
    return RangeNotWritable("protected_range_rects", sheet_index);
  }
  fields.pwd = legacy_password_verifier(range.password);
  return fields;
}

}  // namespace

RangeProtectionRead decode_range_protection(ByteSpan payload, ByteSpan iso, ProtectedRange& out) {
  ByteSpan p = payload;
  auto pwd = read_u16(p);
  std::vector<MergeRange> ranges;
  std::string title;
  ByteSpan descriptor{};
  if (!pwd || !ReadRangeAndTitle(p, ranges, title, descriptor) || p.size != 0U) {
    return RangeProtectionRead::kUndecodable;
  }
  ProtectedRange range;
  if (iso.size != 0U) {
    ByteSpan q = iso;
    auto spin = read_u32(q);
    std::vector<MergeRange> iso_ranges;
    std::string iso_title;
    ByteSpan iso_descriptor{};
    std::vector<std::uint8_t> hash;
    std::vector<std::uint8_t> salt;
    if (pwd.value() != 0U || !spin || !ReadRangeAndTitle(q, iso_ranges, iso_title, iso_descriptor) ||
        iso_ranges != ranges || iso_title != title || !read_blob(q, hash) || hash.empty() || !read_blob(q, salt)) {
      return RangeProtectionRead::kUndecodable;
    }
    auto algorithm = read_xlnullablewidestring(q);
    if (!algorithm || q.size != 0U) {
      return RangeProtectionRead::kUndecodable;
    }
    if (iso_descriptor.size != descriptor.size ||
        !std::equal(descriptor.data, descriptor.data + descriptor.size, iso_descriptor.data)) {
      return RangeProtectionRead::kSecurityDescriptor;
    }
    range.spin_count = spin.value();
    range.hash_value = base64_encode(hash.data(), hash.size());
    range.salt_value = base64_encode(salt.data(), salt.size());
    range.algorithm_name = std::move(algorithm).value();
  } else if (pwd.value() != 0U) {
    range.password = legacy_hex(pwd.value());
  }
  if (!ReadDescriptor(descriptor, range.security_descriptor)) {
    return RangeProtectionRead::kSecurityDescriptor;
  }
  range.name = std::move(title);
  range.sqref = format_sqref_text(ranges);
  out = std::move(range);
  return RangeProtectionRead::kDecoded;
}

std::uint32_t unwritten_range_passwords(const std::vector<ProtectedRange>& ranges) {
  std::uint32_t count = 0U;
  for (const ProtectedRange& range : ranges) {
    count += !range.hash_value.empty() && !range.password.empty() ? 1U : 0U;
  }
  return count;
}

Expected<void, Error> emit_range_protections(std::vector<std::uint8_t>& dst, const std::vector<ProtectedRange>& ranges,
                                             std::size_t sheet_index) {
  for (const ProtectedRange& range : ranges) {
    ASSIGN_OR_RETURN(auto fields, CheckRange(range, sheet_index));
    const std::vector<MergeRange>& rfx = fields.rects;
    if (rfx.size() > kMaxProtectedRangeRects) {
      continue;
    }
    std::uint16_t pwd = fields.pwd;
    std::vector<std::uint8_t> payload;
    if (!range.hash_value.empty()) {
      std::vector<std::uint8_t> hash;
      std::vector<std::uint8_t> salt;
      if (!DecodeHashAndSalt(range.hash_value, range.salt_value, hash, salt)) {
        return make_error(FormulonErrorCode::kInvalidArgument, "Protected range hash or salt is not base64",
                          kWriteXlsbContext);
      }
      emit_u32(payload, range.spin_count);
      EmitRangeAndTitle(payload, rfx, range.name, fields.descriptor);
      emit_blob(payload, hash);
      emit_blob(payload, salt);
      emit_xlnullablewidestring(
          payload, range.algorithm_name.empty() ? std::nullopt : std::optional<std::string_view>(range.algorithm_name));
      emit_record(dst, kBrtRangeProtectionIso, payload);
      payload.clear();
      pwd = 0U;  // the Iso record's companion carries no legacy verifier
    }
    emit_u16(payload, pwd);
    EmitRangeAndTitle(payload, rfx, range.name, fields.descriptor);
    emit_record(dst, kBrtRangeProtection, payload);
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> add_range_protections14(std::vector<std::uint8_t>& records,
                                              const std::vector<ProtectedRange>& ranges, std::size_t sheet_index) {
  std::vector<std::uint8_t> body;
  for (const ProtectedRange& range : ranges) {
    ASSIGN_OR_RETURN(auto fields, CheckRange(range, sheet_index));
    if (fields.rects.size() <= kMaxProtectedRangeRects) {
      continue;
    }
    std::vector<std::uint8_t> payload;
    emit_u32(payload, kFrtHeaderSqrefs);
    emit_u32(payload, 1U);
    emit_u32(payload, kFrtItemFlags);
    EmitRects(payload, fields.rects);
    emit_u16(payload, fields.pwd);
    EmitTitle(payload, range.name, fields.descriptor);
    emit_record(body, kBrtRangeProtection14, payload);
  }
  if (body.empty()) {
    return Expected<void, Error>::Ok();
  }
  const std::vector<FramedRecord> recs = split_records(records);
  std::vector<std::uint8_t> block;
  // Excel refuses a future-record block directly after the last legacy one.
  const bool has_print = std::any_of(recs.begin(), recs.end(), [](const FramedRecord& r) {
    return r.type == kBrtPrintOptions || r.type == kBrtMargins || r.type == kBrtPageSetup;
  });
  if (!has_print) {
    const std::array<std::uint8_t, 2> default_print_options = {0x10, 0x00};
    emit_record(block, kBrtPrintOptions, ByteSpan{default_print_options.data(), default_print_options.size()});
  }
  emit_frt_begin(block, kFrtVersionWord);
  block.insert(block.end(), body.begin(), body.end());
  emit_empty_record(block, kFrtEnd);
  const std::size_t at =
      frt_container_insertion_point(recs, records.size(), {kBeginCfs14, kBeginDVals14, kBeginSparklineGroups});
  records.insert(records.begin() + static_cast<std::ptrdiff_t>(at), block.begin(), block.end());
  return Expected<void, Error>::Ok();
}

void take_range_protections14(std::vector<std::uint8_t>& records, std::vector<ProtectedRange>& out) {
  const std::vector<FramedRecord> recs = split_records(records);
  std::vector<std::pair<std::size_t, std::size_t>> cuts;
  for (std::size_t i = 0; i < recs.size(); ++i) {
    if (recs[i].type != kFrtBegin || i + 1U >= recs.size() || recs[i + 1U].type != kBrtRangeProtection14) {
      continue;
    }
    std::vector<ProtectedRange> block;
    std::size_t j = i + 1U;
    bool decoded = true;
    for (; j < recs.size() && recs[j].type == kBrtRangeProtection14; ++j) {
      ProtectedRange range;
      decoded = decoded && DecodeRangeProtection14(recs[j].payload, range) == RangeProtectionRead::kDecoded;
      block.push_back(std::move(range));
    }
    if (decoded && j < recs.size() && recs[j].type == kFrtEnd) {
      cuts.emplace_back(recs[i].begin, recs[j].end);
      for (ProtectedRange& range : block) {
        out.push_back(std::move(range));
      }
    }
    i = j;
  }
  for (auto it = cuts.rbegin(); it != cuts.rend(); ++it) {
    records.erase(records.begin() + static_cast<std::ptrdiff_t>(it->first),
                  records.begin() + static_cast<std::ptrdiff_t>(it->second));
  }
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
