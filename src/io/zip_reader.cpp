//
// `ZipReader` implementation. Wraps the miniz `mz_zip_reader_*` API in a
// PIMPL so the header is miniz-free. All methods are non-throwing and
// surface errors via `Expected<T, Error>` per Formulon convention.

#include "io/zip_reader.h"

#include <cstddef>
#include <cstdint>
#include <cstring>
#include <memory>
#include <string>
#include <string_view>
#include <unordered_set>
#include <utility>
#include <vector>

#include "miniz.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/heap_budget.h"
#include "utils/resource_budget.h"

namespace formulon {
namespace io {

namespace {

FormulonErrorCode ErrorCodeForMiniz(mz_zip_error error) {
  if (error == MZ_ZIP_ALLOC_FAILED) {
    return FormulonErrorCode::kOutOfMemory;
  }
  return error == MZ_ZIP_UNSUPPORTED_ENCRYPTION ? FormulonErrorCode::kIoZipEncrypted : FormulonErrorCode::kIoZipCorrupt;
}

/// Builds the miniz failure error: `context_head` followed by the decimal miniz error code.
Error MinizError(mz_zip_error err, std::string context_head, const char* message) {
  context_head.append(std::to_string(static_cast<int>(err)));
  return make_error(ErrorCodeForMiniz(err), message, std::move(context_head));
}

}  // namespace

struct ZipReader::Impl {
  mz_zip_archive archive{};
  bool open = false;
  // Reusable scratch buffer for filename queries. miniz's
  // `mz_zip_reader_get_filename` is the cheapest way to probe a name; it
  // requires a caller-supplied buffer. We keep one resident on the impl
  // so `entry_name` does not allocate per call.
  mutable std::string name_buf;
  // Running charge for every extraction attempt in the current open
  // session. `ResourceBudget` deliberately charges before allocation, so a
  // failed extraction remains charged and cannot be retried indefinitely.
  mutable ResourceBudget total_extracted_bytes;
  // The first refusal for lack of memory of the current session.
  mutable Expected<void, Error> memory_status = Expected<void, Error>::Ok();

  // Passes `error` on, keeping the first one for lack of memory.
  Error note_memory(Error error) const {
    if (error.code == FormulonErrorCode::kOutOfMemory && memory_status) {
      memory_status = error;
    }
    return error;
  }

  Impl() : total_extracted_bytes(kMaxTotalExtractedBytes, "zip_total_bytes") { name_buf.resize(kInitialNameCapacity); }

  // The miniz archive holds internal pointers into the user's input
  // buffer (after `init_mem`); copying or moving the struct would
  // silently corrupt those references. Make the breakage compile-time
  // instead by disabling all four; ownership is conveyed through the
  // outer `ZipReader`'s `unique_ptr<Impl>` instead.
  Impl(const Impl&) = delete;
  Impl& operator=(const Impl&) = delete;
  Impl(Impl&&) = delete;
  Impl& operator=(Impl&&) = delete;

  ~Impl() { close(); }

  enum class NameStatus { kOk, kNoName, kLookupFailed };

  /// Loads entry `index`'s name into `name_buf`; `*len` excludes miniz's trailing NUL.
  NameStatus load_name(mz_uint index, std::size_t* len) {
    // Passing a zero-size buffer is miniz's documented way to query the length.
    const mz_uint needed = mz_zip_reader_get_filename(&archive, index, nullptr, 0);
    if (needed == 0U) {
      return NameStatus::kNoName;
    }
    if (name_buf.size() < needed) {
      name_buf.resize(needed);
    }
    const mz_uint written =
        mz_zip_reader_get_filename(&archive, index, name_buf.data(), static_cast<mz_uint>(name_buf.size()));
    if (written == 0U) {
      return NameStatus::kLookupFailed;
    }
    std::size_t name_len = written;
    if (name_buf[name_len - 1U] == '\0') {
      --name_len;
    }
    *len = name_len;
    return NameStatus::kOk;
  }

  void close() noexcept {
    if (open) {
      // best-effort: the destructor never returns a failure
      mz_zip_reader_end(&archive);
      open = false;
    }
  }

  // OOXML part names are typically <100 bytes; pre-size accordingly so the
  // common case avoids any growth. The buffer auto-grows in `entry_name`
  // when miniz reports a longer name.
  static constexpr std::size_t kInitialNameCapacity = 256;
};

ZipReader::ZipReader() : impl_(std::make_unique<Impl>()) {}
ZipReader::~ZipReader() = default;
ZipReader::ZipReader(ZipReader&&) noexcept = default;
ZipReader& ZipReader::operator=(ZipReader&&) noexcept = default;

Expected<void, Error> ZipReader::open(ByteSpan bytes, std::size_t max_total_extracted_bytes) {
  // Reset any previously opened archive first so callers can reuse the
  // instance (idempotent open).
  impl_->close();
  // The parameter can only tighten the bound; a request above it is refused.
  if (max_total_extracted_bytes > kMaxTotalExtractedBytes) {
    return make_error(
        FormulonErrorCode::kSecurityResourceLimit, "the extraction budget exceeds the limit",
        limit_context("zip_total_bytes", max_total_extracted_bytes, kMaxTotalExtractedBytes) + " context=zip_reader");
  }
  impl_->total_extracted_bytes = ResourceBudget(max_total_extracted_bytes, "zip_total_bytes");
  impl_->memory_status = Expected<void, Error>::Ok();

  if (bytes.data == nullptr || bytes.size == 0) {
    return make_error(FormulonErrorCode::kIoZipCorrupt, "the archive buffer is empty",
                      "context=zip_reader bytes_size=0");
  }

  // miniz's mz_zip_archive must be zero-initialised before init.
  std::memset(&impl_->archive, 0, sizeof(impl_->archive));

  if (mz_zip_reader_init_mem(&impl_->archive, bytes.data, bytes.size, /*flags=*/0) == MZ_FALSE) {
    const mz_zip_error err = mz_zip_get_last_error(&impl_->archive);
    return MinizError(err, "context=zip_reader miniz_error=", "the data is not a valid ZIP archive");
  }

  // Reject archives whose central directory advertises an unreasonable
  // number of parts before we hand a usable reader back. Doing this at
  // open-time means callers never start iterating through entries that
  // the policy would refuse anyway, and the cap is enforced even if the
  // caller never exercises `read_entry`.
  const mz_uint num_files = mz_zip_reader_get_num_files(&impl_->archive);
  if (static_cast<std::size_t>(num_files) > kMaxParts) {
    mz_zip_reader_end(&impl_->archive);
    std::string ctx = limit_context("zip_parts", num_files, kMaxParts);
    ctx.append(" context=zip_reader");
    return make_error(FormulonErrorCode::kSecurityResourceLimit, "the archive holds more entries than the limit allows",
                      std::move(ctx));
  }

  // Preflight the complete central directory before exposing the archive to
  // callers. Duplicate non-directory names are rejected: miniz's lookup
  // policy for duplicate catalogue records is not a safe content-addressing
  // contract, and accepting first/last-wins ambiguity would let an attacker
  // swap the bytes of a critical or passthrough part between inventory and
  // extraction. Per-entry size and compression-ratio policies remain in
  // `read_entry`, where the returned buffer is actually allocated.
  std::unordered_set<std::string> seen_names;
  seen_names.reserve(static_cast<std::size_t>(num_files));
  for (mz_uint i = 0; i < num_files; ++i) {
    mz_zip_archive_file_stat stat{};
    if (mz_zip_reader_file_stat(&impl_->archive, i, &stat) == MZ_FALSE) {
      const mz_zip_error err = mz_zip_get_last_error(&impl_->archive);
      mz_zip_reader_end(&impl_->archive);
      return MinizError(err,
                        "context=zip_reader preflight miniz_error=", "the ZIP central directory could not be read");
    }
    std::size_t name_len = 0;
    const Impl::NameStatus name_status = impl_->load_name(i, &name_len);
    if (name_status == Impl::NameStatus::kNoName) {
      mz_zip_reader_end(&impl_->archive);
      return make_error(FormulonErrorCode::kIoZipCorrupt, "a ZIP central-directory entry has no filename",
                        "context=zip_reader preflight");
    }
    if (name_status == Impl::NameStatus::kLookupFailed) {
      mz_zip_reader_end(&impl_->archive);
      return make_error(FormulonErrorCode::kIoZipCorrupt, "a ZIP central-directory filename could not be read",
                        "context=zip_reader preflight");
    }
    if (std::memchr(impl_->name_buf.data(), '\0', name_len) != nullptr) {
      mz_zip_reader_end(&impl_->archive);
      return make_error(FormulonErrorCode::kIoZipCorrupt, "a ZIP entry name contains an embedded NUL byte",
                        "context=zip_reader preflight embedded_nul");
    }
    if (stat.m_is_directory) {
      continue;
    }
    if (!seen_names.emplace(impl_->name_buf.data(), name_len).second) {
      std::string ctx("context=zip_reader duplicate_entry=");
      ctx.append(impl_->name_buf.data(), name_len);
      mz_zip_reader_end(&impl_->archive);
      return make_error(FormulonErrorCode::kIoZipCorrupt, "the archive contains duplicate entry names", std::move(ctx));
    }
  }

  impl_->open = true;
  return Expected<void, Error>::Ok();
}

std::size_t ZipReader::entry_count() const noexcept {
  if (!impl_->open) {
    return 0;
  }
  return static_cast<std::size_t>(mz_zip_reader_get_num_files(&impl_->archive));
}

std::string_view ZipReader::entry_name(std::size_t index) const noexcept {
  if (!impl_->open) {
    return {};
  }
  const mz_uint count = mz_zip_reader_get_num_files(&impl_->archive);
  if (index >= static_cast<std::size_t>(count)) {
    return {};
  }
  std::size_t len = 0;
  if (impl_->load_name(static_cast<mz_uint>(index), &len) != Impl::NameStatus::kOk) {
    return {};
  }
  return std::string_view{impl_->name_buf.data(), len};
}

bool ZipReader::has_entry(std::string_view name) const noexcept {
  if (!impl_->open || name.empty() || name.find('\0') != std::string_view::npos) {
    return false;
  }
  // mz_zip_reader_locate_file requires a NUL-terminated C string. We pass
  // MZ_ZIP_FLAG_CASE_SENSITIVE so OOXML part names compare exactly --
  // miniz's default is case-insensitive (a Windows-ism hold-over) which
  // would let `XL/WORKBOOK.XML` match a real `xl/workbook.xml` entry.
  // `unique_ptr::operator->` returns a non-const pointer regardless of
  // outer constness, so `&impl_->archive` is already `mz_zip_archive*`
  // and no cast is needed.
  std::string c_name(name);
  const int idx = mz_zip_reader_locate_file(&impl_->archive, c_name.c_str(), nullptr,
                                            /*flags=*/MZ_ZIP_FLAG_CASE_SENSITIVE);
  return idx >= 0;
}

Expected<std::vector<std::uint8_t>, Error> ZipReader::read_entry(std::string_view name) const {
  if (!impl_->open) {
    return make_error(FormulonErrorCode::kIoZipCorrupt, "the archive is not open",
                      "context=zip_reader entry=" + std::string(name));
  }

  if (name.find('\0') != std::string_view::npos) {
    return make_error(FormulonErrorCode::kIoFileNotFound, "the requested entry is not in the archive",
                      "context=zip_reader entry=embedded_nul");
  }

  std::string c_name(name);
  const int located = mz_zip_reader_locate_file(&impl_->archive, c_name.c_str(), nullptr,
                                                /*flags=*/MZ_ZIP_FLAG_CASE_SENSITIVE);
  if (located < 0) {
    return make_error(FormulonErrorCode::kIoFileNotFound, "the requested entry is not in the archive",
                      "context=zip_reader entry=" + c_name);
  }

  // Probe the central directory entry first so we can reject ZIP bombs
  // before miniz allocates the full uncompressed size on the heap. A
  // crafted entry can claim 99:1 compression: a few KB of archive bytes
  // expanding into hundreds of MB of memory. Refuse anything past
  // `kMaxExtractedBytesPerEntry`.
  mz_zip_archive_file_stat stat{};
  if (mz_zip_reader_file_stat(&impl_->archive, static_cast<mz_uint>(located), &stat) == MZ_FALSE) {
    const mz_zip_error err = mz_zip_get_last_error(&impl_->archive);
    return impl_->note_memory(MinizError(
        err, "context=zip_reader entry=" + c_name + " miniz_error=", "the entry metadata could not be read"));
  }
  if (stat.m_is_encrypted) {
    std::string ctx("context=zip_reader entry=");
    ctx.append(c_name);
    return make_error(FormulonErrorCode::kIoZipEncrypted, "the entry is encrypted, which is not supported",
                      std::move(ctx));
  }
  if (stat.m_uncomp_size > static_cast<mz_uint64>(kMaxExtractedBytesPerEntry)) {
    std::string ctx = limit_context("zip_entry_bytes", stat.m_uncomp_size, kMaxExtractedBytesPerEntry);
    ctx.append(" entry=");
    ctx.append(c_name);
    ctx.append(" context=zip_reader");
    return make_error(FormulonErrorCode::kSecurityResourceLimit,
                      "the entry uncompressed size exceeds the per-entry limit", std::move(ctx));
  }

  // Reject pathological compression ratios. The compressed size comes from
  // the central directory; it can be zero for an empty/malformed entry, so
  // keep the guard to avoid division by zero. A stored non-empty entry has a
  // non-zero compressed size equal to its uncompressed size.
  if (stat.m_comp_size > 0) {
    const std::uint64_t ratio =
        static_cast<std::uint64_t>(stat.m_uncomp_size) / static_cast<std::uint64_t>(stat.m_comp_size);
    if (ratio > static_cast<std::uint64_t>(kMaxRatio)) {
      std::string ctx = limit_context("zip_entry_ratio", ratio, kMaxRatio);
      ctx.append(" entry=");
      ctx.append(c_name);
      ctx.append(" uncompressed_size=");
      ctx.append(std::to_string(static_cast<std::uint64_t>(stat.m_uncomp_size)));
      ctx.append(" compressed_size=");
      ctx.append(std::to_string(static_cast<std::uint64_t>(stat.m_comp_size)));
      ctx.append(" context=zip_reader");
      return make_error(FormulonErrorCode::kIoZipBomb, "the entry compression ratio exceeds the limit", std::move(ctx));
    }
  }

  // Charge the advertised size before touching the destination allocation.
  // `ResourceBudget::consume()` is uint64/overflow-safe and leaves the used
  // count unchanged on refusal. A successful charge is intentionally not
  // rolled back if miniz later rejects the bytes: failed extraction attempts
  // still consume the session's bounded work budget.
  auto charged = impl_->total_extracted_bytes.consume(static_cast<std::uint64_t>(stat.m_uncomp_size));
  if (!charged) {
    Error error = std::move(charged.error());
    error.set_message("the cumulative extracted size exceeds the limit");
    error.append_context(" entry=");
    error.append_context(c_name);
    error.append_context(" context=zip_reader");
    return error;
  }

  const std::size_t advertised = static_cast<std::size_t>(stat.m_uncomp_size);

  // Extract straight into the caller-owned vector. `advertised` is the
  // stat's `m_uncomp_size`, already validated against the per-entry, ratio,
  // and cumulative caps above. Sizing the destination once and
  // decompressing into it avoids the second full-size buffer that
  // `extract_to_heap` + `memcpy` + `mz_free` would hold simultaneously,
  // halving the extraction's peak footprint.
  if (auto room = check_heap({advertised}); !room) {
    return impl_->note_memory(std::move(room.error()));
  }
  std::vector<std::uint8_t> bytes;
  bytes.resize(advertised);
  if (advertised > 0) {
    if (mz_zip_reader_extract_to_mem(&impl_->archive, static_cast<mz_uint>(located), bytes.data(), bytes.size(),
                                     /*flags=*/0) == MZ_FALSE) {
      const mz_zip_error err = mz_zip_get_last_error(&impl_->archive);
      return impl_->note_memory(
          MinizError(err, "context=zip_reader entry=" + c_name + " miniz_error=", "the entry could not be extracted"));
    }
  }
  return bytes;
}

Expected<void, Error> ZipReader::memory_status() const {
  return impl_->memory_status;
}

std::vector<std::string> ZipReader::list_entries() const {
  std::vector<std::string> out;
  const std::size_t n = entry_count();
  out.reserve(n);
  for (std::size_t i = 0; i < n; ++i) {
    out.emplace_back(entry_name(i));
  }
  return out;
}

}  // namespace io
}  // namespace formulon
