//
// Implementation of the miniz part-add wrappers.

#include "io/ooxml/zip_part_writer.h"

#include <cstddef>
#include <cstdint>
#include <cstring>
#include <ctime>
#include <string>
#include <string_view>
#include <unordered_set>
#include <utility>
#include <vector>

#include "io/ooxml/part_number_allocator.h"
#include "miniz.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/heap_budget.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"

namespace formulon {
namespace io {

namespace {

/// Returns an `Error` when `path`, ASCII case folded as OPC compares part names, is already in `*seen_paths`, else
/// records it and returns success. A no-op (always succeeds) when
/// `seen_paths` is null, so callers that have not opted into the guard
/// see no behaviour change.
Expected<void, Error> CheckAndRecordPath(std::string_view path, std::unordered_set<std::string>* seen_paths) {
  if (seen_paths == nullptr) {
    return Expected<void, Error>::Ok();
  }
  if (!seen_paths->emplace(part_name_key(path)).second) {
    std::string context("part=");
    context.append(path);
    return make_error(FormulonErrorCode::kIoWriteFailed, "duplicate zip entry path", std::move(context));
  }
  return Expected<void, Error>::Ok();
}

/// The entry timestamp: 1980-01-01 00:00, the DOS epoch Excel writes, so
/// saving an unchanged model twice yields identical bytes. miniz converts
/// through `localtime`, so building the value with `mktime` round-trips in
/// any time zone.
MZ_TIME_T FixedEntryTime() {
  std::tm epoch{};
  epoch.tm_year = 80;
  epoch.tm_mday = 1;
  epoch.tm_isdst = -1;
  return std::mktime(&epoch);
}

/// Adds `size` bytes at `data` as entry `path`; `failure` is the error
/// message when miniz rejects the entry.
Expected<void, Error> AddEntry(mz_zip_archive* archive, std::string_view path, const void* data, std::size_t size,
                               std::unordered_set<std::string>* seen_paths, const char* failure) {
  if (path.find('\0') != std::string_view::npos) {
    return make_error(FormulonErrorCode::kIoWriteFailed, "zip entry path contains embedded NUL",
                      "context=zip_writer embedded_nul");
  }
  if (auto dup_check = CheckAndRecordPath(path, seen_paths); !dup_check) {
    return std::move(dup_check.error());
  }
  MZ_TIME_T modified = FixedEntryTime();
  const mz_bool ok = mz_zip_writer_add_mem_ex_v2(archive, std::string(path).c_str(), data, size, nullptr, 0,
                                                 static_cast<mz_uint>(MZ_DEFAULT_COMPRESSION), 0, 0, &modified, nullptr,
                                                 0, nullptr, 0);
  if (ok == MZ_FALSE) {
    std::string context("part=");
    context.append(path);
    return ZipWriteError(archive, failure, std::move(context));
  }
  return Expected<void, Error>::Ok();
}

/// Refuses a package `ZipReader` would refuse: too many entries, an entry past the per-entry size or compression ratio,
/// or entries whose sizes sum past the cumulative cap.
Expected<void, Error> CheckReadLimits(mz_zip_archive* archive, const PackageReadLimits& limits, const char* context) {
  const mz_uint count = mz_zip_reader_get_num_files(archive);
  if (static_cast<std::size_t>(count) > limits.parts) {
    return make_error(FormulonErrorCode::kSecurityResourceLimit,
                      "the package holds more entries than the reader allows",
                      limit_context("zip_parts", count, limits.parts) + " " + context);
  }
  std::uint64_t total = 0;
  for (mz_uint i = 0; i < count; ++i) {
    mz_zip_archive_file_stat stat{};
    if (mz_zip_reader_file_stat(archive, i, &stat) == MZ_FALSE) {
      return make_error(FormulonErrorCode::kIoWriteFailed, "miniz mz_zip_reader_file_stat failed",
                        std::string(context));
    }
    const std::string entry = std::string(" entry=") + stat.m_filename + " " + context;
    if (stat.m_uncomp_size > limits.entry_bytes) {
      return make_error(FormulonErrorCode::kSecurityResourceLimit,
                        "the entry uncompressed size exceeds the reader's per-entry limit",
                        limit_context("zip_entry_bytes", stat.m_uncomp_size, limits.entry_bytes) + entry);
    }
    if (stat.m_comp_size > 0 && stat.m_uncomp_size / stat.m_comp_size > limits.ratio) {
      return make_error(FormulonErrorCode::kIoZipBomb, "the entry compression ratio exceeds the reader's limit",
                        limit_context("zip_entry_ratio", stat.m_uncomp_size / stat.m_comp_size, limits.ratio) + entry);
    }
    total += stat.m_uncomp_size;
    if (total > limits.total_bytes) {
      return make_error(FormulonErrorCode::kSecurityResourceLimit,
                        "the package uncompressed size exceeds the reader's cumulative limit",
                        limit_context("zip_total_bytes", total, limits.total_bytes) + entry);
    }
  }
  return Expected<void, Error>::Ok();
}

}  // namespace

Error ZipWriteError(mz_zip_archive* archive, const char* message, std::string context) {
  switch (mz_zip_get_last_error(archive)) {
    case MZ_ZIP_ALLOC_FAILED:
    // A heap buffer takes every write unless it cannot grow, which miniz then reports as the caller's failure.
    case MZ_ZIP_FILE_WRITE_FAILED:
    case MZ_ZIP_COMPRESSION_FAILED:
      return make_error(FormulonErrorCode::kOutOfMemory, "out of memory while writing the package", std::move(context));
    default:
      return make_error(FormulonErrorCode::kIoWriteFailed, message, std::move(context));
  }
}

Expected<void, Error> AddPart(mz_zip_archive* archive, std::string_view path, const std::string& body,
                              std::unordered_set<std::string>* seen_paths) {
  return AddEntry(archive, path, body.data(), body.size(), seen_paths, "miniz mz_zip_writer_add_mem_ex_v2 failed");
}

Expected<void, Error> AddPartBytes(mz_zip_archive* archive, std::string_view path,
                                   const std::vector<std::uint8_t>& body, std::unordered_set<std::string>* seen_paths) {
  return AddEntry(archive, path, body.data(), body.size(), seen_paths,
                  "miniz mz_zip_writer_add_mem_ex_v2 failed (binary part)");
}

Expected<std::vector<std::uint8_t>, Error> FinalizeArchive(ZipWriterGuard& writer, const char* context,
                                                           const PackageReadLimits& limits) {
  RETURN_IF_ERROR(CheckReadLimits(writer.get(), limits, context));
  void* archive_ptr = nullptr;
  std::size_t archive_size = 0;
  if (mz_zip_writer_finalize_heap_archive(writer.get(), &archive_ptr, &archive_size) == MZ_FALSE) {
    return ZipWriteError(writer.get(), "miniz mz_zip_writer_finalize_heap_archive failed", context);
  }
  if (mz_zip_writer_end(writer.get()) == MZ_FALSE) {
    // Finalize succeeded but end failed: still free the buffer miniz handed
    // us before surfacing the error.
    if (archive_ptr != nullptr) {
      mz_free(archive_ptr);
    }
    writer.release();
    return make_error(FormulonErrorCode::kIoWriteFailed, "miniz mz_zip_writer_end failed", std::string(context));
  }
  writer.release();

  if (auto room = check_heap({archive_size}); !room) {
    mz_free(archive_ptr);
    return std::move(room.error());
  }
  // Copy into a std::vector so the caller owns the bytes through normal RAII.
  std::vector<std::uint8_t> bytes;
  bytes.resize(archive_size);
  if (archive_size > 0 && archive_ptr != nullptr) {
    std::memcpy(bytes.data(), archive_ptr, archive_size);
  }
  if (archive_ptr != nullptr) {
    mz_free(archive_ptr);
  }
  return bytes;
}

}  // namespace io
}  // namespace formulon
