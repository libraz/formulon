#ifdef FORMULON_WASM_HOST_IMPORT

#include "c_api/parts/host_import_trampoline.h"

#include <cstdint>

extern "C" __attribute__((import_module("env"), import_name("formulon_host_invoke"))) std::int32_t formulon_host_invoke(
    std::int32_t kind, std::int32_t record_id, std::int64_t token, std::int32_t call);
extern "C" __attribute__((import_module("env"), import_name("formulon_progress_invoke"))) std::int32_t
formulon_progress_invoke(std::int32_t iteration, double max_residual, std::int32_t max_iterations,
                         std::int32_t record_id);

namespace {

// Trampoline kinds shared with the Python host. Progress has its own import, as its
// arguments do not fit `formulon_host_invoke`.
constexpr std::int32_t kHostImportCall = 0;
constexpr std::int32_t kHostImportRelease = 1;
constexpr std::int32_t kHostImportCancel = 2;
constexpr std::int32_t kHostImportProgress = 3;

std::int32_t address_word(const void* pointer) noexcept {
  return static_cast<std::int32_t>(reinterpret_cast<std::uintptr_t>(pointer));
}

std::int32_t host_record_id(void* user_data) noexcept {
  return address_word(user_data);
}

std::int32_t host_call_address(fm_host_call_t* call) noexcept {
  return address_word(call);
}

fm_status_t host_call_trampoline(fm_host_call_t* call, void* user_data) {
  return static_cast<fm_status_t>(
      formulon_host_invoke(kHostImportCall, host_record_id(user_data), 0, host_call_address(call)));
}

void host_user_data_free_trampoline(void* user_data) {
  (void)formulon_host_invoke(kHostImportRelease, host_record_id(user_data), 0, 0);
}

void host_cancel_trampoline(std::uint64_t token, void* user_data) {
  (void)formulon_host_invoke(kHostImportCancel, host_record_id(user_data), static_cast<std::int64_t>(token), 0);
}

std::int32_t progress_trampoline(std::uint32_t iteration, double max_residual, std::uint32_t max_iterations,
                                 void* user_data) {
  return formulon_progress_invoke(static_cast<std::int32_t>(iteration), max_residual,
                                  static_cast<std::int32_t>(max_iterations), host_record_id(user_data));
}

template <typename Function>
std::int32_t table_index(Function function) noexcept {
  return static_cast<std::int32_t>(reinterpret_cast<std::uintptr_t>(function));
}

}  // namespace

extern "C" FM_API std::int32_t formulon_host_trampoline(std::int32_t kind) {
  switch (kind) {
    case kHostImportCall:
      return table_index(&host_call_trampoline);
    case kHostImportRelease:
      return table_index(&host_user_data_free_trampoline);
    case kHostImportCancel:
      return table_index(&host_cancel_trampoline);
    case kHostImportProgress:
      return table_index(static_cast<fm_iterative_progress_cb>(&progress_trampoline));
    default:
      return 0;
  }
}

#endif  // FORMULON_WASM_HOST_IMPORT
