#ifndef FORMULON_C_API_PARTS_HOST_IMPORT_TRAMPOLINE_H_
#define FORMULON_C_API_PARTS_HOST_IMPORT_TRAMPOLINE_H_

#ifdef FORMULON_WASM_HOST_IMPORT

#include <cstdint>

#include "c_api/formulon_c.h"

// Private export used by the Python WASM host to obtain callback table
// indices. This is deliberately absent from the public C header.
extern "C" FM_API std::int32_t formulon_host_trampoline(std::int32_t kind);

#endif  // FORMULON_WASM_HOST_IMPORT

#endif  // FORMULON_C_API_PARTS_HOST_IMPORT_TRAMPOLINE_H_
