//
// Counts the XML library's allocations and refuses one of them, as a full
// heap would.

#ifndef FORMULON_TESTS_SUPPORT_REFUSED_XML_ALLOCATION_H_
#define FORMULON_TESTS_SUPPORT_REFUSED_XML_ALLOCATION_H_

#include <cstddef>
#include <cstdint>

#include "io/xml_utils.h"
#include "pugixml.hpp"

namespace formulon {
namespace test {

/// Refuses the allocation of index `refused` while it lives. How many a call makes depends on where its pages lie, so
/// a test walks the indexes until one is not reached. The allocator is process-wide: at most one lives at a time.
class RefusedXmlAllocation {
 public:
  explicit RefusedXmlAllocation(std::int64_t refused)
      : allocate_(pugi::get_memory_allocation_function()), release_(pugi::get_memory_deallocation_function()) {
    state() = State{allocate_, 0, refused};
    pugi::set_memory_management_functions(Allocate, release_);
  }
  ~RefusedXmlAllocation() { pugi::set_memory_management_functions(allocate_, release_); }
  RefusedXmlAllocation(const RefusedXmlAllocation&) = delete;
  RefusedXmlAllocation& operator=(const RefusedXmlAllocation&) = delete;

  /// Whether the allocation to refuse was asked for.
  bool reached() const { return state().count > state().refused; }

 private:
  struct State {
    pugi::allocation_function allocate;
    std::int64_t count;
    std::int64_t refused;
  };
  static State& state() {
    static State current{};
    return current;
  }
  static void* Allocate(std::size_t size) {
    if (state().count++ == state().refused) {
      io::note_failed_xml_allocation();
      return nullptr;
    }
    return state().allocate(size);
  }

  pugi::allocation_function allocate_;
  pugi::deallocation_function release_;
};

}  // namespace test
}  // namespace formulon

#endif  // FORMULON_TESTS_SUPPORT_REFUSED_XML_ALLOCATION_H_
