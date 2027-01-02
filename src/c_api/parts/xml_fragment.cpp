
#include "c_api/parts/xml_fragment.h"

#include <cstddef>
#include <string>
#include <string_view>
#include <utility>

#include "c_api/parts/common.h"
#include "io/ooxml_defs.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"

namespace formulon {
namespace c_api {
namespace parts {
namespace {

FragmentValidation Refuse(std::string context) {
  return {false, std::move(context), {}};
}

}  // namespace

FragmentValidation validate_single_element_fragment(std::string_view fragment, std::string_view expected_name) {
  // The full parse mode keeps declarations, comments, processing
  // instructions and doctypes in the document tree so they can be
  // rejected as top-level siblings instead of being silently discarded.
  // The caller retains the original bytes; this parser owns its copy.

  // A fragment to respell is re-serialised, so its whitespace-only text must survive the parse.
  const bool respell = io::declares_respelled_namespace(fragment, io::kNsSpreadsheetMl);
  pugi::xml_document doc;
  const pugi::xml_parse_result parse = doc.load_buffer(
      fragment.data(), fragment.size(), pugi::parse_full | (respell ? pugi::parse_ws_pcdata : 0U), pugi::encoding_utf8);
  if (!parse) {
    return Refuse("pugixml=parse_failed description=" + std::string(parse.description()) +
                  " offset=" + std::to_string(parse.offset));
  }

  pugi::xml_node root;
  std::size_t top_level_count = 0;
  for (pugi::xml_node node : doc.children()) {
    ++top_level_count;
    if (node.type() != pugi::node_element) {
      return Refuse("pugixml=top_level_node_rejected type=" + std::to_string(static_cast<int>(node.type())) +
                    " index=" + std::to_string(top_level_count - 1U));
    }
    if (root) {
      return Refuse("pugixml=multiple_top_level_elements count_at_rejection=" + std::to_string(top_level_count));
    }
    root = node;
  }
  if (!root) {
    return Refuse("pugixml=no_top_level_element");
  }
  if (respell) {
    io::canonicalize_namespace_prefixes(doc, io::kNsSpreadsheetMl);
  }
  if (std::string_view(root.name()) != expected_name) {
    return Refuse("pugixml=wrong_root " + quoted_context("name", root.name()) +
                  " expected=" + std::string(expected_name));
  }
  if (!io::check_xml_memory()) {
    return Refuse("pugixml=out_of_memory");
  }
  FragmentValidation ok{true, "pugixml=ok top_level_elements=1", {}};
  if (respell) {
    io::append_raw_xml(ok.canonical, root);
  } else {
    ok.canonical.assign(fragment);
  }
  return ok;
}

bool fragment_within_size_limit(std::string_view fragment, std::size_t limit_bytes) {
  return fragment.size() <= limit_bytes;
}

}  // namespace parts
}  // namespace c_api
}  // namespace formulon
