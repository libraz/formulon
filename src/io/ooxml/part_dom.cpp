#include "io/ooxml/part_dom.h"

#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "io/xml_utils.h"
#include "passthrough_part.h"
#include "utils/error.h"
#include "utils/status_macros.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace ooxml {

const PassthroughPart* find_passthrough_part(const Workbook& wb, std::string_view path) {
  for (const PassthroughPart& part : wb.passthrough_parts()) {
    if (part.path == path) {
      return &part;
    }
  }
  return nullptr;
}

Expected<void, Error> load_part_dom(const Workbook& wb, std::string_view path, std::string_view reader_module,
                                    pugi::xml_document& doc) {
  const PassthroughPart* part = find_passthrough_part(wb, path);
  if (part == nullptr) {
    return make_error(FormulonErrorCode::kInvalidArgument, "path does not name a passthrough part",
                      "part=" + std::string(path));
  }
  return load_xml_buffer(doc, part->bytes, reader_module, path);
}

Expected<void, Error> store_part_dom(Workbook& wb, std::string_view path, const pugi::xml_document& doc) {
  RETURN_IF_ERROR(check_xml_memory());
  std::string xml(kXmlDecl);
  append_raw_xml(xml, doc.document_element());
  return wb.replace_passthrough_part(path, std::vector<std::uint8_t>(xml.begin(), xml.end()));
}

}  // namespace ooxml
}  // namespace io
}  // namespace formulon
