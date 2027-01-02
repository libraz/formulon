#include "io/protection_xml.h"

#include <array>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

#include "io/xlsb/protection_records.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"
#include "utils/strings.h"
#include "utils/xsd_bool.h"

namespace formulon::io {
namespace {

constexpr std::string_view kWorkbookProtection = "workbookProtection";
constexpr std::string_view kProtectedRanges = "protectedRanges";
constexpr std::string_view kSecurityDescriptor = "securityDescriptor";

// The order Excel saves a protected range's attributes in; any others follow in the order read.
constexpr std::array<std::string_view, 8> kProtectedRangeAttrOrder = {
    "password", "algorithmName", "hashValue", "saltValue", "spinCount", "sqref", "name", "securityDescriptor"};

/// Puts `range`'s attributes in Excel's order; true when that moved any.
bool OrderProtectedRangeAttrs(pugi::xml_node range) {
  std::vector<std::pair<std::string, std::string>> attrs;
  for (pugi::xml_attribute attr : range.attributes()) {
    attrs.emplace_back(attr.name(), attr.value());
  }
  std::vector<std::pair<std::string, std::string>> ordered;
  for (std::string_view name : kProtectedRangeAttrOrder) {
    for (const auto& attr : attrs) {
      if (attr.first == name) {
        ordered.push_back(attr);
        break;
      }
    }
  }
  for (const auto& attr : attrs) {
    bool known = false;
    for (std::string_view name : kProtectedRangeAttrOrder) {
      known = known || attr.first == name;
    }
    if (!known) {
      ordered.push_back(attr);
    }
  }
  if (ordered == attrs) {
    return false;
  }
  range.remove_attributes();
  for (const auto& attr : ordered) {
    range.append_attribute(attr.first.c_str()).set_value(attr.second.c_str());
  }
  return true;
}

void SetBoolAttr(pugi::xml_node node, const char* name, bool value) {
  node.remove_attribute(name);
  if (value) {
    node.append_attribute(name).set_value("1");
  }
}

void SetTextAttr(pugi::xml_node node, const char* name, const std::string& value) {
  node.remove_attribute(name);
  if (!value.empty()) {
    node.append_attribute(name).set_value(value.c_str());
  }
}

void SetUintAttr(pugi::xml_node node, const char* name, std::uint32_t value) {
  node.remove_attribute(name);
  if (value != 0U) {
    node.append_attribute(name).set_value(value);
  }
}

}  // namespace

WorkbookProtection parse_workbook_protection(std::string_view xml) {
  WorkbookProtection out;
  pugi::xml_document doc;
  if (xml.empty() || !doc.load_buffer(xml.data(), xml.size())) {
    return out;
  }
  const pugi::xml_node node = doc.child(std::string(kWorkbookProtection).c_str());
  out.lock_structure = read_xsd_bool(node, "lockStructure", false);
  out.lock_windows = read_xsd_bool(node, "lockWindows", false);
  out.lock_revision = read_xsd_bool(node, "lockRevision", false);
  out.workbook_password = attr_str(node, "workbookPassword");
  out.workbook_algorithm_name = attr_str(node, "workbookAlgorithmName");
  out.workbook_hash_value = attr_str(node, "workbookHashValue");
  out.workbook_salt_value = attr_str(node, "workbookSaltValue");
  out.workbook_spin_count = attr_u32(node, "workbookSpinCount", 0U);
  out.revisions_password = attr_str(node, "revisionsPassword");
  out.revisions_algorithm_name = attr_str(node, "revisionsAlgorithmName");
  out.revisions_hash_value = attr_str(node, "revisionsHashValue");
  out.revisions_salt_value = attr_str(node, "revisionsSaltValue");
  out.revisions_spin_count = attr_u32(node, "revisionsSpinCount", 0U);
  return out;
}

std::uint16_t legacy_password_verifier(std::string_view text) {
  if (text.size() > 4U) {
    return 0U;
  }
  std::uint16_t value = 0;
  for (const char c : text) {
    const int digit = strings::hex_digit_value(c);
    if (digit < 0) {
      break;
    }
    value = static_cast<std::uint16_t>(value * 16U + static_cast<unsigned>(digit));
  }
  return value;
}

std::string saved_legacy_password(std::string_view text) {
  const bool well_formed =
      !text.empty() && text.size() <= 4U && text.find_first_not_of("0123456789abcdefABCDEF") == std::string_view::npos;
  const std::uint16_t verifier = legacy_password_verifier(text);
  if (verifier == 0U) {
    return std::string();
  }
  return well_formed ? std::string(text) : xlsb::legacy_hex(verifier);
}

bool file_sharing_reserved(std::string_view algorithm_name, std::string_view reservation_password) {
  return !algorithm_name.empty() || legacy_password_verifier(reservation_password) != 0U;
}

bool file_sharing_says_nothing(const pugi::xml_node& node) {
  for (const pugi::xml_attribute& attr : node.attributes()) {
    const std::string_view name = attr.name();
    const bool silent = name == "userName" ||
                        (name == "readOnlyRecommended" && !read_xsd_bool(node, "readOnlyRecommended", false)) ||
                        (name == "reservationPassword" && legacy_password_verifier(attr.value()) == 0U);
    if (!silent) {
      return false;
    }
  }
  return true;
}

std::string saved_protection_xml(const std::string& xml) {
  const bool book = xml.rfind("<workbookProtection", 0) == 0;
  const bool sharing = xml.rfind("<fileSharing", 0) == 0;
  if (!book && !sharing && xml.rfind("<protectedRanges", 0) != 0) {
    return xml;
  }
  pugi::xml_document doc;
  if (!doc.load_buffer(xml.data(), xml.size())) {
    return xml;
  }
  bool changed = false;
  const auto save = [&changed](pugi::xml_node node, const char* name) {
    pugi::xml_attribute attr = node.attribute(name);
    if (!attr) {
      return;
    }
    const std::string saved = saved_legacy_password(attr.value());
    if (saved == attr.value()) {
      return;
    }
    changed = true;
    if (saved.empty()) {
      node.remove_attribute(attr);
    } else {
      attr.set_value(saved.c_str());
    }
  };
  pugi::xml_node root = doc.first_child();
  if (book) {
    save(root, "workbookPassword");
    save(root, "revisionsPassword");
  } else if (sharing) {
    save(root, "reservationPassword");
    if (root.attribute("userName") && !file_sharing_reserved(root.attribute("algorithmName").value(),
                                                             root.attribute("reservationPassword").value())) {
      root.remove_attribute("userName");
      changed = true;
    }
    if (file_sharing_says_nothing(root)) {
      return std::string();
    }
  } else {
    for (pugi::xml_node range : root.children("protectedRange")) {
      save(range, "password");
      changed = OrderProtectedRangeAttrs(range) || changed;
    }
  }
  return changed ? raw_xml(root) : xml;
}

std::string apply_workbook_protection(std::string_view existing, const WorkbookProtection& protection) {
  pugi::xml_document doc;
  const std::string name(kWorkbookProtection);
  if (existing.empty() || !doc.load_buffer(existing.data(), existing.size()) || !doc.child(name.c_str())) {
    doc.reset();
    doc.append_child(name.c_str());
  }
  pugi::xml_node node = doc.child(name.c_str());
  SetTextAttr(node, "workbookPassword", protection.workbook_password);
  SetTextAttr(node, "workbookAlgorithmName", protection.workbook_algorithm_name);
  SetTextAttr(node, "workbookHashValue", protection.workbook_hash_value);
  SetTextAttr(node, "workbookSaltValue", protection.workbook_salt_value);
  SetUintAttr(node, "workbookSpinCount", protection.workbook_spin_count);
  SetTextAttr(node, "revisionsPassword", protection.revisions_password);
  SetTextAttr(node, "revisionsAlgorithmName", protection.revisions_algorithm_name);
  SetTextAttr(node, "revisionsHashValue", protection.revisions_hash_value);
  SetTextAttr(node, "revisionsSaltValue", protection.revisions_salt_value);
  SetUintAttr(node, "revisionsSpinCount", protection.revisions_spin_count);
  SetBoolAttr(node, "lockStructure", protection.lock_structure);
  SetBoolAttr(node, "lockWindows", protection.lock_windows);
  SetBoolAttr(node, "lockRevision", protection.lock_revision);
  return kept_xml(node.first_attribute() || node.first_child() ? node : pugi::xml_node(), existing);
}

std::vector<ProtectedRange> read_protected_ranges(const WorksheetRawExtensions& children) {
  std::vector<ProtectedRange> out;
  for (const WorksheetRawChild& child : children) {
    if (!is_raw_child(child, kProtectedRanges)) {
      continue;
    }
    pugi::xml_document doc;
    if (!doc.load_buffer(child.xml.data(), child.xml.size())) {
      continue;
    }
    for (pugi::xml_node node : doc.child(kProtectedRanges.data()).children("protectedRange")) {
      ProtectedRange range;
      range.name = attr_str(node, "name");
      range.sqref = attr_str(node, "sqref");
      range.password = attr_str(node, "password");
      range.algorithm_name = attr_str(node, "algorithmName");
      range.hash_value = attr_str(node, "hashValue");
      range.salt_value = attr_str(node, "saltValue");
      range.spin_count = attr_u32(node, "spinCount", 0U);
      range.security_descriptor = attr_str(node, "securityDescriptor");
      // Excel reads the child form as the same field and re-saves it as the attribute.
      if (range.security_descriptor.empty()) {
        range.security_descriptor = node.child(kSecurityDescriptor.data()).text().get();
      }
      out.push_back(std::move(range));
    }
  }
  return out;
}

void append_password_hash_attrs(std::string& out, const std::string& algorithm_name, const std::string& hash_value,
                                const std::string& salt_value, std::uint32_t spin_count) {
  if (!algorithm_name.empty()) {
    append_xml_attr(out, "algorithmName", algorithm_name);
  }
  if (!hash_value.empty()) {
    append_xml_attr(out, "hashValue", hash_value);
  }
  if (!salt_value.empty()) {
    append_xml_attr(out, "saltValue", salt_value);
  }
  if (spin_count != 0U) {
    append_xml_attr_uint(out, "spinCount", spin_count);
  }
}

void write_protected_ranges(WorksheetRawExtensions& children, const std::vector<ProtectedRange>& ranges) {
  // Child elements of the existing ranges, by range name, re-emitted with the range; a
  // `<securityDescriptor>` child is carried by the field instead.
  std::unordered_map<std::string, std::string> kept_children;
  for (const WorksheetRawChild& child : children) {
    pugi::xml_document doc;
    if (!is_raw_child(child, kProtectedRanges) || !doc.load_buffer(child.xml.data(), child.xml.size())) {
      continue;
    }
    for (pugi::xml_node node : doc.child(kProtectedRanges.data()).children("protectedRange")) {
      std::string inner;
      for (pugi::xml_node element : node.children()) {
        if (kSecurityDescriptor != element.name()) {
          append_raw_xml(inner, element);
        }
      }
      if (!inner.empty()) {
        kept_children.emplace(std::string(attr_str(node, "name")), std::move(inner));
      }
    }
  }
  std::string xml;
  if (!ranges.empty()) {
    xml = "<protectedRanges>";
    for (const ProtectedRange& range : ranges) {
      xml.append("<protectedRange");
      if (!range.password.empty()) {
        append_xml_attr(xml, "password", range.password);
      }
      append_password_hash_attrs(xml, range.algorithm_name, range.hash_value, range.salt_value, range.spin_count);
      append_xml_attr(xml, "sqref", range.sqref);
      append_xml_attr(xml, "name", range.name);
      // The descriptor is kept in the spelling Excel keeps, and dropped where Excel drops it.
      if (const std::string descriptor = xlsb::canonical_security_descriptor(range.security_descriptor);
          !descriptor.empty()) {
        append_xml_attr(xml, "securityDescriptor", descriptor);
      }
      if (const auto it = kept_children.find(range.name); it != kept_children.end()) {
        xml.append(">").append(it->second).append("</protectedRange>");
      } else {
        xml.append("/>");
      }
    }
    xml.append("</protectedRanges>");
  }
  // `ranges` and the children kept above come from a parse that may have run out of memory.
  if (!check_xml_memory()) {
    return;
  }
  replace_raw_child(children, kProtectedRanges, std::move(xml));
}

void canonicalize_protected_ranges(WorksheetRawExtensions& children) {
  const std::vector<ProtectedRange> ranges = read_protected_ranges(children);
  for (const ProtectedRange& range : ranges) {
    if (xlsb::canonical_security_descriptor(range.security_descriptor) != range.security_descriptor) {
      write_protected_ranges(children, ranges);
      return;
    }
  }
}

}  // namespace formulon::io
