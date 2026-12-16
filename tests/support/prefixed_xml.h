// Test-only rewrite of an OOXML part into a spelling Excel also reads: the
// part's default namespace bound to a prefix instead.

#ifndef FORMULON_TESTS_SUPPORT_PREFIXED_XML_H_
#define FORMULON_TESTS_SUPPORT_PREFIXED_XML_H_

#include <cstddef>
#include <string>
#include <string_view>

namespace formulon {
namespace test {

/// `xml` with every unprefixed element moved into a prefixed default
/// namespace: `x:`, or `p:` when `x` is taken. Empty when the part has no
/// single default declaration to move.
inline std::string prefix_default_namespace(const std::string& xml) {
  constexpr std::string_view kDefault = " xmlns=\"";
  const std::size_t decl = xml.find(kDefault);
  if (decl == std::string::npos || xml.find(kDefault, decl + 1U) != std::string::npos) {
    return {};
  }
  const auto name_start = [](char c) { return (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || c == '_'; };
  const auto name_char = [&](char c) { return name_start(c) || (c >= '0' && c <= '9') || c == '.' || c == '-'; };
  const std::string prefix = xml.find("xmlns:x=") == std::string::npos ? "x" : "p";
  std::string out;
  for (std::size_t i = 0; i < xml.size(); ++i) {
    out.push_back(xml[i]);
    if (xml[i] != '<') {
      continue;
    }
    std::size_t name = i + 1U;
    if (name < xml.size() && xml[name] == '/') {
      out.push_back('/');
      ++name;
    }
    std::size_t end = name;
    if (end < xml.size() && name_start(xml[end])) {
      while (end < xml.size() && name_char(xml[end])) {
        ++end;
      }
    }
    if (end > name && end < xml.size() &&
        (xml[end] == ' ' || xml[end] == '/' || xml[end] == '>' || xml[end] == '\n' || xml[end] == '\r' ||
         xml[end] == '\t')) {
      out.append(prefix).push_back(':');
    }
    i = name - 1U;
  }
  const std::string declared = " xmlns:" + prefix + "=\"";
  const std::size_t at = out.find(kDefault);
  out.replace(at, kDefault.size(), declared);
  return out;
}

}  // namespace test
}  // namespace formulon

#endif  // FORMULON_TESTS_SUPPORT_PREFIXED_XML_H_
