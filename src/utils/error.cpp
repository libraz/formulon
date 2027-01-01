//
// Error texts and the `make_error` overloads.

#include "utils/error.h"

#include <memory>
#include <new>
#include <string>
#include <string_view>
#include <utility>

namespace formulon {

struct Error::Texts {
  std::string message;
  std::string context;
};

namespace {
// Built on first use, so an error read by a static initialiser finds it.
const std::string& no_text() noexcept {
  static const std::string text;
  return text;
}
}  // namespace

void Error::DropTexts::operator()(Texts* texts) const noexcept {
  delete texts;
}

Error::Error(FormulonErrorCode error_code, std::string message, std::string context) : code(error_code) {
  if (Texts* const own = texts(); own != nullptr) {
    own->message = std::move(message);
    own->context = std::move(context);
  }
}

Error::Error(const Error& other) : code(other.code) {
  if (other.texts_ != nullptr && texts() != nullptr) {
    *texts_ = *other.texts_;
  }
}

Error& Error::operator=(const Error& other) {
  return *this = Error(other);
}

const std::string& Error::message() const noexcept {
  return texts_ != nullptr ? texts_->message : no_text();
}

const std::string& Error::context() const noexcept {
  return texts_ != nullptr ? texts_->context : no_text();
}

Error::Texts* Error::texts() noexcept {
  if (texts_ == nullptr) {
    texts_.reset(new (std::nothrow) Texts());
  }
  return texts_.get();
}

void Error::set_message(std::string message) {
  if (Texts* const own = texts(); own != nullptr) {
    own->message = std::move(message);
  }
}

void Error::append_context(std::string_view text) {
  if (Texts* const own = texts(); own != nullptr) {
    own->context.append(text);
  }
}

Error make_error(FormulonErrorCode code, std::string message, std::string context) {
  return Error(code, std::move(message), std::move(context));
}

Error make_error(FormulonErrorCode code, std::string message) {
  return Error(code, std::move(message), std::string());
}

Error make_error(FormulonErrorCode code, const char* message) {
  return Error(code, message, std::string());
}

Error make_error(FormulonErrorCode code, const char* message, const char* context) {
  return Error(code, message, context);
}

Error make_error(FormulonErrorCode code, const char* message, std::string context) {
  return Error(code, message, std::move(context));
}

}  // namespace formulon
