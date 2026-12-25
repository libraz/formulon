// Free (non-method) bindings exposed on the module exports object:
// `evaluateFormula`, `getVersion`, `setLogMinLevel`,
// `setLogSink`, the loader-only `__setErrorClass`, and the workbook-free
// catalog, locale, collation and image-probe functions. All but
// `__setErrorClass` attach through `RegisterModuleFunctions`; `addon.cc::Init`
// attaches that one. Declared here without leaking the per-area TU layout.

#ifndef FORMULON_NODE_ADDON_PARTS_FREE_FUNCS_H_
#define FORMULON_NODE_ADDON_PARTS_FREE_FUNCS_H_

#include "node_addon/parts/addon_common.h"

namespace formulon_node {

/// `evaluateFormula(formula)`: convenience that mirrors the embind variant.
/// Evaluates `formula` read-only against a fresh single-sheet workbook,
/// anchored at `Sheet1!A1`, and returns the whole result as
/// `{ rows, cols, cells }` (a scalar is 1 x 1). Nothing is written and no
/// recalc runs, so an anchor-referencing formula such as `=A1` reads the
/// (blank) anchor rather than becoming a self-reference.
Napi::Value EvaluateFormula(const Napi::CallbackInfo& info);

/// Returns the engine version string (`fm_get_version`).
Napi::Value Version(const Napi::CallbackInfo& info);

/// `setLogMinLevel(level)`: sets the engine's minimum structured-log
/// severity. Process-wide, not per workbook handle. The default is
/// `FM_LOG_LEVEL_OFF` (4), under which the engine writes nothing.
Napi::Value SetLogMinLevel(const Napi::CallbackInfo& info);

/// `setLogSink(cb | null)`: routes structured-log records to `cb`, or
/// restores the (silent at the default threshold) stderr fallback.
/// Process-wide, not per workbook handle.
Napi::Value SetLogSink(const Napi::CallbackInfo& info);

/// `getFunctionMetadata(name, profileId)`: the catalog record of a built-in the profile's host offers, or `null`.
Napi::Value FunctionMetadata(const Napi::CallbackInfo& info);

/// `listFunctionNames(profileId)`: the canonical name of every built-in the profile's host offers.
Napi::Value FunctionNames(const Napi::CallbackInfo& info);

/// `listProfileIds()`: every profile id the engine accepts, in table order.
Napi::Value ListProfileIds(const Napi::CallbackInfo& info);

/// `localizeFunctionName(name, profileId)`.
Napi::Value LocalizeFunctionName(const Napi::CallbackInfo& info);

/// `canonicalizeFunctionName(name, profileId)`.
Napi::Value CanonicalizeFunctionName(const Napi::CallbackInfo& info);

/// `localizeDefinedName(name, profileId)`.
Napi::Value LocalizeDefinedName(const Napi::CallbackInfo& info);

/// `canonicalizeDefinedName(name, profileId)`.
Napi::Value CanonicalizeDefinedName(const Napi::CallbackInfo& info);

/// `localizeFormula(formula, profileId, options?)`.
Napi::Value LocalizeFormula(const Napi::CallbackInfo& info);

/// `canonicalizeFormula(formula, profileId, options?)`.
Napi::Value CanonicalizeFormula(const Napi::CallbackInfo& info);

/// `getLocaleFacts(profileId)`: separators, boolean names, date order,
/// currency placement and localized error names of a profile.
Napi::Value LocaleFacts(const Napi::CallbackInfo& info);

/// `compareText(a, b, strength, profileId)`: the profile's collation order.
Napi::Value CompareText(const Napi::CallbackInfo& info);

/// `convertCivilToSerial(civil, date1904)`: the Excel serial of a civil date and time.
Napi::Value ConvertCivilToSerial(const Napi::CallbackInfo& info);

/// `convertSerialToCivil(serial, date1904)`: the civil date and time of an Excel serial.
Napi::Value ConvertSerialToCivil(const Napi::CallbackInfo& info);

/// `getCollationClasses(values, strength, profileId)`: equal-under-collation
/// class ids of `values`.
Napi::Value CollationClasses(const Napi::CallbackInfo& info);

/// `getImageInfo(bytes)`: format and pixel size sniffed from an image header.
Napi::Value ProbeImage(const Napi::CallbackInfo& info);

/// `__setErrorClass(FormulonError)`: records the constructor every failure
/// is thrown as. The package loader calls it once, before any other call;
/// a later call replaces the class.
Napi::Value SetErrorClass(const Napi::CallbackInfo& info);

}  // namespace formulon_node

#endif  // FORMULON_NODE_ADDON_PARTS_FREE_FUNCS_H_
