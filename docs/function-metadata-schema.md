# Function metadata provider schema

Formulon's calculation engine deliberately ships **no** human-readable
function documentation. `getFunctionMetadata(name, profileId)` returns only the
data the engine actually owns — canonical name, arity bounds, and an
availability class — and leaves `signature` / `description` as
`null` (`None` in Python). Display-name tables beyond the engine's own function-name
translation are likewise empty.

That content is a UI concern, not a calculation concern. Rather than bake
several hundred localized strings into the WASM binary, the bindings expose
a **provider seam**: a host (an editor, an MCP server, a docs site) supplies
its own metadata document and merges it over the engine's structural result
at display time. This file is the canonical contract for that document.

## Scope

This metadata is **display-only**. It never affects how a formula is
parsed or evaluated.

- Formula **input parsing is fixed to English canonical function names.**
  A formula written with a localized function name (formula-language
  localization) is **not** interpreted by this seam — that is a separate
  engine-level concern and is out of scope here.
- The engine's own locale calls — `fm_localize_function_name` /
  `fm_canonicalize_function_name` (and the formula-text and locale-facts calls
  `fm_localize_formula`, `fm_canonicalize_formula`, `fm_get_locale_facts`) — are
  keyed by an Excel profile id (`{mac,win}-365-{ja_JP,en_US,de_DE,fr_FR,
  zh_CN,ko_KR,th_TH,es_ES,es_MX,pt_BR,ru_RU,zh_TW,it_IT,nl_NL}`) and are **not** driven by this provider. They carry
  Excel's own spelling of function names, separators and error names; this
  provider carries display text only.
- `ja-JP` function names are identical to the English canonical names
  (apart from three renames the engine handles itself), so a `ja-JP`
  `aliases` entry is normally the identity mapping and may be omitted.

## Document shape

```json
{
  "version": 1,
  "functions": {
    "XLOOKUP": {
      "signature": "XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])",
      "description": "Searches a range or an array, and returns an item corresponding to the first match it finds.",
      "aliases": { "fr-FR": "RECHERCHEX" },
      "localized": {
        "fr-FR": {
          "signature": "RECHERCHEX(valeur_cherchée, tableau_recherche, tableau_retour, [si_non_trouvé], [mode_correspondance], [mode_recherche])",
          "description": "Recherche dans une plage ou un tableau et renvoie l'élément correspondant à la première correspondance trouvée."
        }
      }
    }
  }
}
```

### Fields

| Field | Type | Meaning |
|-------|------|---------|
| `version` | integer | Schema version. Currently `1`. |
| `functions` | object | Map keyed by **canonical UPPERCASE** function name. |
| `functions[NAME].signature` | string? | Default (locale-agnostic) signature template. |
| `functions[NAME].description` | string? | Default (locale-agnostic) description. |
| `functions[NAME].aliases` | object? | Map of locale tag → localized display name. |
| `functions[NAME].localized` | object? | Map of locale tag → `{ signature?, description? }` overrides. |

- Keys of `functions` are **canonical, uppercase, English** function names
  (`XLOOKUP`, `SUM`, `VLOOKUP`), matching the engine's canonical name.
- Keys inside `aliases` and `localized` are BCP-47 locale tags
  (`fr-FR`, `de-DE`, ...). They are the **display locale** the host chose,
  independent of the profile id passed to the engine's locale calls.
  Metadata locale keys are hyphenated (`fr-FR`); the locale part of a profile
  id is underscored (`fr_FR`), and the two are unrelated identifiers.

## Merge semantics

A host resolves the displayed metadata for a function by calling the
engine, then merging a provider entry over it with the pure helper
`mergeFunctionMetadata` (the native Node package, and also the WASM
`@libraz/formulon` package for browser/worker hosts) or
`merge_function_metadata` (Python). Given `base` (the engine metadata: the `getFunctionMetadata(name, profileId)` result in JavaScript, or the `get_function_metadata(name, profile_id)` return value in Python), `entry`
(`functions[NAME]`, or absent), and a display `locale` tag, each field is
resolved by first-non-null precedence:

- **signature** — `entry.localized[locale].signature` → `entry.signature`
  → engine value (`null`).
- **description** — `entry.localized[locale].description` →
  `entry.description` → engine value (`null`).
- **display name** — `entry.aliases[locale]` → the canonical name.

When no provider entry exists for a function, the merge is the identity:
`base` is returned unchanged, so `signature` / `description` stay `null`
exactly as the engine reports them. This preserves the engine's behaviour
for hosts that inject nothing.

## Reference example

`docs/examples/function-metadata.example.json` is a small, schema-conformant
document (`XLOOKUP`, `SUM`, `VLOOKUP`) suitable as a starting point.
