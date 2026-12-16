//
// Hand-written TypeScript declarations for the Formulon WASM bindings.
//
// The entry point is `createFormulon`, the default and a named export of
// `@libraz/formulon` (single-threaded) and `@libraz/formulon/threads`
// (pthread); both share this surface. It resolves to the frozen `Formulon`
// object declared below.
//
// Mirror of the WASM module's registered bindings and of the pure-JS members
// and handle classes the npm package adds.
// Keep this file in sync when adding or removing bindings.

/// <reference lib="esnext.disposable" />
