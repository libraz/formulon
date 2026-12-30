# Formulon convenience targets.
#
# Long-running commands (lint, test, full builds) should redirect output to a
# file and grep the file — never pipe directly into grep.

BUILD_DIR ?= build
GENERATOR ?=
CMAKE ?= cmake
CTEST ?= ctest
CLANG_FORMAT ?= clang-format
CLANG_TIDY ?= clang-tidy

# Node.js binary. Overridable so CI can dodge emsdk's bundled non-executable
# `node` shim (see release.yml's `make CMAKE=... NODE=...` pattern).
NODE ?= node
EMCC ?= emcc

# Python formatter/linter. Two config scopes, resolved by ruff's
# closest-config discovery:
#   packages/python  -> packages/python/pyproject.toml ([tool.ruff])
#   tools/, tests/   -> ruff.toml at the repo root
# uvx resolves a cached ruff (first run downloads it); override RUFF to
# point at a pinned install.
RUFF ?= uvx ruff

# Repo-tooling Python trees governed by the root ruff.toml. `tools`
# covers oracle/catalog/ci/codegen/dev/bench/dbcs; `tests` picks up
# the standalone .py drivers (tests/parity/run_parity.py,
# tests/codegen/*.py) -- ruff only visits Python files, so the C++ and
# .mjs trees underneath are ignored. Excludes for build*/venv/vendored
# dirs live in ruff.toml.
RUFF_TOOL_PATHS := tools tests

# JS/TS formatter/linter for the .mjs scripts and hand-written .d.ts fragments.
# Config lives in biome.json at the repo root; the major is pinned to match
# that config's schema. npx serves it from the npm cache after the first run.
BIOME ?= npx --yes @biomejs/biome@2

# Trees biome covers (biome.json's files.includes narrows these to the
# editable .mjs / .d.ts files and excludes the assembled and staged copies).
BIOME_PATHS := packages/npm packages/npm-native tests/wasm src/wasm

# Build parallelism for every `cmake --build` recipe, bounded so a local run
# leaves a shared host usable; CI passes `JOBS` explicitly for full width.
# Never empty: a bare `--parallel` under the Unix Makefiles generator is
# unbounded and exhausts a runner's memory. Never derived from the CPU count.
JOBS ?= 3

# Test parallelism, `make test CTEST_JOBS=N`; follows `JOBS` by default.
CTEST_JOBS ?= $(JOBS)

SRC_DIRS := src tests
CPP_GLOB := $(shell find $(SRC_DIRS) -type f \( -name '*.cpp' -o -name '*.h' \) 2>/dev/null)

.PHONY: all build release build-type test test-slow test-all format format-check lint checks pre-push clean \
        wasm wasm-threads wasm-debug wasm-capi test-wasm test-python size-check \
        notice dts npm-package npm-test npm-pack npm-check-dts npm-typecheck \
        node-native node-package node-test surface-parity \
        python-package python-test python-wheel docs-snippets \
        parity-test \
        oracle-setup oracle-setup-mac oracle-setup-wsl \
        oracle-gen oracle-gen-cf oracle-gen-chart oracle-gen-workbook oracle-promote \
        oracle-verify oracle-contribute oracle-contribute-list \
        ironcalc-import ironcalc-verify \
        fuzz fuzz-long bench coverage mutation \
        function-status behavior-status

all: build

build:
	$(CMAKE) -B $(BUILD_DIR) -DCMAKE_BUILD_TYPE=Debug
	$(CMAKE) --build $(BUILD_DIR) --parallel $(JOBS)

release:
	$(CMAKE) -B build-release -DCMAKE_BUILD_TYPE=Release
	$(CMAKE) --build build-release --parallel $(JOBS)

# A gate result is only a claim about the tree it ran in, and that tree's
# configuration can change without this file being touched: any
# `cmake -B $(BUILD_DIR)` carrying a different `-DCMAKE_BUILD_TYPE`
# rewrites the cache in place, so `build:` having once created the
# directory says nothing about how it is configured now. It matters
# because the suite is not the same size in every configuration --
# `assert`-backed death tests exist only where `NDEBUG` is unset, and
# their release-mode counterparts are different tests -- so a passing
# count from one configuration is not the count CI produces from
# another. Printing the type on every run is what makes the count
# comparable; inferring it is what makes a green report unverifiable.
build-type:
	@type=$$(sed -n 's/^CMAKE_BUILD_TYPE:STRING=//p' $(BUILD_DIR)/CMakeCache.txt 2>/dev/null); \
	if [ -z "$$type" ]; then \
	  echo "$(BUILD_DIR): build type unset (unconfigured, or configured without CMAKE_BUILD_TYPE)"; \
	else \
	  echo "$(BUILD_DIR): CMAKE_BUILD_TYPE=$$type"; \
	fi

test: build-type
	(cd $(BUILD_DIR) && $(CTEST) -LE "SLOW|BENCH|TSAN" -j $(CTEST_JOBS) --output-on-failure --timeout 30)

test-slow: build-type
	(cd $(BUILD_DIR) && $(CTEST) -LE "BENCH|TSAN" -j $(CTEST_JOBS) --output-on-failure --timeout 120)

test-all: build-type
	(cd $(BUILD_DIR) && $(CTEST) -j $(CTEST_JOBS) --output-on-failure --timeout 300)

# `format` is the single auto-fix entry point and must cover every tree
# with editable source. Current coverage:
#   src/ tests/            -> clang-format over *.cpp, *.h, *.cc and *.c
#                             (Google style, .clang-format)
#   packages/python        -> ruff format + ruff check --fix
#                             (config: packages/python/pyproject.toml)
#   packages/npm           -> biome check --write over the .mjs scripts/tests
#   packages/npm-native    -> biome check --write over .mjs + the hand-written
#                             dts-delta.d.ts
#   tests/wasm, src/wasm   -> biome check --write over run.mjs and the
#                             hand-written declaration fragments src/wasm/dts/
#                             (config: biome.json at the repo root)
#   tools/, tests/**/*.py  -> ruff format + ruff check --fix over the
#                             repo-tooling Python (oracle, catalog, ci,
#                             codegen, dev, bench, dbcs, parity runner)
#                             (config: ruff.toml at the repo root)
# `format`, `format-check` and `lint` all fan out over every language and run
# every step even after one fails, then report a per-language summary and exit
# non-zero if any step failed. Stopping at the first failure would let one
# clang-format violation hide Python or JS drift for as long as it took to fix
# the C++, which is the opposite of what a check target is for.
#
# The check half is split on the formatting / static-analysis axis:
#   format-check -> clang-format, ruff format --check, biome check
#   lint         -> clang-tidy, ruff check
# so each check has exactly one home and two targets never fail for the same
# reason. Biome is the one deliberate exception: `biome check` covers
# formatting, linting AND assist actions (import organization), and
# `biome lint` + `biome format` together drop the assists, so splitting it
# would quietly reduce what is enforced. It stays whole in `format-check`.
#
# `$$fail` / `$$summary` are shell variables of the single recipe shell; the
# `step` helper deliberately runs its command outside a subshell so those
# assignments survive.
FORMAT_STEP = fail=0; summary=''; \
	step() { \
	  label="$$1"; shift; \
	  printf '\n== %s ==\n' "$$label"; \
	  if "$$@"; then summary="$$summary  ok        $$label\n"; \
	  else fail=1; summary="$$summary  FAIL      $$label\n"; fi; \
	}
FORMAT_REPORT = printf '\n== %s summary ==\n%b' "$@" "$$summary"; exit $$fail

format:
	@$(FORMAT_STEP); \
	step 'clang-format ($(SRC_DIRS))' sh -c "find $(SRC_DIRS) -type f \( -name '*.cpp' -o -name '*.h' -o -name '*.cc' -o -name '*.c' \) -print0 | xargs -0 -r $(CLANG_FORMAT) -i"; \
	step 'ruff format (packages/python)' $(RUFF) format packages/python; \
	step 'ruff check --fix (packages/python)' $(RUFF) check --fix packages/python; \
	step 'ruff format ($(RUFF_TOOL_PATHS))' $(RUFF) format $(RUFF_TOOL_PATHS); \
	step 'ruff check --fix ($(RUFF_TOOL_PATHS))' $(RUFF) check --fix $(RUFF_TOOL_PATHS); \
	step 'biome check --write' $(BIOME) check --write $(BIOME_PATHS); \
	$(FORMAT_REPORT)

format-check:
	@$(FORMAT_STEP); \
	step 'clang-format ($(SRC_DIRS))' sh -c "find $(SRC_DIRS) -type f \( -name '*.cpp' -o -name '*.h' -o -name '*.cc' -o -name '*.c' \) -print0 | xargs -0 -r $(CLANG_FORMAT) --dry-run --Werror"; \
	step 'ruff format --check (packages/python)' $(RUFF) format --check packages/python; \
	step 'ruff format --check ($(RUFF_TOOL_PATHS))' $(RUFF) format --check $(RUFF_TOOL_PATHS); \
	step 'biome check' $(BIOME) check $(BIOME_PATHS); \
	$(FORMAT_REPORT)

# `lint` is static analysis only -- it never rewrites a file. Coverage:
#   src/                   -> clang-tidy (advisory, see below)
#   packages/python        -> ruff check (config: packages/python/pyproject.toml)
#   tools/, tests/**/*.py  -> ruff check (config: ruff.toml at the repo root)
# JS/TS static analysis rides along in `format-check`'s `biome check` for the
# assist-actions reason recorded above.
#
# clang-tidy is reported but NEVER fails this target. It carries a large
# pre-existing warnings backlog that no realistic change will clear, and the
# project's standing policy is that a tunable-threshold signal is not a
# pass/fail gate. A target that always fails is not a signal -- it teaches
# everyone to stop running it. The finding count goes in the summary so a
# backlog that doubles is visible rather than silent.
#
# That advisory status is a property of the target, deliberately, rather than
# something CI gets for free by not having a build directory. If it were the
# latter, the first CI job to cache `build/` and call `make lint` would turn
# the backlog into a hard gate and nobody would see it coming. As written,
# `make lint` is safe to gate on anywhere.
#
# The advisory step pipes through `tee` so a long clang-tidy run stays visible
# while it works. That loses the command's exit status to the pipe, which is
# only acceptable because this step's status is discarded by design -- do not
# copy the pattern into `step`, where the exit code is the whole point.
#
# clang-tidy runs in bounded batches (`xargs -n 25`) rather than one
# invocation over all ~560 files. Handed the whole set at once it crashes in
# the lexer part-way through, loses every diagnostic it had collected, and
# still prints "All checks passed!" -- so the step reported nothing at all
# while the same checks over 50 files report thousands of findings. Do not
# "simplify" this back to `find -exec ... {} +`.
#
# Batching recovers most but not all of it: clang-tidy 18 still segfaults
# parsing src/sheet.h's namespace on a minority of batches, and a batch that
# crashes contributes nothing. The count is therefore a floor, and the summary
# says so whenever a crash was seen rather than presenting a clean number that
# quietly omits part of the tree.
lint:
	@$(FORMAT_STEP); \
	advisory() { \
	  label="$$1"; shift; \
	  printf '\n== %s (advisory) ==\n' "$$label"; \
	  log=$$(mktemp); \
	  "$$@" 2>&1 | tee "$$log"; \
	  found=$$(grep -c 'warning:' "$$log" 2>/dev/null || true); \
	  crashed=$$(grep -c 'Stack dump' "$$log" 2>/dev/null || true); \
	  rm -f "$$log"; \
	  if [ "$$crashed" -gt 0 ]; then \
	    summary="$$summary  advisory  $$label ($$found findings, FLOOR ONLY: $$crashed batch(es) crashed and reported nothing)\n"; \
	  else \
	    summary="$$summary  advisory  $$label ($$found findings, not a gate)\n"; \
	  fi; \
	}; \
	if [ -f $(BUILD_DIR)/compile_commands.json ]; then \
	  advisory 'clang-tidy (src)' sh -c "find src -type f \( -name '*.cpp' -o -name '*.h' \) -print0 | xargs -0 -n 25 $(CLANG_TIDY) -p $(BUILD_DIR)"; \
	else \
	  printf '\n== clang-tidy (src) ==\n'; \
	  echo "skipped: $(BUILD_DIR)/compile_commands.json not found (run 'make build' first)"; \
	  summary="$$summary  skip      clang-tidy (src) (no $(BUILD_DIR)/compile_commands.json)\n"; \
	fi; \
	step 'ruff check (packages/python)' $(RUFF) check packages/python; \
	step 'ruff check ($(RUFF_TOOL_PATHS))' $(RUFF) check $(RUFF_TOOL_PATHS); \
	step 'package NOTICE sync' python3 tools/release/sync_notice.py --check; \
	$(FORMAT_REPORT)

# Source-only checkers: binding surface and README drift, the API ledger and
# CHANGELOG, codegen drift, source seams and test-registration rules, plus the
# unit tests of those checks. They need no build, so CI runs them in its first
# job; ctest runs them again with the suite.
CHECK_PY ?= uv run --no-project --with pyyaml python

checks:
	@$(FORMAT_STEP); \
	step 'assemble d.ts' python3 tools/codegen/assemble_dts.py; \
	step 'binding drift' $(CHECK_PY) tools/dev/check_binding_drift.py; \
	step 'binding drift unit tests' $(CHECK_PY) -m tools.dev.binding_drift_test; \
	step 'binding drift ledger rule tests' $(CHECK_PY) -m tools.dev.binding_drift.api_conventions_bindings_test; \
	step 'binding drift consistency rule tests' $(CHECK_PY) -m tools.dev.binding_drift.api_conventions_consistency_test; \
	step 'internal refs' $(CHECK_PY) tools/dev/check_internal_refs.py; \
	for seam in array-alloc xml-passthrough layers limit-origin elementary-math number-parse integer-parse reference-epoch; do \
	  step "source seam $$seam" $(CHECK_PY) tools/dev/check_source_seams.py $$seam; \
	done; \
	step 'source seam unit tests' $(CHECK_PY) -m unittest tools.dev.check_source_seams_test; \
	step 'test sources listed' $(CHECK_PY) tools/dev/check_test_sources_listed.py; \
	step 'gtest param names' $(CHECK_PY) tools/dev/check_gtest_param_names.py; \
	for c in 'tools/api/validate_names.py' 'tools/api/check_case_tables.py' 'tools/api/check_label_classes_test.py' \
	         'tools/api/gen_migration_table.py --check' 'tools/api/apply_renames.py --check' \
	         'tools/api/apply_renames.py --check-fields' 'tools/api/check_field_docs.py' \
	         'tools/api/gen_roundtrip_cases.py --check' 'tools/api/check_changelog_identifiers_test.py' \
	         'tools/api/check_upgrade_guide_abi_test.py' 'tools/api/check_abi_baseline_release_test.py' \
	         'tools/api/extract_names_test.py' \
	         'tools/catalog/gen_rich_value_iftab.py --check' 'tools/codegen/gen_status_codes.py --check' \
	         'tools/codegen/gen_facade_tables.py --check' 'tools/codegen/gen_error_display_names.py --check' \
	         'tools/codegen/gen_shape_default_names.py --check' '-m unittest tools.dev.struct_init_rewrite_test' \
	         '-m unittest tools.codegen.gen_facade_tables_adoption_test' \
	         '-m unittest tools.codegen.gen_facade_tables_owner_test'; do \
	  step "$$c" $(CHECK_PY) $$c; \
	done; \
	$(FORMAT_REPORT)

# Local gate before a push: formatting and the source-only checkers. Not a hook;
# clang-tidy (`make lint`) stays out because it is advisory and slow.
pre-push: format-check checks

# Regenerates packages/*/NOTICE from the root NOTICE; `make lint` checks for drift.
notice:
	python3 tools/release/sync_notice.py

# Removes every build tree, not a hand-maintained list of them: the set that
# accumulates in practice is open-ended (per-configuration, per-sanitizer and
# ad-hoc trees), and a fixed list silently leaves the rest on disk. The rule
# is `.gitignore`'s own -- `build/` and `build-*/` are declared build output
# there, so anything matching is disposable by the repo's own contract.
#
# Scoped to top-level directories so a source tree whose name merely starts
# with "build" is out of reach, and `-type d` skips symlinks rather than
# deleting through one. `$(BUILD_DIR)` is removed explicitly as well, since it
# is overridable and need not match the pattern.
clean:
	@removed=$$(find . -maxdepth 1 -type d \( -name build -o -name 'build-*' \) | wc -l | tr -d ' '); \
	if [ "$$removed" -gt 0 ]; then \
	  echo "removing $$removed build director$$([ "$$removed" = 1 ] && echo y || echo ies)"; \
	fi
	@find . -maxdepth 1 -type d \( -name build -o -name 'build-*' \) -exec rm -rf {} +
	@rm -rf $(BUILD_DIR) $(WASM_BUILD_DIR) $(WASM_THREADS_BUILD_DIR) $(WASM_DEBUG_BUILD_DIR) $(WASM_CAPI_BUILD_DIR)

# -- WASM build / smoke-test targets --------------------------------------
# `make wasm`        -> Release-mode single-threaded formulon.{js,wasm}
#                       under build-wasm/ (the npm package root), plus
#                       stack_probe.{js,wasm} (the shadow-stack guard;
#                       a second artifact, never staged into a package).
# `make wasm-threads`-> Release-mode pthread formulon_threads.{js,wasm}
#                       under build-wasm-threads/ (`@libraz/formulon/threads`),
#                       plus its own stack_probe.
# `make wasm-debug`  -> Debug-mode artifact (with assertions) under
#                       build-wasm-debug/.
# `make test-wasm`   -> Node-based smoke tests against both embind builds,
#                       then each build's shadow-stack guard.
#
# All three short-circuit cleanly when the host lacks emscripten so the
# native CI path stays green without an Emscripten install.
EM_CMAKE := emcmake cmake
WASM_BUILD_DIR ?= build-wasm
WASM_THREADS_BUILD_DIR ?= build-wasm-threads
WASM_DEBUG_BUILD_DIR ?= build-wasm-debug
WASM_CAPI_BUILD_DIR ?= build-wasm-capi

wasm:
	@if ! command -v emcmake >/dev/null 2>&1; then \
	  echo "wasm: emscripten toolchain not found in PATH"; \
	  echo "  Install: https://emscripten.org/docs/getting_started/downloads.html"; \
	  exit 1; \
	fi
	$(EM_CMAKE) -B $(WASM_BUILD_DIR) -DCMAKE_BUILD_TYPE=Release \
	  -DFM_BUILD_WASM=ON -DFM_BUILD_TESTING=OFF -DFM_BUILD_CLI=OFF
	$(CMAKE) --build $(WASM_BUILD_DIR) --parallel $(JOBS) \
	  --target formulon_wasm formulon_wasm_stack_probe
	@echo ""
	@echo "wasm artifacts:"
	@ls -la $(WASM_BUILD_DIR)/formulon.wasm $(WASM_BUILD_DIR)/formulon.js 2>/dev/null || \
	  echo "  (artifacts not found; check build log above)"

wasm-threads:
	@if ! command -v emcmake >/dev/null 2>&1; then \
	  echo "wasm-threads: emscripten toolchain not found in PATH"; \
	  exit 1; \
	fi
	$(EM_CMAKE) -B $(WASM_THREADS_BUILD_DIR) -DCMAKE_BUILD_TYPE=Release \
	  -DFM_BUILD_WASM=ON -DFM_WASM_THREADS=ON \
	  -DFM_BUILD_TESTING=OFF -DFM_BUILD_CLI=OFF
	$(CMAKE) --build $(WASM_THREADS_BUILD_DIR) --parallel $(JOBS) \
	  --target formulon_wasm formulon_wasm_stack_probe
	@echo ""
	@echo "wasm-threads artifacts:"
	@ls -la $(WASM_THREADS_BUILD_DIR)/formulon_threads.wasm $(WASM_THREADS_BUILD_DIR)/formulon_threads.js 2>/dev/null || \
	  echo "  (artifacts not found; check build log above)"

wasm-debug:
	@if ! command -v emcmake >/dev/null 2>&1; then \
	  echo "wasm-debug: emscripten toolchain not found in PATH"; \
	  exit 1; \
	fi
	$(EM_CMAKE) -B $(WASM_DEBUG_BUILD_DIR) -DCMAKE_BUILD_TYPE=Debug \
	  -DFM_BUILD_WASM=ON -DFM_BUILD_TESTING=OFF -DFM_BUILD_CLI=OFF
	$(CMAKE) --build $(WASM_DEBUG_BUILD_DIR) --parallel $(JOBS) --target formulon_wasm

# capi WASM: standalone reactor build consumed by wasmtime-py. No JS
# glue, no pthread, exports the curated fm_* list from
# tools/wasm/capi_exports.txt. Drives the PyPI distribution.
wasm-capi:
	@if ! command -v emcmake >/dev/null 2>&1; then \
	  echo "wasm-capi: emscripten toolchain not found in PATH"; \
	  exit 1; \
	fi
	$(EM_CMAKE) -B $(WASM_CAPI_BUILD_DIR) -DCMAKE_BUILD_TYPE=Release \
	  -DFM_BUILD_WASM=ON -DFM_WASM_VARIANT=capi \
	  -DFM_BUILD_TESTING=OFF -DFM_BUILD_CLI=OFF
	$(CMAKE) --build $(WASM_CAPI_BUILD_DIR) --parallel $(JOBS) \
	  --target formulon_wasm formulon_wasm_stack_probe
	@echo ""
	@echo "wasm-capi artifact:"
	@ls -la $(WASM_CAPI_BUILD_DIR)/formulon_capi.wasm 2>/dev/null || \
	  echo "  (artifact not found; check build log above)"

test-wasm:
	@for f in $(WASM_BUILD_DIR)/formulon.js $(WASM_BUILD_DIR)/stack_probe.js \
	          $(WASM_THREADS_BUILD_DIR)/formulon_threads.js $(WASM_THREADS_BUILD_DIR)/stack_probe.js; do \
	  if [ ! -f $$f ]; then \
	    echo "test-wasm: $$f missing; run 'make wasm wasm-threads' first"; \
	    exit 1; \
	  fi; \
	done
	@if ! command -v $(NODE) >/dev/null 2>&1; then \
	  echo "test-wasm: '$(NODE)' not found"; \
	  exit 1; \
	fi
	FORMULON_WASM_BUILD_DIR="$(WASM_BUILD_DIR)" $(NODE) tests/wasm/run.mjs
	FORMULON_WASM_BUILD_DIR="$(WASM_THREADS_BUILD_DIR)" FORMULON_WASM_THREADS=1 $(NODE) tests/wasm/run.mjs
	$(NODE) $(WASM_BUILD_DIR)/stack_probe.js
	$(NODE) $(WASM_THREADS_BUILD_DIR)/stack_probe.js
# The public C header must hold its layout asserts on wasm32 too.
	$(EMCC) -std=c11 -fsyntax-only -Isrc tests/c_api/formulon_c_header_compile.c

# -- Declaration files ----------------------------------------------------
# `make dts` -> assemble src/wasm/formulon.d.ts and packages/npm-native/index.d.ts
#               (both untracked) from the fragments under src/wasm/dts/.
dts:
	$(PYTHON) tools/codegen/assemble_dts.py

# -- npm packaging targets ------------------------------------------------
# `make npm-package` -> stage both embind builds, the entry shims and the
#                       assembled .d.ts into packages/npm/dist/.
# `make npm-test`    -> run node:test smoke tests against the staged
#                       package (catches staging mistakes that running
#                       against build-wasm/ would mask).
# `make npm-pack`    -> produce a publishable .tgz under build-wasm/.
#
# None of these run automatically as part of `make build` / `make test`.
# Publishing is a manual, out-of-band step.
NPM_PKG_DIR := packages/npm

# The two embind builds run one after the other even under `make -j`: each
# is a full parallel compile, and two at once oversubscribe the host.
npm-package: dts
	@if ! command -v $(NODE) >/dev/null 2>&1; then \
	  echo "npm-package: '$(NODE)' not found"; \
	  exit 1; \
	fi
	$(MAKE) wasm
	$(MAKE) wasm-threads
	$(NODE) $(NPM_PKG_DIR)/scripts/stage.mjs \
	  --build-dir $(WASM_BUILD_DIR) \
	  --threads-build-dir $(WASM_THREADS_BUILD_DIR) \
	  --out-dir $(NPM_PKG_DIR)/dist

# `make npm-check-dts` -> fail if the staged dist/formulon.d.ts has
#                         drifted from the assembled src/wasm/formulon.d.ts.
# Needs no WASM build, so it is cheap to run in CI and locally.
npm-check-dts: dts
	@if ! command -v $(NODE) >/dev/null 2>&1; then \
	  echo "npm-check-dts: '$(NODE)' not found"; \
	  exit 1; \
	fi
	$(NODE) $(NPM_PKG_DIR)/scripts/check-dts.mjs

# The d.ts check runs inside the recipe, after npm-package has staged dist/: as a
# prerequisite it could run before staging under -j.
npm-test: npm-package
	@if ! command -v $(NODE) >/dev/null 2>&1; then \
	  echo "npm-test: '$(NODE)' not found"; \
	  exit 1; \
	fi
	$(NODE) $(NPM_PKG_DIR)/scripts/check-dts.mjs
	(cd $(NPM_PKG_DIR) && $(NODE) --test 'test/*.test.mjs')
	(cd $(NPM_PKG_DIR) && FORMULON_NPM_ENTRY=./threads $(NODE) --test 'test/*.test.mjs')

# `make npm-typecheck` -> type-check the README examples and the d.ts type tests
#                         against the staged package with the pinned TypeScript in
#                         tools/typecheck/. TYPECHECK_ARGS passes --types-only or --docs <dir>.
npm-typecheck: npm-package
	cd tools/typecheck && yarn install --immutable
	$(NODE) tools/typecheck/typecheck.mjs $(TYPECHECK_ARGS)

npm-pack: npm-package
	@if ! command -v npm >/dev/null 2>&1; then \
	  echo "npm-pack: npm not found in PATH"; \
	  exit 1; \
	fi
	(cd $(NPM_PKG_DIR) && npm pack --pack-destination ../../$(WASM_BUILD_DIR)/)
	@echo ""
	@echo "npm tarball:"
	@ls -la $(WASM_BUILD_DIR)/libraz-formulon-*.tgz 2>/dev/null | tail -1 || \
	  echo "  (tarball not found; check log above)"

# -- Python packaging targets --------------------------------------------
# `make python-package` -> stage build-wasm-capi/formulon_capi.wasm into
#                          packages/python/formulon/_wasm/.
# `make python-test`    -> run the unittest smoke suite against the
#                          staged source tree (catches stage / packaging
#                          errors).
# `make python-wheel`   -> produce build-py/dist/formulon-*-py3-none-any.whl.
#
# The Python distribution is pure-Python with a bundled WebAssembly
# module. The WASM is built by `make wasm-capi` (Emscripten toolchain
# required); the wheel itself is py3-none-any and works on every OS
# and arch wasmtime supports.
PY_PKG_DIR := packages/python
PY_BUILD_DIR ?= build-py
PYTHON ?= $(shell python3 -c 'import sys; print(sys.executable)')
# The package tests run on packages/python/.venv (`uv sync --group test`) when it exists;
# an explicit PYTHON= still selects the interpreter.
PY_TEST_PYTHON ?= $(if $(filter command line environment,$(origin PYTHON)),$(PYTHON),$(or $(wildcard $(abspath $(PY_PKG_DIR))/.venv/bin/python),$(PYTHON)))

python-package: wasm-capi
	@if ! command -v $(PYTHON) >/dev/null 2>&1; then \
	  echo "python-package: python3 not found in PATH"; \
	  exit 1; \
	fi
	$(PYTHON) $(PY_PKG_DIR)/scripts/stage.py \
	  --build-dir $(WASM_CAPI_BUILD_DIR)

python-test: python-package dts
	@if ! $(PY_TEST_PYTHON) -c "import wasmtime, yaml" >/dev/null 2>&1; then \
	  echo "python-test: $(PY_TEST_PYTHON) lacks the test dependencies (wasmtime, PyYAML); install with:"; \
	  echo "  (cd $(PY_PKG_DIR) && uv sync --group test)"; \
	  exit 1; \
	fi
	@(cd $(PY_PKG_DIR) && $(PY_TEST_PYTHON) -m unittest discover -v tests)
	$(NODE) $(WASM_CAPI_BUILD_DIR)/stack_probe.js
	@# The oracle's print round-trip fixtures are authored through this
	@# binding, so they belong to whatever interpreter can import it. The
	@# CTest copy runs on the oracle venv, which installs the capture
	@# dependencies rather than the wheel, and skips the authoring half.
	@PYTHONPATH=$(PY_PKG_DIR) $(PY_TEST_PYTHON) -m unittest tools.oracle.print_roundtrip_test

python-wheel: python-package
	@if ! $(PYTHON) -m pip --version >/dev/null 2>&1; then \
	  echo "python-wheel: pip not available for python3"; \
	  exit 1; \
	fi
	@if ! $(PYTHON) -c "import setuptools" >/dev/null 2>&1; then \
	  echo "python-wheel: Python package 'setuptools' not installed"; \
	  exit 1; \
	fi
	@if ! $(PYTHON) -c "import wheel" >/dev/null 2>&1; then \
	  echo "python-wheel: Python package 'wheel' not installed"; \
	  exit 1; \
	fi
	mkdir -p $(PY_BUILD_DIR)/dist
	(cd $(PY_PKG_DIR) && $(PYTHON) setup.py bdist_wheel \
	    --dist-dir ../../$(PY_BUILD_DIR)/dist/)
	@echo ""
	@echo "python wheel:"
	@ls -la $(PY_BUILD_DIR)/dist/formulon-*.whl 2>/dev/null | tail -1 || \
	  echo "  (wheel not found; check log above)"

# -- Node native (N-API) packaging targets ----------------------------
# `make node-native`  -> build formulon.node via FM_BUILD_NODE_ADDON=ON.
# `make node-package` -> stage build/bin/formulon.node + JS shim into
#                        packages/npm-native/dist/.
# `make node-test`    -> node:test smoke against the staged package.
NODE_NATIVE_PKG_DIR := packages/npm-native
NODE_NATIVE_BUILD_DIR ?= build

node-native:
	$(CMAKE) -B $(NODE_NATIVE_BUILD_DIR) -DCMAKE_BUILD_TYPE=Release -DFM_BUILD_NODE_ADDON=ON
	$(CMAKE) --build $(NODE_NATIVE_BUILD_DIR) --target formulon_node --parallel $(JOBS)

node-package: node-native dts
	@if ! command -v $(NODE) >/dev/null 2>&1; then \
	  echo "node-package: '$(NODE)' not found"; exit 1; \
	fi
	$(NODE) $(NODE_NATIVE_PKG_DIR)/scripts/stage.mjs \
	  --build-dir $(NODE_NATIVE_BUILD_DIR) \
	  --out-dir $(NODE_NATIVE_PKG_DIR)/dist
	$(PYTHON) tools/dev/check_binding_drift.py staged-dist

node-test: node-package
	(cd $(NODE_NATIVE_PKG_DIR) && $(NODE) --test 'test/*.test.mjs')

# `make surface-parity` -> the checks that load both the WASM and the native package,
#   kept out of npm-test and node-test so each of those needs only its own package.
surface-parity: npm-package node-package
	$(NODE) --test 'packages/npm/test/cross/*.test.mjs'

# -- Documentation snippets -----------------------------------------------
# `make docs-snippets FORMULON_DOCS_DIR=../formulon-homepage/src` -> run the
#   `run` / `run:node-server` / `no-run` fences of every .md under the directory
#   (plus the READMEs) against the staged npm, native and Python packages.
FORMULON_DOCS_DIR ?=

docs-snippets: npm-package node-package python-package
	@if [ -z "$(FORMULON_DOCS_DIR)" ]; then \
	  echo "docs-snippets: set FORMULON_DOCS_DIR to a directory of .md files"; exit 1; \
	fi
	@rc=0; \
	(cd $(NPM_PKG_DIR) && FORMULON_DOCS_DIR="$(abspath $(FORMULON_DOCS_DIR))" $(NODE) --test test/readme_snippets.test.mjs) || rc=1; \
	(cd $(NODE_NATIVE_PKG_DIR) && FORMULON_DOCS_DIR="$(abspath $(FORMULON_DOCS_DIR))" $(NODE) --test test/readme_snippets.test.mjs) || rc=1; \
	(cd $(PY_PKG_DIR) && FORMULON_DOCS_DIR="$(abspath $(FORMULON_DOCS_DIR))" $(PY_TEST_PYTHON) -m unittest tests.test_readme_snippets) || rc=1; \
	exit $$rc

# -- Cross-channel parity gate ------------------------------------------------
# `make parity-test` -> evaluate fixtures.json on every available channel
#                       (CLI / npm / Python wheel) and assert all channels
#                       agree at %.15g-canonicalized IEEE-754 bit
#                       granularity. Fewer than two active channels exits
#                       with CTest's conventional skip code (77); otherwise
#                       any disagreement, failed channel, or unmet fixture
#                       expectation fails (exit 1).
#
# Intentionally has no make-level dependency on `npm-package`, `python-package`,
# or the native build: the runner itself decides which channels to exercise
# based on what is on disk. Driving the prerequisite builds is a CI-side
# concern.
parity-test:
	@command -v python3 >/dev/null 2>&1 || { \
	  echo "parity-test: python3 not found"; exit 1; }
	python3 tests/parity/run_parity.py

# Alias kept for backward compatibility with `make test-python`.
test-python: python-test

# Standalone .wasm size report. Reads both npm artifacts (`make wasm`,
# `make wasm-threads`) and gates each against the size ceiling; a consumer
# loads one or the other, so each carries the budget on its own. See
# tools/bench/wasm_size_report.sh and CLAUDE.md "WASM Size Policy".
size-check:
	@sh tools/bench/wasm_size_report.sh $(WASM_BUILD_DIR)/formulon.wasm
	@sh tools/bench/wasm_size_report.sh $(WASM_THREADS_BUILD_DIR)/formulon_threads.wasm

# -- Oracle targets --------------------------------------------------------
# Drive Mac Excel 365 to generate golden JSON (oracle-gen), and verify
# Formulon's output against committed goldens (oracle-verify). The
# generator is macOS-only; the verifier runs on any platform that can
# build the test binary because it only reads committed JSON.
#
# Python tooling is managed by rye (https://rye.astral.sh/):
#   tools/oracle/pyproject.toml      project + deps
#   tools/oracle/requirements.lock   pinned versions (committed)
#   tools/oracle/.venv/              local venv (gitignored)
#
# See tools/oracle/README.md.
ORACLE_DIR := tools/oracle
ORACLE_VENV := $(ORACLE_DIR)/.venv
ORACLE_PY := $(ORACLE_VENV)/bin/python
ORACLE_GEN := $(ORACLE_PY) tools/oracle/oracle_gen.py

# All `oracle-gen*` targets below run an M365 sentinel at startup and
# abort with a clear error on Office 2019 / pre-M365 Excel. The check is
# implemented by OracleDriver.assert_m365_or_abort (formula + workbook
# tracks) and a parallel open-coded probe in cf_oracle_gen (CF track).

# Shared venv guard for the oracle-gen* targets. Each target prefixes
# this with `@$(call require_oracle_venv,<target-name>)` so the error
# message names the actual target the user invoked.
define require_oracle_venv
if [ ! -x "$(ORACLE_PY)" ]; then \
  echo "$(1): run 'make oracle-setup' first"; exit 1; \
fi
endef

oracle-setup:
	@uname_s=$$(uname -s); \
	if [ "$$uname_s" = "Darwin" ]; then \
	  $(MAKE) oracle-setup-mac; \
	elif [ "$$uname_s" = "Linux" ] && grep -qi microsoft /proc/version 2>/dev/null; then \
	  $(MAKE) oracle-setup-wsl; \
	else \
	  echo "oracle-setup: unsupported host $$uname_s"; \
	  echo "  supported: macOS (Darwin) for primary, WSL2 (Linux+Microsoft) for windows variant"; \
	  exit 1; \
	fi

oracle-setup-mac:
	@if ! command -v rye >/dev/null 2>&1; then \
	  echo "oracle-setup-mac: rye not found in PATH."; \
	  echo "  Install from https://rye.astral.sh/ (curl -sSf https://rye.astral.sh/get | bash)"; \
	  echo "  or: brew install rye"; \
	  exit 1; \
	fi
	@(cd $(ORACLE_DIR) && rye sync)
	@echo "oracle-setup-mac: venv ready at $(ORACLE_VENV)"
	@echo "Grant Automation permission: System Settings -> Privacy & Security"
	@echo "    -> Automation -> (your terminal) -> Microsoft Excel"
	@$(ORACLE_VENV)/bin/python tools/oracle/cli.py setup --target mac-365-ja_JP || true

oracle-setup-wsl:
	@if ! command -v rye >/dev/null 2>&1; then \
	  echo "oracle-setup-wsl: rye not found. Install: curl -sSf https://rye.astral.sh/get | bash"; \
	  exit 1; \
	fi
	@(cd $(ORACLE_DIR) && rye sync)
	@echo "oracle-setup-wsl: venv ready at $(ORACLE_VENV)"
	@echo ""
	@echo "Next steps for the Windows side (run in PowerShell, one-time):"
	@echo "  winget install Python.Python.3.12"
	@echo "  py -m pip install xlwings pywin32 pyyaml"
	@echo ""
	@echo "Then point the bridge at the Windows-side python.exe (preferred):"
	@echo "  export FORMULON_WIN_PYTHON=\"/mnt/c/Users/<you>/AppData/Local/Programs/Python/Python312/python.exe\""
	@echo "  # the cli.py setup step below auto-discovers candidates and prints"
	@echo "  # the exact export line; copy that into your shell rc."
	@echo "  # (Editing tools/oracle/targets.yaml is only for private forks — the"
	@echo "  # env var keeps per-machine paths out of committed files.)"
	@$(ORACLE_VENV)/bin/python tools/oracle/cli.py setup --target win-365-ja_JP || true

oracle-gen:
	@$(call require_oracle_venv,oracle-gen)
	@$(ORACLE_GEN) $(if $(SUITE),--suite $(SUITE),) $(if $(TARGET),--target $(TARGET),) $(if $(INCREMENTAL),--incremental,)

# CF (conditional-formatting) track. macOS-only; see cf_oracle_gen.py for
# the supported rule subset.
oracle-gen-cf:
	@$(call require_oracle_venv,oracle-gen-cf)
	@$(ORACLE_PY) tools/oracle/cf_oracle_gen.py $(if $(SUITE),--suite $(SUITE),)

# Chart track (caches, reference following, creation, edits). macOS-only;
# needs the chart_model_dump binary, which reads every chart model.
oracle-gen-chart:
	@$(call require_oracle_venv,oracle-gen-chart)
	@cmake --build $(BUILD_DIR) --target chart_model_dump
	@$(ORACLE_PY) tools/oracle/chart_oracle_gen.py capture $(if $(SUITE),--suite $(SUITE),) \
	  --dump $(BUILD_DIR)/tests/oracle/chart_model_dump

# Workbook track (pivot tables + print areas). Target is auto-detected
# from the host OS; pass TARGET=<name> to override, GOLDEN_DIR=<path> to
# choose where the capture lands.
#
# A target whose manifest status is still `wanted` has no established
# provenance, so its capture stages outside the repository and is landed
# by `make oracle-promote` after review -- the generator prints the path.
oracle-gen-workbook:
	@$(call require_oracle_venv,oracle-gen-workbook)
	@$(ORACLE_PY) tools/oracle/cli.py workbook \
	  $(if $(TARGET),--target $(TARGET),) $(if $(SUITE),--suite $(SUITE),) \
	  $(if $(GOLDEN_DIR),--golden-dir $(GOLDEN_DIR),)

# Lands a staged capture in the repository: verifies the staged
# PROVENANCE.candidate.json against the goldens beside it, copies them in,
# writes the directory's PROVENANCE.json, and flips the manifest status
# from `wanted` to `scaffolded`.
#
#   make oracle-promote                          # workbook track, its primary
#   make oracle-promote TRACK=workbook TARGET=win-365-ja_JP
#   make oracle-promote DRY_RUN=1                # check only, write nothing
oracle-promote:
	@$(call require_oracle_venv,oracle-promote)
	@$(ORACLE_PY) tools/oracle/promote_capture.py \
	  $(if $(TRACK),--track $(TRACK),) $(if $(TARGET),--target $(TARGET),) \
	  $(if $(FROM),--from $(FROM),) $(if $(DRY_RUN),--dry-run,)

# oracle-verify shells to `ctest -L oracle`, which already selects the
# workbook oracle binary: formulon_workbook_oracle_tests carries the
# "oracle" CTest label, so the workbook track is verified alongside the
# formula and CF tracks with no extra selector.
oracle-verify:
	@if [ ! -f $(BUILD_DIR)/CMakeCache.txt ]; then \
	  echo "oracle-verify: run 'make build' first"; exit 1; \
	fi
	@$(CMAKE) --build $(BUILD_DIR) --target formulon_oracle_tests --parallel $(JOBS)
	@$(CMAKE) --build $(BUILD_DIR) --target formulon_workbook_oracle_tests --parallel $(JOBS)
	@# gtest_discover_tests caches the parameter list keyed by binary
	@# timestamp, but our goldens aren't a build input. Force
	@# rediscovery so newly regenerated golden_wb/*.golden.json files land
	@# in the ctest test list on the next run.
	@rm -f $(BUILD_DIR)/tests/oracle/formulon_workbook_oracle_tests*_tests.cmake
	@(cd $(BUILD_DIR) && $(CTEST) -L oracle --output-on-failure --timeout 60)

# One-command contributor onramp. Runs oracle-setup when the venv is
# missing, then dispatches to cli.py contribute, which probes Excel for
# version + locale, picks (or maps) the target, skips generation if the
# committed golden already covers the contributor's Excel build, and
# otherwise runs preflight + oracle_gen + push instructions.
#
# Override the auto-detected target with TARGET=<name> when needed.
oracle-contribute:
	@if [ ! -x "$(ORACLE_PY)" ]; then \
	  echo "oracle-contribute: venv missing -- bootstrapping via oracle-setup..."; \
	  $(MAKE) oracle-setup; \
	fi
	@$(ORACLE_PY) tools/oracle/cli.py contribute $(if $(TARGET),--target $(TARGET),)

# Lists every contribution target known to `tools/oracle/targets.yaml`
# along with the current host's runnable subset.
oracle-contribute-list:
	@if [ ! -x "$(ORACLE_PY)" ]; then \
	  echo "oracle-contribute-list: venv missing -- bootstrapping via oracle-setup..."; \
	  $(MAKE) oracle-setup; \
	fi
	@$(ORACLE_PY) tools/oracle/cli.py list

# -- IronCalc secondary oracle --------------------------------------------
# Imports xlsx fixtures vendored from IronCalc (dual MIT / Apache-2.0)
# into Formulon's golden JSON schema, then runs the secondary verifier
# registered under the `ironcalc` CTest label.
ironcalc-import:
	@if [ ! -x "$(ORACLE_PY)" ]; then \
	  echo "ironcalc-import: run 'make oracle-setup' first (or 'cd tools/oracle && rye sync')"; \
	  exit 1; \
	fi
	@$(ORACLE_PY) tools/oracle/ironcalc_import.py

ironcalc-verify:
	@if [ ! -f $(BUILD_DIR)/CMakeCache.txt ]; then \
	  echo "ironcalc-verify: run 'make build' first"; exit 1; \
	fi
	@$(CMAKE) --build $(BUILD_DIR) --target formulon_ironcalc_oracle_tests --parallel $(JOBS)
	@# Force ctest to rediscover parameter list; the goldens aren't a
	@# build input so the cache would otherwise stick.
	@rm -f $(BUILD_DIR)/tests/oracle/formulon_ironcalc_oracle_tests*_tests.cmake
	@(cd $(BUILD_DIR) && $(CTEST) -L ironcalc --output-on-failure --timeout 60)

# libFuzzer harnesses. They need a Clang that ships libFuzzer and a
# sanitizer build of the core, so they get their own build directory rather
# than contaminating $(BUILD_DIR): the instrumented core is a separate object
# library, and reusing one tree would force a full rebuild on every switch.
#
# Apple's bundled clang does not ship `libclang_rt.fuzzer_osx.a`, so
# FUZZ_CC / FUZZ_CXX default to a Homebrew LLVM if one is present and
# otherwise fall back to the default compiler. Point them at any Clang with
# libFuzzer to override.
#
# ASan is off by default because LLVM 18's ASan runtime deadlocks in its own
# shadow-memory init against recent macOS dyld, before reaching main. Set
# FUZZ_SANITIZERS=fuzzer,address,undefined on a host where it works.
FUZZ_BUILD_DIR ?= build-fuzz
FUZZ_LLVM_PREFIX ?= $(shell test -x /opt/homebrew/opt/llvm@18/bin/clang && echo /opt/homebrew/opt/llvm@18)
FUZZ_CC ?= $(if $(FUZZ_LLVM_PREFIX),$(FUZZ_LLVM_PREFIX)/bin/clang,clang)
FUZZ_CXX ?= $(if $(FUZZ_LLVM_PREFIX),$(FUZZ_LLVM_PREFIX)/bin/clang++,clang++)
FUZZ_SANITIZERS ?= fuzzer,undefined
# Per-harness wall clock for `make fuzz-long`; the smoke entries registered
# in ctest are iteration-bounded instead and take seconds.
FUZZ_TIME ?= 300

fuzz:
	$(CMAKE) -B $(FUZZ_BUILD_DIR) -DCMAKE_BUILD_TYPE=Debug -DFM_BUILD_FUZZ=ON \
	  -DFM_FUZZ_SANITIZERS="$(FUZZ_SANITIZERS)" \
	  -DCMAKE_C_COMPILER="$(FUZZ_CC)" -DCMAKE_CXX_COMPILER="$(FUZZ_CXX)"
	$(CMAKE) --build $(FUZZ_BUILD_DIR) --parallel $(JOBS)
	@(cd $(FUZZ_BUILD_DIR) && $(CTEST) -R Fuzz --output-on-failure --timeout 300)

# The same harnesses under a wall-clock budget instead of an iteration cap.
# A crash leaves its reproducer in the working directory as `crash-<sha1>`.
#
# The two package readers are given the same seed corpora their ctest entries
# use. Without them a session spends its whole budget being rejected at the
# ZIP header, because neither format's container is reachable from random
# bytes; the harness would run and prove nothing.
fuzz-long: fuzz
	@for harness in parser_fuzz eval_fuzz xlsx_fuzz xlsb_fuzz print_settings_fuzz; do \
	  corpus=""; \
	  case $$harness in \
	    xlsx_fuzz) corpus="$(FUZZ_BUILD_DIR)/tests/fuzz/corpus_xlsx_seed";; \
	    xlsb_fuzz) corpus="$(FUZZ_BUILD_DIR)/tests/fuzz/corpus_xlsb_seed";; \
	  esac; \
	  echo "== $$harness (max $(FUZZ_TIME)s) =="; \
	  $(FUZZ_BUILD_DIR)/bin/$$harness -max_total_time=$(FUZZ_TIME) -timeout=10 $$corpus || exit 1; \
	done

# Microbenchmark regression check. Excluded from the fast suite because its
# threshold is tunable, so it is run on demand rather than gated.
bench:
	$(CMAKE) -B $(BUILD_DIR) -DCMAKE_BUILD_TYPE=Release
	$(CMAKE) --build $(BUILD_DIR) --parallel $(JOBS)
	@(cd $(BUILD_DIR) && $(CTEST) -L BENCH --output-on-failure --timeout 600)

# Local coverage diagnostic. Builds with the gcov-instrumented preset,
# runs fast tests, and prints a per-area report plus the list of files
# the fast suite never touches. Targets in the report (util/value/eval
# 95% / functions 98% / io 90%) are aspirational; this is *not* a CI
# gate. Set FORMULON_COV_STRICT=1 for ad-hoc local enforcement.
# Driver: tools/dev/run_coverage.sh.
coverage:
	bash tools/dev/run_coverage.sh

# Mutation testing report. mull-runner-cxx mutates the C++ source under
# the configured filter, runs the test binary against each mutant, and
# reports the kill rate. Local diagnostic only. CI does NOT gate on
# mutation score; thresholds drift with refactors.
# Set FORMULON_MUT_STRICT=1 for ad-hoc local enforcement (~70% target).
# Driver: tools/dev/run_mutation.sh.
mutation:
	bash tools/dev/run_mutation.sh

# Function implementation coverage report. Scans src/eval/ for registered
# and lazy-dispatched function names and diffs them against the canonical
# catalog at tools/catalog/functions.txt. No build step required.
function-status:
	@python3 tools/catalog/status.py

# Behaviour-vocabulary report. Parallels function-status but operates on
# function sub-behaviours (TEXT format codes, DATEVALUE era strings, CP932
# CHAR / CODE ranges, SEARCH / FIND wildcards). See
# tools/catalog/behaviors.yaml.
behavior-status:
	@python3 tools/catalog/behaviors.py --report
