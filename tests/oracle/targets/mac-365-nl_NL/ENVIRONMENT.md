# Oracle Environment

This corpus contains 123 suites captured by the maintainers from Mac Excel 365 with the calculation locale set to nl-NL.

- **Excel version**: `16.113.3`, `16.113.4`
- **Excel locale**: `nl-NL` (`AppleLanguages` = `nl-NL`, `AppleLocale` = `nl_NL`)
- **Capture timestamps (UTC)**: `2026-10-09T23:01:36Z` through `2026-10-10T06:25:54Z`
- `text_format` recaptured with Excel 16.118.1 (CFBundleVersion 16.118.26121929) at 2026-12-29T13:46:41Z.
- **date1904 / iterative**: recorded separately in each golden

`formulon_oracle_nl_nl_tests` evaluates these goldens with the explicit `mac-365-nl_NL` profile. It is registered in CTest with the `oracle` label, independently of the optional variant binary. The ja-JP primary oracle and the `win-365-en_US` runtime default remain unchanged.

The target retains `status: scaffolded` in `tools/oracle/targets.yaml`. These maintainer captures use the dedicated oracle gate rather than the contributor provenance opt-in path. Shared skips come from `tests/divergence.yaml`; target-specific overrides belong in this directory's `divergence.yaml`.
