# Oracle Environment

This file records the oldest Excel version any committed suite
in `tests/oracle/targets/win-365-ja_JP/golden/` was generated against. Reviewers
should watch this file on oracle-gen PRs to catch
version-driven divergences early.

- **Excel version**: `16.0.20527`
- **Excel locale**: `ja-JP`
- **date1904**: `False`
- **iterative**: `False`
- **generated_at**: `2026-10-25T22:45:18Z`

## Awaiting a Windows recapture

`aggregate_reference_arguments.golden.json` still records the earlier setups of
these cases, captured when their exponent values were written as text cells;
the case file now writes them as numbers:
`median_even_0`, `median_even_1`, `median_even_4`, `median_even_7`,
`median_even_8`, `median_even_9`, `median_even_10`, `median_even_11`,
`median_even_12`.

## Estimated from the Mac measurement

The Thai Analysis ToolPak functions (`ISTHAIDIGIT`, `ROUNDBAHTDOWN`,
`ROUNDBAHTUP`, `THAIDAYOFWEEK`, `THAIDIGIT`, `THAIMONTHOFYEAR`,
`THAINUMSOUND`, `THAINUMSTRING`, `THAISTRINGLENGTH`, `THAIYEAR`) have no
Windows capture: the engine returns `#VALUE!` after an error argument, as every
Mac locale does, and the `win-*` profiles follow that measurement.
