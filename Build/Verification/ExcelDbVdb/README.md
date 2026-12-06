# DB and VDB results from Windows Excel

`excel-db-vdb.xlsx` is an original workbook saved by Microsoft Excel for Windows
16.0.20625.20142 (x64, calculation version 191029) using `Range.Formula2`,
`Application.CalculateFullRebuild()` and `SaveAs(..., 51)`. It contains 50 DB
cases and 51 VDB cases. Column B holds the formulas and columns E–F hold the
typed operands used by reference cases.

- SHA-256 `fde7abe332d7d808c88a4371961145d12e2859b2749461ca792fe46a97635e8d`
- OfficeIMO base `2aa2eaaafd18c8c9e2e2fb00eb1716a5c3065cfa`
- [cases.tsv](cases.tsv) gives each case and its input formula.
- [expected-caches.json](expected-caches.json) records the exact worksheet,
  address, case ID, formula text, XML `c/@t` and raw `c/v` from the saved
  workbook. A null `xmlType` means Excel omitted `t` for a numeric cache.
  Error cells have `t="e"`. The recorded Excel error codes are
  `#DIV/0!` (2007), `#VALUE!` (2015), `#NUM!` (2036) and `#N/A` (2042).

Selected results from this build:

| Cell | Observation |
| --- | --- |
| DB!B13 | Month 7.9 yields 215.25, the same value as month 7 in B5. |
| DB!B14–B16 | An empty month slot and a blank month reference yield `#NUM!`. An empty-string month yields `#VALUE!`. |
| DB!B19–B20 | With life 5.5 and period 6, the default-month case yields `#NUM!` and the seven-month case yields 21.38354845379634. |
| DB!B38–B40 | The rates just below, at and just above the nominal 0.1235 midpoint yield 123000000, 124000000 and 124000000. |
| DB!B41–B43 | Life 1000 provides distinguishable late-period caches for a rounded rate of 0.001. |
| VDB!B9–B12 | Over periods 4–8, default switching and explicit `FALSE` both yield 291.40625. Explicit `TRUE` with factor 2 yields 216.2933349609375. An empty factor slot with `TRUE` yields 0. |
| VDB!B13–B15 | A window spanning the salvage cap yields 66.40625 with either switch setting. A subsequent window yields 0. |
| VDB!B49–B52 | The midpoint probes preserve full precision in the raw numeric caches, including `1235.0000000000002` at the nominal midpoint. |

The argument syntax and the VDB financial examples are documented by Microsoft.
[DB function](https://support.microsoft.com/en-us/excel/functions/db-function)
[VDB function](https://support.microsoft.com/en-us/excel/functions/vdb-function)

## Replay

Run from this directory in a Windows desktop session with Microsoft Excel
installed and PowerShell 7 or later. Choose an output directory without the two
evidence filenames.

```powershell
pwsh -NoProfile -STA -File ./New-ExcelDbVdbEvidence.ps1 -OutputDirectory ./replay
```

The script generates a fresh workbook in a dedicated Excel process, checks the
saved typed operands and formula caches directly in the XLSX, and reopens the
file read-only in Excel. It compares all 101 rows with the checked-in JSON and
reports any cache differences. Each save has its own file hash because Excel
writes package metadata such as timestamps. The checked-in SHA identifies the
original capture. Use `-Capture` to record results separately for another build.
