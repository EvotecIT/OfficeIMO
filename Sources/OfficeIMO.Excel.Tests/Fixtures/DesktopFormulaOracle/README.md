# Desktop Excel formula oracle

These two workbooks contain original synthetic inputs. Microsoft Excel for
Microsoft 365 (x64, version 16.0, build 20625, executable version
16.0.20625.20142) entered each case using `Range.Formula2`, ran
`CalculateFullRebuild`, and saved the workbooks as XLSX. The files are the
unmodified Excel output. The workbook-level personal-information removal
option was on at save time.

Run `New-ExcelFormulaOracle.ps1 -OutputDirectory <fresh-directory>` in
Windows PowerShell with desktop Excel installed. The script creates an owned
Excel instance, disables macro execution for automation, and uses no input
documents. The 1900 workbook holds nine categories. The 1904 workbook repeats
the date cases, including dates on both sides of the epoch and serial 60.

The comparison uses Excel's stored result values and cell types, including
every cell in each saved spill range. It clears formula and spill caches in
OfficeIMO before calling the public `Calculate()` API. Numeric values use a
relative tolerance of 1e-10 with a floor of 1e-10. Text, Boolean values and
serialized error tokens are compared exactly. Rich errors also require value metadata. The blocked spill uses the error
token Excel stores in XLSX, which can differ from its on-screen text.

`expected-gaps.tsv` records observations by workbook, sheet and formula
anchor. An unsupported case is one OfficeIMO's formula inspection declines
to evaluate. A mismatch is a case it reports as supported where the saved
result differs. New and changed discrepancies fail the test, as do gaps that
now match and should be removed.

| Date system | Formula cases | Matching | Mismatching | Unsupported |
| --- | ---: | ---: | ---: | ---: |
| 1900 | 243 | 240 | 2 | 1 |
| 1904 | 25 | 25 | 0 | 0 |

Operator-only formulas count in the case totals.

Regeneration requires Excel. Running the comparison against the committed
workbooks requires only the test project's normal dependencies.
