# Windows Excel LAMBDA oracle

`ExcelLambdaOracle.xlsx` is the first native XLSX save after assigning the case formulas via `Range.Formula2` and running `Application.CalculateFullRebuild` in Windows Excel 16.0.20625.20142. `ExcelLambdaOracle.json` records the SHA-256, runtime identity, Formula2 readback, live spill ranges, display text, COM `Value2`, and `ERROR.TYPE` for error results. The saved cell XML includes the cached type, value, array range and metadata indexes. Numeric cells can omit the type attribute. The JSON also includes the saved defined names, MAP source cells, and original dynamic-array and rich-value metadata parts.

| Cells on `Cases` | Native observation |
| --- | --- |
| B2:B3 | Immediate LAMBDA with SEQUENCE consumed by SUM gives 6. The returned closure gives 7. |
| B4:B6 | Both qualified calls to `'Rates (FY26)'!fn` give 102. The caller-local LET control gives 3. |
| B7:B9 | The named LAMBDA uses the workbook constant even under a caller LET shadow, giving 42 in both calls. The caller-local LET control gives 1002. |
| B10:D11 | Omitted-seed REDUCE gives 24. SCAN spills 2, 6, 24. |
| B12:C31 | MAKEARRAY accepts numeric text and TRUE on each axis. Zero, negative, nonnumeric text, FALSE and the tested fractional dimensions produce #VALUE!. |
| B32:D38 | MAP spills 3 × 3 for each operand order. At C32/C36 the paired #DIV/0! and #REF! produce the error of the first addition operand. Missing positions produce #N/A. |
| B40:B41 | BYROW and BYCOL display #CALC! for non-scalar returns. Both save `t="e"`, `<v>#VALUE!</v>`, and `vm="1"`. The linked rich `_error` fields are `errorType=13` and `subType=1`. Excel reports `ERROR.TYPE=14` for both. |

## Regenerate

Run from this directory in a fresh Windows PowerShell 7 process on a Windows machine with desktop Excel. Check the host's benchmark reservations and timed runs before invoking the script.

```powershell
pwsh -NoProfile -STA -File ./New-ExcelLambdaOracle.ps1 -OutputDirectory ./replay
Get-FileHash ./replay/ExcelLambdaOracle.xlsx -Algorithm SHA256
```

The output directory must be new. The script confirms Excel COM returned a separate, empty process before changing application settings. Excel's `Names.Add` parser rejected the LAMBDA definitions on this installation, so the script seeds only three names into a separate blank workbook's XML. Excel opens that name seed, receives every case formula via Formula2, recalculates and writes a separate original XLSX. The script deletes the seed, quits the owned instance and reads the saved XLSX ZIP in read-only mode. Check the regenerated SHA-256 against its companion JSON. Compare formulas, results, ranges and metadata across runs because timestamps and Excel builds can change the XLSX bytes.

OfficeIMO review base `ac8e0cd785488b9ea16db7f32f0defc5b0bdf597`.
