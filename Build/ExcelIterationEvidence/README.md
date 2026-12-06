# Excel single-cell iteration evidence

These workbooks were created and saved by Windows desktop Excel 16.0.20625.20142. Excel reported calculation version 191029. They cover one self-reference in A1, with B1 as an optional acyclic dependent and C1 as the optional numeric input.

## Replay

From this directory, run the generator in a verified Windows desktop Excel reservation. Choose a new output directory.

```powershell
powershell.exe -NoProfile -STA -File .\New-ExcelIterationEvidence.ps1 -OutputDirectory .\replay
```

The script verifies the COM server belongs to a new, hidden automation process before configuring it. It keeps an empty workbook open while it creates the cases, restores the instance's settings, closes its workbooks, and quits. Every XLSX is a native `SaveCopyAs` result. [observations.json](fixtures/observations.json) records the live COM reads, ZIP fields, and SHA-256 for each copy. `beforeSave` is the live value at the end of the operation being measured. `afterSave` and `package.cells` record what saving did in memory and on disk.

## One warm recalculation with changed input

1. In Manual mode, enable iteration with Maximum Iterations = 1 and Maximum Change = 0.001. Set `CalculateBeforeSave = false`. Enter C1 = 16, A1 = `(A1+C1)/2`, and B1 = `A1*2`. Formula entry yields A1 = 8 and B1 = 16. Call `Application.Calculate()` once to establish the warm starting values 12 and 24. Save the source copy.
2. In the same open workbook, set C1 = 32 once. A1 and B1 stay at 12 and 24 while pending. Call `Application.Calculate()` once and save the expected copy. A1 = 22 and B1 = 44 both before and after the save.
3. Repeat from a fresh workbook with the same setup, substituting one `Application.CalculateFullRebuild()` after the edit. The rebuild also gives 22 and 44, which uses the existing A1 = 12 seed. A zero seed with C1 = 32 gives 16 after one pass.

The paired files are [Calculate source](fixtures/half-manual-calculate-source.xlsx), [Calculate expected](fixtures/half-manual-calculate-expected.xlsx), [rebuild source](fixtures/half-manual-rebuild-source.xlsx), and [rebuild expected](fixtures/half-manual-rebuild-expected.xlsx). Opening the saved Calculate source read-only under Manual retained 12 and 24. The same edit and single Calculate call again saved [22 and 44](fixtures/half-reopen-warm-expected.xlsx).

The [dirty-zero source](fixtures/half-manual-dirty-zero-source.xlsx) was saved by Excel after entering the formulas with C1 = 0, then editing C1 to 32 without an explicit calculation. It reopened in Manual with cached zeros and reached [16 and 32](fixtures/half-reopen-dirty-zero-expected.xlsx) after one Calculate call. With C1 already 32 at formula entry, Excel wrote A1 = 16 and B1 = 32 before any explicit calculation. Disabling worksheet calculation during entry still produced those values. The native cold controls therefore have numeric caches.

## Automatic mode and saves

With A1 and B1 starting at zero, a single Automatic-mode edit of C1 from 0 to 16 gives the following values. Each save column follows the live observation directly. The unchanged Calculate call follows the first save, so its seed is the value produced by that save.

| Maximum Iterations | A1 immediately after edit | A1 after saving expected | A1 after unchanged Calculate | A1 after saving again |
| ---: | ---: | ---: | ---: | ---: |
| 1 | 8 | 12 | 14 | 15 |
| 2 | 12 | 15 | 15.75 | 15.9375 |
| 100 | 15.99951171875 | 15.999755859375 | 15.9998779296875 | 15.99993896484375 |

B1 held twice A1 at every measured step. Maximum Change was 0.001. The saves advanced iteration in Automatic mode despite `CalculateBeforeSave = false`. To preserve the single-edit result in an XLSX, the [count-1 freeze case](fixtures/half-auto-count1-freeze-expected.xlsx) switches to Manual immediately after the Automatic edit. A1 = 8 and B1 = 16 survive that switch and the save. The file records Manual mode.

For `A1=A1+1` with no intervening edits, the source save left A1 at 3 with Maximum Iterations = 1 and at 5 with Maximum Iterations = 2. One explicit `Calculate()` advanced those values to 4 and 7 respectively. The following Automatic save advanced them to 5 and 9.

## Maximum Change equality

Each case starts from A1 = 0 and edits C1 to 8, with Maximum Iterations = 2. The first step changes A1 by exactly 4. With B1 present, that step changes B1 by exactly 8.

| Formulas | Maximum Change | Live A1 after edit | Live B1 after edit |
| --- | ---: | ---: | ---: |
| A1 alone | 3.75 | 6 | |
| A1 alone | 4 | 6 | |
| A1 alone | 4.25 | 4 | |
| A1 with B1 | 4 | 6 | 12 |
| A1 with B1 | 8 | 6 | 12 |
| A1 with B1 | 8.25 | 4 | 8 |

Equality allowed a second step in both cases. With B1 present, its larger change determined the stopping threshold for this workbook. The table uses the live values before the Automatic save.

## Stored workbook fields

All 42 copies contain Excel-authored numeric `<v>` values with the cell `t` attribute omitted. `calcPr` stores `iterate="1"`, `calcId="191029"`, and `calcOnSave="0"` throughout. Excel omitted `calcMode` in Automatic mode, `iterateCount` at 100, and `iterateDelta` at 0.001. Manual copies include `calcMode="manual"` and `calcCompleted="0"` in this run.

Each copy contains `xl/calcChain.xml`. Automatic copies with B1 list A1 then B1, with `l="1"` on A1. Automatic copies without B1 list A1 alone. The Manual first-entry and dirty-zero sources list B1 then A1. The observations preserve the attributes and order for each individual file.
