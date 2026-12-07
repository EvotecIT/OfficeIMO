# Excel iterative calculation over circular formulas

These workbooks were created and saved by Windows desktop Excel 16.0.20625.20174 (calculation version 191029, English UI, Windows 10.0.26300). They record what Excel caches for self-references, two-cell cycles on one sheet and across sheets, divergent and oscillating recurrences, errors inside a cycle, Maximum Change boundaries and two independent cycles in one workbook.

## Replay

Run the generator in a Windows session where no other automation is driving Excel. Choose a new output directory, then check it with the verifier.

```powershell
powershell.exe -NoProfile -STA -File .\New-ExcelIterativeCircularEvidence.ps1 -OutputDirectory .\replay
pwsh -NoProfile -File .\Test-ExcelIterativeCircularEvidence.ps1 -Directory .\replay
```

The generator refuses an Excel process that existed before it started or one under user control. It keeps an empty control workbook open, creates each case in a new workbook, restores the instance settings and quits. Every XLSX is an unmodified `Workbook.SaveCopyAs` result.

Each case runs entirely in Manual mode with `CalculateBeforeSave = false`. The only calculations are formula entry and the explicit `Application.Calculate()` or `Application.CalculateFullRebuild()` steps. [observations.json](fixtures/observations.json) lists every step in order, with the live COM values after it. Each save records the live values before and after saving and the package's SHA-256, length, `calcPr`, `calcChain` and cell caches.

The verifier reads the ZIPs without starting Excel. It checks the hashes, cached values and `t` attributes against the live values, the absence of save-time changes, `calcPr`, `calcChain`, the warm-cache continuity and the reopen replays. The committed set gives `Checks passed: 5796; failed: 0` for 168 workbooks, 67 cases and 4 reopen replays.

## Scenarios

Every family uses Maximum Iterations 1, 2 and 100 with Maximum Change 0.001. Files are named `<family>-<scenario>-count<N>-<snapshot>.xlsx`.

- **zero:** enter the inputs as 0, then the formulas, so the formula caches are 0. Change the inputs without calculating and save `source`. Run one `Calculate()` and save `expected`.
- **warm:** as above, but run one `Calculate()` after the first input change and save `warm`. Change an input again and save `source`, which holds the warm cache with a pending edit. Run one `Calculate()` and save `expected`.
- **rebuild:** the zero and warm scenarios for `half`, `pair-ab` and `cross-sheet` at count 1, with `CalculateFullRebuild()` as the final step. They give the same values as `Calculate()`, so a full rebuild keeps the cached seeds.
- **reopen:** four warm `source` files reopened read-only in Manual mode with matching settings, followed by one `Calculate()`. Each reproduces the original `expected` values exactly.

| Family | Formulas | Inputs: zero → first → second |
| --- | --- | --- |
| `half` | A1 `=(A1+C1)/2`, B1 `=A1*2` | C1: 0 → 16 → 32 |
| `divergent` | A1 `=A1+1`, B1 `=A1*10` | none |
| `oscillation` | A1 `=C1-A1`, B1 `=A1*2` | C1: 0 → 10 → 4 |
| `error-sticky` | A1 `=A1+C1/D1`, B1 `=A1*2` | C1, D1: 0, 1 → 1, 0 → D1 = 1 |
| `error-recover` | A1 `=IFERROR(A1,0)+C1/D1`, B1 `=A1*2` | as `error-sticky` |
| `pair-ab`, `pair-ba` | A1 `=B1/2+C1`, B1 `=A1/4+D1`, E1 `=A1+B1` (`pair-ba` enters B1 first) | C1, D1: 0, 0 → 8, 2 → C1 = 16 |
| `cross-sheet` | Sheet1!A1 `=Sheet2!A1/2+C1`, Sheet2!A1 `=Sheet1!A1/4+D1`, Sheet1!E1 `=A1+Sheet2!A1` | Sheet1!C1, Sheet2!D1 as `pair` |
| `two-groups` | A1 `=(A1+C1)/2`, E1 `=E1*0.9+G1*0.1`, H1 `=A1+E1` | C1, G1: 0, 0 → 16, 16 → C1 = 32 |

## Saved results

Values are the cached formula results in the `expected` files (identical to the live values). Warm results start from the count's own warm cache.

| Family | Count 1 zero / warm | Count 2 zero / warm | Count 100 zero / warm |
| --- | --- | --- | --- |
| `half` A1 | 8 / 20 | 12 / 27 | 15.99951171875 / 31.999511703848839 |
| `divergent` A1 | 2 / 3 | 3 / 5 | 101 / 201 |
| `oscillation` A1 | 10 / -6 | 0 / 0 | 0 / 0 |
| `error-sticky` A1 | #DIV/0! / #DIV/0! | #DIV/0! / #DIV/0! | #DIV/0! / #DIV/0! |
| `error-recover` A1 | #DIV/0! / 1 | #DIV/0! / 2 | #DIV/0! / 100 |
| `pair-ab` A1, B1, E1 | 8, 4, 12 / 18, 6.5, 24.5 | 10, 4.5, 14.5 / 19.28125, 6.8203125, 26.1015625 | 10.28564453125, 4.5714111328125, 14.8570556640625 / see JSON |
| `cross-sheet` A1, Sheet2!A1, E1 | 8, 4, 8 / 18, 6.5, 22 | 10, 4.5, 14 / 19.28125, 6.8203125, 25.84375 | 10.28570556640625, 4.5714263916015625, 14.85711669921875 / see JSON |
| `two-groups` A1, E1 | 8, 1.6 / 20, 3.04 | 12, 3.04 / 27, 5.5024 | 16, 15.991879539423097 / 31.99951171875, 15.998328069178692 |

What the values show:

- **One explicit Calculate is one pass per iteration count.** A Maximum Iterations value of N advances the recurrence N steps unless Maximum Change stops it earlier. The divergent and oscillating cases run to the cap.
- **Two-cell cycles update in place, A1 before B1.** From (0, 0) with C1 = 8 and D1 = 2, one pass gives (8, 4). Simultaneous evaluation would give (8, 2), and B1 first would give (9, 2). `pair-ba` enters B1 before A1 and gives identical results.
- **The cross-sheet order leaves a downstream cell stale.** After calculation the chain is Sheet1!A1, Sheet1!E1, Sheet2!A1. E1 is computed between the two cycle cells, so every saved E1 uses the previous Sheet2!A1: 8 instead of 12 at count 1, 14 instead of 14.5 at count 2. The same-sheet E1 always equals A1 + B1.
- **Convergence is tested across all cycles together.** Alone, `half` stops at 15.99951171875 after 15 steps. With the slow E1 cycle in the same workbook, A1 continues for the 72 steps E1 needs and reaches 16. In the warm case only C1 changes, yet E1 advances by another 15 steps.
- **An error stays inside a self-reference.** With `A1+C1/D1`, restoring D1 = 1 leaves #DIV/0! in A1 and B1. `IFERROR(A1,0)` clears it on the next pass and then counts up by 1 per step. Error caches are stored with `t="e"`.
- **Excel stops when a step's change is below Maximum Change, not equal to it.** The `threshold` cases run from 0 toward C1 = 8 with Maximum Iterations 100, so A1 moves by 4, 2, 1, 0.5.

| Case | Maximum Change | A1 | B1 |
| --- | ---: | ---: | ---: |
| A1 alone | 1.1 | 7 | |
| A1 alone | 1 | 7.5 | |
| A1 alone | 0.75 | 7.5 | |
| A1 with B1 `=A1*2` | 2.2 | 7 | 14 |
| A1 with B1 `=A1*2` | 2 | 7.5 | 15 |
| A1 with B1 `=A1*2` | 1.1 | 7.5 | 15 |

  A change equal to the limit continues. B1's larger change also counts, which is why Maximum Change 1.1 stops at 7 alone but continues to 7.5 with B1.

- **Iteration disabled:** `half-zero-iteration-disabled` enters the same formulas with `Application.Iteration = false`. No prompt appeared with `DisplayAlerts = false`, and `Calculate()` left A1 and B1 at 0 with C1 = 16.

## Stored workbook fields

Every file stores numeric caches without a `t` attribute and errors as `t="e"` with the error text. Formula entry and input edits never changed values on save.

`calcPr` always has `calcId="191029"`, `calcMode="manual"`, `calcCompleted="0"` and `calcOnSave="0"`. `iterate="1"` is present whenever iteration is enabled. Excel omits `iterateCount` at 100 and `iterateDelta` at 0.001. It writes `iterateDelta="1.1000000000000001"` and `"2.2000000000000002"` for 1.1 and 2.2.

Every file has `xl/calcChain.xml` with `i` sheet indexes. Before the first explicit calculation the chain is in reverse entry order, with `l="1"` on the last formula entered. After calculation Excel saves the evaluation order: A1, B1, E1 for both pair entry orders; Sheet1!A1, Sheet1!E1, Sheet2!A1 for the cross-sheet case.

## Probes not used and limitations

- **Automatic mode:** in an earlier capture with the same Excel build family, saving in Automatic mode advanced iteration even with `CalculateBeforeSave = false`. No case here uses Automatic mode, so every pass is an explicit step.
- **Formula entry calculates.** Entering a formula evaluates it once even in Manual mode. Zero seeds therefore come from entering the formulas over zero inputs. `divergent` has no input, so its entry value is 1 and its `source` holds A1 = 1 and B1 = 10.
- **Iteration counts are not observable.** Excel does not report how many passes it ran. The counts above are derived from the values.
- **Settings are per application.** Iteration settings belong to the Excel instance, so each case uses its own workbook in sequence. With the control workbook open, Excel keeps the current settings when a file is opened, so the reopen replays set them explicitly before opening.
- **Verifier runtime:** Windows PowerShell's JSON reader does not round-trip every recorded double, so the verifier requires PowerShell 7.
