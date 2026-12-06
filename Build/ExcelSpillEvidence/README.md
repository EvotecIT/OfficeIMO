# Native Excel spill dependency and reshape

These four workbooks were saved by Microsoft Excel desktop x64 (16.0.20625.20142) through COM on Windows. The OfficeIMO reference revision is `ccd9b44460c32bd56694f4bf245a2ed61ca18013`. Each workbook has `Dependents` first and `Source` second.

| Native workbook | Source state and saved array refs | Saved `Dependents!A1` |
| --- | --- | ---: |
| `01-dependency-blank.xlsx` | `D1` is absent. `A1:A2` caches 13, 14 and `B1:B2` caches 1, 2. | 27 |
| `02-dependency-spill-child.xlsx` | `C1:D1` caches 20, 21, with `D1` a child of `C1`. `A1:A2` caches 55, 56 and `B1:B2` caches 22, 23. | 111 |
| `03-reshape-before.xlsx` | `G1=3`. `A1:A3` and `C1:E1` each cache 1, 2, 3. | 6 |
| `04-reshape-after.xlsx` | `G1=1`. `A1` and `C1` each cache 1, retain dynamic-array metadata and save single-cell refs. `A2:A3` and `D1:E1` are absent from the worksheet XML. | 1 |

The dependency pair uses `=SEQUENCE(2,1,SUM(B1#)+10)` in `Source!A1`, `=SEQUENCE(2,1,D1+1)` in `Source!B1` and `=SUM(Source!A1#)` in `Dependents!A1`. The second file saves the same workbook after adding `=SEQUENCE(1,2,20)` in `Source!C1`.

The reshape pair uses `=SEQUENCE(G1)` in `Source!A1`, `=TOROW(A1:A3,1)` in `Source!C1` and `=SUM(Source!C1#)` in `Dependents!A1`. Only the value of `G1` changes between captures. After the edit, COM reports `HasSpill=False` for both one-cell results, and the saved XML records `<f t="array" ref="A1">` and `<f t="array" ref="C1">`. The dependent's spill-reference formula still returns 1.

`observations.json` records the producer version, UTC timestamp, SHA-256 of each original, Excel `Formula2`, live values and spill geometry, workbook and worksheet XML order, raw saved formulas and refs, and dynamic-array metadata. In the XML section, `cellType: null` means the `c/@t` attribute is absent and the saved `v` has the default numeric type. A cell missing from the XML list has no saved cell element. The originals were also reopened read-only in Excel and their hashes matched after closing.

## Replay

Run on Windows with desktop Excel that supports `SEQUENCE`, `TOROW` and dynamic arrays. Use an empty output directory.

```powershell
powershell.exe -NoProfile -NonInteractive -STA -File .\Replay.ps1 -OutputDirectory .\replay-output
```

The script uses manual calculation while entering and editing inputs, calls `CalculateFullRebuild` before each save, and writes the edited states with `SaveCopyAs`. It reads the ZIP/XML after closing the workbooks. Compare formula, geometry and cache observations across runs. Excel-generated timestamps and identifiers can change the file hashes.
