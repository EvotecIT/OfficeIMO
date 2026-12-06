# Windows Excel dynamic-array arithmetic oracle

The two workbooks in `Fixtures` are original saves from Windows Excel `16.0.20625.20142`. The generator assigned result formulas through `Range.Formula2`, called `Application.CalculateFullRebuild`, and saved the size-3 workbook. It changed only `Source!J1` from 3 to 5 before rebuilding and saving the second workbook. The `Source` sheet contains inputs and `Results` contains the nonoverlapping output ranges below.

`Fixtures/ExcelArrayOracle.json` records SHA-256 for each workbook, live Formula2 readback, `Value2`, display text, `ERROR.TYPE`, spill addresses, and original saved cell XML. It includes the source cells, shared strings, and the original dynamic-array and rich-value metadata. In saved XML, the dependent formula's `A1#` appears as `_xlfn.ANCHORARRAY(A1)`.

| Results range | Native result |
| --- | --- |
| A1:A3 → A1:A5, D1:D3 → D1:D5 | `SEQUENCE(Source!J1)*10` grows from `10,20,30` to `10,20,30,40,50`. `A1#+100` grows from `110,120,130` to `110,120,130,140,150`. Both saved array refs expand. |
| B8:B10, B12:B14 | Aligned range multiplication gives `20,60,120`. Scalar multiplication gives `4,6,8`. |
| B16:D18 | A 1×3 row plus a 3×1 column broadcasts each singleton axis. Rows are `3,4,5`, `4,5,6`, and `5,6,7`. |
| B21:D23 | 2×3 plus 3×2 calculates the overlapping 2×2 as `11,22` and `34,45`. All five unmatched positions are `#N/A`. |
| B26:B27, B30:B31 | Two paired errors use the first operand at matched positions. Swapping the arrays changes `#DIV/0!, #N/A` to `#REF!, #NUM!`. |
| B34:B38 | Blank, text `"7"`, text `"bad"`, TRUE, and FALSE plus 1 give `1,8,#VALUE!,2,1`. |
| B40:B42, B44:B46 | Division gives `2,#DIV/0!,2`. Concatenation caches strings `2:10`, `3:20`, and `4:30`. |
| B48:B50, B52:B54, B56:B58 | Default precedence gives `21,42,63`. Parentheses give `23,45,67`. Power with percent gives `1,2.25,4`. |
| B60:D62, B65:D67 | Both orders give `#N/A` at unpaired source errors, including the `#DIV/0!` at D60/D65 and the `#REF!` at C62/C67. |
| B70 | C70 blocks the spill. Excel displays `#SPILL!` with `ERROR.TYPE=9`. The saved cell has `t="e"`, `<v>#VALUE!</v>`, and `vm="1"`. Its rich `_error` record contains `errorType=8` and `subType=1`. |

## Regenerate

Run from this directory in a fresh PowerShell 7 process on Windows with desktop Excel. Check that controlled benchmark runs have released the host. The script confirms Excel COM returned a separate, empty process before changing application settings. It closes the workbook and quits that instance after the second save, then opens both XLSX packages in read-only mode to capture their caches.

```powershell
pwsh -NoProfile -STA -File ./New-ExcelArrayOracle.ps1 -OutputDirectory ./replay
Get-FileHash ./replay/ExcelArrayOracle-size*.xlsx -Algorithm SHA256
```

Use a new or empty output directory. Compare replay hashes to the companion JSON from that run. Compare cache types, values, refs and metadata across runs because timestamps and Excel builds can change the XLSX bytes.

OfficeIMO review base `5785b2e2c4d2b6cebd88262b7156ade9d700b709`.
