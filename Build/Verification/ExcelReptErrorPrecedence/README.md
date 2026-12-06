# Native Excel REPT error precedence

OfficeIMO source anchor: `ccd9b44460c32bd56694f4bf245a2ed61ca18013`.
Windows desktop Excel 16.0 (COM build 20625, EXCEL.EXE 16.0.20625.20142)
produced the workbook on 2026-12-06 UTC. The replay sets each cell through
`Range.Formula2`, verifies the formula readback, calls `CalculateFullRebuild`,
checks `xlDone`, and saves an XLSX with `Workbook.SaveAs`. The committed
`rept-error-precedence.xlsx` is the original Excel save.

## Saved caches

| Cell | Formula2 | XML `c/@t` | XML `v` |
|---|---|---|---|
| A1 | `=REPT(NA(),1000000)` | `e` | `<v>#N/A</v>` |
| A2 | `=IFERROR(REPT(NA(),1000000),99)` | omitted (numeric) | `<v>99</v>` |
| A3 | `=REPT(NA(),-1)` | `e` | `<v>#N/A</v>` |
| A4 | `=REPT(NA(),#DIV/0!)` | `e` | `<v>#N/A</v>` |
| A5 | `=REPT(#DIV/0!,NA())` | `e` | `<v>#DIV/0!</v>` |
| A6 | `=REPT("a",1000000)` | `e` | `<v>#VALUE!</v>` |
| A7 | `=IFERROR(REPT("a",1000000),99)` | omitted (numeric) | `<v>99</v>` |
| A8 | `=REPT("",1000000)` | `str` | `<v/>` (empty string) |
| A9 | `=REPT("a",-1)` | `e` | `<v>#VALUE!</v>` |

`caches.json` records the cells parsed directly from `xl/worksheets/sheet1.xml`.
An empty `typeAttribute` represents an omitted `t`. The XML serializer adds the
spreadsheet namespace to each standalone `valueXml` fragment.

## Replay

Run from this directory using Windows PowerShell 5.1 and Windows desktop Excel
with `Formula2` support. Choose an output directory that does not exist.

```powershell
powershell.exe -NoProfile -File .\Replay.ps1 -OutputDirectory .\replay-output
```

The script launches a dedicated Excel instance and saves a fresh workbook.
Compare `replay-output/caches.json` with `caches.json`. A second native run on
the recorded build produced identical cache records for all nine formulas.
Separate Excel saves have their own workbook hashes. `provenance.json` records
the original workbook hash, the replay script hash and the Excel environment.
The replay script hash applies to the Git blob bytes with LF line endings.
