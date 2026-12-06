# Native Excel fractional-dollar and ISPMT caches

Windows desktop Excel x64 16.0 (COM build 20625, EXCEL.EXE 16.0.20625.20142,
UI LCID 1033) saved [fractional-dollars-ispmt.xlsx](fractional-dollars-ispmt.xlsx)
on 2026-12-06 at 23:21 UTC. The OfficeIMO source anchor is
`6a1161a6cd5745f09a21e9868ffd45a3c3a5f66f`. Excel entered each formula through
`Range.Formula2`, ran `CalculateFullRebuild`, reached `xlDone`, and wrote the
original XLSX with `Workbook.SaveAs` format 51. The replay uses decimal dot
and thousands comma. Excel removed personal metadata at save time.

| Worksheet | Formulas | Numeric | Error | String |
| --- | ---: | ---: | ---: | ---: |
| Inputs | 5 | 1 | 3 | 1 |
| DOLLARDE | 64 | 35 | 29 | 0 |
| DOLLARFR | 62 | 33 | 29 | 0 |
| ISPMT | 53 | 35 | 18 | 0 |
| DB-VDB | 32 | 31 | 1 | 0 |

Column A labels each case. Column B holds the Excel formula or input.
[cases.tsv](cases.tsv) records the exact entry text and input kind. The
original worksheet XML omits `c/@t` for numeric caches, uses `t="e"` for
errors, and uses `t="str"` with an empty `v` for the empty-string formula.
The referenced Boolean cells use `t="b"`, the numeric text is stored in
shared strings, and the blank `Inputs!B16` is physically absent.

## Selected saved values

- Both fractional-dollar functions return `#DIV/0!` for denominator `0` or
  `0.999999999`, and `#NUM!` for `-0.999999999`. Denominators at `2147483648`
  and `1E+307` produce numbers in both functions. The expression `1E+307*100`
  yields `#NUM!`.
- `DOLLARDE(Inputs!B16,8)` returns `0` and `DOLLARDE(,8)` returns `#N/A`.
  The two-error rows capture the winning error in both argument orders.
- ISPMT with rate `0.1`, nper `4`, and pv `1000` saves `-100`, `-75`, `-25`,
  and `0` at per `0`, `1`, `3`, and `4`. The `-0` literals entered through
  Formula2 appear as `0` in saved formula text. These rows document Excel's
  treatment of the input spelling. Excel also saves the entered denominator
  `9007199254740991` as `9007199254740990` in the formula text.
- DB with life `0.5` and period `1` saves `#NUM!` for month `12` and
  `249.97500000000002` for month `6`. VDB with cost `1000`, salvage `1200`,
  and switching enabled saves `-200` for starts `0` and `0.5` and `0` for
  starts `1` and `3.5`. The switch controls bracket start `3` with fractional
  starts on either side while holding the end at `4.25`.

## Verify and replay

From this directory, Python 3 can check the original ZIP and worksheet XML
without Excel. Add `--dump` to see every case address, `f`, `c/@t`, and `v`.

```powershell
python .\verify.py .\fractional-dollars-ispmt.xlsx
```

Run the following on Windows with desktop Excel and Formula2 support.
Choose a fresh output path to preserve the original save.

```powershell
powershell.exe -NoProfile -File .\Replay.ps1 -OutputPath .\replay.xlsx
python .\verify.py .\fractional-dollars-ispmt.xlsx --compare .\replay.xlsx
```

A fresh native replay on the recorded build matched all 231 records,
including 216 formulas, 14 populated input cells, and the blank cell.
The comparison uses exact saved formula text, type attributes, and value
strings. Each Excel save has its own ZIP hash.

## Original SHA-256

Worksheet hashes cover the uncompressed ZIP member bytes.

```text
e988f69e9bb507e47b8b0424b793d2481cb83def33b252415286759833865fd1  fractional-dollars-ispmt.xlsx
073687da514bb02220c5d2a2239b0f26d211bfde66f62fa130b38a51b969a260  xl/sharedStrings.xml
095e5c65e544e7338cc9ac84e362e57a4345da2f6a0933d462a72823cc42cccc  xl/workbook.xml
515f2daea9c990bf39f899d8141de4aea9a4549dd248e1ff1505d8f35361ca67  docProps/core.xml
efa712233a97e45f22fd0f99d3bd64432d181177ee5d3da49e40399950198318  xl/_rels/workbook.xml.rels
ba9a9259341dccf0992d067fbe3690187d127c38e75b80df7f1cb73e468bcd74  xl/worksheets/sheet1.xml
d4c6a344f255406aeb5fbdc126efd8be850bb07f7d314bb9d2b3d04e78e7d9eb  xl/worksheets/sheet2.xml
79a594873036b20b6c34a9e5df151d381cdad7d7995cb5f9683948a25e4db0ab  xl/worksheets/sheet3.xml
4f59e2daac1e99c822299af51e85c5a585109154039f24e96cb7354a3699c49e  xl/worksheets/sheet4.xml
f299599ca2b6679f6a55dac2da84ecd3ef2bdb80a089df9dda7a2f9c0a470d93  xl/worksheets/sheet5.xml
```
