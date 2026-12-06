# Native Excel structured table references

Microsoft Excel for Windows 16.0.20625.20142 generated these XLSX files using
real `ListObject` tables. Windows reported a valid Microsoft Corporation
Authenticode signature for the producer executable. The capture is based on
OfficeIMO commit `ccd9b44460c32bd56694f4bf245a2ed61ca18013` and uses Excel
COM for formula entry, calculation and saving.

| Original | ListObject state |
| --- | --- |
| `01-original.xlsx` | `SelectorTable` has 3 body rows, visible headers and a SUM totals row. |
| `02-renamed-resized.xlsx` | The table has 4 body rows and is named `RenamedTable`. `Qty` became `Units!`. |
| `03-no-totals.xlsx` | The totals row is off. |
| `04-hidden-headers.xlsx` | Headers and totals are off. |

All four saves include `EmptyTable`, with zero `ListRows` and a null
`DataBodyRange` in COM. Its native table XML still covers a blank insertion
row. The originals were saved after `Application.CalculateFullRebuild()`
with calculation set to automatic.

## Observations

- Excel accepted 44 of 54 Formula2 entries. The ten rejected entries raised
  `0x800A03EC` and left no saved formula at their destination. Formulas
  that returned worksheet errors have their own typed XLSX cache entries.
- Excel accepted `'Table Data'!SelectorTable[Qty]` on both tested sheets.
  It also accepted `Probes!SelectorTable[Qty]` when the table lived on
  `Table Data`. Formula2 and worksheet XML dropped the qualifier in each
  case. The cross-sheet XLOOKUP resolved the bare table name and returned 30.
  The A1-style cross-sheet control retained its sheet qualifier and changed
  from `A5:A7` to `A5:A8` across the resize and totals-row operations.
- The accepted header spellings include `[Bang!]`, `[O''Brien]`,
  `['[Box']]`, `['#Data]`, `['@Tag]`, `[City, State]`, `[Start:End]`,
  `[Inner  Space]`, `[  Edge  ]` and `[A1]`. The unescaped apostrophe
  and at-sign attempts were rejected. `[#Data]` selected the entire data
  body. Collapsing interior spaces or trimming edge spaces caused rejection
  for the two tested labels. Both simple and escaped column spans worked.
- Unqualified `[@Qty]` and `[[#This Row],[Qty]]` both returned 10 inside
  the table. Both were rejected outside the table on the same row and on
  the other sheet. The explicit current-row reference returned 10 from
  outside the table on the same row and from the other sheet. The explicit
  references above and below the body cached `#VALUE!`.
- With the resized table, `#Data` + `#Totals` on the quantity column
  returned 5 rows and a sum of 200. With totals off it returned 4 rows and
  a sum of 100, and `#Totals` alone cached `#REF!`.
- On the resized table, `#Headers` + `#Data` returned 5 rows with
  visible headers and 4 with hidden headers. Its first item changed from
  `Units!` to 10 when headers were hidden. `#Headers` alone cached
  `#REF!` in the hidden-header state.
- On `EmptyTable`, the bare quantity sum and explicit `#Data` scalar
  both cached 0. `ROWS` returned 1 for `#Data` and 2 for `#All`.
  The header returned `Qty` and `#Totals` cached `#REF!`.
- The cross-sheet direct sum moved from 60 to 100 immediately after resize
  and the new input, before the next full rebuild. The table and column
  rename rewrote the saved sum to `SUM(RenamedTable[Units!])` and updated
  `SelectedQty`. The two in-table current-row forms saved as
  `RenamedTable[[#This Row],[Units!]]` after the rename. The named sum
  and a LET-bound range both returned 100 after the mutation.

## Replay

From this directory, use PowerShell 7 on Windows with desktop Excel
installed. Choose a new output directory. The capture records the installed
Excel build, executable SHA-256 and signature status.

```powershell
pwsh -NoProfile -File ./New-ExcelStructuredSelectorsOracle.ps1 -OutputDirectory ./replay
python ./Read-ExcelStructuredSelectorsOracle.py ./replay
python ./Read-ExcelStructuredSelectorsOracle.py ./replay --check
```

With Python 3.10 or later, verify the checked-in report and workbook hashes
without launching Excel.

```powershell
python ./Read-ExcelStructuredSelectorsOracle.py . --check
```

`formula2-entry.json` records submitted strings, immediate read-back, COM
exceptions, table state and pre-save Formula2. `typed-xml-report.json`
binds the entry log and originals to SHA-256 hashes. It records each probe's
worksheet part, decoded `<f>` and its attributes, raw `<v>` text, cache
type and typed value. It includes the saved table definitions and
calculated-column and totals formulas. New Excel saves can have different
package hashes, timestamps and generated IDs.
