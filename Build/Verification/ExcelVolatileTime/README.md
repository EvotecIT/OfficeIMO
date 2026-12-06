# Excel NOW and TODAY calculation passes

Microsoft Excel for Windows 16.0, build 20625 (EXCEL.EXE 16.0.20625.20142,
x64), created four XLSX files on December 7, 2026 in the Central European
Standard Time Windows zone (UTC+01:00 during capture, locale pl-PL). The
source baseline is `ccd9b44460c32bd56694f4bf245a2ed61ca18013`.

| Date system | Raw NOW cache, pass 1 | Raw NOW cache, pass 2 | NOW advance (s) | Raw TODAY cache, both passes |
|---|---:|---:|---:|---:|
| 1900 | 46363.001987962962 | 46363.002018402774 | 2.630 | 46363 |
| 1904 | 44901.002019907406 | 44901.002049421295 | 2.550 | 44901 |

Each NOW value in the table applies to all three independent NOW cells in that
file. In all four workbooks, `NOW()-NOW()`, `INT(NOW())-TODAY()` and both
cross-sheet subtractions cached the literal `0`. The `Early` sheet precedes
`Late` in workbook order. `Early!A6` subtracts `Late!A1` from `Early!A1`,
and `Late!A3` performs the reverse subtraction. The RANDBETWEEN control
and its dependent formula cached `7` and `8`.

All 11 formula cells in each file used the default numeric XLSX cell type
(omitted `c/@t`), and each stored value matched the pre-save Excel COM
`Value2` as a `System.Double`. Excel omitted `workbookPr/@date1904` in
the 1900 files and wrote `date1904="1"` in the 1904 files. The TODAY
serials identify the same local date and differ by exactly 1,462 days.
The epoch pairs were captured sequentially and their NOW fractions reflect
different calculation times.

For each epoch a fresh workbook underwent `CalculateFullRebuild` and
`SaveAs`, followed by a wait of at least 2.5 seconds, another
`CalculateFullRebuild`, and `SaveCopyAs`. Manual calculation and disabled
calculation on save kept each file tied to the explicit rebuild. Between
passes only the three NOW caches changed within worksheet data. The ZIP part
diff also shows Excel-generated save metadata changes in `docProps/core.xml`
and `xl/workbook.xml`.

## Replay

Verify the original files on any platform with Python 3.11 or later. This
reads the ZIP/XML directly and validates the capture manifest, formula caches,
types, epochs, sheet order, pass timing and data differences.

```powershell
python ./inspect_caches.py ./evidence
```

Reproduce the experiment from this directory on Windows with desktop Excel
and PowerShell 7. Use a new output directory. New runs produce new serials,
timestamps and file hashes.

```powershell
./Capture-ExcelVolatileTime.ps1 -OutputDirectory ./replay-output
python ./inspect_caches.py ./replay-output
```

`evidence/capture.json` contains Excel version, pass timestamps, live
`Value2` readings and SHA-256 hashes. `evidence/saved-caches.json` contains
the raw XML observations and pass differences from the inspector.
