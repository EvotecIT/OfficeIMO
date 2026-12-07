# Desktop legacy feature oracles

Word, Excel, and PowerPoint created these original workshop files using Microsoft Office build 16.0.20625.20142. Each JSON file records the SHA-256 of the corresponding legacy file and properties read by reopening it through the same desktop application. The test expectations come from those native observations.

| File | Native evidence |
| --- | --- |
| `FieldGuide.doc` | Running header and PAGE footer, footnote, endnote, reviewer comment and insertion, a two-item list, a landscape second section, and a table of contents |
| `FieldGuide.xls` | Merged heading, cross-sheet formula and cached result, defined-name formula and cache, conditional formatting, and whole-number validation |
| `FieldGuide.ppt` | Slide master text and title/content layout, grouped shapes, table, a SmartArt diagram with the node “Review”, and a timed fade through black. The binary file carries a picture preview, which the converter preserves and reports as a loss of editability. |

Set the corresponding desktop COM switch to `1` and run `Build/New-ExtendedLegacyOracle.ps1` with `-Product Word`, `-Product Excel`, or `-Product PowerPoint` and an output directory. The script starts a fresh application instance and reopens its own output. The tests use the checked-in files without starting Office.
