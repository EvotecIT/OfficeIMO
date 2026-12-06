# Windows Excel formula review evidence

These six workbooks were created and saved by Windows desktop Excel. They cover
[LET #4257](https://github.com/EvotecIT/OfficeIMO/pull/4257),
[LAMBDA #4261](https://github.com/EvotecIT/OfficeIMO/pull/4261),
[spill references #4256](https://github.com/EvotecIT/OfficeIMO/pull/4256),
[spill replanning #4265](https://github.com/EvotecIT/OfficeIMO/pull/4265), and
[3D references #4262](https://github.com/EvotecIT/OfficeIMO/pull/4262).
The source base is `3addce8c9aa6b008b24eea23733082c0b01c8d6d`.

## Read the evidence

[observations.json](evidence/observations.json) records the exact input and
acceptance of every `Range.Formula2` or name assignment, HRESULTs for rejected
inputs, and the post-`CalculateFullRebuild` Excel formula, display, and spill
address and dimensions. Each `savedXlsx` record contains the original file's
SHA-256, ordered sheets, worksheet dimensions, cell and formula attributes,
untouched formula text and `v` text, shared string resolution, defined names,
and dynamic-array metadata. Join probes to saved cells by sheet and address.
An empty cell `type` means Excel omitted the OOXML `t` attribute. For example
`b` with `v="0"` is Boolean false, `e` is an error, and `str` is a
string result.

The producer was Microsoft 365 Excel x64, version `16.0`, build `20625`,
installed product and executable version `16.0.20625.20142`, calculation
version `191029`. The Excel executable had a valid Microsoft Corporation
Authenticode signature. The report includes the executable SHA-256 and signer
thumbprint.

## Review observations

| Workbook and cells | Observed boundary |
| --- | --- |
| [let.xlsx](evidence/let.xlsx), LET Aggregates | SUM / AVERAGE / COUNT agree across an outer aggregate consuming LET, the direct argument, and aggregation inside LET. Scalar numeric text gives `8 / 8 / 1` and scalar TRUE gives `1 / 1 / 1`. One-cell text and Boolean arrays, and references to text or Boolean cells, give `0 / #DIV/0! / 0`. One-cell numeric arrays and numeric references give `2 / 2 / 1`. The mixed array and mixed reference give `6 / 3 / 2`. |
| LET Aggregates, rows 16–24 | Excel rejects all 30 literal double-brace submissions such as `=SUM(LET(bound,{{"8"}},bound))` with `0x800A03EC`. The single-brace one-cell array controls are accepted. |
| LET Shape, B1:G11 | ROWS / COLUMNS produce `1 / 1` for scalar and one-cell computed cases, `2 / 3` for the computed rectangular arrays, and `3 / 2` for the reference containing blanks and an error. Scalar `NA()` propagates `#N/A`. A reference to the cell containing `#N/A` gives `1 / 1`. A literal invalid reference propagates `#REF!`. |
| LET Comparisons, B1:B7 and spill children | True-blank `A1=""` and `1=1` both save scalar Boolean TRUE. The row-vector comparison spills TRUE / FALSE into `B3:C3`. Numeric and Boolean one-cell comparison operands retain single-cell array geometry in `B4` and `B5`. The raw numeric one-cell array at `B6` has a numeric cache and the raw Boolean one at `B7` has a Boolean cache. |
| [lambda.xlsx](evidence/lambda.xlsx), LAMBDA Aggregates | Inline and defined-name calls agree. SEQUENCE returns a 2×2 spill and aggregates to `10 / 2.5 / 4`. Numeric text returns a string and aggregates to `8 / 8 / 1`. One-cell text and Boolean arrays produce `0 / #DIV/0! / 0`. A one-cell numeric array gives `2 / 2 / 1`. |
| LAMBDA Closures and Callable Alone | Inline, named-factory and stored-defined-name calls return `7`. Two independent inline captures return `20`. The three callable-only cells display `#CALC!` live and save error caches of `#VALUE!`. The workbook also stores the callable definition `NamedAddFive`, which returns `7` when invoked with `2`. |
| [spill-order.xlsx](evidence/spill-order.xlsx) | Workbook order is `Dependents`, then `Source`. Source D1 is absent from the worksheet XML. Source A1:A2 caches `12, 13` and B1:B2 caches `1, 2`. Dependents A1 caches `3` with saved formula `SUM(_xlfn.ANCHORARRAY(Source!B1))`. |
| [3d-original.xlsx](evidence/3d-original.xlsx) and deletion variants | Excel accepts `=SUM('Sheet1:Sheet3'!A1:'Sheet1:Sheet3'!C3)` and caches `#VALUE!`. The ordinary 3D range caches `666`. Deleting [Sheet1](evidence/3d-delete-first.xlsx) rewrites both qualifiers to `Sheet2:Sheet3` and gives `555` in the ordinary range control. Deleting [Sheet3](evidence/3d-delete-last.xlsx) independently rewrites both qualifiers to `Sheet1:Sheet2` and gives `333` in that control. The repeated-qualified formula retains the `#VALUE!` cache in both cases. |

## Regenerate

Run from this directory on Windows with English desktop Excel supporting
Formula2, LET, LAMBDA, and dynamic arrays. The script starts a hidden Excel
process, verifies its binary signature, and closes the process it owns.

```powershell
powershell -NoProfile -STA -File .\New-ExcelFormulaReviewOracle.ps1 -OutputDirectory .\replay
```

Use a new output directory. The script uses the installed Excel list separator
in `Names.Add(RefersToLocal)`. It reads XLSX ZIP members after Excel closes.
Excel writes fresh document and ZIP timestamps, so use the report's hashes to
identify each run's files and compare the observations across runs.
