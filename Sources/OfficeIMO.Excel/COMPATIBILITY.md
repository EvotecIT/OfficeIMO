# OfficeIMO.Excel compatibility

This matrix describes the current workbook contract. “Partial” means useful behavior exists with an explicit preservation, mutation, rendering, or interoperability boundary.

## Formats

| Format | Current contract | Boundary |
| --- | --- | --- |
| XLSX/XLSM/XLTX/XLTM | Native create, load, inspect, edit, preserve, and save through the normal `ExcelDocument` surface | Unknown or preservation-sensitive package parts are reported before edit-heavy workflows |
| XLS | First-party BIFF8 import, supported native cell/style/formula and worksheet lifecycle editing, chart/VBA preservation, guarded XLS/XLSX conversion, package security, XOR/classic RC4/RC4 CryptoAPI password-to-open import and classic RC4/CryptoAPI preservation output | Native records and compound streams are preserved within the documented edit subset; arbitrary chart, pivot, VBA/OLE and signature authoring remain outside it |
| Raw XLS (BIFF2–4), XLW (BIFF4 workbook) | Bounded worksheet import and XLSX conversion through the ordinary Excel loader. Retains typed cells, supported local-reference/function expressions and typed caches, XF/font/palette styling and inheritance, row/column geometry, and BIFF4 workbook sheet names and order. | Unsupported expressions retain their original result with cell-level loss findings. Defined names, shared/array formula groups, workbook links, charts, macro sheets and unprojected records remain diagnosed omissions. Heights above 409 points and widths above 255 characters are bounded with layout-loss findings; authored zero column widths report their fallback to editable defaults. Numeric zero row heights and explicit visibility are retained. Supported character-unit widths are retained; physical widths with differing per-sheet default fonts are unqualified. Encrypted early BIFF, external workspaces, and early binary output are outside this profile. |
| XLSB | First-party BIFF12 import, supported native writer subset, byte-identical unchanged save, native cell/style/formula and worksheet lifecycle editing, chart/VBA preservation, Agile password-to-open output, and XLSB-to-XLSX conversion | Unsupported mutations and save-time transforms fail before output; XLSX bytes are never mislabeled as XLSB |
| XML Spreadsheet 2003 | `Load` recognizes the file by content and `Save` writes it for a `.xml` path or `ExcelFileFormat.SpreadsheetMl2003`, over the existing workbook model | Typed cells, ordinary formulas/caches, inherited styles, supported rich text, column/merge geometry, scoped names, comments, links, ordinary print/view settings and selected protection flags. Font metrics and native font-colour limits are diagnosed; unsupported workbook features remain explicit. |

The detailed legacy contracts are documented in [XLS/XLSX compatibility](../../Docs/officeimo.excel.legacy-xls-compatibility.md) and [Word/Excel interoperability](../../Docs/officeimo.word-excel-interoperability.md).

XML Spreadsheet column widths use point units. Automatic conversion uses whole-pixel default-font metrics at 96 DPI and reports an approximation, including when the font is installed. Native Excel can rasterize the Normal font at a different window DPI and display a different physical width. Point dimensions are quantized to the 96-DPI pixel grid before storage in XLSX character units. `DefaultFontMaximumDigitWidth` accepts an explicit measured advance for the receiving environment. Exact native physical-width qualification remains open in the [roadmap](../../Docs/ROADMAP.md#document-format-depth).

## Workbook capabilities

| Area | Status | Current contract and boundary |
| --- | --- | --- |
| Create/load/save | Supported | File, byte, and caller-owned stream workflows share deterministic lifecycle behavior; remote HTTPS loading uses explicit limits and detached save semantics |
| Typed reads | Supported | Rows, streaming rows, objects, dictionaries, `DataTable`, and range projections with deterministic header matching and ambiguity diagnostics |
| Large-workbook generation and editing | Supported for documented shapes | Direct data paths, automatic eligible package writers, deferred AutoFit saves, streaming reads, file-backed Open XML editing, budgets, and cancellation are described in the [large-workbook guide](../../Docs/officeimo.excel.large-workbook-guidance.md) |
| Structural edits | Supported with ownership guards | Transactional row, column, and cell shifts plus copy, move, and transpose expose bounded dry-runs, rollback, and package diagnostics; unsafe array, pivot, table, and worksheet-boundary conflicts fail before commit |
| Worksheet copy and workbook merge | Supported with a documented part set | `CopyWorksheet`, package-mode `CopyWorksheetFrom`, and package-mode `MergeWorkbookFrom` copy worksheet XML, styles, tables, referenced names, and in-cell images, and clone drawings (images, charts with their style and embedded-data parts, shapes), legacy comments with their VML, threaded comments with the workbook people they reference, header/footer VML, background pictures, and external hyperlinks. Copied VML shapes and threaded comments get workbook-unique ids, and chart series move to the copied sheet. Chart references to sheets that are not copied keep their source sheet names. OLE objects, form controls, pivot tables, query tables, slicers, timelines, custom properties, and printer settings are removed from the copy. Every route also copies the sheet's print area and print titles, including dynamic ones and the names they use, and counts them against `MaxDefinedNames` and `MaxDefinedNameCharacters`. Values mode copies cell values, tables and the sheet layout: sheet properties and views, default sizes, column definitions, row heights and visibility, merged cells, conditional formats, data validations, print options, page margins and setup, headers and footers, and page breaks, with column, row and conditional-format styles merged into the target stylesheet and the defined names those rules use copied as names of the new sheet. Like package mode, a values copy whose rules or their names reference another workbook fails unless `CopyExternalWorkbookReferences` is set, which copies the links and renumbers the references. Copied sheet views keep only the workbook windows the target has. Formulas carried by a copy, in cells, rules, thresholds, validations, tables, print settings and defined names, are rewritten token by token: sheet, table and external-workbook references follow the copy, while string literals stay unchanged. Theme and indexed colors in tab colors, color scales and data bars, like those in copied styles, keep their source appearance when the target's theme or palette differs. Values mode omits cell formatting, formulas, worksheet AutoFilters (tables keep theirs), protection, hyperlinks and relationship-backed features other than tables. `MergeWorkbookFrom` names each imported worksheet from `TargetSheetNames` or `SheetNamePrefix` and rewrites formulas, table formulas, validations, conditional formats, internal hyperlinks, chart series, and copied names from each source sheet name directly to its target name, so a target name may reuse another source sheet's name. Imported worksheets drop their source tab selection, leaving only the active worksheet selected. Every copy, in both modes, keeps its source worksheet's hidden or very hidden state. When a copy leaves the active worksheet hidden, the first visible worksheet becomes active, and a copy that would leave no visible sheet is shown. `MergeWorkbookFrom` applies both rules once, after all worksheets are imported |
| Tables, names, filters, validation, and formatting | Broad | Table schema/resize, AutoFilter state and criteria, reference-aware names, range algebra, named styles, conditional formatting, views, print state, allowed-edit regions, ignored errors, and sparkline lifecycles have public read/mutate/remove paths |
| Charts | Broad authoring, bounded imported mutation | Common, 3-D, radar, stock, surface, combo, and dashboard charts are available; native ChartEx supports funnel, waterfall, box-and-whisker, treemap, and sunburst creation plus title, layout, placement, and OfficeIMO-authored data updates while preserving unknown imported siblings |
| Pivot tables and interactions | Broad native subset | Worksheet-source pivots cover common fields, layouts, values, grouping, filters, calculated fields, styles, shared-cache-aware source updates, refresh metadata, and native slicer/timeline views for supported PivotTable fields; unsupported imported interaction markup remains preserved |
| Query-backed tables | Guarded native subset | Native connection/query-table chains can be authored, inspected, refreshed, detached, and structurally remapped; execution requires a caller-provided host, explicit policy, bounded result materialization, cancellation, and separate opt-in for imported commands |
| Formulas | Broad authoring/inspection, bounded evaluation | One syntax tree owns A1/R1C1 conversion and reference rewriting across formula-bearing structures; inspection distinguishes authored, cached, evaluated, dirty, deferred, unsupported, and dynamic-array state; unsupported calculations remain intact for Excel |
| Templates | Broad | Typed marker binding, repeating/optional rows and sheets, Custom XML/content-control mapping, floating and native in-cell images, diagnostics, and preservation-aware relationship cloning are available; unowned imported relationship graphs remain capability-diagnosed |
| Comments and collaboration | Partial | Legacy comments and common threaded-comment read/update/resolve/remove workflows are supported; complete collaboration authoring semantics are not claimed |
| Macros and embedded payloads | Inspect/preserve/manage | VBA, package, OLE, and ActiveX payloads can be inventoried, hashed, extracted, attached/replaced/removed through bounded package operations; OfficeIMO does not execute VBA or provide a full OLE/ActiveX editor |
| Protection and encryption | Broad | OOXML password encryption plus supported legacy password import are separate from worksheet/workbook protection; permission fidelity remains format-specific |
| Hidden data and personal information | Supported | `InspectHiddenData` and `RemoveHiddenData` cover properties, notes, threaded comments and persons, hidden sheets, rows, columns and names (opt-in), cached external-link values, custom XML, image metadata and printer settings. External workbook and pivot source paths are reported and retained; see the [hidden data support matrix](../../Docs/officeimo.hidden-data-support-matrix.md) |
| Feature inspection and preflight | Supported | `InspectFeatures()`, `Can`, `EnsureCan`, capability diagnostics, repair hints, and preservation reports route reads, calculation, edits, templates, rendering, and save workflows explicitly |

## Formula evaluator

`ExcelDocument.Calculate()` and `ExcelSheet.Calculate()` evaluate the reporting-oriented subset below and write cached results. This is not a complete Excel calculation engine: unsupported formulas remain in the workbook and can be delegated to Excel through recalculation settings. Custom application functions can be registered through `ExcelCalculationOptions`.

| Family | Built-in functions |
| --- | --- |
| Aggregation | `SUM`, `AVERAGE`, `AVERAGEA`, `MIN`, `MINA`, `MAX`, `MAXA`, `COUNT`, `COUNTA`, `COUNTBLANK`, `SUBTOTAL`, `PRODUCT`, `AGGREGATE` |
| Conditional aggregation | `COUNTIF`, `SUMIF`, `AVERAGEIF`, `COUNTIFS`, `SUMIFS`, `AVERAGEIFS`, `MINIFS`, `MAXIFS` |
| Statistics and reporting | `MEDIAN`, `LARGE`, `SMALL`, `MODE.SNGL`, `MODE`, `GEOMEAN`, `HARMEAN`, `AVEDEV`, `DEVSQ`, `SUMXMY2`, `SUMX2MY2`, `SUMX2PY2`, `SUMSQ`, `SUMPRODUCT`, `STDEV.S`, `STDEV.P`, `VAR.S`, `VAR.P`, `PERCENTILE.INC`, `PERCENTILE.EXC`, `QUARTILE.INC`, `QUARTILE.EXC`, `PERCENTRANK.INC`, `PERCENTRANK.EXC`, `RANK.EQ`, `RANK.AVG`, `COVAR`, `COVARIANCE.P`, `COVARIANCE.S`, `CORREL`, `SLOPE`, `INTERCEPT`, `RSQ`, `FORECAST.LINEAR`, `STDEV`, `STDEVP`, `VAR`, `VARP`, `PERCENTILE`, `QUARTILE`, `PERCENTRANK`, `RANK`, `FORECAST`, `FREQUENCY`, `MODE.MULT`, `PEARSON`, `STEYX`, `STANDARDIZE`, `FISHER`, `FISHERINV`, `PHI`, `GAUSS`, `CONFIDENCE.NORM`, `CONFIDENCE.T`, `CONFIDENCE`, `GAMMA`, `GAMMALN`, `GAMMALN.PRECISE`, `PROB` |
| Distributions | `NORM.DIST`, `NORM.INV`, `NORM.S.DIST`, `NORM.S.INV`, `T.DIST`, `T.DIST.2T`, `T.DIST.RT`, `T.INV`, `T.INV.2T`, `CHISQ.DIST`, `CHISQ.DIST.RT`, `CHISQ.INV`, `CHISQ.INV.RT`, `NORMDIST`, `NORMINV`, `NORMSDIST`, `NORMSINV`, `TDIST`, `TINV`, `CHIDIST`, `CHIINV`, `BINOM.DIST`, `BINOMDIST`, `POISSON.DIST`, `POISSON`, `EXPON.DIST`, `EXPONDIST`, `LOGNORM.DIST`, `LOGNORMDIST`, `LOGNORM.INV`, `LOGINV`, `BETA.DIST`, `BETA.INV`, `BETADIST`, `BETAINV`, `GAMMA.DIST`, `GAMMA.INV`, `GAMMADIST`, `GAMMAINV`, `WEIBULL.DIST`, `WEIBULL`, `F.DIST`, `F.DIST.RT`, `F.INV`, `F.INV.RT`, `FDIST`, `FINV` |
| Financial | `PMT`, `IPMT`, `PPMT`, `PV`, `FV`, `NPER`, `NPV`, `RATE`, `IRR`, `XIRR`, `XNPV`, `EFFECT`, `NOMINAL`, `RRI`, `PDURATION`, `FVSCHEDULE`, `COUPNCD`, `COUPPCD`, `COUPNUM`, `COUPDAYBS`, `COUPDAYSNC`, `COUPDAYS`, `SLN`, `SYD`, `DDB`, `DB`, `VDB`, `CUMIPMT`, `CUMPRINC`, `MIRR`, `DOLLARDE`, `DOLLARFR`, `ISPMT`, `TBILLEQ`, `TBILLPRICE`, `TBILLYIELD`, `DISC`, `INTRATE`, `RECEIVED`, `PRICEDISC`, `YIELDDISC`, `PRICEMAT`, `YIELDMAT`, `PRICE`, `YIELD`, `DURATION`, `MDURATION` (`COUPDAYS` supports bases 0, 2, 3 and 4) |
| Lookup and reference | `VLOOKUP`, `HLOOKUP`, `XLOOKUP`, `LOOKUP`, `INDEX`, `MATCH`, `XMATCH`, `OFFSET`, `INDIRECT`, `ADDRESS`, `ROW`, `COLUMN`, `ROWS`, `COLUMNS`, `GETPIVOTDATA`, `HYPERLINK`, `AREAS`, `SHEET`, `SHEETS` |
| Arrays | `SEQUENCE`, `FILTER`, `SORT`, `SORTBY`, `UNIQUE`, `TRANSPOSE`, `MMULT`, `VSTACK`, `HSTACK`, `TEXTSPLIT`, `TAKE`, `DROP`, `CHOOSECOLS`, `CHOOSEROWS`, `TOCOL`, `TOROW`, `WRAPROWS`, `WRAPCOLS`, `EXPAND`, `TRIMRANGE` |
| Mathematics | `ABS`, `SIGN`, `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `MROUND`, `TRUNC`, `INT`, `CEILING.MATH`, `FLOOR.MATH`, `CEILING`, `FLOOR`, `POWER`, `SQRT`, `LN`, `LOG10`, `EXP`, `PI`, `RADIANS`, `DEGREES`, `MOD`, `LOG`, `EVEN`, `ODD`, `FACT`, `COMBIN`, `GCD`, `LCM`, `RAND`, `RANDBETWEEN`, `RANDARRAY`, `QUOTIENT`, `FACTDOUBLE`, `SQRTPI`, `CEILING.PRECISE`, `FLOOR.PRECISE`, `ISO.CEILING`, `SIN`, `COS`, `TAN`, `ASIN`, `ACOS`, `ATAN`, `ATAN2`, `SINH`, `COSH`, `TANH`, `ASINH`, `ACOSH`, `ATANH`, `COT`, `COTH`, `CSC`, `CSCH`, `SEC`, `SECH`, `ACOT`, `ACOTH` |
| Date and time | `DATE`, `TIME`, `DATEVALUE`, `TIMEVALUE`, `TODAY`, `NOW`, `YEAR`, `MONTH`, `DAY`, `HOUR`, `MINUTE`, `SECOND`, `DATEDIF`, `YEARFRAC`, `EDATE`, `EOMONTH`, `DAYS`, `DAYS360`, `WEEKDAY`, `WEEKNUM`, `ISOWEEKNUM`, `NETWORKDAYS`, `WORKDAY`, `WORKDAY.INTL`, `NETWORKDAYS.INTL` |
| Logical and information | `IF`, `IFS`, `SWITCH`, `CHOOSE`, `ISBLANK`, `ISNUMBER`, `ISTEXT`, `ISERROR`, `ISERR`, `ISNA`, `ISFORMULA`, `AND`, `OR`, `NOT`, `IFERROR`, `IFNA`, `TRUE`, `FALSE`, `NA`, `N`, `TYPE`, `ERROR.TYPE`, `ISLOGICAL`, `ISNONTEXT`, `ISREF`, `ISEVEN`, `ISODD`, `XOR` |
| Text | `CONCAT`, `CONCATENATE`, `TEXT`, `TEXTJOIN`, `TEXTBEFORE`, `TEXTAFTER`, `FORMULATEXT`, `LEFT`, `RIGHT`, `MID`, `LEN`, `TRIM`, `UPPER`, `LOWER`, `PROPER`, `SUBSTITUTE`, `FIND`, `SEARCH`, `VALUE`, `EXACT`, `REPT`, `CLEAN`, `T`, `UNICHAR`, `UNICODE`, `NUMBERVALUE`, `REPLACE`, `CHAR`, `CODE`, `REGEXTEST`, `REGEXEXTRACT`, `REGEXREPLACE` |
| Names and lambdas | `LET`, `LAMBDA`, `ISOMITTED`, `MAP`, `REDUCE`, `SCAN`, `BYROW`, `BYCOL`, `MAKEARRAY` |
| Engineering | `BIN2DEC`, `BIN2HEX`, `BIN2OCT`, `DEC2BIN`, `DEC2HEX`, `DEC2OCT`, `HEX2BIN`, `HEX2DEC`, `HEX2OCT`, `OCT2BIN`, `OCT2DEC`, `OCT2HEX`, `BITAND`, `BITLSHIFT`, `BITOR`, `BITRSHIFT`, `BITXOR`, `ERF`, `ERFC`, `ERF.PRECISE`, `ERFC.PRECISE`, `DELTA`, `GESTEP` |
| Database | `DAVERAGE`, `DCOUNT`, `DCOUNTA`, `DGET`, `DMAX`, `DMIN`, `DPRODUCT`, `DSTDEV`, `DSTDEVP`, `DSUM`, `DVAR`, `DVARP` |

The evaluator handles whole-column and whole-row references, array arithmetic and comparisons, functions calculated for every element of an array argument in array formulas, spill references, and implicit intersection in ordinary ones. Dependency chains can have any length, and a formula that can't be calculated keeps its cached value. It defers a dependent calculation when spill ownership remains unresolved. It resolves supported structured table selectors and rewrites references when a worksheet is deleted. When iterative calculation is enabled, it evaluates supported direct self-references and bounded circular groups. Volatile formulas share a time snapshot during a recalculation pass. Function-specific argument shapes, coercion, and array behavior follow the cases covered by the formula tests.

`SUBTOTAL` leaves out the rows its worksheet or table filter hides and, for codes 101 to 111, the rows hidden by hand; a row hidden inside the range of an active filter counts as filtered. `COUNTIF` and the related functions tell text, numbers, blanks and errors apart like Excel. Approximate lookups search by halves, so an unsorted list gives the same row as Excel. References combine with the range (`:`), intersection (space) and union (`,`) operators; a union that holds `IFS`, `SWITCH` or `XLOOKUP`, or an `IF` or `CHOOSE` that tests a range, stays uncalculated. A relative reference in a defined name moves with the cell that uses the name. `FORMULATEXT` shows formulas as typed in Excel. `GETPIVOTDATA` keeps the stored value for its older two-argument text form and for `.xls` pivot tables that aren't imported.

`INDIRECT` reads A1 and R1C1 text, sheet-qualified references and defined names; whole-row and whole-column text and names the workbook lacks stay uncalculated. Distribution functions take numeric arguments only and truncate the degrees of freedom. `LOOKUP` searches like `VLOOKUP`'s approximate mode, so its input must be sorted ascending. `SORTBY` uses `SORT`'s qualified key collation. `SetArrayFormula` writes the Excel compatibility prefix for `SEQUENCE`, `FILTER`, `SORT` and `UNIQUE` only; workbooks authored with `SORTBY`, `VSTACK`, `HSTACK`, `TEXTSPLIT` or the `NORM`, `T` and `CHISQ` functions are calculated here but not yet stored with the prefix Excel expects.

### Functions not yet calculated

Formulas using these functions keep their cached value for Excel to recalculate. Each group is ordered by how often reporting workbooks use it, most used first.

| Family | Not yet calculated |
| --- | --- |
| Lookup and reference | `CELL`, `INFO`, `GROUPBY`, `PIVOTBY` |
| Text | `FIXED`, `DOLLAR`, `VALUETOTEXT`, `ARRAYTOTEXT`, `LEFTB`, `RIGHTB`, `MIDB`, `LENB`, `FINDB`, `SEARCHB`, `REPLACEB`, `ASC`, `DBCS`, `PHONETIC`, `BAHTTEXT` |
| Statistics | `STDEVA`, `STDEVPA`, `VARA`, `VARPA`, `TRIMMEAN`, `KURT`, `SKEW`, `SKEW.P`, `TREND`, `GROWTH`, `LINEST`, `LOGEST`, `FORECAST.ETS`, `FORECAST.ETS.CONFINT`, `FORECAST.ETS.SEASONALITY`, `FORECAST.ETS.STAT`, `BINOM.DIST.RANGE`, `BINOM.INV`, `HYPGEOM.DIST`, `NEGBINOM.DIST`, `T.TEST`, `Z.TEST`, `F.TEST`, `CHISQ.TEST`, `PERMUT`, `PERMUTATIONA`, `HYPGEOMDIST`, `NEGBINOMDIST`, `CRITBINOM`, `TTEST`, `ZTEST`, `FTEST`, `CHITEST` |
| Mathematics and trigonometry | `COMBINA`, `MULTINOMIAL`, `SERIESSUM`, `MDETERM`, `MINVERSE`, `MUNIT`, `ROMAN`, `ARABIC`, `BASE`, `DECIMAL` |
| Financial | `COUPDAYS` with actual/actual basis, `ACCRINT`, `ODD*`, `AMOR*` |
| Engineering | `CONVERT`, `BESSELI`, `BESSELJ`, `BESSELK`, `BESSELY`, `COMPLEX` and the `IM*` functions |
| Outside headless calculation | `WEBSERVICE`, `FILTERXML`, `ENCODEURL`, `RTD`, `IMAGE`, `TRANSLATE`, `DETECTLANGUAGE`, `COPILOT`, `PY`, `STOCKHISTORY`, `CUBE*`, `CALL`, `REGISTER.ID`, `EUROCONVERT` |

## Image and PDF export

Range, worksheet, and workbook export uses shared `OfficeIMO.Drawing` primitives for PNG, JPEG, TIFF, WebP, and SVG output. The Excel adapter owns worksheet geometry, print areas, page breaks, headers/footers, cells, comments, images, charts, shapes, conditional formatting, and sparklines. Unsupported or approximate layout remains in export diagnostics; OfficeIMO does not claim to reproduce the Microsoft Excel layout engine.

PDF output uses the Excel print model and the shared PDF/Drawing owners. Route evidence and fidelity states are generated in the [PDF conversion support matrix](../../Docs/officeimo.pdf-conversion-support-matrix.md).

## Security and preservation

`ExcelLoadOptions.PackageSecurity` applies shared limits and policy to Open XML, XLSB, and compound XLS inputs before parsing. Secure defaults retain compatible active content within structural limits; untrusted defaults reject active and external content. Typed findings identify the rejecting rule and part.

Unknown or preservation-sensitive content is inspected before mutation. Relationship-backed drawings, workbook structures, charts, modern-chart parts, pivot/query metadata, and template bindings are retained through load/clone/edit/save paths covered by the package-preservation corpus. A successful save is not treated as evidence that every feature became editable.

Native XLS and XLSB saves retain supported imported chart sheets, embedded charts,
and inert or active VBA carriers through the documented cell, formula, style and
worksheet lifecycle edits. Macro/dialog sheet kinds, signed VBA host changes and
other unsupported mutations can still block saving before destination changes.
VBA execution and arbitrary chart or macro authoring are outside this contract.

Password-to-open XLS import supports the documented XOR, classic RC4 and RC4
CryptoAPI variants. `SaveEncrypted` writes native XLS using classic RC4, retaining
CryptoAPI for imported protected auxiliary entries,
native XLSB using Agile package encryption, and encrypted Open XML workbooks.
Retained XLS pivot caches and revision logs are encrypted under the native stream
rules. Encrypted-property input is accepted by native Excel. The
[native encryption corpus](../OfficeIMO.TestAssets/Documents/ExcelNativeEncryptionCorpus/README.md)
qualifies import, cell/formula editing and password rotation of a Mac Excel-produced
CryptoAPI XLS with an embedded XLSX package, including native SaveAs readbacks.
Native-producer encrypted summary properties remain an explicit evidence gap;
Mac Excel saves those properties in plaintext.

## Performance evidence

The [benchmark website](https://officeimo.com/benchmarks/) is the current cross-library evidence surface. Results remain separated by workload, format, operating system, runtime, run mode, validation contract, and source provenance. The package README does not embed a historical single-machine ranking.

## Validation

- [Excel tests](../OfficeIMO.Excel.Tests)
- [Office interoperability gate](../../Build/Test-OfficeInteroperabilityGate.ps1)
- [Large-workbook guidance](../../Docs/officeimo.excel.large-workbook-guidance.md)
- [Benchmark harness](../OfficeIMO.Excel.Benchmarks/README.md)
- [Image export capability matrix](../../Docs/officeimo.image-export-capability-matrix.md)
