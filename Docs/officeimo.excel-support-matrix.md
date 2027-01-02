# OfficeIMO Excel support matrix

Last reviewed: 2026-12-08

This matrix lists what `OfficeIMO.Excel` does with each SpreadsheetML capability in `.xlsx`, `.xlsm`, `.xltx` and `.xltm` workbooks. It covers the engine's own package layer; no Open XML SDK or Office installation is involved. A cell reads `Yes` only when a test or a runnable example exercises that operation. The [compatibility matrix](../Sources/OfficeIMO.Excel/COMPATIBILITY.md) covers XLS, XLSB and XML Spreadsheet 2003, and the [Excel guide](officeimo.excel-guide.md) shows the APIs with examples.

Columns:

- **Create**: the public API writes the feature into a new or loaded workbook.
- **Read**: a typed API exposes the feature on a loaded workbook.
- **Edit**: the public API changes or removes an existing instance.
- **Preserve**: the feature survives load and save unchanged when the caller doesn't touch it.

`Partial` means a useful subset with the limit named in the last column. `No` means there is no public API for that operation.

## Cells and formatting

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Numbers, text, booleans | Yes | Yes | Yes | Yes | `ExcelCell.Value(...)`, `SetValues`, `GetValue`/`TryGetValue`. Integers beyond 15 digits use an exact text path. |
| Dates and times | Yes | Yes | Yes | Yes | `DateTime`, `DateOnly`, `TimeOnly`, `TimeSpan` and `DateTimeOffset` with automatic number formats; 1900 and 1904 date systems. Offsets before the epoch are written as text. |
| Error values | Yes | Yes | Yes | Yes | `SetError` with `ExcelErrorCode`. `#SPILL!` and `#CALC!` rich-value errors are read from cell metadata. |
| Rich text runs | Yes | Yes | Yes | Yes | `SetRichText`, `GetRichText`, `ExcelRichTextRun`. |
| Inline strings | Partial | Yes | Yes | Yes | The writer chooses shared or inline strings; there is no switch to force inline storage. |
| Number formats | Yes | Yes | Yes | Yes | `SetNumberFormat` with built-in IDs or custom codes. The built-in table maps IDs 0–4, 9–22, 27, 30, 36–40 and 45–49; the locale-dependent IDs 5–8 and 41–44 aren't mapped. |
| Fonts | Yes | Yes | Yes | Yes | Family, size, bold, italic, underline, strikethrough, colour, superscript and subscript on cells and ranges; `GetStyle()` returns `ExcelCellStyleInfo`. |
| Fills | Yes | Yes | Yes | Yes | Solid fills and all 19 pattern fills, with pattern and background colours, through `FillColor(color, pattern, patternColor)` and `ExcelStyleDefinition.FillPattern`/`PatternColor`; linear gradients through `GradientFill`. Path gradients are read and preserved but can't be authored. |
| Borders | Yes | Yes | Yes | Yes | `SetBorder` and `SetDiagonalBorder` per edge. |
| Alignment, wrap, shrink, rotation | Yes | Yes | Yes | Yes | Horizontal and vertical alignment, `SetWrapText`, `SetShrinkToFit`, `SetTextRotation` (0–180 and stacked). |
| Indent | Yes | Yes | Yes | Yes | `Indent(0-250)` on cells and ranges and `ExcelStyleDefinition.Indent`; read through `ExcelCellStyleInfo.Indent`. Indenting text that has no horizontal alignment aligns it left, as Excel does. |
| Named cell styles | Yes | Yes | Yes | Yes | `DefineNamedStyle`, `GetNamedStyles`, `RemoveNamedStyle`, `ApplyNamedStyle`. `ExcelStyleDefinition` covers font, fill colour and pattern, per-side and diagonal borders, alignment, indent, wrap, protection and number format. |
| Cell locked and formula hidden | Yes | Yes | Yes | Yes | `Locked(bool)` and `FormulaHidden(bool)` on cells and ranges, and `ExcelStyleDefinition.Locked`/`FormulaHidden` for named and tabular styles; read through `ExcelCellStyleInfo.Locked`/`FormulaHidden`. They take effect once the sheet is protected. |

## Formulas and calculation

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Formulas | Yes | Yes | Yes | Yes | `SetFormula`, `GetFormulaText`, `GetFormulaCells`, `InspectFormulas`, `SearchFormulas`. A1 and R1C1 share one syntax tree, which also rewrites references after structural edits. |
| Shared formulas | No | Yes | Partial | Yes | Read as expanded formulas and kept as written. Structural edits materialize them when they need to; the API never writes new shared formulas. |
| Legacy array formulas | Yes | Yes | Yes | Yes | `SetArrayFormula`, `ClearArrayFormula`, `ExcelFormulaArrayInfo`. |
| Dynamic arrays and spills | Yes | Yes | Yes | Yes | `SetDynamicArrayFormula`; recalculation resizes spill ranges and reports blocked spills. |
| Newer functions | Yes | Yes | Yes | Yes | `_xlfn.` and `_xlws.` prefixes, `@`, `#`, optional `LAMBDA` parameters and function names given in place of a lambda are written the way Excel stores them. |
| Calculation engine | Yes | n/a | n/a | n/a | `Calculate`, `Calculate` and custom functions through `ExcelCalculationOptions`. 501 functions are evaluated, including `LET`, `LAMBDA` and its helpers, dynamic arrays and array shaping, `GROUPBY` and `PIVOTBY` with Excel's spill layout, totals, subtotals, sorting, filters and `PERCENTOF`, lookup, text, statistics with the compatibility names, regression (`LINEST`, `LOGEST`, `TREND`, `GROWTH`), the `FORECAST.ETS` functions where the season is given or clear, matrices, trigonometry, engineering with complex numbers, `CONVERT` and Bessel functions, database functions, and the financial functions including odd-period bonds and depreciation. Results are checked against workbooks calculated by Excel. Functions that need a connection, add-in or host, such as `CUBE*`, `WEBSERVICE`, `RTD`, `INFO` and `CELL`, aren't evaluated; those formulas and `FORECAST.ETS` with an [unclear season or dates](officeimo.excel-guide.md#formula-inspection-and-calculation-policy) keep their cached values. `GROUPBY` and `PIVOTBY` also keep cached values for keys whose order depends on locale collation and for `PIVOTBY` column totals over several value columns with one function. |
| Calculation chain | n/a | n/a | n/a | Yes | Kept byte-identical on an untouched save and updated when formula edits require it. |
| Recalculate on open | Yes | Partial | Yes | Yes | Calculation properties and full-calculation-on-load requests. |
| Defined names | Yes | Yes | Yes | Yes | `SetNamedRange`, `SetNamedFormula`, `GetNamedRange`, `GetAllNamedRanges`, `RemoveNamedRange`, rename; workbook and sheet scope, hidden names. |

## Worksheet structure and views

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Merged cells | Yes | Yes | Yes | Yes | `ExcelRange.Merge`, `Unmerge`, `GetMergedRanges`. |
| Row heights and column widths | Yes | Yes | Yes | Yes | Per row and column plus sheet defaults; widths use the workbook's default-font grid. |
| Hidden rows and columns | Yes | Yes | Yes | Yes | `SetRowHidden`, `SetColumnHidden`. |
| Outline grouping | Yes | Yes | Yes | Yes | `GroupRows`, `GroupColumns`, outline levels and summary positions. |
| AutoFit | Yes | n/a | Yes | n/a | Rows and columns, measured with font metrics; results can differ slightly from Excel's own measurement. |
| Insert and delete rows, columns and cells | Yes | n/a | Yes | n/a | Formulas, names, tables, validation, conditional formatting, charts and pivots are remapped. `Plan*` methods dry-run the change; conflicts with pivots, arrays or tables fail before anything is written. |
| Copy, move and transpose ranges | Yes | n/a | Yes | n/a | `CopyTo`, `MoveTo`, `TransposeTo`, with relative references translated. |
| Sort a range | Yes | n/a | Yes | n/a | `SortByColumn` on ranges and tables sorts the cells physically. |
| Find and replace | Yes | n/a | Yes | n/a | `FindFirst`, `ReplaceAll`, `Find` over values; formats aren't searched. |
| Add, delete, rename and reorder sheets | Yes | Yes | Yes | Yes | Renaming rewrites formulas, charts, validation and conditional formatting. |
| Save after an edit | n/a | n/a | Yes | Yes | A sheet the edit did not change keeps its stored bytes, also when other sheets of the workbook changed. |
| Copy sheets and merge workbooks | Yes | n/a | Yes | n/a | `CopyWorksheet`, `CopyWorksheetFrom`, `MergeWorkbookFrom`. Slicer frames are dropped when copying a sheet into another workbook. |
| Merge two people's changes | Yes | n/a | Yes | n/a | `MergeChanges(ancestor, incoming)` combines two changed copies of a workbook into a new one, cell by cell with values and formats separately. Cells both changed are reported in `OfficeMergeConflictException`. So are pictures, charts and controls both changed on one sheet, and changes to a sheet in which the other copy moved cells by inserting, deleting or sorting rows or columns, when they touch moved cells, or rules, merged areas, tables and other parts tied to ranges. Excel recalculates the result when it opens it. Signed workbooks are refused. |
| Hidden and very hidden sheets, tab colour | Yes | Yes | Yes | Yes | `SetHidden`, `SetVeryHidden`, `SetTabColor`. |
| Freeze panes | Yes | Yes | Yes | Yes | `ExcelSheetView.Freeze` and unfreeze. |
| Split panes | Yes | Yes | Yes | Yes | `ExcelSheetView.Split(leftPaneWidth, topPaneHeight, topLeftCell, activePane)`, measured from the window edge with the headings included, as Excel stores it; `Split()` with no sizes removes the split. `Inspect()` reads it. |
| Sheet view options | Yes | Yes | Yes | Yes | Zoom, gridlines, right-to-left, headings, zero values, normal, page layout and page break preview. Custom views are preserved only. |

## Data features

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Conditional formatting | Yes | Yes | Yes | Yes | Cell value, formula, colour scales, data bars, icon sets, top/bottom, above average, duplicate and unique values, text, blanks, errors and dates occurring, including the Excel 2010 extensions. Rules can be read, updated, cloned, reordered and removed. Unknown imported rule types are editable only in their common fields. |
| Data validation | Yes | Yes | Yes | Yes | Lists (inline, range, named range), whole number, decimal, date, time, text length and custom formulas, with input and error messages. `UpdateDataValidations` changes an existing rule's type, operator, formulas, blank and dropdown flags and messages in place, keeping its range; rules can also be removed. Rules that refer to another sheet are written in the Excel 2010 extension form, as Excel does. |
| Tables | Yes | Yes | Yes | Yes | `AddTable`, styles and banding options, totals row, resize, rename, schema and append. `CalculatedColumn` sets a column's formula, which is written to every row and to rows added later through append and resize; `ClearCalculatedColumn` removes it and keeps the values. `ExcelTableColumnInfo.CalculatedColumnFormula` reads it. |
| Structured references | Yes | Yes | Yes | Yes | In formulas; the calculation engine evaluates the common forms. |
| AutoFilter | Yes | Yes | Yes | Yes | Value lists, custom criteria, top 10, blanks and dynamic filters. Filter state is written; rows aren't hidden until Excel applies the filter. |
| Pivot tables | Yes | Yes | Yes | Yes | Worksheet-range sources with rows, columns, values, filters, calculated fields, date and number grouping and styles; read back, materialize, update the source and refresh on open. OLAP and data-model sources aren't supported. |
| Pivot charts | Yes | Partial | Partial | Yes | `AddChart` with `ExcelChartOptions.PivotTableName`. |
| Slicers and timelines | Yes | Yes | Yes | Yes | `AddSlicer` adds a slicer for a pivot table or an Excel table field, `AddPivotTimeline` a timeline; both can be read and removed. A table slicer goes with its table's worksheet when that sheet is removed. |
| Query tables and connections | Partial | Yes | Partial | Yes | Connection and query-table chains can be authored, inspected and refreshed through a caller-provided host. Power Query definitions are kept as metadata and never executed. |

## Charts and drawings

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Charts | Yes | Yes | Yes | Yes | Column, bar, line, area, pie, doughnut, scatter, bubble, radar, stock and surface charts, the 3-D variants and pie-of-pie, with stacked and 100% forms. Titles, axes, legends, data labels, point styles, style presets and data or range updates. |
| Newer chart types | Yes | Yes | Partial | Yes | Funnel, waterfall, box and whisker, treemap, sunburst, histogram and Pareto. Data in imported charts of these types is read-only. Image, PDF and HTML export draw them with all their series; treemaps and sunburst charts are divided by all levels of their names. The settings of single labels in box and whisker charts, and bin settings that differ between series, are not drawn; the export reports them. |
| Combo charts and secondary axes | Yes | Yes | Yes | Yes | |
| Trendlines | Yes | Partial | Yes | Yes | `SetSeriesTrendline` (null removes the trendline). |
| Error bars | Yes | Yes | Yes | Yes | `SetSeriesErrorBars` (an `OfficeChartErrorBars`, or `null` to remove) and `GetSeriesErrorBars`: fixed value, percentage, standard deviation, standard error and custom ranges; both, plus or minus, end cap, line colour and width. Bar, column, line and area series get value-axis bars; scatter and bubble series get one set per direction. |
| Chart sheets | Yes | Yes | Yes | Yes | `ExcelChartOptions.ChartSheetName` puts any `AddChart` chart on its own chart sheet. `ExcelDocument.ChartSheets` lists them with `Name`, `Hidden`, `Chart` and `Remove()`; the last visible sheet can't be removed. Existing chart sheets are kept, hidden and copied. |
| Sparklines | Yes | Yes | Yes | Yes | `AddSparklines`, `GetSparklines`, `SetSparklineType`, `RemoveSparklines`. |
| Pictures | Yes | Yes | Yes | Yes | `AddImage` with one-cell, two-cell and absolute anchors, SVG with a PNG fallback, alt text, crop, rotation, flip and hyperlinks. `ExcelImage.Remove()` deletes the anchor and releases the media and an emptied drawing part only when nothing else uses them; `ReplaceImage` swaps the image bytes and keeps the anchor, size, crop, alt text and hyperlink. |
| Pictures in cells | Yes | Yes | Yes | Yes | `SetInCellImage`, `GetInCellImages`, `RemoveInCellImage`; they follow structural edits. |
| Shapes and text boxes | Yes | Yes | Yes | Yes | `AddShape` with `ExcelShapeOptions`, `ExcelSheet.Shapes` and `GetShape`: preset geometry, solid, linear or path gradient, preset pattern and picture fills (`OfficeShapeFill`), outline colour, width and dash, rotation, rich text runs, paragraph alignment and vertical anchor, with one-cell, two-cell and absolute anchors. Text, paint and geometry can be edited, and shapes moved, resized and removed. `AddConnector` draws straight, elbow and curved connectors between points or shape connection sites, with line paint, dash and arrowheads. `GroupShapes` groups shapes, pictures, connectors and other groups; `ExcelGroupShape` reads them through typed `Children`, and groups can be moved, resized, ungrouped and removed. Charts can't be grouped. Image and worksheet canvas PDF export draw gradients, preset patterns, picture fills, connectors and grouped pictures. Group rotations and flips apply to nested drawings. Export warns and skips a rotated child if unequal group scaling would shear it. Direct SVG tiles repeat at their intrinsic size when the SVG can be rasterized. PDF export reports an unreadable picture and continues with the remaining drawings. Pattern spacing can differ from Excel. Export reports and skips cropped grouped pictures, cropped picture fills, unsupported picture effects and tiles with custom scaling, offsets, alignment or flips. The `Images` flag includes grouped pictures. The `DrawingObjects` flag includes picture-filled shapes. |
| SmartArt | No | No | No | Yes | PDF and image export draw a diagram from the drawing Office stored in the file, with its text as text in PDF and SVG. The PDF needs the worksheet canvas layout. A diagram without a drawing that matches its text is laid out by the layout definition in the file. Diagrams in a group are reported, and so are diagrams whose definition cannot be followed, and shapes of a diagram that cannot be drawn. |
| Form controls and ActiveX | No | Partial | Partial | Yes | Listed, extracted, replaced and removed as embedded payloads. |
| OLE objects | No | Yes | Partial | Yes | Payloads can be listed, extracted, replaced and removed; new objects can't be inserted. PDF, images and HTML draw the picture stored with an object. |

## Comments, links and review

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Notes (legacy comments) | Yes | Yes | Yes | Yes | `SetComment`, `SetCommentRichText`, `GetComments`, `FindComments`, `UpdateComments`, `ClearComment`. |
| Threaded comments | Yes | Yes | Yes | Yes | Add, reply, resolve, update and remove. Mentions aren't authored. |
| Hyperlinks | Yes | Yes | Yes | Yes | External URLs, internal cell links and picture links with tooltips. `mailto:` links use the same external path and aren't covered by an XLSX test. |
| External workbook links | Yes | Yes | Yes | Yes | `ExcelDocument.ExternalLinks` lists each link's target, sheet names and cached values. `UpdateCachedValues` refreshes them from a supplied workbook, and `Break()` turns the formulas that use the link into their values and removes the link. Formulas that are a single linked cell get the new value; others are recalculated when Excel opens the file. A link still used by conditional formatting, data validation, a chart or a table formula can't be broken. Links are remapped when sheets are copied. A formula or defined name that names another workbook (`[Book.xlsx]Sheet1!A1`, `'C:\Data\[Book.xlsx]Sheet 1'!B2:B5`) creates or reuses the link, one per file and folder, and is stored as `[n]Sheet1!A1` as Excel stores it; formula text reads back in the workbook form. Saving removes links nothing uses and renumbers the rest. References across several sheets of another workbook, names defined in it, and links from conditional-format or data-validation formulas aren't created. |

## Security, macros and workbook settings

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Sheet protection | Yes | Yes | Yes | Yes | `Protect` with `ExcelSheetProtectionOptions`, `Unprotect`, table-editing preset. |
| Workbook structure protection | Yes | Yes | Yes | Yes | `ProtectWorkbook`, `UnprotectWorkbook` for structure and windows separately. |
| Allowed edit ranges | Yes | Yes | Yes | Yes | `SetAllowedEditRange`, `GetAllowedEditRanges`, `RemoveAllowedEditRange`. |
| Password to open | Yes | Yes | Yes | Yes | Agile encryption on load and save, including `SaveCopy`. Workbooks using the older Standard encryption (AES-128, 192 or 256) open too; they are saved with Agile encryption. |
| Macros | Yes | Yes | Yes | Yes | `.xlsm` round trips; `GetVbaProject`, `SetVbaProject`, `RemoveVbaProject`, `GetVbaProjectBytes`, VBA signing and validation. Macros are never executed. |
| Page setup | Yes | Yes | Yes | Yes | Orientation, paper size, margins, scaling, fit to page, centring and page order through `PageSetup` and `ApplyLayout`. |
| Print headers and footers | Yes | Yes | Yes | Yes | Odd, even and first-page variants, section-level edits and header pictures. |
| Print area, titles and page breaks | Yes | Yes | Yes | Yes | `PrintArea`, `SetPrintTitles`, manual row and column breaks. |
| Document properties | Yes | Yes | Yes | Yes | Core, extended and custom properties. |
| Themes | Yes | Yes | Yes | Yes | Create with a theme, read it, apply, rename and reset. |
| Templates | Yes | Yes | Yes | Yes | Saving to `.xltx` or `.xltm` changes the package type; marker templates are filled through `ApplyTemplate`. |
| Strict Open XML | Yes | Yes | Yes | Yes | Workbooks saved by Excel in Strict mode load, and stay Strict when edited and saved. `ExcelSaveOptions.StrictOpenXml` saves any `.xlsx`-family workbook in Strict form; the default save stays Transitional. XLS and XLSB have no Strict form. |

## Package

| Capability | Create | Read | Edit | Preserve | API and limits |
| --- | --- | --- | --- | --- | --- |
| Raw package parts | Yes | Yes | Yes | Yes | `ExcelDocument.Parts` lists parts and their relationships, reads a part as XML or bytes, adds a part with its content type and a relationship from the package, workbook or a worksheet, and replaces or removes parts. Parts the workbook model owns (workbook, sheets, styles, shared strings, tables, charts, comments) are read with any pending edits but can't be replaced or removed this way. |

## Large files and data exchange

| Capability | Status | API and limits |
| --- | --- | --- |
| Streaming write | Yes | `CreateWriter` and the incremental table writer produce output while the source is still being read, without loading the workbook into memory. See [large-workbook guidance](officeimo.excel.large-workbook-guidance.md). |
| Streaming read | Yes | `OpenReader` returns a `DbDataReader`; `EnumerateCells` walks a sheet without building the full model. |
| Import | Yes | Objects, `DataTable`, `DataSet` and `DbDataReader` into sheets or tables; JSON, YAML, TOML, XML, CSV and TSV rows through `ImportData` in OfficeIMO.Data.Conversions.Excel. |
| Export | Yes | `ToDataTable`, `RowsAs<T>`; JSON, YAML, TOML and XML through OfficeIMO.Data.Conversions.Excel. |
| Other formats | Yes | XLSB and XLS load into the same model and save within their [documented subsets](../Sources/OfficeIMO.Excel/COMPATIBILITY.md); CSV, OpenDocument, PDF, HTML and image output come from the sibling packages. |
