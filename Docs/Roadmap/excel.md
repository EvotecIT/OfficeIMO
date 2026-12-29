# Excel, CSV and Parquet

Open work for workbooks and tabular data. The [Excel support matrix](../officeimo.excel-support-matrix.md), [XLS, XLSB and XML Spreadsheet compatibility](../../Sources/OfficeIMO.Excel/COMPATIBILITY.md), the [CSV guide](../officeimo.csv-guide.md) and [Parquet support](../../Sources/OfficeIMO.Data.Parquet/SUPPORT.md) describe current behavior.

## Formulas

- **`FORECAST.ETS` family**: Calculate the forecast, confidence interval, seasonality and statistics functions with results that match Excel. This needs workbooks calculated by Excel for seasonal and noisy series, because its parameter search is undocumented. Until then formulas keep their stored values.
- **Sort order of text**: Extend [array calculation](../officeimo.excel-guide.md#formula-inspection-and-calculation-policy) with `SORT` and `SORTBY` keys whose order depends on the language. Results must match values saved by Excel.
- **Array arguments without a reference result**: Calculate `INDEX` over several columns of cells with a list of rows and column 0, and the coupon, bond, accrued interest, `AMORDEGRC`, `AMORLINC` and number base functions, `QUOTIENT`, `COMBINA` and the dates of `WORKDAY.INTL` and `NETWORKDAYS.INTL` over ranges of several cells. This needs workbooks calculated by Excel that show whether each one returns every element or `#VALUE!`.
- **Odd and accrued interest**: Match Excel for `ODDFPRICE` and `ODDLPRICE` with 30/360 coupons on 29 February, `ACCRINT` with its last argument `FALSE` after the first coupon, and `YIELD` of a bond in its last coupon period where Excel returns 0.
- **Rich errors**: Give more detail when an array formula returns or meets one of the newer rich-value errors.

## Pivot tables

- **Date and number groups**: Extend [pivot output without Excel](../officeimo.excel-guide.md#pivot-tables-and-pivot-backed-charts) to date levels and layouts beyond Years/Months and Years/Quarters/Months, and to shared caches whose views use different groupings.
- **Label filters**: Support more numeric formats and language-dependent label order. Date captions stay with the separate date filters, as in Excel.
- **Value filters**: Cover deeper and mixed hierarchies, interactions between several measures, ties at a percent or sum cutoff, and items shown without data. Check layouts, subtotals and `GETPIVOTDATA` against workbooks calculated by Excel.
- **Ranking error values**: Rank all-error groups by percent or sum, and newer errors by any rule, once stable Excel references exist. Repeated Excel 16.0 runs on the same input returned different items.
- **Slicers and timelines**: Extend slicer and timeline support to these layouts after their pivot results match Excel.

## Legacy formats

- **XLS editing**: Extend [XLS support](../officeimo.excel.legacy-xls-compatibility.md#preserve-imported-biff8-workbooks) to more sheet kinds, more formula grammar and editing of imported charts. Check each addition with files from other producers and in Excel. Macros are never executed.
- **Shapes in XLS**: Keep links on shapes, the connection between a connector and its shapes, glows and paragraph spacing when saving as XLS, and form controls and charts inside groups. They are [reported and left out](../officeimo.excel.legacy-xls-compatibility.md#native-xls-write-capability) today. Confirm the saved shapes in Excel.
- **Encrypted XLS properties**: Confirm import of CryptoAPI-encrypted XLS files with encrypted summary properties and embedded storage saved by Excel on Windows. The [corpus procedure](../../Sources/OfficeIMO.TestAssets/Documents/ExcelNativeEncryptionCorpus/README.md#remaining-windows-encrypted-summary-check) lists the load, edit, password-change and resave checks.
- **XML Spreadsheet 2003 column widths**: Match Excel's column widths across default fonts and screen DPI, including hidden columns and repeated conversion. The [96 DPI approximation](../../Sources/OfficeIMO.Excel/COMPATIBILITY.md) changes only with evidence measured in Excel.
- **XLS and XLSB rendering like XLSX**: Compare the pages of one workbook that Excel itself saved as XLSX, XLSB and XLS, on top of the comparison with files OfficeIMO saved. Keep the pictures that only the first page or even pages show in their header or footer.

## XLSB

- **Chart sheets and newer drawings**: Write chart sheets, newer chart types such as waterfall and treemap (ChartEx), and SmartArt when saving as XLSB. The [XLSB matrix](../Compatibility/generated/excel-xlsb.md) lists what is refused today.
- **Extended data validation**: Read and write the validation rules that Excel 2010 and later store in `BrtDVal14` records.
- **Slicers, timelines and pivots**: Write slicers and timelines with their caches, and pivot tables with OLAP or external sources, consolidated ranges, calculated fields and items, or attached conditional formatting.
- **Rich values in `.xlsb`**: Write linked data types and pictures in cells.
- **Formulas `.xlsb` can't store yet**: Of the 169,284 formulas in this repository's workbooks, a save leaves out 94 with a `LAMBDA` that is called where it is written, such as `LAMBDA(x,x+1)(5)`, 17 with trimmed ranges such as `A1.:.B9`, 6 with a name the workbook doesn't define and 1 with a multi-sheet reference that starts at a chart sheet. The published format doesn't describe how to store them. Calls of functions from the workbook's own VBA project are left out as well.
- **Edits to loaded XLSB workbooks**: Save the edits that are still refused: new named cell styles, workbook properties, protection with a modern password hash, new printer settings, table columns removed while a slicer or an unreadable formula uses them, notes beside other drawing objects, and removed or reordered external link entries.
- **Moving cells in loaded XLSB workbooks**: Update cell references in content kept as native records when rows, columns or cells move. Moves are refused today beside scenarios, watched cells, form controls, XML-mapped cells, shared-workbook history, and formulas, names, tables, pivots or rules that can't be read.

## PDF export

- **Excel to PDF fidelity**: Improve charts, pivot table snapshots, conditional formatting, stored values from external links and advanced page setup, checked against Excel-produced pages.
- **Large sheets to PDF**: Compose pages with charts or drawings, and those of workbooks whose pivot tables are calculated for the PDF, while the PDF is written, as other pages are. Calculate those pivot tables without copying the workbook for undo before each one. Keep less of the opened workbook in memory during the export. Pages, text and geometry stay identical, with time and allocation recorded on Windows, Linux and macOS.

## Other formats and data sources

- **Excel and ODS**: Convert pivot tables with label, value or date filters and hand-picked groups, chart series that lie apart, rotated pies, doughnut hole sizes, averages with standard deviations and advanced styles from Excel to ODS, beyond the [current subsets](../../Sources/OfficeIMO.Excel.OpenDocument/README.md), checked with files from several producers.
- **Arrow to XLSX**: Add a direct writer from Arrow `RecordBatch` to XLSX in the existing Arrow and Excel packages. Define the schema, null and empty text, date and time units, ownership and batch boundaries, and reuse the public row writer.
- **Parquet conversion**: Add Parquet to the [structured-data conversions](../officeimo.data-conversions-design.md). The Parquet package reads and writes through ADO.NET today.
- **Mapping to `ref struct` models**: Map rows to `ref struct` models without the factory that `RowsAsBorrowed<T>` needs on .NET 10. First define constructor and property binding, conversions, borrowed-field lifetime, supported types and target frameworks. Ordinary model mapping stays portable.

## Speed and memory

- **Opening and scanning XLSX**: Lower the cost of the first workbook opened in a process, which is mostly just-in-time compilation, and the first-row delay for shared-string tables that need the general XML reader. The checks that run before the first row stay the same.
- **Large typed reads**: Read XLSB sheets that span all 16,384 columns but fill only a few without storing and checking every blank cell, as XLSX sheets are read. Do the same for XLSX sheets whose rows are out of order.
- **CSV first use**: Shorten the first read and write in a new process. The time is just-in-time compilation spread over 130 to 210 small methods, so it needs fewer methods on that path. Precompiled (ReadyToRun) packages don't help: on .NET 10 on an Arm64 Mac, loading the larger Core library took back what they saved, and reading was about 10% slower once warm. Measure CSV reading and writing on Windows and Linux too.
- **Tabular benchmarks**: Extend the Windows .NET 10 reading benchmarks to native Linux and macOS and the remaining sizes, covering first-row delay, peak memory and high-cardinality strings. Compared readers must return equivalent, validated output.
- **Database pipelines**: Benchmark SQL query results to Excel and CSV, and Excel and CSV into bulk copy for SQL Server, PostgreSQL, MySQL and SQLite, against common alternatives. DbaClientX is a benchmark reference only.
