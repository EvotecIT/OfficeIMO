# Excel, CSV and Parquet

Open work for workbooks and tabular data. The [Excel support matrix](../officeimo.excel-support-matrix.md), [XLS, XLSB and XML Spreadsheet compatibility](../../Sources/OfficeIMO.Excel/COMPATIBILITY.md), the [CSV guide](../officeimo.csv-guide.md) and [Parquet support](../../Sources/OfficeIMO.Data.Parquet/SUPPORT.md) describe current behavior.

## Formulas

- **`FORECAST.ETS` family**: Calculate the forecast, confidence interval, seasonality and statistics functions with results that match Excel. This needs workbooks calculated by Excel for seasonal and noisy series, because its parameter search is undocumented. Until then formulas keep their stored values.
- **Array sorting and masks**: Extend [array calculation](../officeimo.excel-guide.md#formula-inspection-and-calculation-policy) with `SORT` keys whose order depends on the language, error keys and text masks. Results must match values saved by Excel.
- **Array arguments of more functions**: Calculate every element for the financial, distribution and engineering functions, `WORKDAY.INTL` and `NETWORKDAYS.INTL` over ranges, and `INDEX` with a list of rows and column 0.
- **Bond and coupon functions**: Match the values Excel stores for `COUPDAYS` and related functions at month ends, in the 1904 date system and in the last coupon period.
- **Rich errors**: Give more detail when an array formula returns or meets one of the newer rich-value errors.

## Pivot tables

- **Date and number groups**: Extend [pivot output without Excel](../officeimo.excel-guide.md#pivot-tables-and-pivot-backed-charts) to date levels and layouts beyond Years/Months and Years/Quarters/Months, and to shared caches whose views use different groupings.
- **Label filters**: Support more numeric formats and language-dependent label order. Date captions stay with the separate date filters, as in Excel.
- **Value filters**: Cover deeper and mixed hierarchies, interactions between several measures, ties at a percent or sum cutoff, and items shown without data. Check layouts, subtotals and `GETPIVOTDATA` against workbooks calculated by Excel.
- **Ranking error values**: Rank all-error groups by percent or sum, and newer errors by any rule, once stable Excel references exist. Repeated Excel 16.0 runs on the same input returned different items.
- **Slicers and timelines**: Extend slicer and timeline support to these layouts after their pivot results match Excel.

## Legacy formats

- **XLS editing**: Extend [XLS support](../officeimo.excel.legacy-xls-compatibility.md#preserve-imported-biff8-workbooks) to more sheet kinds, more formula grammar and editing of imported charts. Check each addition with files from other producers and in Excel. Macros are never executed.
- **Encrypted XLS properties**: Confirm import of CryptoAPI-encrypted XLS files with encrypted summary properties and embedded storage saved by Excel on Windows. The [corpus procedure](../../Sources/OfficeIMO.TestAssets/Documents/ExcelNativeEncryptionCorpus/README.md#remaining-windows-encrypted-summary-check) lists the load, edit, password-change and resave checks.
- **XML Spreadsheet 2003 column widths**: Match Excel's column widths across default fonts and screen DPI, including hidden columns and repeated conversion. The [96 DPI approximation](../../Sources/OfficeIMO.Excel/COMPATIBILITY.md) changes only with evidence measured in Excel.
- **XLS and XLSB rendering like XLSX**: Give both formats the same PDF and image output as XLSX through the shared model. A corpus check compares page count and text with a natively saved XLSX and names the features the older format cannot carry.

## XLSB

- **Chart sheets and newer drawings**: Write chart sheets, newer chart types such as waterfall and treemap (ChartEx), and SmartArt when saving as XLSB. The [XLSB matrix](../Compatibility/generated/excel-xlsb.md) lists what is refused today.
- **Extended data validation**: Read and write the validation rules that Excel 2010 and later store in `BrtDVal14` records.
- **Slicers, timelines and pivots**: Write slicers and timelines with their caches, and pivot tables with OLAP or external sources, consolidated ranges, calculated fields and items, or attached conditional formatting.
- **Lambda calls and rich values in `.xlsb`**: Write a `LAMBDA` that is called where it is written, such as `LAMBDA(x,x+1)(5)`, cells that show `#SPILL!` or `#CALC!`, names local to another worksheet, linked data types and pictures in cells.
- **Edits to loaded XLSB workbooks**: Save the edits that are still refused: new named cell styles, workbook properties, protection with a modern password hash, new printer settings, table columns removed while a slicer or an unreadable formula uses them, notes beside other drawing objects, and removed or reordered external link entries.
- **Moving cells in loaded XLSB workbooks**: Update cell references in content kept as native records when rows, columns or cells move. Moves are refused today beside scenarios, watched cells, form controls, XML-mapped cells, shared-workbook history, and formulas, names, tables, pivots or rules that can't be read.

## PDF export

- **Excel to PDF fidelity**: Improve charts, pivot table snapshots, conditional formatting, stored values from external links and advanced page setup, checked against Excel-produced pages.
- **Drawings that start in hidden cells**: Draw the part over the visible rows and columns, as Excel does. PDF and images of a whole sheet leave out pictures, charts, shapes and objects whose first row or column is hidden.
- **Large sheets to PDF**: Reduce the time spent laying out and painting table cell text, about half of the conversion, in the shared PDF table code. Pages, text and geometry stay identical, with time and allocation recorded on Windows, Linux and macOS.

## Other formats and data sources

- **Excel and ODS**: Convert more custom validation formulas, conditional formatting, charts, pivot tables and advanced styles beyond the [current subsets](../../Sources/OfficeIMO.Excel.OpenDocument/README.md), checked with files from several producers.
- **Arrow to XLSX**: Add a direct writer from Arrow `RecordBatch` to XLSX in the existing Arrow and Excel packages. Define the schema, null and empty text, date and time units, ownership and batch boundaries, and reuse the public row writer.
- **Parquet conversion**: Add Parquet to the [structured-data conversions](../officeimo.data-conversions-design.md). The Parquet package reads and writes through ADO.NET today.
- **Mapping to `ref struct` models**: Map rows to `ref struct` models without the factory that `RowsAsBorrowed<T>` needs on .NET 10. First define constructor and property binding, conversions, borrowed-field lifetime, supported types and target frameworks. Ordinary model mapping stays portable.
- **PostgreSQL null marker in TSV**: Tell the null marker `\N` apart from the escaped text `\\N` when reading with `CsvEscapeMode.Backslash`. Both read as the text `\N` today.

## Speed and memory

- **Workbook inspection**: Collect the formulas, comments, links, table cells and counts the Reader needs from worksheet XML in one pass. `ExcelDocument.Inspect` took 62% of a 25,000-row Reader read. The full snapshot stays available, with the same limits and cancellation.
- **Opening and scanning XLSX**: Lower first-row delay and allocation for shared strings, styles, XML and the ZIP index across typical workbook shapes. The whole selected worksheet and its shared strings are still validated before the first row.
- **Large typed reads**: Speed up typed scans of up to one million rows, including numeric and decimal `DataTable` loads and worksheets without cell references. Investigate the uneven allocation at 65,000 rows before setting limits.
- **Writing long text**: Make long plain text export to XLSX 25 to 30% faster through `WriteRows`, `WriteRowsAsync`, `WriteDataReader` and `WriteUtf8`. Set separate limits for compact and default output, and measure XLSB saving the same way.
- **CSV writing**: Reduce time and allocation for mixed fields, file output and first use without losing the gains for long notes and heavily quoted text. Measure on Windows, Linux and macOS.
- **Backslash-escaped TSV**: Read escaped TSV through the span and UTF-8 fast paths instead of creating a string for every field.
- **Tabular benchmarks**: Extend the Windows .NET 10 reading benchmarks to native Linux and macOS and the remaining sizes, covering first-row delay, peak memory and high-cardinality strings. Compared readers must return equivalent, validated output.
- **Database pipelines**: Benchmark SQL query results to Excel and CSV, and Excel and CSV into bulk copy for SQL Server, PostgreSQL, MySQL and SQLite, against common alternatives. DbaClientX is a benchmark reference only.
