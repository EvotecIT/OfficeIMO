# Reporting support by operation

The input adapters return a shared `ReportDefinition`. Request each output explicitly. Compiling a definition checks its supported features and the selected loss policy. Preparing validates bindings and snapshots the data. A run can still fail on values, page geometry or resource limits.

| Operation | Supported scope | Limits |
| --- | --- | --- |
| Crystal inventory | Single file, stream or bounded directory scan. Container header, feature counts, bindings, declared saved row count and readiness by output when accessible. | Protected definitions require a caller-supplied format key. Counts come from the catalog. Inspection does not validate every row. |
| Crystal parameter inventory | Read the name and value type of each root parameter and identify optional, date-only, range and multiple-value inputs without running the report. | Excludes child declarations and captured values. Unsupported declaration profiles fail the inventory. |
| Crystal data | Recognized classic record and positioned-band profiles. Application tables or explicit saved records. Scalar parameters, qualified selection, sorting, groups, summaries, running maxima over Number fields, formulas and linked child profiles. | No database calls or scripts. A single numeric lower-bound selection can replay its fixed captured value. A saved display-only Number and text pair can supply overridable defaults. When a linked subreport stores a separate copy of two numeric prompts, the child identifiers and values must agree with the parent. Both values stay fixed. Other parameterized selections and read-pass accumulators require fresh rows. An unsupported data profile prevents execution. |
| Crystal timestamps | Stored DateTime values preserve whole seconds since midnight without a time zone. Version 14 monthly groups can share a timestamp field with a single-measure chart and accept an optional numeric prompt. | The monthly chart profile supports data output only. Its label, sort expression, month interval and integer measure must match the declared scope. |
| Crystal XI selection | A literal text list can be combined with a Currency lower bound. Record selection runs before totals. A minimum group sum filters visible rows while retaining the report total and percentage denominator. | The compact grouped profiles support data exports only. The reader checks the named summary, group key and comparison. |
| Crystal text groups | Version 14 can print a deferred label once per text group and compare the current group name with a prompt to suppress a group section. Text counts include empty strings and skip nulls. | RDL export supports text counts. It rejects group section suppression with `RDL_EXPORT_CRYSTAL_LAYOUT`. |
| Crystal group footers | A footer can compare a grouped count with a numeric parameter and the last selected text field with a text parameter. Hiding the footer keeps the selected records and counts. | The count must name the declared field and group. A centered numeric group formula with alternate alignment requires explicit acceptance of default vertical placement (`CRYSTAL_PRINT_GROUP_ALIGNMENT`). Page footers can read the last group record without detail bands when a single group footer advances the record scope. |
| Crystal nested groups | Up to two ascending text or integer keys in XI and three ascending text keys in version 14. XI integer groups support Currency counts and averages. Tabular exports preserve row order. JSON and XML also carry child groups, absolute zero-based row offsets and separate totals. | Data output only. No ranking. The XI calculated Currency sum requires non-null amounts and four-place precision within the signed Currency range. |
| Crystal formulas | Typed Crystal `Select` expressions with numeric or text selectors, Basic `Select Case`, numeric display text, custom thousands separators, date projections, six-part DateTime literals, field and summary expressions, and conditional four-digit padding. | A Number result may convert Currency only when the value round-trips exactly. The `#` text format requires a whole value. Other incompatible branch types and unsupported statements block evaluation. The padding pattern indexes four characters and inserts a colon. It does not interpret time values. |
| Crystal stored records | Explicit extraction of the root saved snapshot into tabular XLSX, CSV, JSON or XML. One or two memo fields can use a separate UTF-16 value stream. An empty string stays distinct from a missing value. Formula inventory reads root slots independently. | Memo decoding requires one root batch, sequential fields and a standard presence bitmap. Stored records are unfiltered. No child records, selection, formula execution or presentation in this path. |
| Crystal page-header subreports | A child linked only to report parameters can repeat the same snapshot on every page. The child can include rounded, filled report-header boxes. | The application supplies rows once per placement. The resolver receives the typed parameters with no page or detail index. Page-dependent links and conditional placement based on a parent record are unsupported. |
| Crystal detail counters | A fixed text formula can show the current page and total page count on each detail row. Flow outputs omit page counters. | The expression must be independent of record fields. Conditional counters, blank-section suppression, multiple columns and totals with numbering resets are unsupported. |
| Crystal pages | Qualified sections, page furniture, single-section bottom-aligned report footer areas, solid vertical rules within version 14 report footers, XI detail boundary lines, version 12 vertical rule endpoints within half a stroke of the last detail edge, standalone A4 paper rectangles, compact landscape Letter and A4 Small printer rectangles, numeric display formulas on detail fields and report sums, conditional text, images, chart and cross-tab profiles. | Unsupported print features can leave tabular export available. XI maps with one or two local text axes preserve the report data and block page output. Specific XI, 12 and 14 option records and repeated version 12 layouts allow only unfiltered record output. Printer-dependent forms require known geometry. Portable device fonts require explicit substitution and acceptance of presentation loss. |
| RDL and RDLC | Local definitions with supported 2008, 2010 and 2016 namespaces. Application data, scoped aggregates, nested tablix, growing text and dynamic row group KeepTogether. | Queries are inert. No report server, remote resources or custom code execution. |
| Data output | Tabular XLSX, CSV by dataset, JSON and XML. | These represent rows. Use layout XLSX to compare a printed report. |
| Page output | PDF, PNG by page, fixed HTML and layout XLSX. | Accepted approximations are output-specific. Spreadsheet layout can reject drawings or unsupported overlaps. |
| Flow output | Responsive HTML, DOCX and RTF. | Flow layout can change pagination. Inspect diagnostics before allowing loss. |
| Definition export | RDL and the supported exchange profiles. | A saved XML document still needs target-runtime validation. Number formatting and positioned formulas can require explicit loss approval. No native RPT writer. |
| Host inspection | Workflows, CLI, MCP, PSWriteOffice and Windows Studio expose definition readiness. | No Crystal execution or keys in these surfaces. The CLI and MCP return codes and counts without paths or parameter values. PowerShell includes the resolved path. |
| Local RDL execution | Workflows, CLI, MCP, PSWriteOffice and Windows Studio accept local JSON rows for PDF or page-layout XLSX. Studio previews prepared pages. | No database, script or query execution. No external parameter bindings. Destinations must be new. |
| Targets | Libraries include netstandard2.0, net472 and net10.0. The installed-package consumer exercises .NET Framework 4.7.2 and .NET 10 on Windows and a Windows x64 NativeAOT workflow. | The netstandard2.0 assembly is build-checked. Native evidence covers the consumer operations only. |

## Comparing templates

Use `SourceSha256` for exact file identity. Compare `DefinitionFingerprint` only within the same `FingerprintMethod`. Crystal's `crystal-inputs-v2` hashes the decoded root and framed supporting streams, including prompt, saved catalog and print resources. It skips ReportInfo, saved and formula record bodies, and memo values. Recheck changed files, bindings, parameter values and output settings before reusing a result. Fingerprints alone cannot certify equivalence.

## Producer evidence

The [RegionalSales fixture](../OfficeIMO.Reporting.Tests/Fixtures/RegionalSales.provenance.json) uses three synthetic rows. Microsoft ReportViewer 150.1652.0 and the OfficeIMO consumer produced one 612 × 792 point page, North 37.5, South 7.5 and grand total 45.0. The producer workbook and OfficeIMO layout workbook contain those same six nonempty cells including labels. Tabular XLSX preserves the three input rows.

The [Windows qualification scripts](../../Build/Reporting/README.md) exercise 23 variants of that fixture against ReportViewer 15.0.1652.0. On Windows, .NET 10, .NET Framework 4.7.2 and x64 NativeAOT agreed with ReportViewer on page count, first-page dimensions and nonempty XLSX values in worksheet order for all 23. The 21 single-page cases matched per-page PDF text with a maximum measured word-origin difference of 2.91 points. These cases share one report design.

Both 40-group scenarios produce three pages and a total of 820. ReportViewer repeats a boundary value in extracted PDF text for the default case. In the KeepTogether variant it splits group 38 across pages. OfficeIMO keeps that group together. OfficeIMO writes three page worksheets where ReportViewer writes one. The suite flags both PDF differences.

Word and Excel 16.0 build 20625 opened and exported all 23 DOCX and 23 XLSX files generated by the .NET 10 consumer. Word preserved the page count and text after whitespace removal. Excel localized decimal separators in ten cases. These checks cover the tested Office build and synthetic documents.

A separate fictional Crystal order summary rendered three orders totaling 444.50 on one Letter page. The retained SAP-produced PDF agrees on values and page dimensions. Text placement and spacing differ. The workbook contains the three order amounts. This sample provides no native XLSX comparison or controlled Designer edit and resave. Those operations and wider producer profiles remain unqualified.

## Crystal operation coverage

A private Windows corpus contains 280 unique inputs, including a historical subset of 79. Counts below describe these files only. They are overlapping operations and must not be added together.

| Operation | All 280 | Historical 79 |
| --- | ---: | ---: |
| Root formula inventory | 278 | 79 |
| Load an executable definition for application binding | 213 | 72 |
| Compile PDF and tabular XLSX together under the strict policy | 113 | 34 |
| Export saved data through the report to tabular XLSX | 170 | 52 |
| Render saved data to PDF under the strict policy | 89 | 22 |
| Extract unfiltered root rows to XLSX | 196 | 53 |

A total of 238 inputs supported either definition loading or raw extraction, including 73 historical inputs. A definition can compile without saved data. Raw extraction can succeed when a report cannot run. Neither proves native layout equivalence. The raw workbook checks compare row counts against the extracted snapshot, including 159,436 rows across the 196 files.

The [external consumer](../../Build/Reporting/Consumer) exercises the installed packages. The [reporting roadmap](../../Docs/ROADMAP.md#paginated-reports-and-crystal-reports) tracks remaining qualification.
