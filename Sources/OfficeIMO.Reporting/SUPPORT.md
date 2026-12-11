# Reporting support by operation

The input adapters return a shared `ReportDefinition`. Request each output explicitly. Compiling a definition checks its supported features and the selected loss policy. Preparing validates bindings and snapshots the data. A run can still fail on values, page geometry or resource limits.

| Operation | Supported scope | Limits |
| --- | --- | --- |
| Crystal inventory | Single file, stream or bounded directory scan. Container header, feature counts, bindings, declared saved row count and readiness by output when accessible. | Protected definitions require a caller-supplied format key. Counts come from the catalog. Inspection does not validate every row. |
| Crystal data | Recognized classic record and positioned-band profiles. Application tables or explicit saved records. Scalar parameters, qualified selection, sorting, groups, summaries, formulas and linked child profiles. | No database calls or scripts. Use fresh rows for parameterized selection and read-pass accumulators. An unsupported data profile prevents execution. |
| Crystal pages | Qualified sections, page furniture, conditional text, images, chart and cross-tab profiles. | Unsupported print features can leave tabular export available. Printer-dependent forms require known geometry. Portable device fonts require explicit substitution and acceptance of presentation loss. |
| RDL and RDLC | Local definitions with supported 2008, 2010 and 2016 namespaces. Application data, scoped expressions, nested tablix and aggregates. | Queries are inert. No report server, remote resources or custom code execution. |
| Data output | Tabular XLSX, CSV by dataset, JSON and XML. | These represent rows. Use layout XLSX to compare a printed report. |
| Page output | PDF, PNG by page, fixed HTML and layout XLSX. | Accepted approximations are output-specific. Spreadsheet layout can reject drawings or unsupported overlaps. |
| Flow output | Responsive HTML, DOCX and RTF. | Flow layout can change pagination. Inspect diagnostics before allowing loss. |
| Definition export | RDL and the supported exchange profiles. | A saved XML document still needs target-runtime validation. Number formatting and positioned formulas can require explicit loss approval. No native RPT writer. |
| Host inspection | Workflows, CLI, MCP, PSWriteOffice and Windows Studio expose definition readiness. | No report execution or keys in these surfaces. The CLI and MCP return codes and counts without paths or parameter values. PowerShell includes the resolved path. |
| Targets | Libraries include netstandard2.0, net472 and net10.0. The installed-package consumer exercises .NET Framework 4.7.2 and .NET 10 on Windows and a Windows x64 NativeAOT workflow. | The netstandard2.0 assembly is build-checked. Native evidence covers the consumer operations only. |

## Comparing templates

Use `SourceSha256` for exact file identity. Compare `DefinitionFingerprint` only within the same `FingerprintMethod`. Crystal's `crystal-inputs-v1` hashes the decoded root and framed supporting streams, including prompt, saved catalog and print resources. It skips ReportInfo and saved record bodies. Recheck changed files, bindings, parameter values and output settings before reusing a result. Fingerprints alone cannot certify equivalence.

## Producer evidence

The [RegionalSales fixture](../OfficeIMO.Reporting.Tests/Fixtures/RegionalSales.provenance.json) uses three synthetic rows. Microsoft ReportViewer 150.1652.0 and the OfficeIMO consumer produced one 612 × 792 point page, North 37.5, South 7.5 and grand total 45.0. The producer workbook and OfficeIMO layout workbook contain those same six nonempty cells including labels. Tabular XLSX preserves the three input rows.

A separate fictional Crystal order summary rendered three orders totaling 444.50 on one Letter page. The retained SAP-produced PDF agrees on values and page dimensions. Text placement and spacing differ. The workbook contains the three order amounts. This sample provides no native XLSX comparison or controlled Designer edit and resave. Those operations and wider producer profiles remain unqualified.

The [external consumer](../../Build/Reporting/Consumer) exercises the installed packages. The [reporting roadmap](../../Docs/ROADMAP.md#paginated-reports-and-crystal-reports) tracks remaining qualification.
