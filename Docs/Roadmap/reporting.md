# Paginated reports and Crystal Reports

This area covers running RDL, RDLC and Crystal reports without a report server or the Crystal runtime. The [reporting support matrix](../../Sources/OfficeIMO.Reporting/SUPPORT.md) lists current operations and comparisons, and the [reporting design](../officeimo.reporting-design.md) defines the engine and its boundaries.

## RDL and RDLC

- **Styled text and tables**: Render bold, color, alignment, borders, padding and number formats in text boxes and table cells, which most Report Builder files use.
- **Expressions, lines and shapes**: Evaluate arithmetic, date and text functions in expressions, and draw lines and rectangles.
- **Long tables**: Match ReportViewer's page breaks in long tables, including groups kept together, and compare more independently written reports.

## Crystal files

- **Definition coverage**: Read query sessions without exposing credentials. Resolve remaining prompt, mixed subreport placement, chart, custom cross-tab, embedded date and other formatting findings against controlled reports.
- **Comparison with Crystal output**: Compare an original report, a controlled edit and a copy saved again in Crystal Designer with matching native PDF and XLSX files. Check values, placement, page breaks and refusal of unsupported features, and resolve the text spacing difference in the order summary.
- **Formulas and data**: Qualify remaining group orders, supplemental saved-data layouts, null modes, mixed fractional masks, nested and calculated grid members, alerts, globals used by several formulas and shared state across bands with native examples in both languages.
- **More reports without accepted losses**: Compile at least 140 of the 280 Crystal test reports to both PDF and tabular XLSX without accepting presentation losses or overriding the paper size.
- **Page setup and layout**: Support more printer page setups, missing paper sizes, cross-tab breaks inside a merged heading, repeated row labels and chart layouts.
- **Print-time details**: Check static subreport expansion, section breaks, repeated group headers, totals, field visibility, text colors and section fills against native output. Extend barcodes, rich text and column layouts.

## Output and conversion

- **Excel, flow and image output**: Preserve merged cross-tab headings in Word and RTF, retain printable pages for more responsive HTML layouts and improve laid-out XLSX and images.
- **Conversion to RDL**: Translate growing text, visibility rules and filters to RDL. Compare the results in the target report viewer, including high-precision numbers shown as text.
- **Exchange between report formats**: Convert linked child data between Crystal and RDL, and confirm this before the shared schema becomes stable.

## Data sources

- **Live data**: Qualify native table links against approved report definitions and verify database projections with additional ADO.NET providers, including joined nulls and source order.

## Applications and platforms

- **Reports in the applications**: Check the Reader, Studio preview and export on Linux, linked subreports in installed applications and more NativeAOT profiles. Confirm the public API on each supported platform.
- **Access reports**: Check the shared report engine with native Access files, bounded expressions and reports, as the [Access design](../officeimo.access-design.md) requires.

## Production use

- **Test reports and rights**: Confirm redistribution rights and the terms for Crystal keys supplied by the caller. Keep original templates, matching data and native exports with their documented origin before fixing the first schema version.
- **Crystal collection coverage**: Resolve physical table names behind aliases and compare currently unreadable query sessions and prompt defaults without disclosing credentials.
- **A real report collection**: Run a real set of reports side by side with the original system on the same templates and data, without unexplained value differences or silent omissions, and with critical layouts approved.
- **Dependable operation**: Test concurrent batches, retries, cancellation and checking a report again after it was saved in Crystal. Publish support per report version, operation, output and platform.
