# OfficeIMO paginated reporting and Crystal Reports design

This is the design for OfficeIMO.Reporting, the shared first-party engine for paginated reports. It reads RDL/RDLC definitions and native Crystal .rpt definitions, binds application data, paginates once and writes PDF, page images, HTML, Excel, CSV, Word, RTF and data outputs from the same prepared result. RDL/RDLC and Access use the same reporting foundations and retain their own execution semantics. The [reporting roadmap](Roadmap/reporting.md) owns open milestones. Delivered contracts belong in each package README and support matrix.

## Product contract

Run a collection of existing Crystal reports from the same authoritative .rpt files authors continue to edit in Crystal Designer. An application supplies data and parameters, or explicitly resolves approved data sources. Operators inventory their reports, compare outputs against Crystal, move reports in batches, and reevaluate reports when templates change.

1. **Run Crystal reports directly.** Open a native .rpt, bind app-supplied data or explicitly select embedded saved records, and generate output on OfficeIMO’s first-party engine. Retain the report’s formula language and evaluation rules. Encrypted definitions and saved records need a format key that the caller supplies; OfficeIMO doesn't ship one.
2. **Run RDL, RDLC and Access reports.** Load a qualified definition, bind data from the application or an approved provider, and use the shared engine for the supported output profiles.
3. **Inventory the reports.** Discover data sources, tables and commands, parameters, formulas, subreports, objects and feature usage. Grade readiness by operation, find duplicates, and map database dependencies.
4. **Compare before switching.** Compare values and structure using independent semantic evidence and compare the visible output against native producer exports using the same data and run inputs. Record tolerances and acceptance per report.
5. **Convert when a report needs an editable replacement.** Save the supported definition as open OfficeIMO JSON or export RDL with a conversion report. Owner-authored OfficeIMO JSON is an optional input for this workflow.

### Boundary

- Implement parsing, evaluation, layout and rendering in first-party C# on .NET platform APIs and dependency-qualified OfficeIMO components. The program adds no third-party runtime dependencies, vendored code, external renderer, bundled fonts or new third-party license obligations. Keep vendor software and reference implementations outside shipped packages and ordinary builds and tests.
- Use permitted original files, controlled Crystal-authored variations, public documentation and independently observable results to define behavior. Never port, adapt or reference other implementations of these formats. Review applicable SAP terms and fixture rights for the proposed work and any redistributed evidence.
- Preserve the original report as the canonical input. A native resave changes its file fingerprint and triggers reevaluation. Report owners may separately move to open OfficeIMO JSON or RDL where the intended projection is qualified.

### What the contract covers

Running existing reports unchanged needs more than a reader and a basic band renderer. The baseline contract includes:

- **Full formula semantics**: both Crystal languages with `Local`, `Global` and `Shared` variables, arrays, ranges, loops and control flow, and the documented evaluation timing (`BeforeReadingRecords`, `WhileReadingRecords`, `WhilePrintingRecords`, `EvaluateAfter`), so running totals and print-time state come out as the report's authors intended.
- **Charts and cross-tabs** rendered from the evaluated data, including cross-tab suppression, totals and overflow across pages.
- **Subreports with independently bound data**: each subreport binds its own tables, resolvers or providers, linked to the parent row by its declared links, rather than reading one pre-joined table.
- **Live data** through host-supplied data source maps that approve each connection and command, alongside application-supplied data.
- **Tooling for large collections**: inventory, readiness grading, page-by-page comparison and acceptance records across thousands of reports.
- **Deployment** uses OfficeIMO 4.0’s `net10.0`, `net472` and `netstandard2.0` targets. Qualify runtime behavior on .NET 10 and Windows .NET Framework 4.7.2. Verify .NET Standard through actual consumers.
- **Licensing**: MIT, with no per-developer, per-server or per-user fees.

### Outside this baseline

- Writing Crystal definitions back for the vendor's designer. The exit path is the OfficeIMO definition or RDL.
- A visual band designer. Authoring is code-first definitions, text definitions with live preview in Studio, and agent-assisted authoring through `OfficeIMO.Tool`; a visual designer is a separate product decision.
- Platform-server features that exist outside a report definition: repositories, business views, universes, scheduling, OLAP grids and SAP BW sources. Report them as blockers when a native definition or optional export requires them.
- External function libraries as native code. Calls into them are blockers unless the host registers a managed replacement by name.
- Interactive viewer behavior: on-demand subreports, drill-down navigation, parameter prompting UI. Static output follows the documented print and export semantics of those features.

## Ownership and packages

| Capability | Owner | Boundary |
| --- | --- | --- |
| Shared definition and execution model, exchange format, typed values, data binding, grouping and sorting primitives, expression host, pagination, page model and report inventory | `OfficeIMO.Reporting` | Shared first-party engine over Core. Fonts, text measurement, images, chart primitives and JSON Schema validation use existing Core owners. Format-specific evaluation rules stay with their owning format packages. |
| Native `.rpt` reader, exchange-format import, Crystal and Basic formula languages and evaluation timing | `OfficeIMO.Reporting.Crystal` | Owns Crystal producer profiles, binary codecs, saved-record decoding, report provenance and behavior. Decrypts only with a caller-supplied format key. |
| RDL/RDLC read and write, RDL expression language | `OfficeIMO.Reporting.Rdl` | Qualify named 2008, 2010 and 2016 profiles individually. Preserve tablix and aggregate scope semantics. Write supported RDL with a conversion report. |
| PDF rendering, page images and PDF comparison | `OfficeIMO.Reporting.Pdf` | Thin adapter over the public `OfficeIMO.Pdf` API. PNG page images are rasterized from the same PDF pages. Shares the page model and gives it an outline and optional tags. The PDF comparison adapter extracts visible page facts for the shared comparison result. |
| Spreadsheet, CSV, document and HTML output | `OfficeIMO.Reporting.Excel`, `.Csv`, `.Word`, `.Rtf`, `.Html` | Thin adapters over `OfficeIMO.Excel`, `OfficeIMO.Csv`, `OfficeIMO.Word`, `OfficeIMO.Rtf` and the HTML writer. Each output package pulls in only its own engine: HTML doesn't depend on the PDF engine and DOCX doesn't depend on RTF. |
| Host-approved database reads | `OfficeIMO.Reporting` | `WithDatabaseAsync` submits a typed SELECT to the application. The host supplies its own ADO.NET connection and driver. |
| Access report rendering | `OfficeIMO.Access` adapter | Access decodes its report objects and expressions; the shared engine paginates and renders ([Access roadmap](Roadmap/access.md#previews-and-report-output)) |
| Text extraction for search and ingestion | `OfficeIMO.Reader.Reporting` | Thin Reader adapter over inspection of any supported definition |
| CLI, MCP, Workflows, PSWriteOffice, Studio | Existing hosts | Map inputs, call engine APIs, write machine-readable results |

The reporting package plan follows OfficeIMO 4.0. Use `net10.0`, `net472` and `netstandard2.0` for libraries as applicable to the owner. Qualify the initial .NET 10 runtime and CLI on Windows and Linux x64, followed by Linux containers and macOS for advertised operations. Qualify `net472` on Windows with a native Framework consumer and a Windows PowerShell 5.1 module payload. Treat `netstandard2.0` as a consumer compatibility surface with compile, restore and appropriate runtime checks. Validate each shipped target and surface separately. Where a needed API is absent on older targets, qualify an existing first-party compatibility path or implement it in the appropriate shared owner. Base packages install without Word, Excel, PDF or a database driver. Use Core’s chart drawing owner to avoid pulling in the aggregate document-format bridge. Inspect each resolved package graph and payload for additions to its dependency and notice baseline.

## Report model

One immutable definition model holds the report structure. Separate objects hold one run’s inputs, its evaluated result and its pages. Native Crystal, RDL, RDLC, Access, optional exports and code-first authoring use the same internal definition where the semantics agree. Typed format extensions preserve rules the common model cannot express, including Crystal band evaluation and RDL tablix and aggregate scopes.

| Layer | Content |
| --- | --- |
| Definition | Page setup, sections or regions and their items, groups, sorts, record and group selection, summaries and running totals, parameters, formulas, data source descriptors, subreports and links, styles, conditional properties. Every item has a stable identity independent of its display name |
| Expressions | Each formula keeps its source text and language tag (`Crystal`, `CrystalBasic`, `Rdl`, `Access`, `OfficeIMO`). Languages compile to one internal evaluation plan; source text is never rewritten during import, run or export |
| Data | Named tables with typed columns, defined row order, relations and subreport links. Main and subreport data stay distinct scopes |
| Evaluated result | Records after selection, the group tree, summaries, formula values by evaluation phase and per-item display values. Tabular and data outputs read this layer |
| Page model | Positioned text runs with measured fonts, lines, boxes, images, chart drawings and barcodes per page, plus the section and group each came from. PDF, image and fixed-page HTML read this layer |

Semantics that the shared layers can't express stay as typed extensions on the owning item, never as an untyped property bag. Input elements the importer doesn't understand stay attached to their source item with their location, so inspection reports them and a later importer version can use them.

The public inspection view lets callers walk sections, items, formulas, parameters and data sources without running anything. Code-first construction uses a builder that produces immutable definitions. Qualify representative Crystal and RDL callers before stabilizing the writable model and schema. Formula syntax trees, parser records and layout primitives stay internal.

## Report exchange format

Use an OfficeIMO-owned JSON document with a versioned schema and Core’s schema validation. During development, prove the candidate form against a native Crystal report with linked child data and an RDL report with nested tablix and aggregate scopes. Freeze schema v1 once both producer families and code-first consumers exercise the shared contracts.

Round-trip the supported OfficeIMO model data, stable identities, original formula text and language, and supported resources. Keep source provenance, opaque input retention and conversion or rendering loss distinct. An importer may retain an unknown item and still report it as unsupported for a requested operation. Supported images and resources can be inline or supplied through an explicit sidecar resolver. Establish output equivalence for named cases with identical data and environment.

## Crystal import

Native .rpt is the primary input. Detect the wire and producer profile, validate the compound-file structure, and use the shared OfficeIMO compound-file owner for bounded read access. First-party generation-specific codecs decode the definition, sections, object identities, parameters, formulas, data descriptors, saved records, nested reports, assets and source locations. Keep producer-specific wire details internal. The inspection result identifies unrecognized or missing content and its impact on requested operations. A caller explicitly enables saved data or supplies bindings. Retain source-byte identity separately from the normalized definition and semantic fingerprint.

`CrystalReport.ReadDefinition` opens the compound file once. It decodes the root and caches each referenced child for that read. It does not construct an executable data plan. The public snapshot contains declarations, positions in twips and source conditions, with optional root rows available only as a defensive copy. The same field, parameter, formula, total, layout and saved-index readers serve the narrower operations. Inspection associates each saved directory with its own scope, checks the stream references and retains the declared row count and field bindings. A folder search reuses the decoded directories for readiness checks. A limit reached while reading a directory stops further inspection of the file and keeps the names already read. The definition reader and linked data plan share the detail area and section style decoder. A direct list of data-only details has an explicit end and a visibility reference per section. The reader checks the object count, links and condition slots independently of formula execution. Line and box readers share endpoint and stroke decoding with layout. The definition retains the authored end section because pagination can move the endpoint to a different band. Unrecognized parts have locations. Chart data and child declarations do not enter the report's own field or summary lists. Query-session metadata needs independent qualification before the reader can return connection or command information.

Encrypted definition streams and saved-record batches use AES with full-block ciphertext feedback. The decoder is OfficeIMO's own code over .NET's built-in AES block cipher and OfficeIMO's zlib decoder. The byte order of each 32-bit word, the block feedback and the IV construction (from the stream header for definitions, from the batch geometry for saved records) were checked against real files. OfficeIMO doesn't distribute or embed a key: callers supply their own 16-byte key through `CrystalReportLoadOptions.FormatKey` (and `CrystalReport.CreateFormat(options)` for inventory scans), and without one an encrypted stream or a saved-data request fails with `ReportException` code `CRYSTAL_FORMAT_KEY_REQUIRED`. An inventory without a key lists encrypted definitions with a blocked `CRYSTAL_INVENTORY_PROTECTED_DEFINITION` finding. The record-frame byte mask is plain obfuscation and is read as part of the wire format.

Start with identifiable Classic Crystal Reports profiles represented in the evidence corpus. Qualify versions based on actual files and producer output, including an independently verified edit and resave. Detect RPTR, Enterprise and other unqualified variants and report their status. A later Crystal version’s ability to open an older file establishes that producer’s behavior.

The optional migration input is the OfficeIMO exchange format with a Crystal profile. Comparison of two routes into the reporting model requires evidence of equivalent inputs, resources and behavior. Equal model fingerprints alone cannot establish that an export carried every feature of the native file.

### Further input formats

A new importer maps its supported logical definition into the shared model and supplies any required producer-specific evaluation rules. It qualifies the mapping and output independently. Additional importers can reuse the same data binding, rendering and inventory tooling with scope recorded in the operation matrix.

## Formulas and evaluation

The Crystal and Basic front ends share a bounded tokenizer, typed expressions and statement evaluator. Each prepared run keeps the optional file label, refresh locale and viewer values supplied by the host. Row filters and subreports use that same snapshot. Formulas cannot discover the input path or the operating system account. The stored declaration fixes the result type, dependency slots and evaluation phase. Record filters, linked-row formulas and calculated fields bind through the same expression parser. The read pass stores Number or String results by source row before record selection, sorting and grouping. A print program reads the resulting order once per run and reuses the values when layout repeats. Each program checks its global names and types against the variable directory. A text result must fit the declared capacity, and retained characters count toward the work limit. Conversion can use a typed projection of a predicate only when the target preserves its meaning. Runtime values belong to the invocation or report run. Only a qualified variable scope can persist across rows or move between a parent and a linked child. The [function index](../Sources/OfficeIMO.Reporting.Crystal/FORMULAS.md) distinguishes working forms from differences and missing functions.

A formula can depend on an earlier formula, a selected record, a group, an ordered value, a page or the final page count. Bind those dependencies before rendering and reject cycles. Do not run field calculations, query commands or external functions to read source text. Preserve distinctions between Number and Currency, Date and DateTime, a missing parameter and a null record value. A print pass or page reflow must not apply an ordered update twice. Qualify changes to null handling, conversions, control flow and output placement independently.

RDL expressions follow the published RDL specification, with the built-in collections (`Fields`, `Parameters`, `Globals`, `ReportItems`, `User`) and aggregate scopes. Custom code blocks and custom assemblies are inert; calls into them are blockers unless the host registers a managed replacement.

Culture, time zone, print date and time, fonts and paper defaults are explicit run inputs with documented defaults. Nothing reads the host machine's culture or clock implicitly. Pure numeric and date primitives shared with other OfficeIMO evaluators move to Core only where the semantics are identical and tested as such.

For qualified Crystal Data Date and Data Time fields, set `ReportData.RefreshedAt` to the retrieval instant with the offset at the data source. Preparation snapshots it and requires it when a presentation output can display the fields. Tabular exports can run without this metadata. The generated RDL exposes a DateTime parameter for the local date and time at retrieval. Layout XLSX stores the time as a fraction of a day and requires whole-millisecond precision.

## Data, functions and providers

The engine evaluates selection, grouping, sorting and summaries. The caller chooses a source for each scope.

- **Application data**: `IEnumerable<T>`, `DataTable`, `DataSet`, `DbDataReader`, CSV or JSON, bound by table name and the column names and types the definition expects. The binder validates binding registration and the required schema before providers are called where those facts are available. Validate supplied row shape, link keys, cardinality and declared ordering as data is consumed.
- **A resolver** for subreport scopes receives the child definition identity, its invocation path, typed parent link values and the expected schema. Separate invocations of the same child can resolve different rows.
- **An approved provider** supplies a fresh closed connection for one immutable `ReportQuery`. The host maps every declared alias to a table and supplies integer equality joins. The engine verifies the join tree and quotes identifiers before the callback. A null result declines the read. The query contains no SQL from the report. The engine disposes the connection after a bounded read and retains only a row snapshot.

`WithDatabaseAsync` is the only database entry point. The generated SELECT uses named parameters for values. An ordered projection with a host-guaranteed unique integer key can push down direct integer comparisons, their top-level conjunctions and a date null exclusion when no read-time assignment observes rejected rows. Text collation, numeric conversions, disjunctions with nulls and changes to row order can change membership or evaluation. Other predicates stay local. The engine evaluates the original selection again and checks returned names, types, key order and row, cell and work limits. Database errors carry stable codes and omit provider messages.

Saved records, application rows, a resolver and an approved database read are explicit source choices per scope. An absent binding raises a diagnostic with the table, column or report location. Document join ordering, duplicate key and null behavior by producer profile. External function calls resolve only through opt-in host-registered names, typed signatures and managed delegates. Large runs stream rows and spill sorting and grouping to bounded temporary storage. Cancellation disposes provider enumerators and removes engine-owned spills and uncommitted output.

## Layout and pagination

The paginator places sections and items after measuring text with Core's font owners. It covers report, page and group headers and footers, multiple sections per area, repeated group headers, can-grow and can-shrink, suppression and suppress-if-blank, keep-together and keep-group-together, new page before and after, page number reset, underlay, multi-column details, page N of M and other page-count-dependent fields, inline and sectioned subreports, cross-tab and tablix horizontal overflow, and paper and margins from the definition or the run options.

The Crystal XI mailing-label profile places each record in one cell across a row and then down the page. A cell contains the ordered detail sections for that record, including blank spacers. Blank records occupy their assigned slots. Paper dimensions come from the report or an explicit caller selection when the report leaves them to the printer. Paginated outputs retain the label grid. Flow outputs and editable RDL preserve record order and report the loss of the grid and gutters.

The paginator measures a kept group before moving it to the next page. It repeats only the requested ancestor headings at a break. A group that exceeds one page can split at a band boundary. Running summaries use the same selected row order for the details and the group endpoints. The group area evaluates its page break condition once at the first record of the group. The first visible band carries any requested break. Repeating the header does not evaluate that rule again.

The definition and layout readers share the ordered threshold rules for numeric highlights. Section backgrounds, field visibility and font colors use the typed formula evaluator. Visibility and font rules bind declared operands once and compile for each distinct field type at their placements. The run supplies its unformatted value and original text color. It converts the numeric color to RGB at the point of use. Editable export uses the bound expression and refuses a rule it cannot preserve. For straight-line local assignments it binds the input of each assignment before replacing the previous value. A null result keeps the original font color. Text measurement and output share the inline styles for supported HTML header fields. Neither operation retrieves external resources.

Page-count-dependent content uses bounded reflow. The first pass records dependencies on final page count. Later placement iterations recompute measured bounds as necessary and commit print-phase effects once in the qualified order. A layout that doesn't converge within the limit is a diagnostic. Fonts are a run input; a missing font uses an explicit substitution table, every substitution is listed in the result, and comparison runs require the same fonts on both sides.

A fixed Crystal report-header underlay paints at its authored first-page position. A fixed page-header underlay repeats behind the details. The following band starts at the same vertical position as the underlaid band and paints in front of it. Check the painted bounds against the physical footer on each page. The definition and page readers use the same embedded picture references, scaling rules and bitmap decoder. Flow exports retain the underlay content in reading order and report the lost overlap. Editable RDL rejects repeated page-header underlays. It preserves overlapping body positions and reports differences for renderers with soft page breaks and for separate physical page headers. Layout XLSX rejects a floating drawing that would cover text painted in front of it in the source layout.

Field, footer and cross-tab display strings share the typed formula compiler. The language flag selects the grammar. Each call owns its local variables and consumes the report work budget. A display must be stable when pagination measures it again.

A cross-tab display expression binds to its summary cell within the full matrix. Page and flow layout use the same positions and numeric aggregates. Referencing another cell reads its sum directly, so display formulas cannot call one another. The grouped data already indexes members by path. Text lookups use that index with the sort order assigned during grouping.

A growing report-header matrix splits at whole columns and rows. Integer, monthly and two-level XI cross-tabs share the same cursor for the blank page header, per-record detail space and report footer following the grid. A grouped grid with these blank bands requires each continuation to begin at a parent heading. Both stacked Currency values must fit their individual bounds. Horizontal pages share a logical page number. Flow exports keep one table. When a grouped grid and blank bands fill each section, responsive HTML takes spans from the axis members and prints the same pages as fixed HTML. The page and work limits apply to both views. A reading-only run with reported differences can still show repeated labels if headings do not fit. The qualified Crystal cross-tab grid uses centered hairline rules in PDF. Layout XLSX uses worksheet hair borders, and RDL uses quarter-point borders. The blank intersection of the row and column headings has no frame of its own.

Grouped charts bind the declared group level, summary operation and field type before choosing a chart shape. An unresolved reference or a percentage in an absolute series stops compilation.

A supported Crystal companion column chart plots the complete cross-tab column totals after record selection. It shares the matrix evaluation, including categories beyond the first horizontal page. The shared renderer keeps the authored chart bounds and titles, converts plot values to double precision, and supplies the appearance of the plot, axes, and labels. Presentation exports list those differences in the returned report, or stop when `LossPolicy` is `OfficeLossPolicy.Fail`. Presentation exporters reuse the chart image from the evaluated result. RDL export authors an editable column chart and matrix against the same filtered dataset. Its conversion report records the destination renderer's chart styling and plot precision differences.

## Outputs

| Output | Source layer | Contract |
| --- | --- | --- |
| PDF | Page model | Same pages as fixed-page preview; outline from the group tree; embedded fonts; optional tagged structure |
| Image (PNG) | Page model | One image per page, rasterized from the PDF pages by `OfficeIMO.Reporting.Pdf` |
| Fixed-page HTML | Page model | Pages at their printed size: positioned HTML text, inline SVG for rules, boxes and shadows, and embedded pictures. Browsers draw the text with their own fonts, so line breaks can differ slightly from PDF. No dependency on the PDF engine |
| Flow HTML | Evaluated result | Responsive reading view with print pages for intact grouped matrices. Other layouts report dropped positions. |
| Tabular XLSX and CSV | Evaluated result | One row per detail record with typed cells, group and summary columns per profile |
| Layout XLSX | Page model and result | Cells aligned to item positions with typed values |
| Editable DOCX (`OfficeIMO.Reporting.Word`) and RTF (`OfficeIMO.Reporting.Rtf`) | Page model and result | Paragraphs and tables reconstructed from bands, with a loss report for positioning flow layout can't keep |
| Data (JSON, XML) | Evaluated result | Records, group tree and summaries for downstream processing and comparison |

The XML data export writes XML 1.0, which can't carry most C0 control characters (U+0000 to U+001F other than tab, line feed and carriage return), even as character references. A value, group key, summary or name that contains one fails the export with `REPORT_DATA_XML_CHARACTER` instead of being altered or escaped into a private convention. The JSON data export represents the same text exactly.

Path outputs are staged and committed after the run and its export succeed. Cancellation or an export failure preserves the existing destination under the qualified file commit contract. An I/O failure can leave partial bytes in a caller-owned output stream. Several prepared outputs can be written from one run without querying data or reevaluating print-time state. Strict mode blocks any unsupported behavior that could affect the requested output. An explicit preview policy can render visible placeholders with object-level omissions and corresponding export status.

## Inventory, comparison and acceptance

**Inventory.** `ReportInventory.Scan` walks a folder using registered format inspectors and bounded entry count, file size and parallelism. Crystal inspects native `.rpt` files, and RDL inspects RDL, RDLC and candidate RDL-definition exchange files. The inventory records known profiles, original-byte hashes, qualified definition fingerprints, feature counts, available dataset and parameter declarations, external binding status, and compile readiness by output. When a Crystal saved-record catalog uses an unsupported layout, `SavedDataFinding` records the cached-data blocker alongside the definition's readiness with application data. Encrypted Crystal definitions scanned without a format key are listed with a blocked finding. Definition fingerprints describe the qualified model and exact source duplicates use the original-byte hash. JSON and HTML include duplicate groups, feature counts, external binding totals and blockers. The scanner leaves data connections, queries and formulas inert.

**Crystal collection inspection.** Name searches reuse the inventory traversal and the definition reader. The readiness check shares the decoded main and child definitions, verified images and document properties. Each scope has its own cache and the tree shares one pixel allowance. Table aliases come from field bindings. A display caption can include a field name without being a table reference. The result gives scope, kind and name alongside redacted blocker codes. Page comparisons distinguish active printer options and preserve unspecified margins without opening a device. Parameter comparisons include the prompt and the field used for choice lists. The RDL writer quotes a prompt that could otherwise be evaluated as an expression. After reading the declarations in each report, the reader resolves formatting conditions against the stored formula slots. This keeps the location of a broken reference even when its target appears later. The layout and definition readers share the date and clock rules. A standalone field's type comes from its declaration, even if it follows the placement. A date in a text object belongs to its run. Comparison checks the effective date pattern, the calendar override and whether the clock appears. The month and year format omits the unused day separator. An unreadable clock still leaves a finding when its display is disabled.

Semantic comparison follows condition bindings and evaluation settings. It compares recognized formulas by token and preserves literal source for selections the report can display and for unsupported syntax. Incomplete definitions always leave the comparison unresolved. The command line and PowerShell expose these operations explicitly. Ordinary single-file inspection keeps its original summary.

The Crystal inventory counts each chart and cross-tab as an object. A cross-tab owns its authored cells. Their fields, runs and formatting use the ordinary object reader with separate paragraph state and the same record, text and item limits. Comparison visits cells in source order. The reader verifies their level and measure bindings after the surrounding declarations are available. Chart-local and cross-tab-local groups and summaries stay out of the report-level counts. Chart inventory, tabular execution readiness and chart rendering readiness are independent.

**Semantic comparison.** Compare typed values, row order, group membership, summaries, selection and formula behavior with independent producer data exports or authored expected-value fixtures. Run on the same bound inputs and producer settings. Mark evidence missing when only a PDF is available for a claim that needs source rows or internal values.

**Page comparison.** Read native and OfficeIMO PDFs through OfficeIMO.Pdf. Compare page count, row-to-page placement, repeated content and visible text, boxes, images and geometry, with optional raster differences and named tolerances. Report differences per page and item with an HTML view through Core's diff report. Where an owner has a native data export, compare its structure and values directly. A partial producer artifact can qualify only the pages or facts it contains.

**Acceptance records.** Record original source bytes by hash, normalized definition fingerprint, binding schema and effective mapping, data and parameter snapshots or hashes, resource and environment identifiers including fonts and paper settings, engine and profile version, outputs requested, hashes of independent references, results and approver. A source change, engine/profile update or material change in those inputs invalidates the dependent acceptance evidence. A compiled-plan key uses the source identity and the options that affect compilation. A separate run/acceptance key includes data and rendering inputs. Keep templates, private data and export references at the owner unless qualified for redistribution.

## Conversion

Save supported OfficeIMO model data to the exchange format with a defined round-trip contract. Report source features that were omitted or retained opaquely during import. Saving as RDL translates formulas only for proven functions and constructs and reports unsupported expressions, section behavior and objects. Strict conversion blocks on output-affecting loss. Explicit-loss conversion completes with the list of differences. A conversion that rewrites Crystal formulas into OfficeIMO expressions requires same-input behavioral proof.

## Public API

A report file becomes another document in two calls: load, then save. Loading is inert. A save checks the features its output needs, takes a snapshot of the rows and parameters, evaluates the data and lays the pages out. The definition, plan, prepared run and result types are internal.

~~~csharp
using System.Data;
using System.Globalization;
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

DataTable invoices = LoadInvoices(); // named after the report dataset
var data = new ReportData(invoices) {
    TimeZone = TimeZoneInfo.Utc,
    PrintDate = DateTimeOffset.UtcNow
};
data.Parameters.Set("InvoiceId", 12345);

ReportDocument invoice = RdlReport.Load("Invoice.rdl").WithData(data);
invoice.SaveAsPdf("Invoice.pdf", options: new ReportPdfExportOptions { Culture = CultureInfo.GetCultureInfo("en-GB") });
invoice.SaveAsExcel("Invoice.xlsx");
~~~

`CrystalReport.Load` has the same shape. `CrystalReportLoadOptions` carries the format key and `UseSavedData`.

On-demand child data stays outside the page plan until the host sets `CrystalReportLoadOptions.ExpandOnDemandSubreports`. This expands supported placements for static output. Parameter links pass their values without adding a filter. Selection links identify a child field as well as a target parameter. Data-only runs do not call the resolver for these children. Export to editable RDL fails if it would replace an interactive link with an active child report.

A single borderless child in a detail or report footer can continue across pages. The paginator uses measured child bands and retains the parent row while moving to a new page. Content that crosses a cut, repeating child groups and uncertain borders prevent that split.

A subreport without saved child data takes its rows from `ReportData.SubreportResolver`. It is called once per placement with a `ReportSubreportRequest` that carries the child identity, the invoking object, the typed link values in `Parameters`, the expected `Columns` and, for detail invocations, the parent row index. The returned table is copied; returning `null` fails with `REPORT_SUBREPORT_DATA_MISSING`.

~~~csharp
data.SubreportResolver = (request, token) =>
    LoadOrderLines(Convert.ToInt32(request.Parameters["OrderId"], CultureInfo.InvariantCulture), request.Columns, token);
~~~

Inventory uses the same readers:

~~~csharp
ReportInventory inventory = ReportInventory.Scan("Reports", new ReportInventoryOptions {
    Recurse = true,
    MaxDegreeOfParallelism = 4,
    Formats = [CrystalReport.Format, RdlReport.Format]
});
inventory.SaveAsHtml("inventory.html");
~~~

- Loading from a stream reads from its current position and leaves it open. Loading and inventory never run queries, formulas or custom code.
- `ReportDocument` is immutable. `WithData` returns a document bound to one set of rows and parameters, which reuses the same evaluated rows and pages for every save. A document without data can be shared by concurrent saves that each pass their own `ReportData`.
- `ReportData.Parameters` distinguishes missing parameters, explicit null, scalar values, lists and ranges. Declared defaults apply when a value is missing and the report allows it.
- Output names match the rest of OfficeIMO: `SaveAsPdf`, `SaveAsExcel`, `SaveAsWord`, `SaveAsHtml`, `SaveAsRtf`, `SaveAsCsv`, `SaveAsJson`, `SaveAsXml`, `SaveAsRdl`, `ToImages` and `SaveAsImages`, with async forms. A choice between data and page layout is a property of the output options.
- Every save returns an `OfficeConversionReport`. `LossPolicy` in the output options decides whether a difference is listed or stops the export. Paths are staged and replaced only after the export succeeds. Streams stay open.
- `ReportFormat` instances come from the format packages. Applications choose which formats a scan uses but don't define new ones.
- Failures raise `ReportException` with a stable `Code` and a `Location` in the report. Argument errors, cancellation and the shared `OfficeLimitExceededException` for input limits keep their standard .NET and OfficeIMO types.
- The exchange format and the Crystal container, record and codec types stay internal until their contracts are qualified.

### RDL packages with subreports

Use `report.SaveAsRdl("Invoice.zip", new RdlExportOptions { Package = true })` for a supported Crystal report with linked detail or report-footer subreports, or independent inline report-header or report-footer subreports. The archive contains `Report.rdl`, the named child RDL files, and `Manifest.xml`. The path overload replaces the destination atomically. Crystal connections and saved rows are omitted, so the host supplies the data.

1. Load the entry named by `RdlPackage/@root`. Use the `Report` element to map the root dataset columns, parameters and optional print date or data-refresh parameters.
2. Register each `Subreport/@file` under `Subreport/@name`. For a stream-based ReportViewer host, use `LoadReportDefinition` for the root and `LoadSubreportDefinition` for the children. [Microsoft ReportViewer child definition API](https://learn.microsoft.com/en-us/previous-versions/visualstudio/visual-studio-2010/ms252198(v=vs.100))
3. Use the callback report name to select the corresponding `Subreport` entry. If its `activeParameter` is false, supply an empty table with the declared fields and skip data resolution. Otherwise, convert the callback parameter values to the declared CLR types and bind the returned table under the declared dataset name. A `detailRowParameter` identifies the zero-based detail position after RDL filtering and sorting. Report-header and report-footer invocations use their site without a detail ordinal.

The `sourceId`, `sectionOrdinal` and `object` attributes identify the original Crystal invocation. Use them with the detail ordinal when two invocations have identical link values and still need different data. An independent header or footer supplies an empty set of linked parameters. Use its invocation attributes to look up its typed table. A transparent header child uses the printable width remaining at its location. Inspect the conversion diagnostics for layout and binding differences.

When a child declares `contextDataset`, supply that dataset with a single Boolean `Active` column. Add one row with `Active` set to true for an active callback. Supply the same schema with zero rows for an inactive callback. ReportViewer uses this context to keep static child headings and footers visible when the business dataset is empty.

A root print date or data-refresh parameter marked optional is required only when an active child uses it. The generated RDL reports a missing date at that invocation before requesting the child's data.

## Hosts

- **Workflows** owns the shared host path. It registers `report-*` routes with `OfficeConverter`: `OfficeReportExportOptions` reads rows and parameters from objects or a JSON file, and the destination's extension selects the format. `OfficeReportInspection` returns the outputs a definition supports.
- **OfficeIMO.Tool CLI**: `report inspect` and `report export`, with JSON output. Scanning a folder, comparison and conversion remain open.
- **OfficeIMO.Tool MCP**: `officeimo_inspect_report` and `officeimo_export_report`. The Crystal format key comes from a file named by the server's `OFFICEIMO_CRYSTAL_FORMAT_KEY_FILE` environment variable, so an agent never handles it. Report files and data opened through MCP use the limits for untrusted input.
- **PSWriteOffice**: `Get-OfficeReportInfo` and `Export-OfficeReport`, with rows from pipeline-friendly objects, `DataTable`, `DataSet` or a JSON file. Comparison and conversion remain open.
- **Studio**: open supported definitions; inspection tree, render with a sample data file, export, and side-by-side comparison of two PDFs. Studio text ships in every shipped language in the same change, and `Website/data/studio_features.json` records where each capability works.
- **Reader**: `OfficeIMO.Reader.Reporting` exposes report text and structure to search and ingestion pipelines.

## Security and limits

Definitions are inert on load, inspection, scan, conversion and comparison. Connection descriptors, links, function calls and document-sourced paths stay inert unless an approved run resolver explicitly handles them. Redact connection details in inspection, inventory reports, logs and diagnostics. The formula engine has no file, network or process operations. Host-registered managed functions are trusted caller code and require explicit opt-in.

Checked arithmetic and configurable limits apply to container streams and decompression, XML and JSON depth, element counts, formula size, recursion and loop iterations, subreport depth, rows per scope, spills, pages, images and decoded resources. Invalid input, limits and cancellation release engine-owned handles and uncommitted path outputs. Caller-owned streams follow the I/O contract above.

## Tests and evidence

- **Native Crystal.** Use permitted independently authored .rpt files and controlled variants. Record original hashes, producer and build, saved data or supplied inputs, parameters, fonts, printer and page settings, and the native output for the exact run. Include a resave in Crystal, corrupt and unsupported inputs, a linked subreport, multiple output profiles, and a cross-tab that continues horizontally.
- **RDL, RDLC and Access.** Pair original project fixtures and expected results with independent producer output for advertised compatibility. Include nested tablix and aggregate scope for the first RDL profile. The Access report work keeps its own expression and report acceptance criteria and uses the shared engine when the contract is qualified.
- **Exchange format and code-first authoring.** Use hand-authored and builder-produced definitions to exercise the supported model. Compare normalized structure, preserved formula and resource data, and behavior after round-trip. Test unknown extensions and loss policy explicitly.
- **Formula semantics.** Test each supported function family and language construct with public reference behavior or owner-produced cases. Verify exact selected records, grouping and sort, typed values, calculations and print-phase behavior. Freeze the clock, locale and data.
- **Optional import and conversion.** Qualify owner JSON fixtures by producer variant. Record omissions and prove strict conversion diagnoses loss. Unknown inputs remain distinguishable from known unsupported features.
- **Independent visual references.** Compare Crystal, SSRS/RDLC and Access output for advertised profiles, with the same data, parameters, fonts and paper settings. Keep rights-constrained inputs and references outside the repository and pin them by hash. Keep the vendor-free build and ordinary correctness suite separate from optional producer qualification.
- **Runtime and packages.** Exercise cancellation, resource limits, concurrent independent runs, file commit and stream failure contracts. Inspect the resolved dependency and notice graph for every shipped target. Prove normal installation and end-to-end rendering in a clean .NET 10 Linux container and on Windows, with the Windows Framework and host payload checks for their advertised operations.

Closure records identify producer and wire profile, feature, operation, output, shipped surface, target, fixture and input hashes, independent oracle, exact semantic assertions, and the expected rejection or failure behavior. Geometry tolerances are named per fixture class. Host-dependent resource measurements stay in explicit opt-in runs. Missing evidence keeps the affected support row open.

## Open decisions

1. **Package names**, in particular for the Crystal import package.
2. **Visual designer**: whether Studio gets a band designer after live data support, or authoring stays code, text definition, preview and agents.
3. **Viewer component**: whether an embeddable web or desktop viewer with parameter prompts and drill-down is product scope, and on which UI stack.
4. **Producer qualification and pilot reports**. Identify licensed Crystal producer setups, allowed fixture and output use, the wire profiles present in pilot reports, and where templates, snapshots and reference output are held.

## References

- [SAP Crystal Reports help](https://help.sap.com/docs/SAP_CRYSTAL_REPORTS): formula language references (Crystal and Basic syntax), functions, evaluation time, sections and exports.
- [Report Definition Language specification](https://learn.microsoft.com/en-us/openspecs/sql_server_protocols/ms-rdl/53287204-7cd0-4bc9-a5cd-d42a5925dca1): RDL schema and expression model.
- [Access design](officeimo.access-design.md): ownership, qualification states and evidence rules this design follows.
- [JSON Schema validation design](officeimo.json-schema-design.md): validation of the exchange format.

These references establish semantics and input formats. They do not establish OfficeIMO support for any profile until its milestone closes.
