# Microsoft Access

Open work for reading, editing, creating and converting Access databases. The [support matrix](../../Sources/OfficeIMO.Access/SUPPORT.md) lists supported file versions and limits, and the [Access design](../officeimo.access-design.md) sets the scope.

## Tables and conversion

- **A06 keys and fields**: Extend [offline editing](../../Sources/OfficeIMO.Access/SUPPORT.md#offline-row-editing) to more field and key layouts, complex values, descending keys, composite relationships and cascades across several tables, keeping indexes and AutoNumber values correct.
- **A06 schema changes**: Support more type changes and field properties, and schema changes in databases with forms, queries or code. Affected references are checked first, and unknown dependencies block the change.
- **A06 safe rewriting**: Keep untouched objects intact when storage is rebuilt. Row edits never run data macros; they are blocked when required validation, calculations or macros cannot be honored.
- **A06 save locations**: Check offline saves on network volumes and macOS in addition to the current Windows and Linux checks.
- **A06 MDB and ACCDB conversion**: Convert more [table features](../../Sources/OfficeIMO.Access/SUPPORT.md#mdb-and-accdb-feature-assessment), with explicit choices for attachments, multivalued fields and lookups, and test signature handling with an independently signed file. Unsupported content stays blocked.

## Forms and reports

- **A07 Sales Management sample**: Complete the reverse edit of the [sample application](../../Sources/OfficeIMO.Access/SUPPORT.md#sales-management-application), including Jet 4 compact forms and two ACE 12 event bindings. The edited copies must reopen in Access with their resources and hidden queries.
- **A07 layout editing**: Edit images, more section and control types, common properties, and layouts with embedded events or more VBA. Unsupported controls are kept, and unsafe changes to them are blocked.
- **A07 checks in Access**: Resave edited forms and reports in desktop Access to confirm combo boxes, record sources, tab order, views, grouping and sorting, also with code attached.
- **A07 removing forms and reports**: Remove objects with more kinds of code and storage, and confirm in Access that removing the last class and creating it again works.
- **A07 application conversion**: Assess conversion of modern controls, split forms and undecoded layouts with files made in Access, separating limits of the target format from [limits of the writer](../../Sources/OfficeIMO.Access/SUPPORT.md#mdb-and-accdb-feature-assessment).

## Queries

- **A07 query editing**: Edit query layouts from more producers, more pass-through queries, wider `UNION` ordering, and repeated or renamed columns. SQL that isn't understood stays unchanged.
- **A07 query checks in Access**: Confirm edited queries, named controls and navigation shortcuts in Access design view after resaving. References in SQL and VBA that cannot be resolved block the edit.

## Macros and VBA

- **A07 macro actions**: Support actions with arguments beyond messages, cursor settings and page navigation, and bindings on more controls.
- **A07 table macros**: Support statements beyond comments, local assignments, simple comparisons, Null tests and validation errors, and confirm conditions, field assignments and event removal in desktop Access.
- **A07 macro checks in Access**: Confirm creating, replacing and removing standalone, embedded and table macros by resaving in Access, including the first macro in a database and databases with macros that can't be read. Macros are never run.
- **A07 form and report code**: Create code-behind for more forms and reports, and event bindings that are written but not run, beyond the [current VBA support](../../Sources/OfficeIMO.Access/SUPPORT.md#native-vba-persistence). Access and its VBA editor must open the result, with unrelated design content unchanged.
- **A07 design changes with code attached**: Edit more controls and [events](../../Sources/OfficeIMO.Access/SUPPORT.md#event-procedures-retained-by-layout-edits) on forms and reports that have code, keep unknown records, and confirm the changes by resaving in Access.

## Previews and report output

- **A08 expressions**: Extend [control expressions](../../Sources/OfficeIMO.Access/SUPPORT.md#scalar-control-expressions) with more aggregates, text collation, conversions, display masks, references and Boolean labels in more languages. User VBA functions, host references and side effects stay out.
- **A08 form previews**: Draw more native styles and images in [static form previews](../../Sources/OfficeIMO.Access/SUPPORT.md#static-form-preview).
- **A08 report layouts**: Support growing sections, nested groups, images, more controls and more saved designs in [bound reports](../../Sources/OfficeIMO.Access/SUPPORT.md#report-section-evaluation). Unresolved sources and event-dependent layouts are reported.
- **A08 report data**: Accept caller-supplied results from more query shapes than single-table selects, simple grouping, two-table joins and `UNION` queries. Running queries through a provider stays optional and under the caller's control.
- **A08 print settings**: Write print settings to more report designs. Compare paper sizes, orientation, margins, columns, keep-together and `[Page]`/`[Pages]` with [pages exported by Access](../../Sources/OfficeIMO.Access/SUPPORT.md#fixed-height-report-pages).
- **A08 appearance checks**: Compare PDF, HTML and PNG reports with [Access exports](../../Sources/OfficeIMO.Access/SUPPORT.md#native-report-pdf-references) for the Sales reports, check boxes, more fonts, Unicode, and short and long data. Check content and positions before allowing visual differences.

## Protection and older files

- **A09 passwords and encryption**: Open and write selected password-protected and encrypted databases, tested with files from Access, with clear errors and caller-owned passwords. Older user-level security is inspected without signing in or changing permissions.
- **A09 VBA signatures**: Inspect, keep, validate, remove and create VBA signatures in Access files, including differences between Access versions and what an edit does to a signature. Signed `.accdc` packages are not covered.
- **A09 Access 97 files**: Create, edit, save and convert Jet 3 databases beyond the [current read support](../../Sources/OfficeIMO.Access/SUPPORT.md#profiles-and-qualification-boundaries), confirmed with original Access 97 software.
- **A09 newer file variants**: Finish the supported modern ACCDB variants, complex fields in protected files, and damaged signed or encrypted input.

## Apps and integration

- **A10 export to documents**: Export schemas, object lists, form previews and evaluated reports to Word, HTML and PDF through the existing writers, and state clearly which kind of output each one is.
- **A10 Studio**: Browse database objects, extract content and preview edits in Studio with confirmation, and handle errors, empty files and protected files. Check Linux, Apple and browser apps separately.
- **A10 running queries**: Define an optional DbaClientX provider for queries or data movement. Its driver, license and platform limits need a decision first. Without it, reading tables and converting documents still work.
- **A10 packages**: Test the installed Access and Reader packages on the remaining systems.

## Platforms and quality

- **A11 platforms**: Check the base package and optional adapters on Windows, Linux and macOS for each supported framework, with trimming, NativeAOT and browser use tested separately.
- **A11 performance**: Measure inspection, first row, full scans, complex values, saving, creation, rendering, cancellation and memory over repeated operations in optional runs.
- **A11 complete workflows**: Prove full workflows with independent files: read, edit and save; create an application that Access can edit; convert with and without accepted loss; and turn supplied data into a report.
- **A11 examples and documentation**: Complete the package examples, support tables, sample file credits and upgrade notes, review the code independently, and check install examples against published packages.
