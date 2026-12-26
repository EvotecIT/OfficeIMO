# OfficeIMO package catalog

This catalog lists every OfficeIMO package: what it covers, how it relates to the other packages and which third-party libraries it depends on. Package READMEs show installation and usage; their support matrices give exact coverage and known limits.

## Dependencies

OfficeIMO keeps document engines first-party and optional integrations isolated. The table calls out direct non-OfficeIMO runtime dependencies that matter to package selection; Microsoft/BCL compatibility packages are still used where older target frameworks need platform APIs.

| Package family | Direct external runtime dependency | What OfficeIMO owns |
| --- | --- | --- |
| Drawing, OneNote, Markdown, RTF, OpenDocument, AsciiDoc, LaTeX, OPML, DocBook, CSV, YAML, EPUB, ZIP | No third-party document engine | Parsing, object models, writing, rendering primitives, safety limits, and diagnostics |
| CAB and passive MSI extraction | None | Managed Cabinet decoding, embedded MSI payload mapping, bounded extraction, and path validation |
| JavaScript and browser assets | None | Strict TypeScript document layers, streaming XLSX/CSV and embedded portable scripts |
| Apple iWork source reading | No third-party document engine | Bounded package, Snappy/IWA, protobuf-envelope, record-preservation, and Pages/Numbers/Keynote projection layers |
| Word, Excel, PowerPoint | No third-party document engine | Package and XML layers, editable object models, lifecycle, validation, conversions, managed image export, and first-party `.doc`/`.xls`/`.ppt` support |
| HTML document contracts (`OfficeIMO.Html.Core`) | None | Owned nodes, immutable snapshots, edits and parser/charset contracts |
| HTML syntax provider (`OfficeIMO.Html.AngleSharp`) | AngleSharp and `System.Text.Encoding.CodePages` | Translation to owned nodes, selector/serialization services and charset-provider integration |
| HTML conversion and rendering | [AngleSharp](https://github.com/AngleSharp/AngleSharp) and AngleSharp.Css | Resource policy, media filtering, layout scene, and PNG/JPEG/TIFF/SVG/WebP output; opt-in bridges add RTF, MHTML, email rendering, and PDF workflows |
| PDF | `System.Memory` on .NET Standard 2.0 and .NET Framework 4.7.2 | PDF parsing/writing/rendering, password security, signature structure, preservation policy, limits, and diagnostics |
| Email, email stores, and address books | `System.Text.Encoding.CodePages` | EML/MIME, MSG/OFT, TNEF, mbox, PST/OST, OLM, Zimbra TGZ, NSF, EMLX, Outlook OAB, MAPI projection, protected-wrapper preservation, limits, and diagnostics |
| Optional Security provider | [Bouncy Castle](https://www.bouncycastle.org/csharp/) and `System.Security.Cryptography.Xml` | CMS/S/MIME/RFC 3161/X.509/XML DSig orchestration behind one typed provider explicitly supplied to Word, PDF, or Email |
| Optional ChartForgeX bridge | [ChartForgeX](https://github.com/EvotecIT/ChartForgeX) | Vector-first visual artifact conversion, OfficeDrawing fidelity reports, and Word, Excel, PowerPoint, and PDF placement |
| Visio | None beyond the shared core | VSDX/VSTX/VSSX and macro-enabled package model, bounded legacy binary import, diagram builders, editing, validation, topology, and PNG/JPEG/TIFF/SVG/WebP export |
| MarkdownRenderer.Wpf | Microsoft WebView2 | Rendering shell, presets, plug-in model, and WPF host contract |
| Jupyter Notebook | `System.Text.Json` | Bounded notebook reads, typed editing and structural preservation of saved JSON |
| Optional document AI | [OfficeIMO.AI](../Sources/OfficeIMO.AI/README.md) and [IntelligenceX adapter](../Sources/OfficeIMO.AI.IntelligenceX/README.md) | Read-only questions, summaries, field extraction and proposed structure with bounded source evidence; .NET 10 and caller-selected model execution |
| Optional Apple raster codec | Installed Apple ImageIO, CoreGraphics and CoreFoundation frameworks | Bounded HEIC/HEIF composition, transforms, alpha and color policy in Core, with explicit .NET registration |
| Optional OCR providers | A caller-supplied executable or an installed Tesseract CLI | Neutral request/result/geometry contracts, bounded provider execution, and opt-in Reader/PDF integrations |
| Google Workspace packages | `System.Text.Json` and platform HTTP/cryptography | Credentials abstraction, request/retry logic, Drive placement, translation plans, and reports; no Google client SDK |
| Converter packages not listed above | Only the OfficeIMO format packages they connect | Feature mapping, limits, loss reports, and destination APIs |

## At a glance

| Surface | Current repository coverage |
| --- | ---: |
| Modern Office authoring/editing | `.docx`, `.xlsx`, `.pptx`, `.vsdx`, `.vstx`, `.vssx`, `.vsdm`, `.vstm`, `.vssm` |
| First-party legacy binary support | Word 97–2003 `.doc`, Excel BIFF8 `.xls`, PowerPoint 97–2003 `.ppt`/`.pot`/`.pps` |
| First-party Apple iWork support | Modern IWA-based `.pages`, `.numbers`, and `.key` read/inspect plus editable or visual-fallback projection; bounded template-free Keynote text/image/table slides, Pages body documents and Numbers scalar-table spreadsheets |
| First-party offline OneNote support | Desktop/FSSHTTP `.one`, `.onetoc2`, `.onepkg` |
| Jupyter notebooks | Bounded `.ipynb` codec, Reader projection, PDF, standalone HTML, Markdown, editable Word reports and structured table export |
| Managed PNG/JPEG/TIFF/WebP/SVG document export | Drawing; Word, Excel, PowerPoint, HTML, OneNote, Visio, and PDF; HTML-backed email and EPUB; ODT/ODS/ODP through their Office adapters |

The checkboxes describe the exact level of support: authoring, editing, reading, preserving, inspecting, converting, or exporting. A checked inspection or preservation item is not presented as full authoring support.
## Packages

Every checked item below is implemented today. Detailed behavior, examples, and fidelity boundaries live in each project README.

### Native formats and shared foundations

#### [OfficeIMO.Core](../Sources/OfficeIMO.Core/README.md)

- [x] Common `Save`, `SaveAsync`, `SaveCopy`, `ToBytes`, and `ToStream` lifecycle contracts used across formats
- [x] Immutable RGBA colors, named colors, hexadecimal parsing, palettes, and cross-format visual themes
- [x] Image identification, dimensions, MIME metadata, fit modes, projection, cropping, and transform helpers
- [x] Bounded async remote-image loading with URL policy, byte limits, media checks, and diagnostics
- [x] Font descriptors, deterministic text measurement, TrueType font discovery, and glyph-outline reading
- [x] One shaping-provider contract with a dependency-light managed core-Arabic/TrueType implementation and explicit fallback diagnostics
- [x] Shapes, paths, gradients, shadows, clipping, transforms, vector scenes, and text blocks
- [x] Shared chart kinds, chart snapshots, series data, renderers, and visual-quality reports
- [x] Dependency-free raster buffers, drawing canvases, compositing, patterns, data bars, and sparklines
- [x] First-party PNG/JPEG identification, decoding, encoding, and raster export paths
- [x] Explicit composited-GIF frame selection or animation rejection with typed loss evidence
- [x] Dependency-free TIFF output with uncompressed, PackBits, or Deflate strips and deterministic lossless WebP encoding with common raster export options
- [x] Shared SVG primitive writing and scalable drawing export
- [x] Single and batch image-export builders with dimensions, source metadata, and diagnostics
- [x] Reproducible, output-validated identification, decode, encode, resize, and placement-optimization benchmarks with opt-in library comparisons isolated from runtime packages

_Dependency footprint:_ no third-party runtime dependencies; Microsoft's `System.Text.Encoding.CodePages` on netstandard2.0 and net472 only, for double-byte legacy code pages.

#### [OfficeIMO.Archives](../Sources/OfficeIMO.Archives/README.md)

- [x] Bounded ZIP metadata traversal with ingestion warnings and verified member reads in memory
- [x] Managed ZIP extraction with path, declared-size, decoded-length and CRC validation
- [x] Managed single-cabinet extraction with Store, MSZIP, and LZX compression
- [x] Passive MSI extraction maps embedded CAB members through authored Directory, Component, File, and Media tables
- [x] Selective output, path and collision validation, finite resource limits, cancellation, and atomic destination publication
- [x] TAR (ustar, pax, GNU, v7) reading and extraction, plain or wrapped in gzip, Zstandard, xz, lzip or Brotli, and single compressed files; links and device records are listed but never created
- [x] Reproducible ZIP, TAR, .tar.gz and gzip creation with a managed Deflate encoder that gives identical bytes on every platform
- [x] ISO 9660 images with Joliet and Rock Ridge names, links and permissions: reading, extraction and deterministic writing
- [x] Windows imaging files (WIM), uncompressed or with XPRESS or LZX, including several images and split sets: reading and extraction
- [x] XAR archives, and the files that flat macOS installer packages (.pkg) install: reading and extraction
- [x] Opt-in recovery of verified members from damaged ZIPs, with a report of skipped ranges
- [x] Public CRC-32, CRC-32C, CRC-64, Adler-32, xxHash32 and xxHash64, and corruption errors that give the byte offset

_Dependency footprint:_ `OfficeIMO.Core`, plus Microsoft compatibility packages (`System.Memory`, `Microsoft.Bcl.AsyncInterfaces`, `System.Text.Encoding.CodePages`) on netstandard2.0 and net472 only; extraction does not execute installers or custom actions. Cabinet sets, external MSI payloads, and action-dependent installation layouts are unsupported; see the [support matrix](../Sources/OfficeIMO.Archives/SUPPORT.md).

#### [OfficeIMO.IWork](../Sources/OfficeIMO.IWork/README.md)

- [x] Bounded ZIP, directory-bundle, nested `Index.zip`, Snappy-framed IWA, ArchiveInfo, MessageInfo, and protobuf-envelope reading
- [x] Application detection, producer build history, raster/PDF preview discovery, defensive package-entry access, and preservation of primary and auxiliary IWA payloads
- [x] Extended semantic projections: rich Pages content/layout/images/tables; sparse typed Numbers cells/formulas/merges/table metadata; and positioned Keynote rich text/images/tables/notes
- [x] Opt-in `OfficeIMO.Word.IWork`, `OfficeIMO.Excel.IWork`, and `OfficeIMO.PowerPoint.IWork` adapters with editable reconstruction versus visual fallback reports
- [x] Independently sourced corpus evidence across Pages 14.1/14.5, Numbers 11.1–15.1 histories, and Keynote 8.1/14.5/15.2.1
- [x] Template-free native Keynote slides with rich text, PNG/JPEG images and scalar tables; native Pages body documents with page settings and rich paragraphs; independent decoding and fixture-specific Apple reopen/export/edit evidence
- [x] Template-free native Numbers scalar-table spreadsheets with independent decoding and native open/edit/save/export evidence
- [x] Preservation-aware unchanged native saves, direct Keynote image moves/resizes and existing Numbers numeric/boolean cell edits through separate sessions over immutable source snapshots, with explicit visual-cache acceptance and operation reports

_Dependency footprint:_ only `OfficeIMO.Core`; the package and IWA readers are first-party implementations. Word, Excel, and PowerPoint remain independent unless an iWork adapter is installed explicitly.

#### [OfficeIMO.Data.Arrow](../Sources/OfficeIMO.Data.Arrow/README.md)

- [x] Bounded synchronous and asynchronous Apache Arrow record batches from any forward-only `DbDataReader`
- [x] Native Boolean, numeric, decimal, temporal, GUID, binary, and text arrays with explicit unsupported-type policy
- [x] Shared adapter for OfficeIMO Excel, CSV, and ordinary ADO.NET providers without adding Arrow to their runtime graphs

_Dependency footprint:_ `OfficeIMO.Core` and Apache.Arrow; Excel and CSV remain independently usable.

#### [OfficeIMO.Data.Conversions](../Sources/OfficeIMO.Data.Conversions/README.md)

- [x] Streaming conversions between JSON, JSON Lines, YAML, XML and CSV, with exact numbers and per-code loss reports
- [x] Rows of JSON, YAML and XML as a public `DbDataReader` (`StructuredDataReader`) for bulk copy, Arrow and other ADO.NET consumers
- [x] One documented XML convention and canonical-only CSV type inference

_Dependency footprint:_ `OfficeIMO.Core`, `OfficeIMO.Yaml` and `OfficeIMO.Csv`; `System.Text.Json` on netstandard2.0 and net472 only.

#### [OfficeIMO.Data.Conversions.Excel](../Sources/OfficeIMO.Data.Conversions.Excel/README.md)

- [x] Worksheets and workbooks to JSON, JSON Lines and XML; JSON, YAML and XML rows to workbooks through the streaming writer

_Dependency footprint:_ `OfficeIMO.Data.Conversions` and `OfficeIMO.Excel`.

#### [OfficeIMO.Data.Generators](../Sources/OfficeIMO.Data.Generators/README.md)

- [x] Compile-time `RowMapper<T>` configuration shared by Excel, CSV, and other `DbDataReader` sources
- [x] Primary column names, aliases, inherited writable properties, and build diagnostics for unsupported model shapes
- [x] Reflection-free generated mapping validated in a NativeAOT consumer

_Dependency footprint:_ build-time Roslyn analyzer only; no generator assembly is deployed with the application.

#### [OfficeIMO.Drawing.ImageIO](../Sources/OfficeIMO.Drawing.ImageIO/README.md)

- [x] Opt-in Apple ImageIO tile decoding for Core's bounded HEIC/HEIF composition
- [x] Explicit .NET codec registration for image conversion and document insertion, with no automatic activation in PSWriteOffice, Tool or Studio

_Dependency footprint:_ only `OfficeIMO.Core` and the installed Apple ImageIO, CoreGraphics and CoreFoundation frameworks; no native decoder is bundled. The package targets .NET 8 and .NET 10. Native macOS tests and PDF comparisons cover the qualified fixtures; iOS and Mac Catalyst execution require qualification in the consuming app.

#### [OfficeIMO.Drawing.HarfBuzz](../Sources/OfficeIMO.Drawing.HarfBuzz/README.md)

- [x] Optional full OpenType GSUB/GPOS shaping through the shared `IOfficeTextShapingProvider` contract
- [x] Stable logical cluster mappings and positioned glyph advances for TrueType and OpenType/CFF fonts
- [x] Windows, Linux, macOS, and WebAssembly native assets kept out of the dependency-light Drawing and PDF cores

_Dependency footprint:_ `OfficeIMO.Core`, HarfBuzzSharp, and its platform-native runtime assets.

#### [OfficeIMO.CodeGlyphX](../Sources/OfficeIMO.CodeGlyphX/README.md)

- [x] Optional typed bridge from CodeGlyphX QR, matrix, and linear barcode symbols to reusable `OfficeDrawing` scenes
- [x] Neutral SVG handoff without making either core package depend on the other
- [x] Searchable barcode label text and explicit unsupported-import counts
- [x] Shared `OfficeBarcodeOptions` and physical-size rendering for the Word, Excel, PowerPoint and PDF code adapters

_Dependency footprint:_ only `OfficeIMO.Core` and CodeGlyphX 3.1 or later; both core packages remain independently usable.

#### QR code and barcode adapters

- [x] [`OfficeIMO.Word.CodeGlyphX`](../Sources/OfficeIMO.Word.CodeGlyphX/README.md): `AddQrCode` and `AddBarcode` on documents and paragraphs
- [x] [`OfficeIMO.Excel.CodeGlyphX`](../Sources/OfficeIMO.Excel.CodeGlyphX/README.md): codes anchored at a worksheet cell
- [x] [`OfficeIMO.PowerPoint.CodeGlyphX`](../Sources/OfficeIMO.PowerPoint.CodeGlyphX/README.md): codes at a slide position or fitted to a layout box
- [x] [`OfficeIMO.Pdf.CodeGlyphX`](../Sources/OfficeIMO.Pdf.CodeGlyphX/README.md): vector codes in the content flow or at page coordinates
- [x] Every CodeGlyphX symbology through one `SymbolFormat` argument, with alternative text from the payload by default

_Dependency footprint:_ each adapter adds only its format engine, `OfficeIMO.CodeGlyphX` and CodeGlyphX.

#### [OfficeIMO.ChartForgeX](../Sources/OfficeIMO.ChartForgeX/README.md)

- [x] Optional bridge from every ChartForgeX `VisualArtifact` to reusable SVG and `OfficeDrawing` representations
- [x] Point-normalized sizing, accessibility text, region metadata, and explicit preserve-vector, raster-fallback, or require-vector policy
- [x] ChartForgeX watermarks and render options flow through the same conversion, while document/page watermarks remain owned by OfficeIMO

_Dependency footprint:_ only ChartForgeX and `OfficeIMO.Core`. It references no document engine.

#### ChartForgeX placement adapters

- [x] [`OfficeIMO.Word.ChartForgeX`](../Sources/OfficeIMO.Word.ChartForgeX/README.md): SVG pictures with a PNG fallback in paragraphs, fitted to the content width
- [x] [`OfficeIMO.Excel.ChartForgeX`](../Sources/OfficeIMO.Excel.ChartForgeX/README.md): pictures anchored at a cell or fitted to a worksheet range
- [x] [`OfficeIMO.PowerPoint.ChartForgeX`](../Sources/OfficeIMO.PowerPoint.ChartForgeX/README.md): pictures at a slide position or fitted to a layout box
- [x] [`OfficeIMO.Pdf.ChartForgeX`](../Sources/OfficeIMO.Pdf.ChartForgeX/README.md): first-party vector drawings in the PDF content flow
- [x] [`OfficeIMO.Visio.ChartForgeX`](../Sources/OfficeIMO.Visio.ChartForgeX/README.md): native editable Visio projection for CFX topology, flow, and sequence semantics, including containers, Shape Data, hyperlinks, messages, notes, activations, and fragments

_Dependency footprint:_ each adapter adds only its format engine, `OfficeIMO.ChartForgeX` and ChartForgeX. Format packages remain independently usable and do not depend on ChartForgeX.

#### [OfficeIMO.ChartForgeX.Markdown](../Sources/OfficeIMO.ChartForgeX.Markdown/README.md)

- [x] Optional static Mermaid and draw.io fence rendering for Word, PDF, HTML, and Office Markup presentations
- [x] SVG by default with a PNG option for document transforms, captions, accessibility text, diagnostics, and source fallback
- [x] Explicit page selection and optional caller-supplied stencil libraries for draw.io fences

_Dependency footprint:_ ChartForgeX.Markup.Mermaid, ChartForgeX.Drawio, and OfficeIMO.MarkdownRenderer. The document and Markdown cores remain independently usable.

#### [OfficeIMO.Word](../Sources/OfficeIMO.Word/README.md)

- [x] Create, load, edit, append, inspect, and save `.docx` documents
- [x] Read, write, and convert the supported first-party Word 97–2003 `.doc` subset with loss preflight
- [x] Rich runs, fonts, colors, highlights, borders, shading, tabs, spacing, line breaks, and custom paragraph styles
- [x] Bullets, numbering, picture bullets, nested lists, start values, cloning, and list-style detection
- [x] Tables with styles, borders, cell margins, merge/split, nested tables, repeated header rows, widths, heights, and page-break control
- [x] Images from files, streams, bytes, Base64, and URLs with alt text, crop, transparency, wrapping, rotation, flipping, and positioning
- [x] Native charts, shapes, lines, text boxes, equations, embedded documents/objects, and SmartArt inspection/mutation helpers
- [x] Fields, TOCs, bookmarks, hyperlinks, cross-references, document variables, bibliography sources, and field-update reports
- [x] Sections, page sizes, orientation, margins, columns, page/background color, watermarks, and page numbers
- [x] Default, first-page, and even-page headers and footers, including multi-section inheritance and cleanup
- [x] Footnotes, endnotes, comments, revisions, tracked-change helpers, comparison/redline reports, and document merging
- [x] Content controls for text, checkboxes, dates, lists, pictures, rich text, and repeating sections
- [x] Mail merge, formatting-preserving field replacement, conditional template blocks, Custom XML binding, and form-map validation
- [x] Macro add/extract/remove, document protection, encrypted packages, digital-signature inspection, cleanup, repair, and feature preflight
- [x] Managed document export to PNG, JPEG, TIFF, lossless WebP, and SVG; opt-in conversion packages add PDF, HTML, Markdown, RTF, ODT, and Google Docs

_Dependency footprint:_ `OfficeIMO.Core`, plus Microsoft compatibility packages on netstandard2.0 and net472 only; legacy `.doc` support and image export are OfficeIMO implementations. Apple Pages import is opt-in through `OfficeIMO.Word.IWork`.

#### [OfficeIMO.Excel](../Sources/OfficeIMO.Excel/README.md)

- [x] Create, load, edit, inspect, and save `.xlsx` workbooks
- [x] Read, write, and convert the supported first-party BIFF8 `.xls` subset with loss preflight
- [x] Worksheets, cells, range algebra, merges, mutable table schemas, complete filter state, freeze panes, hyperlinks, local/workbook names, and named styles
- [x] Object, dictionary, `DataTable`, `DataSet`, row, stream, and typed-model import/export with editable-row workflows
- [x] Streaming reads, direct package writers, parallel compute/apply phases, progress, cancellation, and large-workbook controls
- [x] Fonts, fills, borders, alignment, number formats, rich text, themes, row/column sizing, and reusable report styling
- [x] Transactional row/column/cell shifts plus copy/move/transpose with dry-runs, rollback budgets, reference remapping, and package diagnostics
- [x] Data validation, conditional formatting, icon sets, data bars, color scales, allowed-edit range management, ignored-error metadata preservation, and sparkline lifecycles
- [x] Shared A1/R1C1 formula/reference syntax, formula-aware search and state diagnostics, dependency graphs, and a bounded calculation engine for reporting functions
- [x] Charts across common 2-D/3-D, pie, radar, stock, surface, combo, secondary-axis, trendline, dashboard, and native ChartEx scenarios
- [x] Pivot tables with fields, layouts, styles, filters, grouping, calculated fields, shared caches, and native slicer/timeline views
- [x] Native query-backed tables with caller-hosted execution, explicit security policy, bounded transactional refresh, cancellation, and structural remapping
- [x] Templates with marker binding, repeated rows, repeated sheets, optional regions, formatters, image binding, and preflight diagnostics
- [x] Legacy comments plus threaded-comment/person metadata inspection and preservation
- [x] Worksheet/workbook protection, encrypted OOXML packages, document properties, and compatibility validation
- [x] Print areas, page breaks, page setup, and first/odd/even headers and footers with supported images
- [x] Native in-cell images plus feature inspection and relationship-preserving round trips for macros, external links, custom XML, embedded packages, signatures, controls, and unowned imported parts
- [x] Explicit file-backed editing with size/part budgets and deterministic cancellation, without changing established direct-write, streaming-read, or unchanged-package fast paths
- [x] Workbook, worksheet, and range export to PNG, JPEG, TIFF, lossless WebP, and SVG; adapters add PDF, HTML, ODS, and Google Sheets
- [x] Reproducible read, write, edit, package-size, and feature-rich cross-library benchmark suites with output validation and platform provenance

_Dependency footprint:_ `OfficeIMO.Core`, plus Microsoft compatibility packages on netstandard2.0 and net472 only; legacy `.xls` support and image export are OfficeIMO implementations. Apple Numbers import is opt-in through `OfficeIMO.Excel.IWork`.

#### [OfficeIMO.PowerPoint](../Sources/OfficeIMO.PowerPoint/README.md)

- [x] Create, load, edit, inspect, and save editable `.pptx` presentations
- [x] Read, author, edit, preserve, encrypt, and convert `.ppt`, `.pot`, and `.pps` through a versioned capability contract and loss preflight
- [x] Slide creation, duplication, deletion, reordering, sections, presentation sizes, layouts, placeholders, and templates
- [x] Text boxes, rich runs, paragraphs, bullets, alignment, spacing, auto-fit, hyperlinks, and theme-aware typography
- [x] PNG/JPEG/SVG pictures from files and streams with crop, replacement, validation, positioning, and effects
- [x] Tables with merges, cell formatting, borders, fills, pagination helpers, and data-driven creation
- [x] Shared chart authoring, data binding, formatting, markers, axes, combo charts, secondary axes, and chart updates
- [x] Auto-shapes, custom geometry, lines, groups, alignment, distribution, grids, sizing, anchors, stacking, and effects
- [x] Backgrounds, gradients, overlays, themes, color transforms, transitions, speaker notes, notes masters, metadata, and media inspection
- [x] Semantic deck plans and reusable executive-summary, chart-story, comparison, screenshot, appendix, architecture, and closing compositions
- [x] Deck preflight and rhythm analysis for density, repetition, long sections, layout balance, and missing closings
- [x] Feature/package inspection, validation, repair, accessibility metadata, SmartArt inspection, and preservation-aware editing
- [x] Encrypted presentation save/load and read-only, stream-backed, detached-load, and explicit-persistence lifecycles
- [x] Slide export to PNG, JPEG, TIFF, lossless WebP, and SVG plus presentation-wide image export; adapters add PDF, HTML, and ODP

_Dependency footprint:_ `OfficeIMO.Core`, plus Microsoft compatibility packages on netstandard2.0 and net472 only; legacy binary support, composition, editing, charting, and managed image export are OfficeIMO implementations. Apple Keynote import is opt-in through `OfficeIMO.PowerPoint.IWork`.

#### [OfficeIMO.Visio](../Sources/OfficeIMO.Visio/README.md)

- [x] Create, load, edit, inspect, and save drawing, template, stencil, and macro-enabled Open XML Visio packages without Visio automation
- [x] Explicit VDX/VSX/VTX XML import/export through the same model, with bounded loading and fidelity reports
- [x] Multi-page documents, page settings, scale, backgrounds, metadata, document settings, and stream/file lifecycles
- [x] Rectangles, ellipses, diamonds, triangles, callouts, custom/master geometry, groups, and shape duplication
- [x] Connectors, connection points, arrows, routing, line jumps, endpoint queries, and topology inspection
- [x] Shape text, text styles, fills, lines, themes, style sheets, Shape Data, hyperlinks, comments, and protection
- [x] Layers, containers, background pages, page instances, and fluent selection/query helpers
- [x] Built-in and learned masters, stencil profiles, master editing, replacement, and migration plans/artifacts
- [x] Flowchart, block, architecture, network, topology, swimlane, org-chart, sequence, timeline, dependency, and graph builders
- [x] Loaded-diagram editing, layout, selection, validation, package checks, desktop compatibility proof, and visual-quality analysis
- [x] Headless PNG, JPEG, TIFF, lossless WebP, and SVG export for individual pages plus document-wide batch export
- [x] Searchable PDF conversion through `OfficeIMO.Visio.Pdf`, with explicit semantic-fallback diagnostics

_Dependency footprint:_ `OfficeIMO.Core`; the VSDX package layer, model and renderers are first-party, while PDF conversion reuses the shared Reader/PDF projection.

#### [OfficeIMO.Invoicing](../Sources/OfficeIMO.Invoicing/README.md)

Typed invoice and credit-note authoring, parsing, editing and bounded CII/UBL
conversion. One decimal calculation owns quantities, adjustments, VAT and payable
totals. Unsupported source data is reported before rewriting. The core has no
external runtime dependencies.

[Standards validation](../Sources/OfficeIMO.Invoicing/README.md#validate-against-xsd-and-schematron) adds
hash-pinned XSD and Schematron releases for all five Factur-X 1.09.2 profiles,
EN 16931, XRechnung and UBL Peppol BIS, plus pinned independent corpus evidence.
Business-rule execution uses an explicitly configured local Java/Saxon runtime.
[`OfficeIMO.Invoicing.Pdf`](../Sources/OfficeIMO.Invoicing.Pdf/README.md) renders localized or
multilingual layouts and attaches the exact captured XML through `PdfInvoiceDocument`.
Native Polish FA(3) reading and bounded authoring keep national declarations
separate from EN totals, with an offline pinned-schema validator and official
fixtures. [`OfficeIMO.Invoicing.KSeF`](../Sources/OfficeIMO.Invoicing.KSeF/README.md) owns token
authentication, encrypted online submission, status and UPO retrieval. Submission
references, accepted status, receipt binding and receipt schema results remain
distinct.

#### [OfficeIMO.Pdf](../Sources/OfficeIMO.Pdf/README.md)

- [x] Create PDFs with page setup, rich text, TrueType/OpenType-CFF subsetting, bounded managed Arabic plus shaping-provider positioning, multilingual font fallback, dictionary hyphenation, mixed inline visuals, typed business recipes, page-aware components, styled multipage containers, balanced block-flow columns, tables, and images
- [x] Conditional and replayable flow, position capture, semantic sections, generated TOCs, named destinations, outlines, and generated optional-content layers
- [x] Vector drawings, chart scenes, backgrounds, page decorations, headers, first/even footers, watermarks, metadata, and viewer preferences
- [x] AcroForm creation, field values, choice fields, appearance generation, filling, flattening, and validation
- [x] Annotations, bookmarks/outlines, named destinations, attachments/associated files, optional-content layers, and structured/tagged output
- [x] Exact-artifact validator-backed generation and proof for PDF/A-2b, PDF/A-3b, PDF/UA-1, Factur-X, and ZUGFeRD, plus fail-closed readiness analysis for other formal profiles
- [x] Text extraction by page/range, layout-aware Markdown, logical paragraphs/headings/lists/tables, links, forms, images, and navigation
- [x] Inspect pages, boxes, fonts, images, attachments, outlines, forms, actions, layers, tags, catalog metadata, security, signatures, and revisions
- [x] Extract, split, merge, import, crop, delete, duplicate, reorder, move, rotate, and overlay/underlay complete source pages
- [x] Edit metadata, forms, annotations, bookmarks, attachments, and security; stamp text/images and apply watermarks
- [x] Redaction search/application/verification, sanitization, optimization, OCR hooks, and document-understanding pipelines
- [x] Standard and modern encrypted PDF read/write plus signature mutation and permissions analysis
- [x] Incremental object updates and append-only annotation paths where the source structure allows them
- [x] Managed page rendering to PNG, JPEG, TIFF, lossless WebP, and SVG with page selections, pixel/page limits, capability diagnostics, and continue-on-error batches
- [x] Shared mutation-portfolio and render-compatibility assessments backed by the canonical preflight/planner and generated capability registry
- [x] Bounded stream serialization with per-save peak-retention, spill, buffering, and passthrough evidence
- [x] Exact embedded TrueType outlines plus shared managed CMYK, Lab, XYZ, and calibrated-color conversion where supported
- [x] Logical recovery used by PDF-to-Word, PDF-to-Excel, PDF-to-PowerPoint, and PDF-to-RTF adapters
- [x] Conversion proof, visual comparison, external-validator hooks, and rewrite-preservation reports for warnings, blockers, and structure drift

_Dependency footprint:_ `OfficeIMO.Core` and `System.Memory` for .NET Standard 2.0 and .NET Framework 4.7.2. Parsing, writing, rendering, and PDF password security are first-party. Install `OfficeIMO.Pdf.Ocr` only for scanned-page recognition and searchable output, and `OfficeIMO.Security` only for its built-in CMS/X.509/RFC 3161 adapter.

#### [OfficeIMO.Invoicing.Pdf](../Sources/OfficeIMO.Invoicing.Pdf/README.md)

- [x] Capture a typed invoice once for visible PDF content and its embedded CII XML
- [x] Render invoices and credit notes with line items, VAT breakdowns, payment details, identifiers, and totals
- [x] Keep later model edits separate from an existing snapshot
- [x] Localize generated labels in English, German, Polish, French, or custom multilingual packs
- [x] Preserve long mixed-script descriptions through embedded font fallbacks and exact XML/PDF agreement checks

_Dependency footprint:_ `OfficeIMO.Invoicing` and `OfficeIMO.Pdf`. Install this optional adapter only when combining the XML invoice engine with PDF generation.

#### [OfficeIMO.Pdf.Ocr](../Sources/OfficeIMO.Pdf.Ocr/README.md)

- [x] Any `IOcrEngine` over bounded rendered PDF pages without a Reader or provider dependency
- [x] Standalone raster image recognition at source resolution, with reusable text/table reconstruction and review snapshots for editable format adapters
- [x] Pixel, point, and normalized geometry projection into cropped and rotated visual PDF coordinates
- [x] Confidence and native-text overlap filtering followed by the canonical language-neutral PDF understanding pipeline
- [x] Searchable invisible-text output with per-page provider, model, language, word, rejection, and diagnostic evidence

_Dependency footprint:_ only `OfficeIMO.Ocr` and `OfficeIMO.Pdf`; providers and native runtimes remain explicit application choices.

#### [OfficeIMO.Pdf.Testing](../Sources/OfficeIMO.Pdf.Testing/README.md)

- [x] Snapshot tests for PDFs in xUnit, NUnit, MSTest or any framework that reports exceptions
- [x] Approved page images from the managed renderer plus an exact structure file with logical text, page sizes, outline, form fields and render diagnostics
- [x] Optional approved PDF with a byte-identical fast path or an exact SHA-256 check
- [x] Pixel tolerances and ignored regions, a line diff of the structure file and an HTML review gallery on mismatch
- [x] Approval through `OFFICEIMO_PDF_SNAPSHOT_ACCEPT=1` or `PdfSnapshot.Accept`, and a clear failure for fonts that are not embedded

_Dependency footprint:_ only `OfficeIMO.Pdf`; no test framework or image-comparison dependency.

#### [OfficeIMO.Security](../Sources/OfficeIMO.Security/README.md)

- [x] Detached and encapsulated CMS signing and verification with bounded parsing and structured findings
- [x] RSA and ECDSA verification, platform X.509 chain/revocation policy, and RFC 3161 timestamp validation
- [x] CMS EnvelopedData encryption/decryption for S/MIME recipients
- [x] Bounded XML Digital Signature creation, verification, and canonicalization for format-owned signing workflows
- [x] Platform-RSA signing without exporting private keys, including CNG/HSM-compatible key handles
- [x] One strongly typed provider explicitly supplied to thin format-package security adapters

_Dependency footprint:_ `OfficeIMO.Core` contracts plus `BouncyCastle.Cryptography` and `System.Security.Cryptography.Xml`; no dependency on Word, PDF, Email, or another format package. Format packages do not depend on Security.

| Format package | Security support without the provider | Optional provider-backed operations |
| --- | --- | --- |
| `OfficeIMO.Word` | OPC/VBA signature discovery, evidence reporting, and fail-safe mutation policy | OPC XML signature creation/validation and VBA CMS/trust/timestamp validation |
| `OfficeIMO.Pdf` | Signature dictionaries, byte ranges, external-signer hooks, preservation and mutation policy | Built-in CMS signing, X.509 validation, and RFC 3161 processing |
| `OfficeIMO.Email` | MIME parsing, S/MIME carrier discovery, and protected-source retention | CMS signing, encryption, verification, decryption, and sign-then-encrypt for RFC 5322/MIME output |
| `OfficeIMO.Excel` | OPC/VBA signature inspection and fail-safe mutation policy | OPC/VBA signature creation, validation, and trust evaluation |
| `OfficeIMO.PowerPoint` | OPC, legacy, and VBA signature inspection plus fail-safe mutation policy | OPC/VBA signature creation, validation, and trust evaluation |
| `OfficeIMO.Visio` | OPC signature inspection plus fail-safe mutation policy | OPC signature creation and validation |
| `OfficeIMO.OpenDocument` | First-party password encryption/decryption, signature discovery, and fail-safe mutation policy | Bounded XML package-manifest signature creation and validation |
| `OfficeIMO.Epub` | IDPF/Adobe font deobfuscation, signature discovery, and diagnostics | Bounded XML package-manifest signature creation and validation |

Install `OfficeIMO.Security` only in applications that use a provider-backed operation. Its cryptographic dependencies
therefore do not change the restore graph, trimming roots, or NativeAOT surface of ordinary format consumers.

#### [OfficeIMO.OpenDocument](../Sources/OfficeIMO.OpenDocument/README.md)

- [x] Native ODT, ODS, ODP, and ODG package and flat-XML loading, editing, inspection, and deterministic saving
- [x] ODT paragraphs, headings, runs, styles, lists, tables, links, bookmarks, sections, page layout, headers/footers, images, and tracked changes
- [x] ODS sparse/repeated cells, typed values, formulas, styles, merges, sizing, visibility, names, validation, and print ranges
- [x] ODP slides, masters/layouts, text, shapes, groups, images, crop, tables, notes, backgrounds, transitions, and basic animation metadata
- [x] ODG pages, groups, basic shapes, text and image editing, FODG conversion, and a reported drawing projection for shared exporters
- [x] Unknown XML and package-part preservation with explicit loss and capability reports
- [x] Dependency-free AES-256-CBC password encryption/decryption with bounded aggregate KDF work and hash-pinned LibreOffice interoperability evidence

_Dependency footprint:_ only `OfficeIMO.Core`; no OpenDocument SDK and no LibreOffice runtime.

#### [OfficeIMO.Publisher](../Sources/OfficeIMO.Publisher/README.md)

Native Publisher publication recovery into positioned pages, styled text stories,
table cells and embedded image assets, with SVG export and explicit fidelity
reports. [OfficeIMO.Publisher.Pdf](../Sources/OfficeIMO.Publisher.Pdf/README.md) adds multi-page
PDF conversion through the shared drawing and PDF engines. The
[support contract](../Sources/OfficeIMO.Publisher/SUPPORT.md) identifies profile and rendering
limits. The reader references only `OfficeIMO.Core` and does not require Publisher.
The [Reader adapter](../Sources/OfficeIMO.Reader.Publisher/README.md) retains complete stories,
physical page inventory and image descriptors for semantic ingestion.
#### [OfficeIMO.Access](../Sources/OfficeIMO.Access/README.md)

Native MDB and ACCDB inspection, preservation, creation, offline editing and conversion.
See the [profile and operation limits](../Sources/OfficeIMO.Access/SUPPORT.md).
[OfficeIMO.Reader.Access](../Sources/OfficeIMO.Reader.Access/README.md) provides an inert inventory and selected local table rows.

#### [OfficeIMO.Comic](../Sources/OfficeIMO.Comic/README.md)

CBZ, CBT, CB7 and supported CBR input through Reader and the Workflows conversions to EPUB,
PDF, HTML, and Markdown. Converts CBT, CB7 and supported CBR to CBZ with the original raster
pages and valid ComicInfo. See the [support matrix](../Sources/OfficeIMO.Comic/SUPPORT.md) for format
profiles and output limits.

#### [OfficeIMO.Chm](../Sources/OfficeIMO.Chm/README.md)

Compiled HTML Help reading with exact entry extraction, topics, embedded resources,
hierarchical contents, and the keyword index. Optional [Markdown](../Sources/OfficeIMO.Chm.Markdown/README.md),
[EPUB](../Sources/OfficeIMO.Chm.Epub/README.md), and [PDF](../Sources/OfficeIMO.Chm.Pdf/README.md) adapters reuse
the existing conversion engines and expose fidelity reports. [Reader ingestion](../Sources/OfficeIMO.Reader.Chm/README.md)
retains archive hashes and topic citations. See [supported profiles](../Sources/OfficeIMO.Chm/SUPPORT.md)
for ITSF/LZX coverage and export limits. Loading is inert and needs no Windows help viewer.

#### [OfficeIMO.DjVu](../Sources/OfficeIMO.DjVu/README.md)

Managed DjVu scanned-book reading, stored UTF-8 text and word geometry, bounded
page rendering, and source navigation. [OfficeIMO.DjVu.Pdf](../Sources/OfficeIMO.DjVu.Pdf/README.md)
adds searchable scanned-page PDFs and explicit OCR for missing text;
[OfficeIMO.Reader.DjVu](../Sources/OfficeIMO.Reader.DjVu/README.md) projects the native document
into Reader. See the [codec and independent qualification contract](../Sources/OfficeIMO.DjVu/SUPPORT.md).

#### [OfficeIMO.Xps](../Sources/OfficeIMO.Xps/README.md)

Portable XPS/OpenXPS package reading, native page editing, and writing, with
embedded fonts, paths, images, and explicit conversion diagnostics. SVG and raster
export reuse the shared drawing engine; [OfficeIMO.Xps.Pdf](../Sources/OfficeIMO.Xps.Pdf/README.md)
adds vector PDF export. [Rendering and preservation boundaries](../Sources/OfficeIMO.Xps/SUPPORT.md)
are documented separately. [OfficeIMO.Reader.Xps](../Sources/OfficeIMO.Reader.Xps/README.md)
adds bounded Unicode, logical-order and page ingestion. The core package references
only `OfficeIMO.Core`.

#### [OfficeIMO.Rtf](../Sources/OfficeIMO.Rtf/README.md)

- [x] Bounded RTF lexer/parser with a lossless syntax tree and exact unchanged-source round trips
- [x] Editable semantic model for paragraphs, runs, styles, lists, tables, sections, headers/footers, notes, fields, images, shapes, objects, comments, and revisions
- [x] Canonical and preserve-mode writing with structured parser, binding, and conversion diagnostics
- [x] HTML bridge and dedicated Markdown, PDF, and Word workflow adapters

_Dependency footprint:_ `System.Text.Encoding.CodePages` plus `OfficeIMO.Core`; no third-party RTF parser.

#### [OfficeIMO.Markdown](../Sources/OfficeIMO.Markdown/README.md)

- [x] Typed Markdown AST and fluent builder for headings, paragraphs, lists, tasks, tables, code, callouts, details, definitions, front matter, footnotes, TOCs, and semantic fenced blocks
- [x] YAML front matter on the YAML engine: nested values, typed reads, lossless save of unedited front matter, and invalid-YAML diagnostics
- [x] Native parsing with source spans, anchors, stable block identities, transforms, and diagnostics
- [x] HTML fragment/document rendering with CSS profiles and optional Prism, Mermaid, chart, and math shell assets
- [x] AOT-friendly typed selectors and DTO-style AST projection for editor, chat, transcript, and document hosts

_Dependency footprint:_ `OfficeIMO.Core` and `OfficeIMO.Yaml`, which reads and writes front matter; Markdown parsing and writing are first-party.

#### [OfficeIMO.Adf](../Sources/OfficeIMO.Adf/README.md)

- [x] Lossless Atlas Document Format JSON model with unknown nodes, marks, attributes, and extension properties preserved
- [x] Structural validation plus Markdown and HTML projections with explicit fidelity diagnostics
- [x] Markdown and HTML import through OfficeIMO's existing document engines

_Dependency footprint:_ OfficeIMO Markdown, Markdown.Html, and HTML plus `System.Text.Json` on compatibility targets; no Atlassian SDK.

#### [OfficeIMO.Html.Core](../Sources/OfficeIMO.Html.Core/README.md)

- [x] Owned HTML nodes, attributes, document modes, source offsets and separate template contents
- [x] Immutable snapshots, independent edits, stable node IDs and detached-node ownership
- [x] Parser, selector/serialization and charset contracts without graphics or browser dependencies

#### [OfficeIMO.Html.AngleSharp](../Sources/OfficeIMO.Html.AngleSharp/README.md)

- [x] Inert full-document parsing with source limits and cooperative cancellation
- [x] Selectors and serialization over owned nodes, preserving parser recovery during edits
- [x] Existing web encoding aliases and code-page support behind a replaceable provider

#### [OfficeIMO.Html](../Sources/OfficeIMO.Html/README.md)

- [x] Canonical `HtmlConversionDocument` with DOM, base-URI, media, resource, and URL-policy ownership
- [x] CSS-aware layout scene shared by PNG, JPEG, TIFF, SVG, WebP, PDF, and Office adapters
- [x] HTML-to-PDF generation and PDF-backed paged images with shared fonts and margin boxes
- [x] Direct PNG, JPEG, TIFF, SVG, and lossless WebP output with structured diagnostics and bounded local/remote resource loading
- [x] Bounded CSS math, deterministic media preferences, caller stylesheets, paged running strings, shared CSS/SVG color parsing, WOFF 1, and Unicode-range-aware font selection
- [x] Stable HTML contracts reused by Office, Markdown, Reader, PDF, and optional cross-format bridges

_Dependency footprint:_ first-party Core, Html.Core, Html.AngleSharp and Pdf, plus AngleSharp and AngleSharp.Css. Email, RTF and MHTML remain separate adapters.

#### [OfficeIMO.Html.Rtf](../Sources/OfficeIMO.Html.Rtf/README.md)

- [x] Semantic HTML-to-RTF and RTF-to-HTML conversion with structured fidelity diagnostics
- [x] Existing `OfficeIMO.Html` conversion namespaces retained while package ownership becomes explicit

_Dependency footprint:_ `OfficeIMO.Core`, `OfficeIMO.Html`, and `OfficeIMO.Rtf`.

#### [OfficeIMO.Mhtml](../Sources/OfficeIMO.Mhtml/README.md)

- [x] MHTML/MHT loading and deterministic saving with HTML root selection
- [x] CID and Content-Location resource resolution through the shared HTML resource policy

_Dependency footprint:_ `OfficeIMO.Core`, `OfficeIMO.Html`, and `OfficeIMO.Email` for MIME parsing.

#### [OfficeIMO.Email.Html](../Sources/OfficeIMO.Email.Html/README.md)

- [x] One safe HTML/RTF/text body-selection contract with untrusted sanitization and remote resources blocked by default
- [x] CID, Content-Location, absolute-location, and filename resource resolution with bounded operation-scoped reads
- [x] Shared prepared projection consumed by `OfficeIMO.Email.Pdf` and `OfficeIMO.Reader.Email`

_Dependency footprint:_ `OfficeIMO.Email`, `OfficeIMO.Html`, and `OfficeIMO.Html.Rtf`; the base Email package remains HTML-free.

#### [OfficeIMO.Email.Pdf](../Sources/OfficeIMO.Email.Pdf/README.md)

- [x] Email body export through the HTML image pipeline with plain-text and RTF fallbacks
- [x] Inline MIME/CID resources, page selection, diagnostics, and bounded output

_Dependency footprint:_ `OfficeIMO.Core`, `OfficeIMO.Email`, `OfficeIMO.Email.Html`, and `OfficeIMO.Html`.

#### [OfficeIMO.Mhtml.Pdf](../Sources/OfficeIMO.Mhtml.Pdf/README.md)

- [x] Bounded MHTML-to-PDF conversion with embedded MIME resources and combined diagnostics
- [x] First-party PDF document, bytes, stream, path, sync, and async result paths

_Dependency footprint:_ `OfficeIMO.Core`, `OfficeIMO.Mhtml`, `OfficeIMO.Html.Pdf`, and `OfficeIMO.Pdf`.

#### [OfficeIMO.AsciiDoc](../Sources/OfficeIMO.AsciiDoc/README.md)

- [x] Dependency-free, source-preserving AsciiDoc parser, typed tree, semantic model, and writer
- [x] Headings, paragraphs, lists, definitions, admonitions, delimited blocks, tables, images, anchors, attributes, and STEM content
- [x] Preserve and canonical output modes with source-located diagnostics
- [x] Explicit bounded processing with root-confined include policy; parsing never executes directives

_Dependency footprint:_ only `OfficeIMO.Core`; no Asciidoctor process or parser package.

#### [OfficeIMO.Latex](../Sources/OfficeIMO.Latex/README.md)

- [x] Source-preserving parser for a bounded LaTeX2e interoperability profile
- [x] Tokens, groups, commands, environments, comments, headings, lists, figures, tables, labels, references, citations, theorems, and math
- [x] Exact unchanged-source writing and visible preservation of unknown commands/environments
- [x] Opt-in bounded expansion for safe document-local simple macros

_Dependency footprint:_ only `OfficeIMO.Core`; no TeX runtime, compiler, or parser dependency.

#### [OfficeIMO.Bibliography](../Sources/OfficeIMO.Bibliography/README.md)

- [x] Format-neutral citation keys, item kinds, contributors, dates, identifiers, publication fields, keywords, notes, and ordered native extensions
- [x] Source-preserving read, edit, deterministic write, and reopen workflows for BibTeX/BibLaTeX, CSL JSON, RIS, NBIB/MEDLINE, and EndNote XML
- [x] Exact unchanged text and loaded-byte output, plus safe same-format unknown-field preservation after edits
- [x] Cross-format conversion reports with strict rejection of approximated or omitted data
- [x] Bounded file, stream, text, sync, and async APIs with cancellation and inert XML/TeX handling

_Dependency footprint:_ `System.Text.Json` and `System.Text.Encoding.CodePages` on compatibility targets; no dependency on another OfficeIMO package, Word, Open XML, TeX, EndNote, rendering, or network clients.

#### [OfficeIMO.Opml](../Sources/OfficeIMO.Opml/README.md)

- [x] OPML 1.0/2.0 create, read, edit, validate, convert, and deterministic write
- [x] Nested outlines, subscription attributes, qualified extension attributes, and exact unchanged-source output
- [x] Explicit size, character, depth, outline, and attribute limits with DTD processing disabled

_Dependency footprint:_ only `OfficeIMO.Core`; no external parser or runtime dependency.

#### [OfficeIMO.BrowserData](../Sources/OfficeIMO.BrowserData/README.md)

- [x] Bookmarks of Chrome, Edge, Brave and other Chromium browsers, Firefox and Safari, from exported files or a named profile
- [x] Netscape HTML, Chromium JSON, Firefox JSON and `jsonlz4`, CSV, Markdown and OPML output with a report of what the target can't hold
- [x] Merging and duplicates by normalized address
- [x] Visited pages and download lists with date and site filters, exports to CSV, JSON and HTML, and counts per site and day
- [x] Backups with a documented manifest and SHA-256 checks, history only when asked for, and planned restores that keep the replaced files

Passwords, cookies, form data, payment cards, sessions, settings, extensions and sync data are never read or backed up. Backups aren't encrypted. History can't be put back into a browser.

_Dependency footprint:_ `OfficeIMO.Core`, `OfficeIMO.Archives`, `OfficeIMO.Csv`, `OfficeIMO.Json` and `OfficeIMO.Opml`; no browser, database or network dependency.

#### [OfficeIMO.Project](../Sources/OfficeIMO.Project/README.md)

- [x] Microsoft Project XML create, read, edit, validate, and source-preserving save
- [x] Qualified MPP/MPT 8, 9, 12, and 14 authoring and editing, document templates, MPX 4 exchange, and assessed format conversion
- [x] Typed tasks, calendars, resources, assignments, baselines, custom fields, and thin fluent builders
- [x] Explicit assignment/progress/cost calculation, resource leveling, earned value, bounded formulas/lookups, and caller-resolved external schedules
- [x] Portable project views and mapped tables; PDF reports through [OfficeIMO.Project.Pdf](../Sources/OfficeIMO.Project.Pdf/README.md), HTML, image and editable Office reports through `OfficeIMO.Workflows`
- [x] Explicit input limits, cancellation, stable identities, and loss assessment

Native producer profiles, opaque-record preservation, scheduling, legacy formats, and rendering have separate [operation boundaries](../Sources/OfficeIMO.Project/SUPPORT.md).

_Dependency footprint:_ only the matching coordinated `OfficeIMO.Core` release; no COM, external parser, or network dependency in file operations.

#### [OfficeIMO.DocBook](../Sources/OfficeIMO.DocBook/README.md)

- [x] DocBook 4.5 and 5.2 article/book creation, bounded reading, editing, validation, conversion, and writing
- [x] Typed common structures for metadata, sections, lists, tables, code, links, notes, media, and indexes
- [x] Lossless extension preservation and exact schema identifiers without claiming exhaustive vocabulary validation

_Dependency footprint:_ only `OfficeIMO.Core`; external schemas are identified but not downloaded at runtime.

#### [OfficeIMO.Csv](../Sources/OfficeIMO.Csv/README.md)

- [x] First-class headers/rows document model with file, stream, text, in-memory, and forward-only streaming lifecycles
- [x] Single- and multi-character delimiters, culture, encoding, newline, quote, escape, whitespace, comment, and null-token controls
- [x] Duplicate/blank header policy, W3C `#Fields:` support, static metadata columns, row-length policy, and custom date formats
- [x] Gzip, deflate, Brotli, and zlib CSV read/write with extension-based detection
- [x] Add/remove/transform columns and rows, filter, sort, materialize, and culture-aware save workflows
- [x] Schema inference and validation with required/optional typed columns, defaults, conversion delegates, and custom rules
- [x] Reflection-free typed object mapping suitable for trimming and NativeAOT-sensitive consumers
- [x] `DataTable`, `IDataReader`/`DbDataReader`, typed-reader, SQL/bulk-copy-shaped, reusable-row, field-span, and trusted-text paths
- [x] Ordered bounded parallel row projection plus a .NET 8 span-backed transient-record path for decoded text
- [x] Cancellation, progress, collected parse errors, quote normalization, field/input limits, string interning, and deterministic diagnostics
- [x] Spreadsheet formula-injection escaping and explicit malformed-input policy for ingestion boundaries
- [x] Cross-library BenchmarkDotNet coverage with row-count and payload checks so lanes cannot win by under-reading

_Dependency footprint:_ BCL compatibility packages only; no third-party CSV parser.

#### [OfficeIMO.Json](../Sources/OfficeIMO.Json/README.md)

- [x] JSON Schema validation for drafts 2020-12, 2019-09, 7 and 4, checked against the official test suite; draft 6 is read with draft 7 rules, and every finding has its line and column
- [x] JSON Patch (RFC 6902) and JSON Merge Patch (RFC 7396): apply a patch to an immutable value, or build one from two documents
- [x] JSON Pointer (RFC 6901) and JSONPath (RFC 9535) queries that return each value with its normalized path and pointer
- [x] `JsonData` values with exact decimals at any precision and their position in the source text
- [x] Limits on nesting, steps, copies and regular expression time for schemas, queries and patches from untrusted sources

_Dependency footprint:_ no other OfficeIMO package; `System.Buffers`/`System.Memory` on .NET Standard 2.0 and .NET Framework only.

#### [OfficeIMO.Yaml](../Sources/OfficeIMO.Yaml/README.md)

- [x] YAML 1.2.2 reading checked against the yaml-test-suite, with Failsafe, JSON, Core and YAML 1.1 schemas, anchors, aliases, merge keys, tags and multi-document streams
- [x] Lossless `YamlDocument`: unchanged files save byte for byte, and edits rewrite only the edited text while comments, quoting, indentation and spellings survive elsewhere
- [x] Path-based reads and edits, comment and anchor editing, and new nodes that follow their neighbors' style
- [x] Overlay merging with replace, append and merge-by-key sequence rules, Helm-style null removal and a `OfficeEditReport`
- [x] Allocation-free `YamlReader` pull events and a deterministic `YamlWriter` with YAML 1.1-safe quoting
- [x] `YamlSerializer` with a packaged source generator for trimming and NativeAOT, plus reflection metadata
- [x] De-facto YAML by default with positioned warnings, `Strict` for the specification's exact rules, duplicate-key policy, resource limits, cancellation and stable error codes

_Dependency footprint:_ only `OfficeIMO.Core` and `OfficeIMO.Json`, plus `System.Buffers`/`System.Memory` on .NET Standard 2.0 and .NET Framework; no third-party YAML parser.

#### [OfficeIMO.Yaml.Configuration](../Sources/OfficeIMO.Yaml.Configuration/README.md)

- [x] `AddYamlFile` and `AddYamlStream` for `Microsoft.Extensions.Configuration`, with the JSON provider's overloads, optional files and reload on change
- [x] Keys flattened with `:` and sequence indexes; scalars keep their decoded text, nulls become empty strings, aliases and merge keys resolve
- [x] Duplicate keys (case-insensitive), multi-document streams and malformed YAML rejected with their line

_Dependency footprint:_ `OfficeIMO.Yaml` plus `Microsoft.Extensions.Configuration.FileExtensions`.

#### [OfficeIMO.Toml](../Sources/OfficeIMO.Toml/README.md)

- [x] TOML 1.1 pull reader with full syntax checking, positioned errors and no per-token allocation
- [x] Lossless document model: unchanged files save byte for byte, including comments, alignment, spelling and a UTF-8 BOM
- [x] Minimal-diff editing of values, keys, tables, arrays of tables, arrays and inline tables in the file's own layout, plus comments and path `Select`/`Set`/`Remove`
- [x] Forward-only writer whose output TOML 1.0 and 1.1 readers both accept
- [x] Depth, node, string-length and input-size limits with `UntrustedDefaults`, and cancellation
- [x] All toml-test 1.1.0 valid and invalid cases, and byte-exact round trips of a real-world corpus

_Dependency footprint:_ only `OfficeIMO.Core` and `OfficeIMO.Json`; no third-party TOML parser.

#### [OfficeIMO.Toml.Configuration](../Sources/OfficeIMO.Toml.Configuration/README.md)

- [x] `AddTomlFile` and `AddTomlStream` for `Microsoft.Extensions.Configuration`, with the JSON provider's overloads, optional files and reload on change
- [x] Tables, dotted keys, inline tables and arrays of tables flattened with `:` and indexes; date-times as ISO 8601 and integers as decimals so they bind
- [x] Keys that differ only in case, duplicate keys and malformed TOML rejected with their line

_Dependency footprint:_ `OfficeIMO.Toml` plus `Microsoft.Extensions.Configuration.FileExtensions`.

#### [OfficeIMO.JavaScript.Assets](../Sources/OfficeIMO.JavaScript.Assets/README.md)

- [x] Value-only tabular XLSX and CSV exports from synchronous or asynchronous JavaScript row iterables
- [x] Current-view projection, multiple sheets, column styles, date formats, frozen headers and autofilters
- [x] Platform raw-deflate compression with stored ZIP fallback, cooperative yielding, progress and cancellation
- [x] CSV formula protection with shared .NET/JavaScript byte vectors
- [x] [Strict TypeScript library](../Sources/OfficeIMO.JavaScript/README.md) under `@evotecit/officeimo`, compiled ES modules and generated declarations
- [x] Public core, ZIP, XML, OPC, XLSX and CSV subpaths, reusable style registry, custom column writers and package parts
- [x] Embedded .NET assets with content-hashed names and a [single-file/bundle example](../Sources/OfficeIMO.JavaScript.Examples/README.md)

_Dependency footprint:_ no JavaScript or third-party .NET runtime dependencies.

#### [OfficeIMO.Email](../Sources/OfficeIMO.Email/README.md)

- [x] Read, create, edit, and write MIME/EML messages
- [x] Native Outlook MSG/OFT/MAPI model with messages, templates, contacts, appointments, tasks, attachments, recipients, properties, and named properties
- [x] TNEF/`winmail.dat` and mbox reading/writing with nested and embedded items
- [x] Standalone iCalendar/ICS and vCard/VCF read, write, mutation, validation, lossless extensions, recurrence, temporal, contact-group, and legacy syntax support
- [x] RTF and compressed-RTF body handling, MIME compatibility, safety limits, diagnostics, and package inspection
- [x] One mixed-artifact discovery API across individual messages, calendars, contacts, stores, and Offline Address Books
- [x] Structured artifact write evidence for preserved/regenerated source selection, attachment lifetime, diagnostic codes, and strict loss disposition
- [x] Explicit-provider S/MIME verification/decryption with trust-policy diagnostics and decrypt-then-verify ordering

##### [Store API](../Sources/OfficeIMO.Email/Store/README.md)

- [x] Fully managed, lazy PST and OST sessions with bounded page caches, selective summaries, queries, and explicit item reads
- [x] Bounded Outlook for Mac OLM, Zimbra TGZ exports, individual EMLX, unified Mbox, lazy Apple Mail trees, Maildir, and EML/MIME directory ingestion
- [x] Common `OfficeIMO.Email.EmailDocument` projection instead of a second message or Outlook-item model
- [x] Resumable semantic content search, special-folder roles, offline-content availability, and deferred attachment streams
- [x] Inspection, bounded PST/OST structural validation, orphan discovery, EML/MSG/OFT/TNEF directory export, streaming mbox export, and native Maildir/EMLX output
- [x] Managed Unicode PST creation with folders, typed items, recipients, attachments, embedded messages, named properties, and multi-valued MAPI properties
- [x] Resumable, source-bound OST/PST/OLM/EMLX/Mbox/mailbox-directory conversion into a separate verified PST with item provenance and explicit partial-result policy
- [x] Existing Unicode PST folder/item mutation through a locked, verified, optionally backed-up atomic rewrite transaction
- [x] Configurable source, cache, tree, item, attachment, archive, XML, directory, and recursion limits with structured diagnostics

##### [AddressBook API](../Sources/OfficeIMO.Email/AddressBook/README.md)

- [x] Bounded Outlook OAB component discovery with v4, display-template, and legacy v2/v3 role inspection
- [x] Lazy v4 Full Details entry and distribution-list enumeration with dynamic schemas and retained raw properties
- [x] Exact-offset resumable search across names, addresses, organization, phones, postal fields, comments, and membership
- [x] Seeded CRC, record-framing, and full-schema validation with progress, cancellation, and explicit limits
- [x] Shared `EmailAddress`, `OutlookContact`, `MapiProperty`, and diagnostics models instead of duplicate directory primitives

_Dependency footprint:_ `System.Text.Encoding.CodePages` plus first-party OfficeIMO Drawing and RTF. `OfficeIMO.Security` is optional for S/MIME signing, encryption, verification, and decryption and is never pulled transitively; there is no Outlook installation, native library, or third-party message/store/OAB parser.

#### [OfficeIMO.OneNote](../Sources/OfficeIMO.OneNote/README.md)

- [x] Managed read, create, edit, save, and round-trip writing for desktop and FSSHTTP-encoded `.one` sections
- [x] Native `.onetoc2` notebook hierarchy and managed Cabinet `.onepkg` read/write
- [x] Pages/subpages, rich content, layout, OCR/media metadata, editable native ink/recognition and structured math, conflicts, versions, revisions, and opaque data
- [x] Shared Drawing canvas with PNG/JPEG/TIFF/SVG/WebP plus position-preserving visual HTML/PDF and semantic conversion paths
- [x] Correct half-inch image geometry, web-picture fallback, and loss-aware unresolved image relationship preservation
- [x] Lazy assets, bounded corruption-resistant parsing, structured diagnostics, legal desktop/FSSHTTP/handwriting fixtures, benchmarks, and Microsoft OneNote open/edit/save/reopen interoperability proof

_Dependency footprint:_ only first-party `OfficeIMO.Core`; zero third-party runtime dependencies and no Microsoft Graph, GraphEssentialsX, COM, installed OneNote, or commercial SDK.

#### [OfficeIMO.Jupyter](../Sources/OfficeIMO.Jupyter/README.md)

- [x] Create, read, edit and save Jupyter `.ipynb` with a typed cell and saved-output model
- [x] Preserve unknown v4 JSON structurally and open v3 notebooks with worksheet normalization diagnostics
- [x] Read notebook text through [OfficeIMO.Reader.Jupyter](../Sources/OfficeIMO.Reader.Jupyter/README.md)
- [x] Export with the focused [PDF](../Sources/OfficeIMO.Jupyter.Pdf/README.md), [Word](../Sources/OfficeIMO.Jupyter.Word/README.md), [HTML](../Sources/OfficeIMO.Jupyter.Html/README.md), [Markdown](../Sources/OfficeIMO.Jupyter.Markdown/README.md) and [Excel](../Sources/OfficeIMO.Jupyter.Excel/README.md) packages

The [notebook support matrix](../Sources/OfficeIMO.Jupyter/SUPPORT.md) specifies the supported notebook versions and saved output types.

#### [OfficeIMO.Jupyter.Import](../Sources/OfficeIMO.Jupyter.Import/README.md)

- [x] Import explicitly selected Polyglot, Jupytext, Quarto, MyST, R Markdown, R Notebook HTML, Deepnote, and Zeppelin profiles into `JupyterDocument`
- [x] Pair saved Jupyter results with Jupytext cells after checking source, order, and available identity
- [x] Retain supported saved results and report omissions and approximations with source locations

#### [OfficeIMO.Mobi](../Sources/OfficeIMO.Mobi/README.md)

Mobipocket and Kindle input through Reader and the Workflows conversions to EPUB, PDF, HTML,
and Markdown. See the [support matrix](../Sources/OfficeIMO.Mobi/SUPPORT.md) for the read profile
and output limits.

#### [OfficeIMO.Epub](../Sources/OfficeIMO.Epub/README.md)

- [x] EPUB container, OPF package, manifest, spine, nav, and NCX parsing
- [x] Metadata and deterministic spine-ordered chapter extraction
- [x] XHTML/XML text extraction and optional raw HTML retention
- [x] Bounded resource payload access with warnings and per-resource/total limits

_Dependency footprint:_ only `OfficeIMO.Core`; no third-party EPUB engine.

#### [OfficeIMO.Fb2](../Sources/OfficeIMO.Fb2/README.md)

FictionBook 2 input through Reader and the Workflows conversions to EPUB, PDF, HTML,
and Markdown. See the [support matrix](../Sources/OfficeIMO.Fb2/SUPPORT.md) for the read profile
and output limits.

#### [OfficeIMO.Epub.Image](../Sources/OfficeIMO.Epub.Image/README.md)

- [x] Direct chapter-to-image export through the shared HTML rendering scene
- [x] Retained EPUB resources, chapter selection, continuous or paged output, cancellation, batch budgets, and fidelity policy
- [x] PNG, JPEG, TIFF, lossless WebP, and SVG through the same result, diagnostics, save, and progress contracts as other document families

_Dependency footprint:_ only first-party OfficeIMO EPUB, HTML, and Drawing packages; no browser or second EPUB engine.

#### [OfficeIMO.GoogleWorkspace](../Sources/OfficeIMO.GoogleWorkspace/README.md)

- [x] Application-owned OAuth/service-account credential abstraction and domain-wide delegation support
- [x] Shared session, safety-aware retry, timeout, diagnostics, scopes, normalized errors, and failure classification
- [x] Drive folder, shared-drive, and existing-file targeting contracts
- [x] Fidelity preflight and translation reports shared by Docs, Sheets, and Slides translators
- [x] Typed files, folders, metadata, capabilities, shared drives, copy/move/delete, and permissions
- [x] Import/export discovery, download/export, multipart/resumable upload, progress, and cancellation
- [x] Comments/replies, revisions, change tokens, and temporary public-content leases with cleanup reporting
- [x] User and per-shared-drive change-feed consumption with independent checkpoint advancement
- [x] Minimal cursors and stable identity/version evidence without document-content storage
- [x] Dry-run, lossy approval, conflicts, cancellation, and item-level partial-failure outcomes

_Dependency footprint:_ `System.Text.Json` and platform HTTP/cryptography; no Google client SDK.

#### [OfficeIMO.GoogleWorkspace.Auth.GoogleApis](../Sources/OfficeIMO.GoogleWorkspace.Auth.GoogleApis/README.md)

- [x] Optional `GoogleCredential`, `UserCredential`, and `ITokenAccess` adapters
- [x] Installed-application authorization with PKCE
- [x] Application-owned token-store boundary; no default plaintext refresh-token persistence

_Dependency footprint:_ Google authentication libraries plus OfficeIMO GoogleWorkspace; not required by the core packages.

### Conversion and cloud bridges

#### [OfficeIMO.Confluence](../Sources/OfficeIMO.Confluence/README.md)

- [x] Confluence Cloud v2 page read, cursor listing, create, update, dry-run request plans, and optimistic version contracts
- [x] Attachment listing/download plus non-retried upload/versioning, cancellation, timeouts, and caller-owned credentials
- [x] ADF, Markdown, HTML, and storage conversion with fidelity reports and marker-delimited managed-section replacement

_Dependency footprint:_ only OfficeIMO ADF and Markdown plus platform HTTP and `System.Text.Json` on compatibility targets; no Atlassian SDK.

#### [OfficeIMO.Word.Html](../Sources/OfficeIMO.Word.Html/README.md)

- [x] Word to HTML and HTML to editable Word conversion
- [x] Headings, paragraphs, styles, lists, tables, captions, links, images/SVG, form controls, notes, comments, sections, headers, and footers
- [x] CSS, base URI, local/remote resource policy, limits, language metadata, and conversion diagnostics

_Dependency footprint:_ `OfficeIMO.Core`, `OfficeIMO.Html`, and `OfficeIMO.Word`; no separate conversion engine.

#### [Additional legacy word formats in OfficeIMO.Word](officeimo.word-guide.md#import-additional-legacy-word-processing-formats)

- [x] Read-only bounded adapters for WordPerfect, WordStar, Ami Pro, Lotus Word Pro, Microsoft Works/Write, and selected Word for DOS profiles
- [x] Structured or salvage quality, explicit loss reports, inert active content, and normal editable `WordDocument` output
- [x] DOCX and plain-text output directly, with ODT, HTML, Markdown, and PDF through the existing Word converter packages

_Dependency footprint:_ included in `OfficeIMO.Word`; no separate package, native office application, process execution, or third-party parser runtime.

#### [OfficeIMO.Word.Markdown](../Sources/OfficeIMO.Word.Markdown/README.md)

- [x] Word to GitHub-friendly Markdown with headings, lists, tasks, tables, images, links, code, and footnotes
- [x] Typed Markdown AST to editable Word conversion
- [x] Image layout policy and selected inline-HTML formatting preservation

_Dependency footprint:_ only OfficeIMO Word, Markdown, HTML, and Drawing packages.

#### [OfficeIMO.Word.Pdf](../Sources/OfficeIMO.Word.Pdf/README.md)

- [x] Word to PDF with sections, columns, headers/footers, tables, links, images, shapes, controls, notes, and TOC links
- [x] PDF to editable Word recovery for parser-supported text, headings, lists, tables, links, destinations, images, and form placeholders
- [x] Page-range import and structured export/import fidelity reports

_Dependency footprint:_ only OfficeIMO Word, PDF, and Drawing packages; no browser, native renderer, or commercial PDF SDK.

#### [OfficeIMO.Word.OpenDocument](../Sources/OfficeIMO.Word.OpenDocument/README.md)

- [x] Word to ODT and ODT to Word conversion
- [x] Ordered body blocks, headings, formatting, links, lists, tables/merges, inline images, page layout, bookmarks, and default headers/footers
- [x] Feature-mapping reports for approximated, skipped, and unsupported content

_Dependency footprint:_ only OfficeIMO Word and OpenDocument packages.

#### [OfficeIMO.Word.Rtf](../Sources/OfficeIMO.Word.Rtf/README.md)

- [x] RTF to editable Word and Word to semantic RTF conversion
- [x] Paragraphs, rich runs, tables, images, notes, sections, styles, numbering, links, bookmarks, revisions, and comments
- [x] Result-bearing mail merge, find/replace, field update, merge, and comparison workflows using the Word engine

_Dependency footprint:_ only OfficeIMO Word and RTF packages.

#### [OfficeIMO.Word.GoogleDocs](../Sources/OfficeIMO.Word.GoogleDocs/README.md)

- [x] Plan, create, tab-aware revision-safe replace, native import, and Drive DOCX fallback
- [x] Core Word structures, links, comments, renderer-owned fallbacks, and explicit unsupported-feature policy
- [x] Format-specific checkpoints/diff plans plus Drive placement and structured diagnostics

_Dependency footprint:_ OfficeIMO Word and GoogleWorkspace plus `System.Text.Json`; no Google client SDK.

#### [OfficeIMO.Excel.Csv](../Sources/OfficeIMO.Excel.Csv/README.md)

- [x] Bidirectional CSV-to-Excel and Excel-to-CSV conversion
- [x] File, stream, decoded-text, and materialized `CsvDocument` imports
- [x] Worksheet and range export to CSV text, files, streams, or `CsvDocument`
- [x] Canonical CSV parsing, schema, compression, and writing options with no duplicate parser

_Dependency footprint:_ only OfficeIMO Excel and CSV packages.

#### [Additional legacy spreadsheet formats in OfficeIMO.Excel](officeimo.excel-guide.md#import-additional-legacy-spreadsheet-formats)

- [x] Read-only bounded adapters for Lotus 1-2-3, Quattro Pro, Multiplan, and selected Microsoft Works spreadsheet profiles
- [x] Structured WK record recovery plus explicit salvage, cached-formula, name, chart-metadata, and loss reporting
- [x] XLSX output through the normal workbook, with ODS, CSV, HTML, and PDF through the existing Excel converter packages

_Dependency footprint:_ included in `OfficeIMO.Excel`; no separate package, and macros, embedded objects, and external connections stay inert.

#### [OfficeIMO.Excel.Html](../Sources/OfficeIMO.Excel.Html/README.md)

- [x] Semantic Excel-to-HTML and HTML-to-editable-Excel round trips
- [x] Sheet names/visibility, used ranges, typed values, formulas, comments, merges, images, and chart inventory
- [x] Importable semantic tables and positioned visual-review HTML with bounded table spans

_Dependency footprint:_ only OfficeIMO Excel, HTML, and Drawing packages.

#### [OfficeIMO.Excel.Pdf](../Sources/OfficeIMO.Excel.Pdf/README.md)

- [x] Excel to PDF using print areas, page setup, breaks, repeated titles, headers/footers, and images
- [x] Cell display values, number formats, fills, fonts, alignment, borders, merges, links, conditional visuals, tables, worksheet images, and chart snapshots
- [x] PDF logical-table recovery into editable Excel output and structured conversion reports

_Dependency footprint:_ only OfficeIMO Excel, PDF, and Drawing packages.

#### [OfficeIMO.Excel.OpenDocument](../Sources/OfficeIMO.Excel.OpenDocument/README.md)

- [x] Excel to ODS and ODS to Excel conversion
- [x] Worksheets, typed values, formulas, links, merges, row/column layout, names, and basic styles
- [x] Bounded sparse expansion and feature-mapping reports for skipped content

_Dependency footprint:_ only OfficeIMO Excel and OpenDocument packages.

#### [OfficeIMO.Excel.GoogleSheets](../Sources/OfficeIMO.Excel.GoogleSheets/README.md)

- [x] Plan, create, version-safe replace, native/range import, and Drive XLSX fallback
- [x] Formula policy, values batching, styles, validation, filters, protection, conditional rules, charts, pivots, outlines, and tables at documented levels
- [x] Format-specific checkpoints/diff plans plus Drive placement and structured diagnostics

_Dependency footprint:_ OfficeIMO Excel and GoogleWorkspace plus `System.Text.Json`; no Google client SDK.

#### [OfficeIMO.PowerPoint.GoogleSlides](../Sources/OfficeIMO.PowerPoint.GoogleSlides/README.md)

- [x] Plan, create, template-copy, revision-safe replace, native import, and Drive PPTX fallback
- [x] Editable text, tables, pictures, basic shapes, backgrounds, links, and speaker notes
- [x] Renderer-owned full-slide fallback for complex content plus explicit support catalog and diff plan

_Dependency footprint:_ OfficeIMO PowerPoint, GoogleWorkspace, and Drive plus `System.Text.Json` on compatibility targets; no Google client SDK.

#### [OfficeIMO.PowerPoint.Html](../Sources/OfficeIMO.PowerPoint.Html/README.md)

- [x] Semantic PowerPoint-to-HTML and HTML-to-editable-PowerPoint round trips
- [x] Slide order/visibility, drawing order, geometry, transforms, notes, table merges, pictures, and chart data
- [x] Importable semantic slides and positioned visual-review HTML with bounded table spans

_Dependency footprint:_ only OfficeIMO PowerPoint, HTML, and Drawing packages.

#### [OfficeIMO.PowerPoint.Pdf](../Sources/OfficeIMO.PowerPoint.Pdf/README.md)

- [x] Slides, notes pages, and handout PDF profiles
- [x] Backgrounds, text boxes, hyperlinks, pictures, tables, charts, and basic auto-shapes
- [x] Shared visual snapshots for faithful PDF, PNG/SVG, and review-HTML output with conversion diagnostics

_Dependency footprint:_ only OfficeIMO PowerPoint, PDF, and Drawing packages.

#### [OfficeIMO.PowerPoint.OpenDocument](../Sources/OfficeIMO.PowerPoint.OpenDocument/README.md)

- [x] PowerPoint to ODP and ODP to PowerPoint conversion
- [x] Slide size/order, hidden slides, text, images, tables/merges, basic shapes, backgrounds, transitions, and notes
- [x] Feature reports for advanced geometry, charts, SmartArt, media, animations, masters, and unsupported transitions

_Dependency footprint:_ only OfficeIMO PowerPoint and OpenDocument packages.

#### [OfficeIMO.Visio.Pdf](../Sources/OfficeIMO.Visio.Pdf/README.md)

- [x] Document-shaped `ToPdf`, `ToPdfDocument`, and path/stream save entry points
- [x] Searchable diagram text and topology through the shared Reader projection
- [x] Explicit preview-versus-semantic-fallback diagnostics without claiming native Visio rendering fidelity

_Dependency footprint:_ OfficeIMO Visio, Reader.Visio, Reader.Pdf, and PDF; conversion behavior remains owned by the shared Reader/PDF pipeline.

#### [OfficeIMO.OpenDocument.Odt.Pdf](../Sources/OfficeIMO.OpenDocument.Odt.Pdf/README.md)

- [x] Bidirectional ODT and PDF workflows through the Word semantic engine
- [x] Path, stream, synchronous, asynchronous, and result-bearing entry points
- [x] Combined OpenDocument feature mapping and PDF conversion diagnostics

_Dependency footprint:_ Word, Word OpenDocument, PDF, and native OpenDocument only; no Excel or PowerPoint stack.

#### [OfficeIMO.OpenDocument.Ods.Pdf](../Sources/OfficeIMO.OpenDocument.Ods.Pdf/README.md)

- [x] Bidirectional ODS and PDF workflows through the Excel semantic engine
- [x] Editable detected-table recovery with non-table page-content loss reporting
- [x] Combined OpenDocument feature mapping and PDF conversion diagnostics

_Dependency footprint:_ Excel, Excel OpenDocument, PDF, and native OpenDocument only; no Word or PowerPoint stack.

#### [OfficeIMO.OpenDocument.Odp.Pdf](../Sources/OfficeIMO.OpenDocument.Odp.Pdf/README.md)

- [x] Bidirectional ODP and PDF workflows through the PowerPoint semantic engine
- [x] Visual-page reconstruction by default, with explicit editable-table mode
- [x] Combined OpenDocument feature mapping and PDF conversion diagnostics

_Dependency footprint:_ PowerPoint, PowerPoint OpenDocument, PDF, and native OpenDocument only; no Word or Excel stack. The current package graph has no all-formats umbrella or bridge-specific Core package.

#### [OfficeIMO.Markdown.Html](../Sources/OfficeIMO.Markdown.Html/README.md)

- [x] HTML to typed Markdown conversion
- [x] Headings, lists, quotes, code, tables, figures, details, definitions, links, images, and selected inline HTML
- [x] Base-URI resolution, visual-host hints, and custom block/inline converter registration

_Dependency footprint:_ only OfficeIMO HTML and Markdown packages; AngleSharp remains isolated in `OfficeIMO.Html`.

#### [OfficeIMO.Markdown.Pdf](../Sources/OfficeIMO.Markdown.Pdf/README.md)

- [x] Markdown to PDF with metadata, outlines, headings, rich text, links, lists/tasks, tables, code, callouts, details, definitions, footnotes, and TOCs
- [x] Shared visual themes, Unicode/font fallback policy, page decoration, and structured conversion warnings
- [x] Direct Markdown-to-PDF workflows through the first-party Markdown, PDF, and Drawing engines

_Dependency footprint:_ only OfficeIMO Markdown, PDF, and Drawing packages.

#### [OfficeIMO.OneNote.Markdown](../Sources/OfficeIMO.OneNote.Markdown/README.md)

- [x] Shared semantic projection for OneNote hierarchy, rich text, lists, tables, links, assets, math, conflicts, and version history
- [x] Markdown text, UTF-8 bytes, and typed `MarkdownDocument` output
- [x] Safe RichEdit/control/noncharacter normalization without mutating the native model
- [x] Bounded cycle, shared-instance, and depth validation across hierarchy, related pages, and recursive content

_Dependency footprint:_ only OfficeIMO OneNote and Markdown; it is the single semantic projection owner used by Reader and the semantic HTML/PDF paths.

#### [OfficeIMO.OneNote.Html](../Sources/OfficeIMO.OneNote.Html/README.md)

- [x] Standalone HTML documents, embeddable fragments, bytes, streams, and sync/async save paths
- [x] Offline rendering through the shared OneNote projection and first-party Markdown HTML renderer
- [x] Position-preserving responsive SVG-page HTML from the shared OneNote Drawing canvas with optional assistive text

_Dependency footprint:_ OfficeIMO OneNote.Markdown, Markdown, and Drawing.

#### [OfficeIMO.OneNote.Pdf](../Sources/OfficeIMO.OneNote.Pdf/README.md)

- [x] PDF document, bytes, streams, and sync/async save paths with first-party conversion diagnostics
- [x] OneNote hierarchy and semantic content rendered through the shared Markdown projection
- [x] Position-preserving image-backed PDF pages from the shared OneNote Drawing canvas with bounded configurable raster scale
- [x] Multilingual system-font fallback by default with explicit strict-font opt-out

_Dependency footprint:_ OfficeIMO OneNote.Markdown, Markdown.Pdf, PDF, and Drawing.

#### [OfficeIMO.Html.Pdf](../Sources/OfficeIMO.Html.Pdf/README.md)

- [x] PDF-to-HTML logical projection and result-bearing diagnostics
- [x] Positioned review HTML with explicit font, image and page-appearance limits

HTML-to-PDF and PDF-backed page images are included in [OfficeIMO.Html](../Sources/OfficeIMO.Html/README.md).

_Dependency footprint:_ only OfficeIMO HTML, PDF, and Drawing packages; no browser process or native HTML renderer.

#### [OfficeIMO.Html.Pdf.Browser](../Sources/OfficeIMO.Html.Pdf.Browser/README.md)

- [x] Explicit Chromium capture for live websites, JavaScript-rendered pages, and browser layout
- [x] HtmlTinkerX lifecycle, navigation, readiness, authentication, and network-policy ownership
- [x] Standard `PdfDocument` output with a typed browser capture report and the usual OfficeIMO extraction, inspection, preflight, and mutation APIs

_Dependency footprint:_ OfficeIMO Core and PDF plus HtmlTinkerX. This optional package does not change the managed `OfficeIMO.Html.Pdf` dependency graph.

#### [OfficeIMO.Printing](../Sources/OfficeIMO.Printing/README.md)

- [x] PDF, XPS, PNG and JPEG printing to Windows queues, CUPS queues and IPP network printers
- [x] Sheet layout, preview, printer checks, job tracking and cancellation
- [x] Required encryption, Digest and Basic authentication, and trusted certificate fingerprints

_Dependency footprint:_ `OfficeIMO.Core`, `OfficeIMO.Pdf` and `OfficeIMO.Xps`. `OfficeIMO.Workflows` adds the formats OfficeIMO converts to PDF. See the [printing guide](officeimo.printing-guide.md).

#### [OfficeIMO.Workflows](../Sources/OfficeIMO.Workflows/README.md)

- [x] Typed, bounded conversion, PDF health, page export, assembly, and cross-format provenance workflows
- [x] Canonical format-owner routing for provenance inspection, combined assessment, and strict selective removal
- [x] Cooperative cancellation, conflict policies, staged reopen validation, atomic publication, and bounded sequential batches

_Dependency footprint:_ first-party OfficeIMO format and conversion packages only; no hosted service, browser process, vendor detector, or bundled provenance executable.

[OfficeIMO.Workflows.IWork](../Sources/OfficeIMO.Workflows.IWork/README.md) adds opt-in Pages-to-Word, Numbers-to-Excel, and Keynote-to-PowerPoint ZIP/stream routes with typed fidelity evidence, complete-preview acceptance, source snapshots, and the same validated publication contract. It keeps iWork outside the default workflow dependency graph.

#### [OfficeIMO.Tool](../Sources/OfficeIMO.Tool/README.md)

- [x] One `officeimo` executable with explicit `html`, `reader`, `markup`, `workflow`, `provenance`, `agent`, and `mcp` command areas
- [x] Bounded HTML/MHTML-to-PDF conversion, document extraction, capability discovery, Markup validation, code emission, and Office export
- [x] Compact inspect/search/fetch operations for documents and mail stores, plus a local STDIO MCP server for Codex and other clients
- [x] Shared help, exit-code, packaging, NativeAOT, and stream contracts without duplicating document logic from the owning libraries

_Dependency footprint:_ the first-party HTML/PDF, Reader.All, and Markup exporter graphs; no browser process, hosted provider, or separate conversion engine.

#### [OfficeIMO.Rtf.Markdown](../Sources/OfficeIMO.Rtf.Markdown/README.md)

- [x] Semantic RTF to Markdown and Markdown to RTF conversion
- [x] Rich inline formatting, lists, tables, links, images, footnotes, and endnotes
- [x] Visible flattening/omission diagnostics and `ThrowIfLoss()` workflows

_Dependency footprint:_ only OfficeIMO RTF, Markdown, and Drawing packages.

#### [OfficeIMO.Rtf.Pdf](../Sources/OfficeIMO.Rtf.Pdf/README.md)

- [x] RTF to PDF with page setup, sections, paragraph layout, tabs, lists, tables/merges, images, notes, annotations, and first/even headers and footers
- [x] PDF to editable RTF recovery for parser-supported metadata, headings, lists, paragraphs, and page transitions
- [x] Structured conversion warnings and an opt-in callback for WMF/EMF rasterization

_Dependency footprint:_ only OfficeIMO RTF, PDF, and Drawing packages.

#### [OfficeIMO.AsciiDoc.Markdown](../Sources/OfficeIMO.AsciiDoc.Markdown/README.md)

- [x] AsciiDoc to typed Markdown and Markdown to canonical AsciiDoc
- [x] Inline formatting, metadata, lists/definitions, admonitions, tables/spans, images, code metadata, anchors, and STEM mappings
- [x] Source-located diagnostics and visible fallbacks for constructs without a safe equivalent

_Dependency footprint:_ only OfficeIMO AsciiDoc and Markdown packages.

#### [OfficeIMO.AsciiDoc.Pdf](../Sources/OfficeIMO.AsciiDoc.Pdf/README.md)

- [x] Direct AsciiDoc-to-PDF lifecycle over the existing loss-aware Markdown projection
- [x] Combined native parser, semantic projection, and PDF diagnostics
- [x] Shared Markdown PDF resource, font, layout, proof, stream-ownership, and cancellation contracts

_Dependency footprint:_ only OfficeIMO AsciiDoc.Markdown and Markdown.Pdf; no additional renderer or external dependency.

#### [OfficeIMO.Latex.Markdown](../Sources/OfficeIMO.Latex.Markdown/README.md)

- [x] Bounded-profile LaTeX to typed Markdown and Markdown to canonical LaTeX
- [x] Front matter, headings, formatting, links, lists/definitions, figures, tables, theorems, verbatim/code, and math transport
- [x] Deterministic escaping/labels and diagnostics for TeX layout or package behavior that cannot be represented

_Dependency footprint:_ only OfficeIMO LaTeX and Markdown packages.

#### [OfficeIMO.Latex.Pdf](../Sources/OfficeIMO.Latex.Pdf/README.md)

- [x] Direct bounded-profile LaTeX-to-PDF lifecycle over the existing loss-aware Markdown projection
- [x] Combined native parser, semantic projection, and PDF diagnostics
- [x] Explicit math, citation, package-behavior, and source-fallback limitations without TeX execution

_Dependency footprint:_ only OfficeIMO Latex.Markdown and Markdown.Pdf; no additional renderer or external dependency.

### Unified Reader family

#### [OfficeIMO.Reader.Core](../Sources/OfficeIMO.Reader.Core/README.md)

- [x] Dependency-light contracts, schemas, routing, limits, processors, and immutable instance-scoped readers
- [x] Normalized Markdown/text chunks, tables, visuals, assets, locations, hashes, metadata, diagnostics, and rich results
- [x] Explicit handler registration with stable capability manifests and `OfficeIMO`/`Custom` origins
- [x] Plain-text and unknown-payload fallbacks without a format-engine dependency
- [x] Source-code files with fenced, language-tagged Markdown, language metadata and shebang detection

_Dependency footprint:_ `OfficeIMO.Core`, plus `System.Text.Json` on compatibility targets; no format engine.

#### [OfficeIMO.Reader.All](../Sources/OfficeIMO.Reader.All/README.md)

- [x] One composition-only `AddAllOfficeIMOHandlers()` preset for local optional Reader formats
- [x] Per-adapter options without duplicating parsers, providers, models, or global registration state
- [x] Explicit exclusion of OCR engines and other host-selected external processes
- [x] Explicit complete local managed graph, with OCR engines and external providers excluded

_Dependency footprint:_ the selective `OfficeIMO.Reader.*` adapter packages; this preset adds no parser or native runtime of its own.

#### [OfficeIMO.Reader.AsciiDoc](../Sources/OfficeIMO.Reader.AsciiDoc/README.md)

- [x] `.adoc`, `.asciidoc`, and `.asc` registration
- [x] Block-aware chunks with source lines, heading paths, tables, compound lists, and typed Markdown projection
- [x] Parser and conversion warnings without duplicating the native AsciiDoc parser

_Dependency footprint:_ only OfficeIMO.Reader.Core, AsciiDoc, and AsciiDoc.Markdown.

#### [OfficeIMO.Reader.Csv](../Sources/OfficeIMO.Reader.Csv/README.md)

- [x] CSV/TSV table-aware chunks with row locations and deterministic identifiers
- [x] Path/stream input, size limits, configurable chunk rows, headers, and Markdown previews

_Dependency footprint:_ only OfficeIMO.Reader.Core and CSV.

#### [OfficeIMO.Reader.Dbf](../Sources/OfficeIMO.Reader.Dbf/README.md)

- [x] Bounded DBF/xBase table chunks through the DbaClientX codec
- [x] Opt-in path memo sidecars, physical record locations and inert Base64 binary values
- [x] CSV/XLSX conversion through the codec's typed reader and existing exporters

_Dependency footprint:_ OfficeIMO.Reader.Core and DBAClientX.Dbf; no database driver.

#### [OfficeIMO.Reader.DocBook](../Sources/OfficeIMO.Reader.DocBook/README.md)

- [x] Dedicated `.dbk` and `.docbook` registration while generic `.xml` remains with Reader.Xml
- [x] Bounded common-structure chunks with section paths and profile warnings

_Dependency footprint:_ only OfficeIMO.Reader.Core and DocBook.

#### [OfficeIMO.Reader.DocumentExtraction](../Sources/OfficeIMO.Reader.DocumentExtraction/README.md)

- [x] `OfficeIMODocumentExtractionClient` for the preview `Microsoft.Extensions.DocumentExtraction` abstraction, using whichever Reader handlers the application registers
- [x] Headings as nested sections, list items, tables with header rows, images with alternative and OCR text, page, slide and sheet frames, and PDF regions
- [x] `AddOfficeIMODocumentExtraction` and keyed registration that compose with the abstraction's middleware

_Dependency footprint:_ `OfficeIMO.Reader.Core` plus the preview `Microsoft.Extensions.DocumentExtraction` packages (which bring `Microsoft.Extensions.AI.Abstractions`); `net10.0` only.

#### [OfficeIMO.Reader.Email](../Sources/OfficeIMO.Reader.Email/README.md)

- [x] One adapter package for EML, MSG/OFT, TNEF, Mbox/MBX, iCalendar, vCard, PST/OST/OLM/EMLX, mailbox directories, and OAB
- [x] Dedicated MHT/MHTML registration with archive resources projected through the lean HTML Reader
- [x] Stable artifact/store/folder/item logical paths, typed metadata, semantic bodies, attachments, hashes, and rich results
- [x] Bounded selective store and address-book projection with visible truncation and opt-in complete-source hashing
- [x] Nested attachment delegation through only the Reader handlers configured by the host

_Dependency footprint:_ `OfficeIMO.Reader.Core`, `OfficeIMO.Email`, `OfficeIMO.Mhtml`, and `OfficeIMO.Reader.Html`; Store and AddressBook do not add NuGet layers.

#### [OfficeIMO.Reader.Word](../Sources/OfficeIMO.Reader.Word/README.md)

- [x] DOCX/DOCM and legacy DOC extraction through the owning Word engine
- [x] Optional legacy-word handler over the owning `OfficeIMO.Word` importer, without duplicating parsing or conversion
- [x] Rich headings, tables, images, metadata, diagnostics, and password-aware detection

_Dependency footprint:_ `OfficeIMO.Reader.Core`, `OfficeIMO.Word`, and `OfficeIMO.Core`.

#### [OfficeIMO.Reader.Excel](../Sources/OfficeIMO.Reader.Excel/README.md)

- [x] XLSX/XLSM/XLSB and legacy XLS extraction through the owning Excel engine
- [x] Optional legacy-spreadsheet handler over the owning `OfficeIMO.Excel` importer, without duplicating parsing or conversion
- [x] Rich workbook, table, image, metadata, diagnostic, and password-aware projection

_Dependency footprint:_ `OfficeIMO.Reader.Core`, `OfficeIMO.Excel`, and `OfficeIMO.Core`.

#### [OfficeIMO.Reader.PowerPoint](../Sources/OfficeIMO.Reader.PowerPoint/README.md)

- [x] PPTX/PPTM and legacy PPT/POT/PPS extraction through the owning PowerPoint engine
- [x] Slide, notes, table, image, metadata, diagnostic, and password-aware projection

_Dependency footprint:_ `OfficeIMO.Reader.Core` and `OfficeIMO.PowerPoint`.

#### [OfficeIMO.Reader.Publisher](../Sources/OfficeIMO.Reader.Publisher/README.md)

Complete native `.pub` story extraction, bullet markers, physical page inventory
and optional embedded-image payloads, with explicit semantic projection losses.

_Dependency footprint:_ `OfficeIMO.Reader.Core` and `OfficeIMO.Publisher`.

#### [OfficeIMO.Reader.Markdown](../Sources/OfficeIMO.Reader.Markdown/README.md)

- [x] Typed Markdown parsing with source spans, heading paths, tables, and supported visual fences
- [x] Deterministic bounded chunks without a document-format dependency

_Dependency footprint:_ `OfficeIMO.Reader.Core` and `OfficeIMO.Markdown`.

#### [OfficeIMO.Reader.Epub](../Sources/OfficeIMO.Reader.Epub/README.md)

- [x] Chapter-aligned text and Markdown chunks with virtual EPUB source paths
- [x] Pages, HTML blocks, tables, links, forms, manifest image assets, metadata, and parser diagnostics
- [x] Path/stream dispatch, non-seekable streams, limits, and propagated EPUB warnings

_Dependency footprint:_ only `OfficeIMO.Reader.Core`, Reader.Html, and EPUB.

#### [OfficeIMO.Reader.IWork](../Sources/OfficeIMO.Reader.IWork/README.md)

- [x] Pages, Numbers, and Keynote package registration through the owning iWork source model
- [x] Logical document, sheet, and slide pages with text, tables, links, images, and diagnostics
- [x] Bounded table projection and optional image payload retention

_Dependency footprint:_ only `OfficeIMO.Reader.Core` and `OfficeIMO.IWork`.

#### [OfficeIMO.Reader.Html](../Sources/OfficeIMO.Reader.Html/README.md)

- [x] HTML/HTM/XHTML-to-Markdown chunks with heading-aware splitting
- [x] Tables, figures, links, forms, media visuals, metadata, and bounded data-URI assets
- [x] HTML profile, transform, converter, and visual round-trip option pass-through

_Dependency footprint:_ `OfficeIMO.Reader.Core`, `OfficeIMO.Html`, and `OfficeIMO.Markdown.Html`; Email, RTF, and MHTML stay outside the HTML Reader graph.

#### [OfficeIMO.Reader.Image](../Sources/OfficeIMO.Reader.Image/README.md)

- [x] Standalone PNG, JPEG, GIF, BMP, TIFF, SVG, EMF, WMF, ICO, PCX, and WebP registration
- [x] Header-level format, dimensions, DPI, asset, visual, and OCR-candidate projection
- [x] Optional payload retention without pixel decoding or OCR execution

_Dependency footprint:_ `OfficeIMO.Reader.Core` and `OfficeIMO.Core`; no pixel-decoding or OCR package.

#### [OfficeIMO.Reader.Json](../Sources/OfficeIMO.Reader.Json/README.md)

- [x] JSON AST traversal into path/type/value rows
- [x] Chunked structured output and optional Markdown tables
- [x] Path/stream dispatch and malformed-input warnings

_Dependency footprint:_ `System.Text.Json` plus `OfficeIMO.Reader.Core`.

#### [OfficeIMO.Reader.Latex](../Sources/OfficeIMO.Reader.Latex/README.md)

- [x] `.tex` ingestion without compiling TeX or loading packages
- [x] Source-located chunks for headings, paragraphs, lists, figures, tables, theorems, and math
- [x] Visible source fallbacks and warnings for content outside the bounded document profile

_Dependency footprint:_ only `OfficeIMO.Reader.Core`, LaTeX, and LaTeX.Markdown.

#### [OfficeIMO.Reader.Jupyter](../Sources/OfficeIMO.Reader.Jupyter/README.md)

- [x] Bounded Jupyter `.ipynb` Markdown, raw, and code-cell projection
- [x] Text, Markdown, stream, and error outputs with explicit count and character limits
- [x] Deterministic ingestion without running kernels or executing cells

_Dependency footprint:_ only `OfficeIMO.Reader.Core`; JSON comes from Reader's established runtime graph.

#### [OfficeIMO.Reader.Opml](../Sources/OfficeIMO.Reader.Opml/README.md)

- [x] `.opml` registration with one or more bounded chunks per nested outline
- [x] Stable IDs, hierarchy paths, and OPML validation warnings

_Dependency footprint:_ only OfficeIMO.Reader.Core and OPML.

#### [OfficeIMO.Reader.OneNote](../Sources/OfficeIMO.Reader.OneNote/README.md)

- [x] Offline `.one`, `.onetoc2`, and `.onepkg` path/stream ingestion with async, non-seekable, cancellation, and input-limit behavior
- [x] Page/subpage hierarchy, chunks, tables, links, assets, metadata, conflicts/version counts, diagnostics, hashes, and Markdown/text projections
- [x] Current-only default with explicit conflict/version/recycle-bin opt-ins and unresolved-image metadata
- [x] Complete-graph projection validation before chunks, tables, assets, links, and metadata traversal
- [x] Thin registration over the native OneNote engine and shared OneNote.Markdown projection

_Dependency footprint:_ only `OfficeIMO.Reader.Core`, OneNote, and OneNote.Markdown.

#### [OfficeIMO.Reader.OpenDocument](../Sources/OfficeIMO.Reader.OpenDocument/README.md)

- [x] ODT paragraph-, heading-, and table-aligned chunks
- [x] Bounded ODS sheet/table chunks with sheet and A1-range locations
- [x] ODP slide chunks with tables and optional speaker notes

_Dependency footprint:_ only `OfficeIMO.Reader.Core` and OpenDocument; no LibreOffice runtime.

#### [OfficeIMO.Ocr](../Sources/OfficeIMO.Ocr/README.md)

- [x] Format-neutral `IOcrEngine`, request, result, capability, geometry, hierarchy, confidence, provenance, and diagnostic contracts
- [x] Explicit pixel, point, and normalized coordinate units for raster, page, slide, worksheet-image, and future source integrations
- [x] Callback adapter for application-owned native, hosted, or cloud recognition implementations

_Dependency footprint:_ none; no Reader, PDF, process, network, or native runtime dependency.

#### [OfficeIMO.Ocr.Process](../Sources/OfficeIMO.Ocr.Process/README.md)

- [x] Versioned JSON request/response protocol for caller-configured OCR executables
- [x] Shell-free process launch, isolated request directories, timeout/output bounds, and process-tree containment
- [x] Neutral OCR results and diagnostics with configurable input, output, and runtime limits

_Dependency footprint:_ `OfficeIMO.Ocr`, plus `System.Text.Json` on legacy targets; the OCR executable is supplied by the application.

#### [OfficeIMO.Ocr.Tesseract](../Sources/OfficeIMO.Ocr.Tesseract/README.md)

- [x] Optional `IOcrEngine` for an installed Tesseract CLI
- [x] Runtime, language, and version discovery; page-segmentation options; and TSV parsing
- [x] Optional immutable, length- and SHA-256-verified `tessdata_fast` provisioning for the curated catalog
- [x] Word/line spans with bounds, normalized confidence, timeouts, and structured failures

_Dependency footprint:_ `OfficeIMO.Ocr.Process` plus an external Tesseract installation; no bundled native binaries or default language payloads.

#### [OfficeIMO.Reader.Ocr](../Sources/OfficeIMO.Reader.Ocr/README.md)

- [x] Bounded, deterministic OCR execution over image candidates from modular Reader adapters
- [x] Candidate-to-asset/hash validation, timeouts, concurrency control, result limits, and diagnostic mapping
- [x] Native-plus-OCR enrichment that retains every neutral provider result and source association

_Dependency footprint:_ only `OfficeIMO.Ocr` and `OfficeIMO.Reader.Core`; no provider, format package, PDF engine, process runner, cloud SDK, or native runtime dependency.

#### [OfficeIMO.Reader.Pdf](../Sources/OfficeIMO.Reader.Pdf/README.md)

- [x] Page-aware text and Markdown chunks with logical tables and confidence/diagnostic signals
- [x] Metadata, outlines, links, forms, annotations, layers, attachments, tags, security/signatures, and passive-action summaries
- [x] Image placeholders, visual geometry, and typed fields where the PDF parser can recover them
- [x] Source-neutral normalized-document-to-PDF projection with explicit page, asset, link, and form policies plus merged source/PDF evidence

_Dependency footprint:_ only `OfficeIMO.Reader.Core`, `OfficeIMO.Core`, and the first-party OfficeIMO PDF engine.

#### [OfficeIMO.Reader.Rtf](../Sources/OfficeIMO.Reader.Rtf/README.md)

- [x] Paragraph, list, table, note, header/footer, object, shape, and image chunks
- [x] Semantic blocks, links, fields, image/object assets, metadata, and structured parser/binder diagnostics
- [x] Shared reports for flattened, omitted, and blocked RTF features

_Dependency footprint:_ only `OfficeIMO.Reader.Core` and the first-party OfficeIMO RTF engine.

#### [OfficeIMO.Reader.Subtitles](../Sources/OfficeIMO.Reader.Subtitles/README.md)

- [x] Local SubRip (`.srt`) and WebVTT (`.vtt`) ingestion
- [x] Source-ordered cue chunks with line locations and machine-readable timing metadata
- [x] Bounded cue parsing and optional markup stripping without media or transcription tooling

_Dependency footprint:_ only `OfficeIMO.Reader.Core` and platform APIs; no audio codec, downloader, or model.

#### [OfficeIMO.Reader.Toml](../Sources/OfficeIMO.Reader.Toml/README.md)

- [x] TOML table traversal into path/type/value rows whose paths `TomlDocument.Select` accepts
- [x] Chunked structured output and optional Markdown tables
- [x] Path/stream dispatch and malformed-input warnings with error codes and positions

_Dependency footprint:_ `OfficeIMO.Toml` plus `OfficeIMO.Reader.Core`.

#### [OfficeIMO.Reader.Visio](../Sources/OfficeIMO.Reader.Visio/README.md)

- [x] Page-aware `.vsdx`, `.vstx`, `.vssx`, `.vsdm`, `.vstm`, and `.vssm` extraction, with valid page-less stencil handling
- [x] Pages, shapes, connectors, hyperlinks, Shape Data tables, and preview metadata
- [x] Point geometry and per-page topology visuals for graph-aware consumers

_Dependency footprint:_ only `OfficeIMO.Reader.Core` and Visio.

#### [OfficeIMO.Reader.Web](../Sources/OfficeIMO.Reader.Web/README.md)

- [x] Explicit caller-injected HTTP(S) transport over an existing Reader instance
- [x] Response-byte, timeout, host, private-target, metadata-privacy, and concurrency bounds
- [x] Existing handler and processor reuse without implicit network registration

_Dependency footprint:_ only `OfficeIMO.Reader.Core` and framework `System.Net.Http`; no HTTP SDK, browser, process, model, or provider.

#### [OfficeIMO.Reader.Xml](../Sources/OfficeIMO.Reader.Xml/README.md)

- [x] Element/attribute tree traversal into path rows
- [x] Chunked structured output and optional Markdown tables
- [x] Path/stream dispatch and malformed-input warnings

_Dependency footprint:_ `OfficeIMO.Reader.Core` plus platform XML APIs.

#### [OfficeIMO.Reader.Yaml](../Sources/OfficeIMO.Reader.Yaml/README.md)

- [x] YAML document traversal into path/type/value rows whose paths select their node in `YamlDocument`
- [x] Multi-document streams, chunked output with source lines, and optional Markdown tables
- [x] Path/stream dispatch and malformed-input warnings

_Dependency footprint:_ `OfficeIMO.Yaml` plus `OfficeIMO.Reader.Core`.

#### [OfficeIMO.Reader.Archives](../Sources/OfficeIMO.Reader.Archives/README.md)

- [x] Documents inside ZIP, 7z, Cabinet, plain and compressed TAR, single compressed files and, on request, Windows Installer packages, chosen from content
- [x] Bounded nested-archive traversal across all of these kinds, and non-seekable stream support
- [x] Warning chunks for rejected, limited, or failed entries

_Dependency footprint:_ only `OfficeIMO.Reader.Core` and `OfficeIMO.Archives`.

### Markdown rendering and OfficeIMO Markup

#### [OfficeIMO.MarkdownRenderer](../Sources/OfficeIMO.MarkdownRenderer/README.md)

- [x] Complete browser/WebView HTML shells and body fragments for Markdown surfaces
- [x] Incremental update scripts and streaming-friendly output
- [x] Strict, portable, minimal, relaxed, and transcript presets
- [x] AST transforms, normalization, HTML post-processing, and plug-in registration

_Dependency footprint:_ OfficeIMO Markdown/Markdown.Html plus `System.Text.Json`; Mermaid, chart, math, and Prism support stays in optional shell assets.

#### [OfficeIMO.MarkdownRenderer.Wpf](../Sources/OfficeIMO.MarkdownRenderer.Wpf/README.md)

- [x] WPF/WebView2 control hosting the OfficeIMO Markdown shell
- [x] Presets, CSS overrides, renderer options, link handling, and clipboard messages
- [x] Pre-rendered body HTML and explicit WebView2 resource disposal

_Dependency footprint:_ Microsoft WebView2 plus OfficeIMO MarkdownRenderer.

#### [OfficeIMO.MarkdownRenderer.IntelligenceX](../Sources/OfficeIMO.MarkdownRenderer.IntelligenceX/README.md)

- [x] IntelligenceX transcript and desktop-shell presets
- [x] Transcript visual aliases and compatibility transforms
- [x] Shared registration for render and HTML round-trip flows

_Dependency footprint:_ only OfficeIMO MarkdownRenderer and Markdown.Html.

#### [OfficeIMO.MarkdownRenderer.SamplePlugin](../Sources/OfficeIMO.MarkdownRenderer.SamplePlugin/README.md)

- [x] Demonstrates third-party-style renderer asset registration
- [x] Demonstrates Markdown document transforms and matching HTML round-trip hints
- [x] Keeps product-specific visuals outside the generic renderer

_Dependency footprint:_ OfficeIMO MarkdownRenderer/Markdown.Html plus `System.Text.Json`; this is a sample package, not part of the coordinated release set.

#### [OfficeIMO.Markup](../Sources/OfficeIMO.Markup/README.md)

- [x] Markdown-inspired semantic authoring model for presentations, documents, and workbooks
- [x] Front matter, containers, slides, sections, sheets, charts, Mermaid, ranges, formulas, tables, text boxes, columns, and cards
- [x] Typed validation and target-aware attributes mapped by thin Office exporters

_Dependency footprint:_ only OfficeIMO Markdown and Drawing; this package is currently outside the coordinated release set.

#### [OfficeIMO.Markup.PowerPoint](../Sources/OfficeIMO.Markup.PowerPoint/README.md)

- [x] Export slides, real sections, text, lists, tables, images, and backgrounds to editable `.pptx`
- [x] Native gradients, overlays, notes, transitions, and charts
- [x] Optional Mermaid-to-image export through a caller-installed Mermaid CLI

_Dependency footprint:_ only OfficeIMO Markup, PowerPoint, and Drawing; Mermaid CLI is optional and external.

#### [OfficeIMO.Markup.VSCode](../Sources/OfficeIMO.Markup.VSCode/README.md)

- [x] Syntax highlighting, snippets, inline validation, and live preview for `.omd` and `.office.md`
- [x] Generate C# or PowerShell and export Word, Excel, and PowerPoint from the editor
- [x] Bundled self-contained CLI builds for Windows, Linux, and macOS on x64 and arm64

_Dependency footprint:_ VS Code plus the bundled `officeimo markup` command; Mermaid CLI integration is optional.

#### [OfficeIMO.Examples](../Sources/OfficeIMO.Examples/README.md)

- [x] Runnable Word, Excel, PowerPoint, Visio, OneNote, PDF, OpenDocument, Markdown, Markup, Reader, and conversion samples
- [x] Focused switches for PDF, presentation, OpenDocument, and Visio showcase artifacts
- [x] Machine-readable summaries and browsable galleries for reviewing generated output

_Dependency footprint:_ project references to the OfficeIMO libraries being demonstrated; this executable documentation project is not a runtime package.

## Conversion graph

The native packages are the source of truth. Adapter packages connect them without creating a second parser or document model.

```mermaid
flowchart LR
    Word["Word: DOC/DOCX"] <--> HTML["HTML"]
    Word <--> Markdown["Markdown"]
    Word <--> RTF["RTF"]
    Word <--> ODT["OpenDocument: ODT"]
    Word -->|"layout export"| PDF["PDF"]
    PDF -->|"semantic recovery"| Word
    Excel["Excel: XLS/XLSX"] <--> HTML
    Excel <--> ODS["OpenDocument: ODS"]
    Excel -->|"layout export"| PDF
    PDF -->|"logical tables only"| Excel
    PowerPoint["PowerPoint: PPT/POT/PPS/PPTX"] <--> HTML
    PowerPoint <--> ODP["OpenDocument: ODP"]
    PowerPoint -->|"layout export"| PDF
    PDF -->|"editable objects, visual pages, hybrid, or tables"| PowerPoint
    OneNote["OneNote: ONE/ONETOC2/ONEPKG"] -->|"semantic adapter"| Markdown
    OneNote -->|"semantic adapter"| HTML
    OneNote -->|"semantic or visual adapter"| PDF
    OneNote -->|"visual projection"| DrawingCanvas["Drawing canvas"]
    EPUB["EPUB"] -->|"retained chapter HTML/resources"| HTML
    DrawingCanvas --> Images["PNG/JPEG/TIFF/SVG/WebP"]
    DrawingCanvas --> HTML
    DrawingCanvas --> PDF
    Markdown <--> HTML
    Markdown <--> RTF
    Markdown <--> AsciiDoc["AsciiDoc"]
    Markdown <--> Latex["LaTeX"]
    Markdown --> PDF
    AsciiDoc -->|"direct PDF adapter"| PDF
    Latex -->|"direct PDF adapter"| PDF
    HTML <--> RTF
    HTML --> PDF
    RTF -->|"layout export"| PDF
    PDF -->|"semantic recovery"| RTF
```

Fixed-layout PDF import is necessarily semantic rather than visually lossless. Result-bearing APIs expose warnings and feature reports so applications can decide whether to accept, reject, or review a conversion.

