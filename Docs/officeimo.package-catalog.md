# OfficeIMO package catalog

This catalog lists every published OfficeIMO package and the third-party libraries it depends on. Each package README shows installation, usage and coverage, and links to its support matrix where there is one. The [conversion route catalog](Compatibility/generated/conversion-routes.md) shows which package converts what.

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
| HTML syntax provider (`OfficeIMO.Html.AngleSharp`) | AngleSharp; `System.Text.Encoding.CodePages` on .NET Standard 2.0 and .NET Framework 4.7.2 | Translation to owned nodes, selector/serialization services and charset-provider integration |
| HTML conversion and rendering | [AngleSharp](https://github.com/AngleSharp/AngleSharp) and AngleSharp.Css | Resource policy, media filtering, layout scene, and PNG/JPEG/TIFF/SVG/WebP output; opt-in bridges add RTF, MHTML, email rendering, and PDF workflows |
| PDF | `System.Memory` on .NET Standard 2.0 and .NET Framework 4.7.2 | PDF parsing/writing/rendering, password security, signature structure, preservation policy, limits, and diagnostics |
| Email, email stores, and address books | `System.Text.Encoding.CodePages` on .NET Standard 2.0 and .NET Framework 4.7.2 | EML/MIME, MSG/OFT, TNEF, mbox, PST/OST, OLM, Zimbra TGZ, NSF, EMLX, Outlook OAB, MAPI projection, protected-wrapper preservation, limits, and diagnostics |
| Optional Security provider | [Bouncy Castle](https://www.bouncycastle.org/csharp/), `System.Security.Cryptography.Xml` and, on .NET 10, `System.Security.Cryptography.Pkcs` | CMS/S/MIME/RFC 3161/X.509/XML DSig orchestration behind one typed provider explicitly supplied to Word, PDF, or Email |
| Optional ChartForgeX bridge | [ChartForgeX](https://github.com/EvotecIT/ChartForgeX) | Vector-first visual artifact conversion, OfficeDrawing fidelity reports, and Word, Excel, PowerPoint, PDF and Visio placement |
| Static diagrams in Markdown (`OfficeIMO.ChartForgeX.Markdown`) | ChartForgeX.Markup.Mermaid and ChartForgeX.Drawio | Fence handling, and image placement in documents and HTML |
| Optional QR codes and barcodes (`OfficeIMO.CodeGlyphX` and its Word, Excel, PowerPoint and PDF adapters) | CodeGlyphX | Conversion of symbols to drawings, and placement in documents |
| Optional text shaping (`OfficeIMO.Drawing.HarfBuzz`) | HarfBuzzSharp and its native files for Windows, Linux, macOS and WebAssembly | The shaping contract, and a managed fallback in Core |
| Browser PDF rendering (`OfficeIMO.Html.Pdf.Browser`) | HtmlTinkerX, which drives Chromium | The hand-over from HTML to the browser and the PDF result |
| Apache Arrow adapter (`OfficeIMO.Data.Arrow`) | Apache.Arrow | Bounded record batches from any `DbDataReader` |
| DBF reading (`OfficeIMO.Reader.Dbf`, and the packages that include it: `OfficeIMO.Reader.All`, `OfficeIMO.Workflows` and `OfficeIMO`) | DBAClientX.Dbf | Reader tables, chunks and limits |
| Configuration providers (`OfficeIMO.Yaml.Configuration`, `OfficeIMO.Toml.Configuration`) | `Microsoft.Extensions.Configuration.FileExtensions` | YAML and TOML parsing and key mapping |
| Command-line and MCP tool (`OfficeIMO.Tool`) | ModelContextProtocol and `Microsoft.Extensions.Hosting`, plus those of the packages it includes | Commands and MCP tools over the OfficeIMO packages |
| Visio | None beyond the shared core | VSDX/VSTX/VSSX and macro-enabled package model, bounded legacy binary import, diagram builders, editing, validation, topology, and PNG/JPEG/TIFF/SVG/WebP export |
| MarkdownRenderer.Wpf | Microsoft WebView2 | Rendering shell, presets, plug-in model, and WPF host contract |
| Jupyter Notebook | `System.Text.Json` | Bounded notebook reads, typed editing and structural preservation of saved JSON |
| Optional C2PA verification and signing (`OfficeIMO.Provenance.C2pa`) | `System.Text.Json` and a caller-supplied `c2patool` | Process limits and typed verification and signing results |
| Optional document AI | None in [OfficeIMO.AI](../Sources/OfficeIMO.AI/README.md); IntelligenceX in the [IntelligenceX adapter](../Sources/OfficeIMO.AI.IntelligenceX/README.md) | Read-only questions, summaries, field extraction and proposed structure with bounded source evidence; .NET 10 and caller-selected model execution |
| Optional Apple raster codec | Installed Apple ImageIO, CoreGraphics and CoreFoundation frameworks | Bounded HEIC/HEIF composition, transforms, alpha and color policy in Core, with explicit .NET registration |
| Optional OCR providers | A caller-supplied executable or an installed Tesseract CLI | Neutral request/result/geometry contracts, bounded provider execution, and opt-in Reader/PDF integrations |
| Google Workspace packages | `System.Text.Json` on .NET Standard 2.0 and .NET Framework 4.7.2; no Google client SDK | Credentials abstraction, request/retry logic, Drive placement, translation plans, and reports |
| Google sign-in adapter (`OfficeIMO.GoogleWorkspace.Auth.GoogleApis`) | Google.Apis.Auth | Adapters from Google credentials to the OfficeIMO token contract |
| Packages not listed above | Only the OfficeIMO packages they build on | Feature mapping, limits, loss reports, and destination APIs |

## Packages

The list comes from each project's `Description` and is written by `Build/CompatibilityCatalog`; to change a line, edit the project file and run the generator. The repository also has [examples](../Sources/OfficeIMO.Examples/README.md), a [VS Code extension for OfficeIMO Markup](../Sources/OfficeIMO.Markup.VSCode/README.md) and a [reader adapter for Microsoft.Extensions.DocumentExtraction](../Sources/OfficeIMO.Reader.DocumentExtraction/README.md) that is not on NuGet yet.

<!-- officeimo-packages:start -->
| Package | What it does |
| --- | --- |
| [OfficeIMO](../Sources/OfficeIMO/README.md) | Document conversion and resumable batches over the OfficeIMO format libraries. |
| [OfficeIMO.Access](../Sources/OfficeIMO.Access/README.md) | Read, create and edit native Access MDB and ACCDB files. Define tables, saved queries, forms and reports. Inspect and edit supported macros and VBA source without executing them. |
| [OfficeIMO.Adf](../Sources/OfficeIMO.Adf/README.md) | Atlassian Document Format model and OfficeIMO conversion support. |
| [OfficeIMO.AI](../Sources/OfficeIMO.AI/README.md) | Provider-neutral document AI operations with bounded evidence, source citations and validated extraction. |
| [OfficeIMO.AI.IntelligenceX](../Sources/OfficeIMO.AI.IntelligenceX/README.md) | IntelligenceX execution adapter for provider-neutral OfficeIMO document AI operations. |
| [OfficeIMO.Archives](../Sources/OfficeIMO.Archives/README.md) | Managed inspection, verification and extraction for ZIP, 7z, RAR5, CAB, MSI, RPM, Debian packages, XAR, macOS installer packages, ar, cpio, WIM, TAR, gzip, Zstandard, xz, lzip, LZ4 and bzip2. Deterministic ZIP, Copy or LZMA2 7z, MSZIP or LZX CAB, ar, cpio, TAR, gzip, Zstandard, LZ4 and bzip2 creation, with ZIP AES support and ZIP editing. |
| [OfficeIMO.AsciiDoc](../Sources/OfficeIMO.AsciiDoc/README.md) | Source-preserving AsciiDoc parser, semantic model, and writer for .NET. |
| [OfficeIMO.AsciiDoc.Markdown](../Sources/OfficeIMO.AsciiDoc.Markdown/README.md) | Loss-aware AsciiDoc and Markdown conversion bridge for OfficeIMO. |
| [OfficeIMO.AsciiDoc.Pdf](../Sources/OfficeIMO.AsciiDoc.Pdf/README.md) | Loss-aware AsciiDoc to PDF adapter over the first-party OfficeIMO Markdown and PDF engines. |
| [OfficeIMO.Bibliography](../Sources/OfficeIMO.Bibliography/README.md) | Source-preserving citation data, deterministic bibliography codecs, local reference resolution, and managed CSL rendering for .NET. |
| [OfficeIMO.BrowserData](../Sources/OfficeIMO.BrowserData/README.md) | Reads, converts, merges, backs up and restores browser bookmarks per profile for Chrome, Edge, Brave and other Chromium browsers, Firefox and Safari. Reads and exports their history and download lists, and lists extensions and a few settings. |
| [OfficeIMO.ChartForgeX](../Sources/OfficeIMO.ChartForgeX/README.md) | Converts ChartForgeX visual artifacts to OfficeIMO drawings and SVG or PNG payloads. The Word, Excel, PowerPoint, PDF and Visio packages place them in documents. |
| [OfficeIMO.ChartForgeX.Markdown](../Sources/OfficeIMO.ChartForgeX.Markdown/README.md) | Optional static ChartForgeX, draw.io and Mermaid rendering for OfficeIMO Markdown document and HTML pipelines. |
| [OfficeIMO.Chm](../Sources/OfficeIMO.Chm/README.md) | Managed CHM archive reading, topics, resources, contents and keyword index. |
| [OfficeIMO.Chm.Epub](../Sources/OfficeIMO.Chm.Epub/README.md) | CHM help-book conversion to EPUB through the OfficeIMO HTML and EPUB engines. |
| [OfficeIMO.Chm.Markdown](../Sources/OfficeIMO.Chm.Markdown/README.md) | CHM help-book conversion through the OfficeIMO HTML and Markdown engines. |
| [OfficeIMO.Chm.Pdf](../Sources/OfficeIMO.Chm.Pdf/README.md) | CHM help-book conversion through the OfficeIMO HTML and PDF engines. |
| [OfficeIMO.CodeGlyphX](../Sources/OfficeIMO.CodeGlyphX/README.md) | Optional CodeGlyphX bridge: QR code and barcode rendering shared by the OfficeIMO Word, Excel, PowerPoint and PDF adapters, and typed conversion of CodeGlyphX symbols to OfficeIMO.Drawing scenes. |
| [OfficeIMO.Comic](../Sources/OfficeIMO.Comic/README.md) | Read CBZ, CBT, CB7 and RAR5 CBR comics as fixed-layout publications or export them to CBZ. |
| [OfficeIMO.Confluence](../Sources/OfficeIMO.Confluence/README.md) | Dependency-light Confluence Cloud client and OfficeIMO content conversion support. |
| [OfficeIMO.Core](../Sources/OfficeIMO.Core/README.md) | Shared document, security, drawing, color, image, and font primitives for OfficeIMO projects. |
| [OfficeIMO.Csv](../Sources/OfficeIMO.Csv/README.md) | A fluent, strongly-typed CSV document model for OfficeIMO. |
| [OfficeIMO.Data.Arrow](../Sources/OfficeIMO.Data.Arrow/README.md) | Apache Arrow adapters for forward-only OfficeIMO and ADO.NET tabular readers. |
| [OfficeIMO.Data.Conversions](../Sources/OfficeIMO.Data.Conversions/README.md) | Streaming structured-data conversions between JSON, JSON Lines, YAML, TOML, XML, CSV and TSV for OfficeIMO, with loss reporting through OfficeConversionReport. |
| [OfficeIMO.Data.Conversions.Excel](../Sources/OfficeIMO.Data.Conversions.Excel/README.md) | Excel worksheets in OfficeIMO structured-data conversions: worksheets and workbooks to JSON, JSON Lines, YAML, TOML and XML, and JSON, YAML, TOML and XML rows to workbooks. |
| [OfficeIMO.Data.Generators](../Sources/OfficeIMO.Data.Generators/README.md) | Incremental source generators for AOT-safe OfficeIMO tabular row mappings. |
| [OfficeIMO.Data.Parquet](../Sources/OfficeIMO.Data.Parquet/README.md) | Managed Apache Parquet reading and writing through the OfficeIMO tabular data stack. |
| [OfficeIMO.DjVu](../Sources/OfficeIMO.DjVu/README.md) | Managed DjVu document reading, stored text and scanned-page rendering for OfficeIMO. |
| [OfficeIMO.DjVu.Pdf](../Sources/OfficeIMO.DjVu.Pdf/README.md) | Managed DjVu scanned-page PDFs with stored text and optional engine-neutral OCR. |
| [OfficeIMO.DocBook](../Sources/OfficeIMO.DocBook/README.md) | Bounded, source-preserving DocBook 4.5 and 5.2 common-structure parser, editor, writer, validator, and converter. |
| [OfficeIMO.Drawing.HarfBuzz](../Sources/OfficeIMO.Drawing.HarfBuzz/README.md) | Optional HarfBuzz text-shaping provider for OfficeIMO.Drawing and OfficeIMO.Pdf. |
| [OfficeIMO.Drawing.ImageIO](../Sources/OfficeIMO.Drawing.ImageIO/README.md) | Optional Apple system ImageIO raster codec for OfficeIMO.Drawing. |
| [OfficeIMO.Email](../Sources/OfficeIMO.Email/README.md) | Managed email and Outlook data engine for EML, MSG/OFT, TNEF, ICS, vCard, Mbox, PST/OST, OLM, Zimbra TGZ, EMLX, DBX, NSF, Maildir, and Offline Address Book artifacts. |
| [OfficeIMO.Email.Html](../Sources/OfficeIMO.Email.Html/README.md) | Dependency-isolated safe HTML, RTF, text, and inline-resource projection for OfficeIMO email artifacts. |
| [OfficeIMO.Email.Pdf](../Sources/OfficeIMO.Email.Pdf/README.md) | HTML-backed image and PDF rendering for OfficeIMO email documents. |
| [OfficeIMO.Epub](../Sources/OfficeIMO.Epub/README.md) | Bounded EPUB 2/3 reading, authoring, editing and package preservation for OfficeIMO. |
| [OfficeIMO.Epub.Image](../Sources/OfficeIMO.Epub.Image/README.md) | Thin EPUB-to-image adapter over OfficeIMO.Html and OfficeIMO.Drawing. |
| [OfficeIMO.Excel](../Sources/OfficeIMO.Excel/README.md) | Open-source, cross-platform .NET library for creating, reading, editing, and converting Microsoft Excel XLS, XLSX, XLSB, XLSM, and XLTX workbooks without Microsoft Office; legacy XLT templates are supported for classification and import. |
| [OfficeIMO.Excel.ChartForgeX](../Sources/OfficeIMO.Excel.ChartForgeX/README.md) | Places ChartForgeX charts, diagrams and other visual artifacts in Excel worksheets built with OfficeIMO.Excel. |
| [OfficeIMO.Excel.CodeGlyphX](../Sources/OfficeIMO.Excel.CodeGlyphX/README.md) | QR codes and barcodes for OfficeIMO.Excel worksheets, rendered by CodeGlyphX as SVG pictures with a PNG fallback. |
| [OfficeIMO.Excel.Csv](../Sources/OfficeIMO.Excel.Csv/README.md) | Bidirectional CSV and Excel conversion adapter using the native OfficeIMO.Csv and OfficeIMO.Excel engines. |
| [OfficeIMO.Excel.GoogleSheets](../Sources/OfficeIMO.Excel.GoogleSheets/README.md) | Create, safely replace, import, diff, and translate Google Sheets documents with OfficeIMO.Excel. |
| [OfficeIMO.Excel.Html](../Sources/OfficeIMO.Excel.Html/README.md) | HTML converter for OfficeIMO.Excel - Export Excel workbooks and worksheets to semantic or visual review HTML. |
| [OfficeIMO.Excel.IWork](../Sources/OfficeIMO.Excel.IWork/README.md) | Opt-in Apple Numbers to OfficeIMO Excel conversion adapter with bounded source and loss reports. |
| [OfficeIMO.Excel.OpenDocument](../Sources/OfficeIMO.Excel.OpenDocument/README.md) | Explicit ODS and Excel conversion adapter with feature-mapping reports. |
| [OfficeIMO.Excel.Pdf](../Sources/OfficeIMO.Excel.Pdf/README.md) | PDF converter for OfficeIMO.Excel - Export Excel workbooks to PDF using the first-party OfficeIMO.Pdf engine. |
| [OfficeIMO.Fb2](../Sources/OfficeIMO.Fb2/README.md) | Read FictionBook 2 XML and FB2.ZIP with bounded EPUB conversion. |
| [OfficeIMO.GoogleWorkspace](../Sources/OfficeIMO.GoogleWorkspace/README.md) | Google Workspace sessions, the typed Google Drive client, and change tracking and plan/apply synchronization for OfficeIMO. |
| [OfficeIMO.GoogleWorkspace.Auth.GoogleApis](../Sources/OfficeIMO.GoogleWorkspace.Auth.GoogleApis/README.md) | Optional Google.Apis.Auth adapters, PKCE desktop authorization, and pluggable token persistence for OfficeIMO Google Workspace libraries. |
| [OfficeIMO.Html](../Sources/OfficeIMO.Html/README.md) | HTML parsing, resource policy, CSS layout, diagnostics, and provider-neutral render scenes for OfficeIMO converters. |
| [OfficeIMO.Html.AngleSharp](../Sources/OfficeIMO.Html.AngleSharp/README.md) | AngleSharp-backed HTML parsing and syntax services for the owned OfficeIMO HTML document model. |
| [OfficeIMO.Html.Core](../Sources/OfficeIMO.Html.Core/README.md) | Owned HTML document, editing, parser provider and lossless CSS syntax contracts for OfficeIMO. |
| [OfficeIMO.Html.Pdf](../Sources/OfficeIMO.Html.Pdf/README.md) | HTML-to-PDF conversion, PDF-backed HTML image export, and PDF-to-HTML semantic and positioned-review conversion for OfficeIMO. |
| [OfficeIMO.Html.Pdf.Browser](../Sources/OfficeIMO.Html.Pdf.Browser/README.md) | Optional HtmlTinkerX browser-PDF bridge for OfficeIMO. |
| [OfficeIMO.Html.Rtf](../Sources/OfficeIMO.Html.Rtf/README.md) | Bidirectional HTML and RTF conversion for OfficeIMO. |
| [OfficeIMO.Invoicing](../Sources/OfficeIMO.Invoicing/README.md) | Typed electronic invoices, CII/UBL authoring, parsing, conversion, model validation, and pinned schema and Schematron validation for .NET. |
| [OfficeIMO.Invoicing.KSeF](../Sources/OfficeIMO.Invoicing.KSeF/README.md) | KSeF v2 token authentication, encrypted online invoice submission, status and UPO retrieval. |
| [OfficeIMO.Invoicing.Pdf](../Sources/OfficeIMO.Invoicing.Pdf/README.md) | Optional PDF presentation and hybrid CII invoice generation for OfficeIMO.Invoicing. |
| [OfficeIMO.IWork](../Sources/OfficeIMO.IWork/README.md) | Bounded Apple iWork package inspection, source projections, template-free native Pages, Numbers and Keynote creation, and preservation-aware native saving. |
| [OfficeIMO.JavaScript.Assets](../Sources/OfficeIMO.JavaScript.Assets/README.md) | Embedded classic scripts and standalone modules built from the OfficeIMO TypeScript document libraries. |
| [OfficeIMO.Json](../Sources/OfficeIMO.Json/README.md) | JSON for .NET with source positions and exact numbers: JSON Schema validation with clear findings, JSON Patch, JSON Merge Patch, JSON Pointer and JSONPath queries, with limits for untrusted input. |
| [OfficeIMO.Jupyter](../Sources/OfficeIMO.Jupyter/README.md) | Managed Jupyter Notebook document model, reader, and writer. |
| [OfficeIMO.Jupyter.Excel](../Sources/OfficeIMO.Jupyter.Excel/README.md) | CSV and Excel export of structured Jupyter notebook output. |
| [OfficeIMO.Jupyter.Html](../Sources/OfficeIMO.Jupyter.Html/README.md) | Offline HTML export for Jupyter notebooks. |
| [OfficeIMO.Jupyter.Import](../Sources/OfficeIMO.Jupyter.Import/README.md) | Bounded offline import of notebook scripts, publishing formats, Deepnote and Zeppelin into OfficeIMO.Jupyter. |
| [OfficeIMO.Jupyter.Markdown](../Sources/OfficeIMO.Jupyter.Markdown/README.md) | Projects Jupyter notebooks into typed OfficeIMO Markdown documents. |
| [OfficeIMO.Jupyter.Pdf](../Sources/OfficeIMO.Jupyter.Pdf/README.md) | Offline PDF export for Jupyter notebooks. |
| [OfficeIMO.Jupyter.PowerShell](../Sources/OfficeIMO.Jupyter.PowerShell/README.md) | Run PowerShell cells in an explicitly started Jupyter notebook session. |
| [OfficeIMO.Jupyter.Word](../Sources/OfficeIMO.Jupyter.Word/README.md) | Editable Word reports from saved Jupyter notebooks. |
| [OfficeIMO.Latex](../Sources/OfficeIMO.Latex/README.md) | Source-preserving LaTeX interoperability profile for .NET. |
| [OfficeIMO.Latex.Markdown](../Sources/OfficeIMO.Latex.Markdown/README.md) | Loss-aware LaTeX and Markdown conversion bridge for OfficeIMO. |
| [OfficeIMO.Latex.Pdf](../Sources/OfficeIMO.Latex.Pdf/README.md) | Loss-aware LaTeX to PDF adapter over the first-party OfficeIMO Markdown and PDF engines. |
| [OfficeIMO.Markdown](../Sources/OfficeIMO.Markdown/README.md) | Markdown builder, typed reader/AST, and HTML renderer for .NET with GitHub-like output and an optional portable reader profile. |
| [OfficeIMO.Markdown.Html](../Sources/OfficeIMO.Markdown.Html/README.md) | HTML converter for OfficeIMO.Markdown - Convert HTML fragments or documents into OfficeIMO.Markdown documents and Markdown text. |
| [OfficeIMO.Markdown.Pdf](../Sources/OfficeIMO.Markdown.Pdf/README.md) | PDF converter for OfficeIMO.Markdown - Export Markdown documents to PDF using the first-party OfficeIMO.Pdf engine. |
| [OfficeIMO.MarkdownRenderer](../Sources/OfficeIMO.MarkdownRenderer/README.md) | WebView-friendly Markdown rendering helpers (shell + incremental updates) built on OfficeIMO.Markdown. |
| [OfficeIMO.MarkdownRenderer.IntelligenceX](../Sources/OfficeIMO.MarkdownRenderer.IntelligenceX/README.md) | IntelligenceX renderer plugin pack for OfficeIMO.MarkdownRenderer with transcript-oriented preset helpers and IX visual aliases. |
| [OfficeIMO.MarkdownRenderer.Wpf](../Sources/OfficeIMO.MarkdownRenderer.Wpf/README.md) | Reusable WPF/WebView2 host control for OfficeIMO.MarkdownRenderer. |
| [OfficeIMO.Markup](../Sources/OfficeIMO.Markup/README.md) | Unified Markdown-inspired OfficeIMO authoring layer with a semantic AST and C#/PowerShell emitters. |
| [OfficeIMO.Markup.PowerPoint](../Sources/OfficeIMO.Markup.PowerPoint/README.md) | PowerPoint renderer for OfficeIMO Markup semantic AST. |
| [OfficeIMO.Mhtml](../Sources/OfficeIMO.Mhtml/README.md) | MHTML archive loading, saving, HTML projection, and embedded MIME resources for OfficeIMO. |
| [OfficeIMO.Mhtml.Pdf](../Sources/OfficeIMO.Mhtml.Pdf/README.md) | Direct MHTML-to-PDF conversion for OfficeIMO. |
| [OfficeIMO.Mobi](../Sources/OfficeIMO.Mobi/README.md) | Read unencrypted PalmDOC, Mobipocket and Kindle Format 8 ebooks and write standalone AZW3 from EPUB. |
| [OfficeIMO.Ocr](../Sources/OfficeIMO.Ocr/README.md) | OCR contracts shared by OfficeIMO document formats and providers. |
| [OfficeIMO.Ocr.Process](../Sources/OfficeIMO.Ocr.Process/README.md) | Optional process-protocol provider for the engine-neutral OfficeIMO OCR contract. |
| [OfficeIMO.Ocr.Tesseract](../Sources/OfficeIMO.Ocr.Tesseract/README.md) | Optional Tesseract CLI provider for the engine-neutral OfficeIMO OCR contract. |
| [OfficeIMO.OneNote](../Sources/OfficeIMO.OneNote/README.md) | Managed, cross-platform Microsoft OneNote file-format engine for .one, .onetoc2, and .onepkg artifacts. |
| [OfficeIMO.OneNote.Html](../Sources/OfficeIMO.OneNote.Html/README.md) | First-party offline OneNote to HTML conversion for OfficeIMO. |
| [OfficeIMO.OneNote.Markdown](../Sources/OfficeIMO.OneNote.Markdown/README.md) | Semantic offline OneNote to Markdown conversion for OfficeIMO. |
| [OfficeIMO.OneNote.Pdf](../Sources/OfficeIMO.OneNote.Pdf/README.md) | First-party offline OneNote to PDF conversion for OfficeIMO. |
| [OfficeIMO.OpenDocument](../Sources/OfficeIMO.OpenDocument/README.md) | Native OpenDocument ODT, ODS, ODP, and ODG reader, writer, and preservation-aware document model for .NET. |
| [OfficeIMO.OpenDocument.Odg.Pdf](../Sources/OfficeIMO.OpenDocument.Odg.Pdf/README.md) | First-party loss-aware OpenDocument drawing to PDF conversion for OfficeIMO. |
| [OfficeIMO.OpenDocument.Odp.Pdf](../Sources/OfficeIMO.OpenDocument.Odp.Pdf/README.md) | Bidirectional, loss-aware ODP and PDF conversion through the PowerPoint semantic engine. |
| [OfficeIMO.OpenDocument.Ods.Pdf](../Sources/OfficeIMO.OpenDocument.Ods.Pdf/README.md) | Bidirectional, loss-aware ODS and PDF conversion through the Excel semantic engine. |
| [OfficeIMO.OpenDocument.Odt.Pdf](../Sources/OfficeIMO.OpenDocument.Odt.Pdf/README.md) | Bidirectional, loss-aware ODT and PDF conversion and ODT page images through the Word semantic engine. |
| [OfficeIMO.Opml](../Sources/OfficeIMO.Opml/README.md) | Lossless OPML 1.0 and 2.0 parser, editor, writer, validator, and conversion model for .NET. |
| [OfficeIMO.Pdf](../Sources/OfficeIMO.Pdf/README.md) | First-party PDF builder, reader, editor, renderer, and signature workflow for .NET. |
| [OfficeIMO.Pdf.ChartForgeX](../Sources/OfficeIMO.Pdf.ChartForgeX/README.md) | Places ChartForgeX charts, diagrams and other visual artifacts in PDF documents built with OfficeIMO.Pdf. |
| [OfficeIMO.Pdf.CodeGlyphX](../Sources/OfficeIMO.Pdf.CodeGlyphX/README.md) | QR codes and barcodes for OfficeIMO.Pdf, rendered by CodeGlyphX as vector drawings. |
| [OfficeIMO.Pdf.Excel](../Sources/OfficeIMO.Pdf.Excel/README.md) | Reconstruct Excel workbooks from PDF using the first-party OfficeIMO engines. |
| [OfficeIMO.Pdf.Ocr](../Sources/OfficeIMO.Pdf.Ocr/README.md) | Optional OCR rendering, native-text merge, and searchable output for OfficeIMO.Pdf. |
| [OfficeIMO.Pdf.PowerPoint](../Sources/OfficeIMO.Pdf.PowerPoint/README.md) | Reconstruct PowerPoint presentations from PDF using the first-party OfficeIMO engines. |
| [OfficeIMO.Pdf.Testing](../Sources/OfficeIMO.Pdf.Testing/README.md) | Framework-neutral PDF snapshot testing for OfficeIMO.Pdf: rendered pages, logical text and structure compared against approved baselines with a visual review gallery. |
| [OfficeIMO.Pdf.Word](../Sources/OfficeIMO.Pdf.Word/README.md) | Reconstruct Word documents from PDF using the first-party OfficeIMO engines. |
| [OfficeIMO.PowerPoint](../Sources/OfficeIMO.PowerPoint/README.md) | Open-source, cross-platform .NET library for creating, reading, editing, and converting Microsoft PowerPoint PPT, PPTX, PPTM, POT, PPS, and related presentations without Microsoft Office. |
| [OfficeIMO.PowerPoint.ChartForgeX](../Sources/OfficeIMO.PowerPoint.ChartForgeX/README.md) | Places ChartForgeX charts, diagrams and other visual artifacts in PowerPoint slides built with OfficeIMO.PowerPoint. |
| [OfficeIMO.PowerPoint.CodeGlyphX](../Sources/OfficeIMO.PowerPoint.CodeGlyphX/README.md) | QR codes and barcodes for OfficeIMO.PowerPoint slides, rendered by CodeGlyphX as SVG pictures with a PNG fallback. |
| [OfficeIMO.PowerPoint.GoogleSlides](../Sources/OfficeIMO.PowerPoint.GoogleSlides/README.md) | Bidirectional OfficeIMO PowerPoint and Google Slides translation with safe replacement, template, and Drive fallback workflows. |
| [OfficeIMO.PowerPoint.Html](../Sources/OfficeIMO.PowerPoint.Html/README.md) | HTML converter for OfficeIMO.PowerPoint - Export presentations to semantic or positioned review HTML. |
| [OfficeIMO.PowerPoint.IWork](../Sources/OfficeIMO.PowerPoint.IWork/README.md) | Opt-in Apple Keynote to OfficeIMO PowerPoint conversion adapter with bounded source and loss reports. |
| [OfficeIMO.PowerPoint.OpenDocument](../Sources/OfficeIMO.PowerPoint.OpenDocument/README.md) | Explicit ODP and PowerPoint conversion adapter with feature-mapping reports. |
| [OfficeIMO.PowerPoint.Pdf](../Sources/OfficeIMO.PowerPoint.Pdf/README.md) | PDF converter for OfficeIMO.PowerPoint - Export PowerPoint presentations to PDF using the first-party OfficeIMO.Pdf engine. |
| [OfficeIMO.Printing](../Sources/OfficeIMO.Printing/README.md) | Print PDF, XPS and image files to Windows printers, CUPS queues and IPP network printers from .NET. |
| [OfficeIMO.Project](../Sources/OfficeIMO.Project/README.md) | Managed Microsoft Project XML and modern MPP/MPT authoring and editing, explicit task scheduling, and assessed source-preserving save with typed and fluent APIs. |
| [OfficeIMO.Project.Pdf](../Sources/OfficeIMO.Project.Pdf/README.md) | Gantt, usage, network and timeline report export to PDF for Microsoft Project documents. |
| [OfficeIMO.Provenance.C2pa](../Sources/OfficeIMO.Provenance.C2pa/README.md) | Optional c2patool process adapter for C2PA Content Credential signing and verification with OfficeIMO. |
| [OfficeIMO.Publisher](../Sources/OfficeIMO.Publisher/README.md) | Managed Microsoft Publisher reading, in-memory authoring, bounded native source saving and SVG rendering with fidelity reports. |
| [OfficeIMO.Publisher.Pdf](../Sources/OfficeIMO.Publisher.Pdf/README.md) | Managed Microsoft Publisher to PDF conversion through the shared OfficeIMO drawing and PDF engines. |
| [OfficeIMO.Reader.Access](../Sources/OfficeIMO.Reader.Access/README.md) | Access table and catalog adapter for OfficeIMO.Reader modular ingestion. |
| [OfficeIMO.Reader.All](../Sources/OfficeIMO.Reader.All/README.md) | Composition-only preset for registering OfficeIMO.Reader's local format adapters. |
| [OfficeIMO.Reader.Archives](../Sources/OfficeIMO.Reader.Archives/README.md) | Archive adapter for OfficeIMO.Reader modular ingestion: ZIP, 7z, RAR5, CAB, ar, cpio, plain or compressed TAR, single compressed files and optional MSI packages, with nested archives. |
| [OfficeIMO.Reader.AsciiDoc](../Sources/OfficeIMO.Reader.AsciiDoc/README.md) | Modular OfficeIMO.Reader adapter for dependency-free AsciiDoc ingestion. |
| [OfficeIMO.Reader.Chm](../Sources/OfficeIMO.Reader.Chm/README.md) | CHM help-book adapter for OfficeIMO.Reader modular ingestion. |
| [OfficeIMO.Reader.Core](../Sources/OfficeIMO.Reader.Core/README.md) | Dependency-light contracts, routing, processing, and normalized document models for modular OfficeIMO readers. |
| [OfficeIMO.Reader.Csv](../Sources/OfficeIMO.Reader.Csv/README.md) | CSV/TSV adapter for OfficeIMO.Reader.Core. |
| [OfficeIMO.Reader.Dbf](../Sources/OfficeIMO.Reader.Dbf/README.md) | DBF/xBase table ingestion backed by the canonical DbaClientX codec. |
| [OfficeIMO.Reader.DjVu](../Sources/OfficeIMO.Reader.DjVu/README.md) | DjVu adapter for OfficeIMO.Reader using the managed OfficeIMO.DjVu engine. |
| [OfficeIMO.Reader.DocBook](../Sources/OfficeIMO.Reader.DocBook/README.md) | Modular OfficeIMO.Reader adapter for bounded DocBook ingestion. |
| [OfficeIMO.Reader.Email](../Sources/OfficeIMO.Reader.Email/README.md) | Unified email, MHTML, Outlook store, and Offline Address Book adapter for OfficeIMO.Reader.Core. |
| [OfficeIMO.Reader.Epub](../Sources/OfficeIMO.Reader.Epub/README.md) | EPUB adapter for OfficeIMO.Reader modular ingestion. |
| [OfficeIMO.Reader.Excel](../Sources/OfficeIMO.Reader.Excel/README.md) | Excel workbook adapter for OfficeIMO.Reader.Core. |
| [OfficeIMO.Reader.Html](../Sources/OfficeIMO.Reader.Html/README.md) | HTML adapter for OfficeIMO.Reader using OfficeIMO.Html. |
| [OfficeIMO.Reader.Image](../Sources/OfficeIMO.Reader.Image/README.md) | First-party image metadata and OCR-readiness adapter for OfficeIMO.Reader. |
| [OfficeIMO.Reader.IWork](../Sources/OfficeIMO.Reader.IWork/README.md) | Apple iWork adapter for OfficeIMO.Reader modular ingestion. |
| [OfficeIMO.Reader.Json](../Sources/OfficeIMO.Reader.Json/README.md) | JSON adapter extensions for OfficeIMO.Reader. |
| [OfficeIMO.Reader.Jupyter](../Sources/OfficeIMO.Reader.Jupyter/README.md) | Bounded Jupyter Notebook adapter for OfficeIMO.Reader. |
| [OfficeIMO.Reader.Latex](../Sources/OfficeIMO.Reader.Latex/README.md) | Modular OfficeIMO.Reader adapter for bounded-profile LaTeX ingestion. |
| [OfficeIMO.Reader.Markdown](../Sources/OfficeIMO.Reader.Markdown/README.md) | Markdown document adapter for OfficeIMO.Reader.Core. |
| [OfficeIMO.Reader.Ocr](../Sources/OfficeIMO.Reader.Ocr/README.md) | Optional OCR execution and enrichment for normalized OfficeIMO.Reader documents. |
| [OfficeIMO.Reader.OneNote](../Sources/OfficeIMO.Reader.OneNote/README.md) | Offline OneNote adapter for OfficeIMO.Reader using OfficeIMO.OneNote. |
| [OfficeIMO.Reader.OpenDocument](../Sources/OfficeIMO.Reader.OpenDocument/README.md) | Native ODT, ODS, and ODP adapter for OfficeIMO.Reader modular ingestion. |
| [OfficeIMO.Reader.Opml](../Sources/OfficeIMO.Reader.Opml/README.md) | Modular OfficeIMO.Reader adapter for bounded OPML ingestion. |
| [OfficeIMO.Reader.Pdf](../Sources/OfficeIMO.Reader.Pdf/README.md) | PDF reader and normalized PDF projection bridge for OfficeIMO.Reader. |
| [OfficeIMO.Reader.PowerPoint](../Sources/OfficeIMO.Reader.PowerPoint/README.md) | PowerPoint presentation adapter for OfficeIMO.Reader.Core. |
| [OfficeIMO.Reader.Project](../Sources/OfficeIMO.Reader.Project/README.md) | Read task, resource and assignment tables from Microsoft Project files with OfficeIMO.Reader. |
| [OfficeIMO.Reader.Publisher](../Sources/OfficeIMO.Reader.Publisher/README.md) | Native Microsoft Publisher adapter for OfficeIMO.Reader modular ingestion. |
| [OfficeIMO.Reader.Rtf](../Sources/OfficeIMO.Reader.Rtf/README.md) | Bounded RTF chunk, table, visual, warning, and provenance adapter for OfficeIMO.Reader. |
| [OfficeIMO.Reader.Subtitles](../Sources/OfficeIMO.Reader.Subtitles/README.md) | Dependency-free SRT and WebVTT adapter for OfficeIMO.Reader. |
| [OfficeIMO.Reader.Toml](../Sources/OfficeIMO.Reader.Toml/README.md) | TOML adapter extensions for OfficeIMO.Reader: pyproject.toml, Cargo.toml, lock files and other TOML configuration as path, type and value chunks. |
| [OfficeIMO.Reader.Visio](../Sources/OfficeIMO.Reader.Visio/README.md) | Visio adapter for OfficeIMO.Reader using OfficeIMO.Visio inspection snapshots. |
| [OfficeIMO.Reader.Web](../Sources/OfficeIMO.Reader.Web/README.md) | Bounded caller-injected HTTP transport for OfficeIMO.Reader. |
| [OfficeIMO.Reader.Word](../Sources/OfficeIMO.Reader.Word/README.md) | Word document adapter for OfficeIMO.Reader.Core. |
| [OfficeIMO.Reader.Xml](../Sources/OfficeIMO.Reader.Xml/README.md) | XML adapter extensions for OfficeIMO.Reader. |
| [OfficeIMO.Reader.Xps](../Sources/OfficeIMO.Reader.Xps/README.md) | XPS/OpenXPS adapter for OfficeIMO.Reader using the native OfficeIMO.Xps engine. |
| [OfficeIMO.Reader.Yaml](../Sources/OfficeIMO.Reader.Yaml/README.md) | YAML adapter extensions for OfficeIMO.Reader. |
| [OfficeIMO.Reporting](../Sources/OfficeIMO.Reporting/README.md) | Shared data binding, execution and pagination for OfficeIMO reports. |
| [OfficeIMO.Reporting.Crystal](../Sources/OfficeIMO.Reporting.Crystal/README.md) | Native Crystal report input for OfficeIMO reporting. |
| [OfficeIMO.Reporting.Csv](../Sources/OfficeIMO.Reporting.Csv/README.md) | CSV export for prepared OfficeIMO report datasets. |
| [OfficeIMO.Reporting.Excel](../Sources/OfficeIMO.Reporting.Excel/README.md) | Tabular and paginated workbook export for prepared OfficeIMO reports. |
| [OfficeIMO.Reporting.Html](../Sources/OfficeIMO.Reporting.Html/README.md) | Fixed-page and responsive HTML export for prepared OfficeIMO reports. |
| [OfficeIMO.Reporting.Pdf](../Sources/OfficeIMO.Reporting.Pdf/README.md) | PDF and page image export for paginated OfficeIMO reports. |
| [OfficeIMO.Reporting.Rdl](../Sources/OfficeIMO.Reporting.Rdl/README.md) | First-party import and export of RDL and RDLC report definitions. |
| [OfficeIMO.Reporting.Rtf](../Sources/OfficeIMO.Reporting.Rtf/README.md) | Editable RTF export for prepared OfficeIMO reports. |
| [OfficeIMO.Reporting.Word](../Sources/OfficeIMO.Reporting.Word/README.md) | Editable document export for prepared OfficeIMO reports. |
| [OfficeIMO.Rtf](../Sources/OfficeIMO.Rtf/README.md) | Managed Rich Text Format (RTF) reader, writer, lossless syntax tree, bounded parser, and editable document model for .NET. |
| [OfficeIMO.Rtf.Markdown](../Sources/OfficeIMO.Rtf.Markdown/README.md) | Semantic Rich Text Format and Markdown conversion bridge for OfficeIMO. |
| [OfficeIMO.Rtf.Pdf](../Sources/OfficeIMO.Rtf.Pdf/README.md) | Bidirectional semantic RTF/PDF converter with shared fidelity diagnostics and managed image handling. |
| [OfficeIMO.Security](../Sources/OfficeIMO.Security/README.md) | Optional CMS, S/MIME, RFC 3161, X.509, and XML Digital Signature support for OfficeIMO packages. |
| [OfficeIMO.Toml](../Sources/OfficeIMO.Toml/README.md) | A dependency-free TOML 1.1 engine for OfficeIMO: a low-allocation pull reader, a lossless document model that saves unchanged input byte for byte and edits with minimal diffs, a writer, and an object serializer with a NativeAOT source generator. |
| [OfficeIMO.Toml.Configuration](../Sources/OfficeIMO.Toml.Configuration/README.md) | TOML configuration provider for Microsoft.Extensions.Configuration, built on the OfficeIMO.Toml engine: AddTomlFile and AddTomlStream with TOML 1.1 tables, arrays of tables, ISO 8601 date-times and positioned errors. |
| [OfficeIMO.Tool](../Sources/OfficeIMO.Tool/README.md) | Unified command-line interface for OfficeIMO document conversion, extraction, markup, provenance, output, intake, and capability discovery. |
| [OfficeIMO.Visio](../Sources/OfficeIMO.Visio/README.md) | An Open Source cross-platform .NET library providing an easy way to create Microsoft Visio documents. |
| [OfficeIMO.Visio.ChartForgeX](../Sources/OfficeIMO.Visio.ChartForgeX/README.md) | Converts ChartForgeX diagrams, topologies and other visual artifacts to editable Visio pages built with OfficeIMO.Visio. |
| [OfficeIMO.Visio.Pdf](../Sources/OfficeIMO.Visio.Pdf/README.md) | First-party loss-aware Visio to PDF conversion for OfficeIMO. |
| [OfficeIMO.Word](../Sources/OfficeIMO.Word/README.md) | Open-source, cross-platform .NET library for creating, reading, editing, and converting Microsoft Word DOC, DOCX, DOCM, DOT, DOTX, and DOTM documents without Microsoft Office. |
| [OfficeIMO.Word.ChartForgeX](../Sources/OfficeIMO.Word.ChartForgeX/README.md) | Places ChartForgeX charts, diagrams and other visual artifacts in Word documents built with OfficeIMO.Word. |
| [OfficeIMO.Word.CodeGlyphX](../Sources/OfficeIMO.Word.CodeGlyphX/README.md) | QR codes and barcodes for OfficeIMO.Word, rendered by CodeGlyphX as SVG pictures with a PNG fallback. |
| [OfficeIMO.Word.GoogleDocs](../Sources/OfficeIMO.Word.GoogleDocs/README.md) | Create, safely replace, import, diff, and translate Google Docs documents with OfficeIMO.Word. |
| [OfficeIMO.Word.Html](../Sources/OfficeIMO.Word.Html/README.md) | HTML converter for OfficeIMO.Word - Convert Word documents to/from HTML using AngleSharp |
| [OfficeIMO.Word.IWork](../Sources/OfficeIMO.Word.IWork/README.md) | Opt-in Apple Pages to OfficeIMO Word conversion adapter with bounded source and loss reports. |
| [OfficeIMO.Word.Markdown](../Sources/OfficeIMO.Word.Markdown/README.md) | Markdown converter for OfficeIMO.Word - Convert Word documents to/from Markdown using OfficeIMO.Markdown |
| [OfficeIMO.Word.OpenDocument](../Sources/OfficeIMO.Word.OpenDocument/README.md) | Explicit ODT and Word conversion adapter with feature-mapping reports. |
| [OfficeIMO.Word.Pdf](../Sources/OfficeIMO.Word.Pdf/README.md) | PDF converter for OfficeIMO.Word - Export Word documents to PDF using the first-party OfficeIMO.Pdf engine. |
| [OfficeIMO.Word.Rtf](../Sources/OfficeIMO.Word.Rtf/README.md) | Result-bearing RTF converter and document workflow bridge for OfficeIMO.Word. |
| [OfficeIMO.Workflows](../Sources/OfficeIMO.Workflows/README.md) | Typed local document workflows that compose first-party OfficeIMO conversion, PDF, and provenance capabilities. |
| [OfficeIMO.Workflows.IWork](../Sources/OfficeIMO.Workflows.IWork/README.md) | Opt-in Pages, Numbers, and Keynote conversion routes for OfficeIMO Workflows. |
| [OfficeIMO.Xps](../Sources/OfficeIMO.Xps/README.md) | Portable XPS and OpenXPS package reading, writing, and fixed-page conversion. |
| [OfficeIMO.Xps.Pdf](../Sources/OfficeIMO.Xps.Pdf/README.md) | XPS and OpenXPS PDF conversion through OfficeIMO fixed-page and PDF engines. |
| [OfficeIMO.Yaml](../Sources/OfficeIMO.Yaml/README.md) | A dependency-free YAML 1.2 engine for OfficeIMO: a lossless document model that saves unchanged input byte for byte, a low-allocation pull reader with schema-aware scalar resolution, and an object serializer with a NativeAOT source generator. |
| [OfficeIMO.Yaml.Configuration](../Sources/OfficeIMO.Yaml.Configuration/README.md) | YAML configuration provider for Microsoft.Extensions.Configuration, built on the OfficeIMO.Yaml engine: AddYamlFile and AddYamlStream with merge keys, aliases and positioned errors. |
<!-- officeimo-packages:end -->
