# OfficeIMO documentation

Use this index to find package guides, cross-package contracts, generated evidence, and open product work. Package READMEs are the best starting point for installation and public API examples; support matrices provide detailed coverage and known limits.

## Start here

- [Build and release](building-and-releasing.md) — combined OfficeIMO/PSWriteOffice validation, publication, and website generation.
- [PSWriteOffice](../PowerShell/PSWriteOffice/README.MD) — PowerShell installation, commands, and examples.

- [Repository overview](../README.md) — what OfficeIMO offers, ways to use it, the format map and the main packages.
- [Platform differences](officeimo.platform-differences.md) — what can differ between .NET Framework and modern .NET for the same document.
- [Package catalog](officeimo.package-catalog.md) — every package, what it covers, its dependencies and the conversion graph.
- Format guides — the API beyond each package README: [Word](officeimo.word-guide.md), [Excel](officeimo.excel-guide.md), [PowerPoint](officeimo.powerpoint-guide.md), [PDF](officeimo.pdf-guide.md), [HTML](officeimo.html-guide.md), [Markdown](officeimo.markdown-guide.md), [Core](officeimo.core-guide.md), [printing](officeimo.printing-guide.md) and the [Reader](officeimo.reader.md).
- [API design](officeimo.api-design.md) — naming, lifecycle, conversion and PowerShell rules shared by every package.
- [README guide](officeimo.readme-guide.md) — how the root README and package READMEs are structured and what belongs elsewhere.
- [Migration guide](../MIGRATION.md) — version-to-version package, API, and behavior changes.
- [Examples](../Sources/OfficeIMO.Examples/README.md) — runnable examples across the package family.
- [Agent plugin](../.agents/plugins/officeimo-document-tools/README.md) — local MCP and portable skills, Codex and Claude installation, authorized file access, and supported operations.
- [Agent distribution](officeimo.agent-distribution.md) — release qualification, MCP Registry publication, and OpenAI, Claude and Cursor directory submissions.
- [Roadmap](ROADMAP.md) — the single backlog for open cross-package and product work.
- [Apple iWork delivery plan](ROADMAP.md#apple-iwork) — package consumers, document fidelity, shared workflows, runtime acceptance and native creation/lifecycle milestones.
- [Microsoft Project milestones](ROADMAP.md#microsoft-project-document-library) — planned XML/MPP/MPX lifecycle, scheduling, conversions, and acceptance evidence.
- [Microsoft Access milestones](ROADMAP.md#microsoft-access-document-library) — native MDB/ACCDB lifecycle, application objects, VBA, integrations, and independent acceptance evidence.
- [Access native API](../Sources/OfficeIMO.Access/README.md) and [support contract](../Sources/OfficeIMO.Access/SUPPORT.md) — MDB/ACCDB catalogs and typed rows, application/VBA inspection, preservation, creation, native edits, conversion and [Reader extraction](../Sources/OfficeIMO.Reader.Access/README.md).
- [Publisher API](../Sources/OfficeIMO.Publisher/README.md), [support contract](../Sources/OfficeIMO.Publisher/SUPPORT.md), [PDF conversion](../Sources/OfficeIMO.Publisher.Pdf/README.md), and [Reader adapter](../Sources/OfficeIMO.Reader.Publisher/README.md) — positioned pages, complete stories, in-memory authoring, bounded native source saving and explicit fidelity reports.
- [Paginated reporting](../Sources/OfficeIMO.Reporting/README.md), [Crystal input](../Sources/OfficeIMO.Reporting.Crystal/README.md), [RDL and RDLC](../Sources/OfficeIMO.Reporting.Rdl/README.md) and [support matrix](../Sources/OfficeIMO.Reporting/SUPPORT.md) — rows and parameters, outputs, limits and producer comparisons.
- [Project document API](../Sources/OfficeIMO.Project/README.md) and [operation matrix](../Sources/OfficeIMO.Project/SUPPORT.md), with [PDF reports](../Sources/OfficeIMO.Project.Pdf/README.md) — typed/fluent XML, native MPP/MPT, MPX, advanced calculation, portable reports, mapped data exchange, and producer-specific limits.
- [GitHub Releases](https://github.com/EvotecIT/OfficeIMO/releases) — release notes, version history, and downloadable artifacts.
- [Website guide](officeimo.website.md) — local build and publication workflow.
- [Format-map videos and social exports](officeimo.format-map-media.md) — recorder commands, output formats, platform presets and updating scenes as the catalog grows.
- [Website search and answer-engine operations](officeimo.website-seo-geo-operations.md) — publication and discovery checks.
- [CI and test strategy](officeimo.ci-test-strategy.md) — test ownership and validation lanes.
- [Native OCR quality corpus](../Sources/OfficeIMO.TestAssets/OcrQuality/README.md) — independently labelled forms and scans, bounded retries, confidence false passes, source hashes, and platform scorecards.
- [Real-world and PDF quality corpus evidence](officeimo.real-world-corpus-evidence.md) — bounded external discovery, strict provenance-bound PDF scorecards, multilingual native/OCR reconstruction measurements, deterministic sampling, isolation, and interpretation limits.
- [Excel benchmark notes](officeimo.excel.benchmark-notes.md) — reproducible comparison-suite execution and provenance.
- [Excel and CSV tabular performance](performance/excel-tabular-data.md) — matched materialized reads, object parsing, native writes, and allocation profiles.
- [Excel formula calculation performance](performance/excel-formula-calculation.md) — validated lookup reports, calculation-pass shared-string reuse, and before/after measurements.
- [OfficeIMO 4.0 against 3.6.2](performance/release-comparison-3.6.2.md) — the read and write paths of every engine, the conversions, the Reader and PSWriteOffice workflows against the 3.6.2 packages.
- [PDF browser-print reading performance](performance/pdf-reading.md) — complete-output checks, column preservation and before/after read measurements.
- [Image engine benchmarks](../Sources/OfficeIMO.Drawing.Benchmarks/README.md) — validated identification, decode, encode, resize, and placement-optimization workloads, with isolated opt-in library comparisons.

## Current product contracts

The package README is the primary usage guide for its public API. These repository-level documents add cross-package contracts or evidence that would be awkward to repeat in every package.

- [Provenance support matrix](officeimo.provenance-support-matrix.md) — exact carrier, package-owner, removal, verification, and resource-limit contracts.
- [Content safety support matrix](officeimo.content-safety-support-matrix.md) — concealed-content, Unicode, cleanup, and format-specific ingestion-security boundaries.
- [Hidden data and personal information](officeimo.hidden-data-support-matrix.md) — Document Inspector-style metadata, comment, identity and hidden-content removal for Word, Excel and PowerPoint.
- [Text formatting support matrix](officeimo.text-formatting-support-matrix.md) — native font, decoration, script, casing, rendering, and compatibility contracts across formats.

### Office formats and interoperability

- [Word support matrix](officeimo.word-support-matrix.md), [Excel support matrix](officeimo.excel-support-matrix.md) and [PowerPoint support matrix](officeimo.powerpoint-support-matrix.md) — create, read, edit and preserve coverage for each Open XML capability.
- [Security and protected-content capabilities](officeimo.security-capabilities.md)
- [Word and Excel interoperability](officeimo.word-excel-interoperability.md)
- [Word advanced editing and evidence contracts](officeimo.word-advanced-contracts.md)
- [Word template and mail-merge scenarios](officeimo.word-template-mail-merge-scenarios.md)
- [Word and HTML support](officeimo.word-html-support-matrix.md)
- [Legacy Word DOC compatibility](officeimo.word.legacy-doc-compatibility.md)
- [Excel large-workbook guidance](officeimo.excel.large-workbook-guidance.md)
- [OfficeIMO JavaScript package and public layers](../Sources/OfficeIMO.JavaScript/README.md), [architecture](officeimo.javascript-architecture.md), [.NET browser assets](../Sources/OfficeIMO.JavaScript.Assets/README.md), and [offline current-view example](../Sources/OfficeIMO.JavaScript.Examples/README.md)
- [Legacy Excel XLS compatibility](officeimo.excel.legacy-xls-compatibility.md)
- [Apple iWork reading and native creation support](officeimo.iwork-support-matrix.md) and [shared conversion workflows](../Sources/OfficeIMO.Workflows.IWork/README.md)
- [Reader package family](officeimo.reader.md)
- [Google Workspace package family](../Sources/OfficeIMO.GoogleWorkspace/README.md)
- [XPS/OpenXPS package API](../Sources/OfficeIMO.Xps/README.md), [support matrix](../Sources/OfficeIMO.Xps/SUPPORT.md), [PDF export](../Sources/OfficeIMO.Xps.Pdf/README.md), and [Reader adapter](../Sources/OfficeIMO.Reader.Xps/README.md)
- [DjVu document API](../Sources/OfficeIMO.DjVu/README.md), [codec and qualification contract](../Sources/OfficeIMO.DjVu/SUPPORT.md), [searchable PDF export](../Sources/OfficeIMO.DjVu.Pdf/README.md), and [Reader adapter](../Sources/OfficeIMO.Reader.DjVu/README.md)
- [OpenDocument package family](../Sources/OfficeIMO.OpenDocument/README.md)
- [PowerPoint package guide](../Sources/OfficeIMO.PowerPoint/README.md)
- [Visio package guide](../Sources/OfficeIMO.Visio/README.md)

### Document and conversion formats

- [YAML document, merge and serializer API](../Sources/OfficeIMO.Yaml/README.md), [Reader adapter](../Sources/OfficeIMO.Reader.Yaml/README.md), [benchmarks and corpus runs](../Sources/OfficeIMO.Yaml.Benchmarks/README.md)
- [CHM archive API](../Sources/OfficeIMO.Chm/README.md), [support and qualification](../Sources/OfficeIMO.Chm/SUPPORT.md), and [Reader adapter](../Sources/OfficeIMO.Reader.Chm/README.md)
- [Electronic invoice model and CII/UBL conversion](../Sources/OfficeIMO.Invoicing/README.md)
- [Typed invoice PDF generation](../Sources/OfficeIMO.Invoicing.Pdf/README.md)
- [Pinned invoice schema and business-rule validation](../Sources/OfficeIMO.Invoicing/README.md#validate-against-xsd-and-schematron)
- [KSeF authentication, encrypted submission and receipt retrieval](../Sources/OfficeIMO.Invoicing.KSeF/README.md)
- [PDF current state](officeimo.pdf.current-state.md)
- [PDF conversion support](officeimo.pdf-conversion-support-matrix.md)
- [PDF reverse-conversion scorecard](pdf-reverse-conversion-scorecard.json) — executable 120-case producer/target matrix, recovery compared with nine Office originals, plus scanned, mixed, encrypted, and malformed stress evidence.
- [HTML rendering support](officeimo.html-support-matrix.md)
- [RTF support](officeimo.rtf-support-matrix.md)
- [Email and Outlook artifact support](officeimo.email-support-matrix.md)
- [Email performance evidence](officeimo.email-performance.md)
- [Email interoperability qualification](../Build/Email/README.md) — managed and opt-in producer validation for contributors.
- [AsciiDoc support](officeimo.asciidoc-support-matrix.md)
- [LaTeX support](officeimo.latex-support-matrix.md)
- [Bibliography support](officeimo.bibliography-support-matrix.md)
- [Markdown compatibility](officeimo.markdown.compatibility-matrix.md)
- [Markdown extension authoring](officeimo.markdown.extension-authoring.md)
- [Markdown lossless round-trip design](officeimo.markdown.lossless-roundtrip-design.md)
- [OneNote current state](officeimo.onenote.current-state.md)

### Rendering and image export

- [Image export contract](officeimo.image-export.md)
- [Image export capability matrix](officeimo.image-export-capability-matrix.md)
- [Static rendering qualification](../Build/Project/Evidence/2026-09-30/html-master-convergence/static-rendering-integration-20261016.json) — font and box geometry, CSS paint, and SVG fill controls across HTML, PDF, SVG and raster output.
- [Shared HTML text qualification](../Build/Project/Evidence/2026-09-30/html-master-convergence/shared-text-adoption-20261019.json) — bounded Arabic/Hebrew, inline shaping, Unicode, PDF/image and package-consumer evidence, with managed fallback limits.
- [Browser-local conversion performance and limits](officeimo.blazor-wasm-conversion-proof.md)

## Architecture

- [Access document design](officeimo.access-design.md) — proposed typed API, native codec ownership, database-provider boundary, preservation, security, and qualification. Open milestones live in the [Access roadmap](ROADMAP.md#microsoft-access-document-library).
- [Owned HTML documents and providers](officeimo.html-guide.md#inspect-and-edit-owned-html) — current snapshot, edit, parsing and charset contracts; lightweight packages and retained runtime dependencies.
- [Independent HTML engine design](officeimo.html-engine-design.md) — proposed shared DOM, CSS, layout, conversion and optional web-runtime boundaries, with staged dependency retirement. Open milestones live in the [roadmap](ROADMAP.md#independent-html-engine).
- [Notes and Domino NSF reading design](officeimo.email-nsf-design.md) — what is known about the NSF format, how the read-only store works, its input limits and what was checked against real databases. Open work lives in the [roadmap](ROADMAP.md#email-artifacts-and-archives).
- [Archive codecs and containers design](officeimo.archives-codecs-design.md) — managed codec set, package placement, specifications, safety and determinism rules, delivery order and benchmark plan. Open work lives in the [roadmap](ROADMAP.md#archive-containers).
- [YAML engine design](officeimo.yaml-engine-design.md) — owned lossless YAML 1.2 engine: layers, editing and merge rules, schemas, serializer, limits, performance and qualification. Open work lives in the [roadmap](ROADMAP.md#yaml-engine).
- [Structured-data conversions design](officeimo.data-conversions-design.md) — streaming JSON, YAML, TOML, XML, CSV/TSV and Excel conversions: event pipeline, packages, table and XML mappings, loss codes and proof. Open work lives in the [roadmap](ROADMAP.md#yaml-engine).
- [TOML engine design](officeimo.toml-engine-design.md) — owned lossless TOML 1.1 engine: reader, editable model, minimal-diff saving, limits and qualification. Open work lives in the [roadmap](ROADMAP.md#toml-engine).
- [Native Apple apps design](officeimo.studio-apple-native-design.md) — Swift apps for macOS, iPadOS and iOS over the shared C# engine: layer ownership, C interface rules, storage boundary and engine builds. Open work lives in the [Studio roadmap](ROADMAP.md#phase-7-native-apple-apps).
- [Document assistant design](officeimo.document-assistant-design.md) — headless AI operations, Studio integration, evidence contracts and support limits. [Evidence measurements](../Build/Benchmarks/README.md) cover local preparation and snapshot reuse. Open work lives in the [roadmap](ROADMAP.md#document-assistant).

## Generated evidence

These reports are generated from repository catalogs, manifests, and test suites:

- `Compatibility/generated/` is produced by the compatibility generators described in [Compatibility/README.md](Compatibility/README.md).
- [Email, stores, and cloud acceptance](Compatibility/generated/email-cloud-acceptance.md) is generated from the machine-readable roadmap acceptance manifest.
- [HTML support](officeimo.html-support-matrix.md) is generated from the HTML capability and diagnostic catalogs.
- [PDF conversion support](officeimo.pdf-conversion-support-matrix.md) is generated from `pdf-conversion-scenarios.json`.
- [CommonMark inventory](officeimo.markdown.commonmark-inventory.md) and [GFM inventory](officeimo.markdown.gfm-inventory.md) are generated by the Markdown test suites.
- [Opt-in tabular comparisons](../Sources/Benchmarks/ExcelReaderTyped/README.md) explain the generated and real-data workloads, field validation, source and package selection, and equivalent-work boundaries.
