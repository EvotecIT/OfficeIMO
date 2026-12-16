# OfficeIMO.DocBook

`OfficeIMO.DocBook` creates, reads, edits, validates, converts, and writes a bounded common-structure profile of DocBook 4 and 5. It prioritizes articles, books, metadata, sections, paragraphs, lists, CALS-shaped tables, code, links, cross-references, admonitions, media, and indexes. It does not claim a typed object for every DocBook or extension element.

## Install

```shell
dotnet add package OfficeIMO.DocBook
```

```csharp
using OfficeIMO.DocBook;

DocBookDocument document = DocBookDocument.Create(new DocBookCreateOptions { Profile = DocBookProfile.DocBook52 });
document.Title = "Deployment guide";

DocBookNode section = document.AddSection("Install");
section.AddParagraph("Install the package from NuGet.");
section.AddProgramListing("dotnet add package OfficeIMO.DocBook", "shell");
section.AddAdmonition(DocBookNodeKind.Note, "Validate before publishing.");

DocBookValidationResult validation = document.Validate();
document.Save("guide.docbook");
```

The typed API is a view over the backing `XDocument`. Unknown elements, attributes, comments, processing instructions, namespace declarations, and document types remain present. An unchanged file or stream is written byte-for-byte; after an edit, preserved XML is serialized around changed values. `AddExtension` and `Xml` provide deliberate access outside the typed common structure.

Typed body additions are inserted before child sections and indexes, including when a section was added first. Bounded validation reports body content placed after subdivisions in native XML. `IsModified` observes direct XML and declaration edits and caches its result between mutations; reverting direct XML edits restores unchanged-source output.

## Exact profiles and validation scope

`DocBookSchemaProfiles` exposes the exact official identifiers associated with each OfficeIMO profile:

- `DocBook45`: public ID `-//OASIS//DTD DocBook XML V4.5//EN` and system ID `http://www.oasis-open.org/docbook/xml/4.5/docbookx.dtd`.
- `DocBook52`: namespace `http://docbook.org/ns/docbook`, the OASIS 5.2 non-XInclude `docbook.rng`, and its Schematron rules.

`Validate()` performs `DocBookValidationScope.OfficeIMOCommonStructure`. Its result sets `IsOfficialSchemaValidated` to `false`: it checks the bounded authoring contract but does not pretend to run the complete external DTD, RELAX NG, Schematron, XInclude, assembly, ITS, or arbitrary extension schemas. Applications requiring formal conformance can run the exposed official artifacts in their chosen validator.

Reading accepts no-namespace DocBook 4 and namespaced DocBook 5 documents; canonical creation writes exactly 4.5 or 5.2. External entity resolution is disabled, and internal subsets containing external or parameter entity declarations are rejected; bounded internal general entities remain supported. Default limits are 32 MiB encoded input, 32 million XML characters, 256 levels, 250,000 elements, one million attributes, and 4,096 entity-expanded characters.

`document.ToOfficeDocumentModel()` and `model.ToDocBook()` use `OfficeDocumentModel.Structure` and deterministic loss diagnostics. Both return the converted value; set `DocBookConversionOptions.OnReport` to receive the `DocBookConversionReport`, and `LossPolicy = OfficeLossPolicy.Fail` to refuse a lossy conversion. `DocBookConversionOptions.Kind` and `Profile` choose the created document, and `SourcePath` is recorded on the model. The shared projection also publishes authors, links, and bounded CALS tables. Independent flat blocks, tables, assets, or links are appended to the document's common content container when recursive structure does not already represent them, with a placement-loss diagnostic; books use a chapter container so typed additions remain schema-valid. Shared-model pages, forms, and structured visuals are outside this bounded profile and produce explicit loss diagnostics instead of being silently discarded. Both conversion directions enforce `DocBookConversionOptions.MaxStructureDepth` and `MaxStructureNodes`; reverse conversion also rejects cyclic structures. Projection defaults to an aggregate 32-million-character text budget, at most 1,024 table columns, 100,000 header rows, 100,000 body rows, and 1,000,000 aggregate column-label and rectangular row-cell slots across the document; `DocBookConversionOptions` can lower those limits, and diagnostics report omitted text, truncation, or layout flattening while the native XML remains preserved. Structured author attribution uses the person's name fields rather than folding affiliation or contact metadata into the display name; the recursive structure still retains those additional author children. Validation and conversion retain at most 100 detailed diagnostics per code by default, followed by one occurrence summary; `DocBookValidationOptions.MaxDetailedDiagnosticsPerCode` and `DocBookConversionOptions.MaxDetailedDiagnosticsPerCode` can lower or raise that budget. `OfficeIMO.Reader.DocBook` adds dedicated `.dbk` and `.docbook` ingestion without taking over generic `.xml` routing; Reader chunks retain enclosing admonition kinds and use content-safe Markdown fences for program listings and screens.

Targets: `netstandard2.0`, `net10.0` and `net472` on Windows.

The [fixture corpus](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.DocBook.Tests/Fixtures/README.md) includes independently produced common content. The [opt-in schema runner](https://github.com/EvotecIT/OfficeIMO/blob/master/Build/StructuredFormatVerification/README.md) checks selected native outputs against the pinned official 5.2 RELAX NG schema. These tests qualify the recorded profile and cases.

## Dependency footprint

- **External:** None; schemas are identified but not downloaded at runtime.
- **OfficeIMO:** `OfficeIMO.Core`.

See the [complete OfficeIMO package map](https://github.com/EvotecIT/OfficeIMO/blob/master/README.md) for related formats and conversion paths.

`Save(path)` associates the successfully written path; `Save()` uses that destination. `Save(stream)` leaves the stream open and keeps the associated path. `ToBytes()` returns native bytes without writing a destination. Loading from a path associates it; parsing text or loading a stream leaves the document detached.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Create | 1 | 0 | 0 | 0 | 0 | 0 |
| Read | 1 | 0 | 0 | 0 | 0 | 0 |
| Edit | 1 | 0 | 0 | 0 | 0 | 0 |
| Preserve | 1 | 0 | 0 | 0 | 0 | 0 |
| Inspect | 1 | 0 | 0 | 0 | 0 | 0 |
| Validate | 1 | 0 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.DocBook` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
