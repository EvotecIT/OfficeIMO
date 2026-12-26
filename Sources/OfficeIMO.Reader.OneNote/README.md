# OfficeIMO.Reader.OneNote

`OfficeIMO.Reader.OneNote` projects native, offline `OfficeIMO.OneNote` content into the shared `OfficeIMO.Reader.Core` contracts. It does not use Microsoft Graph, GraphEssentialsX, COM automation, or require OneNote to be installed.

## Install

```sh
dotnet add package OfficeIMO.Reader.OneNote
```

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.OneNote;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddOneNoteHandler()
    .Build();

OfficeDocumentReadResult result = reader.ReadDocument("Notes.one");
```

The handler accepts `.one`, `.onetoc2` and `.onepkg` files as paths or streams, including streams that cannot seek, with asynchronous reads, cancellation and an input size limit. It emits page and subpage hierarchy, text and Markdown chunks, structured tables, links, diagnostics, and image and embedded-file metadata, with source and payload hashes when `ComputeHashes` is on. `OfficeIMO.OneNote` parses the files, and `OfficeIMO.OneNote.Markdown` supplies the Markdown.

Current pages are the default ingestion surface. Conflict copies and version-history snapshots remain counted in metadata but enter chunks, page hierarchy, links, and assets only when requested:

```csharp
using OfficeIMO.OneNote;
using OfficeIMO.Reader;
using OfficeIMO.Reader.OneNote;

var oneNoteOptions = new ReaderOneNoteOptions {
    IncludeConflictPages = true,
    IncludeVersionHistory = true,
    IncludeAssetPayloads = true,
    LoadOptions = new OneNoteLoadOptions {
        IncludeRecycleBin = true
    }
};

OfficeDocumentReader readerWithHistory = new OfficeDocumentReaderBuilder()
    .AddOneNoteHandler(oneNoteOptions)
    .Build();
```

Image metadata is emitted even when a native image payload cannot be resolved. Resolved payload identifiers remain stable because unresolved images still occupy their native position. Picture dimensions are reported in pixels after converting MS-ONE half-inch units at 96 DPI. Native RichEdit separators and invalid control/noncharacter code points are normalized in projected text without mutating the source model.

Before building chunks, tables, assets, links, or metadata, the adapter applies the shared bounded projection validation to the complete model graph. This includes conflict and version relationships because Reader counts them in metadata even when their content is not selected. Caller-created cycles, shared instances, or excessive section-group, related-page, and content depth therefore fail predictably instead of causing recursive traversal or repeated expansion.

## Targets and dependencies

- Targets: `netstandard2.0`, `net10.0` and `net472` on Windows.
- OfficeIMO dependencies: `OfficeIMO.Reader.Core`, `OfficeIMO.OneNote` and `OfficeIMO.OneNote.Markdown`.
- License: MIT.

