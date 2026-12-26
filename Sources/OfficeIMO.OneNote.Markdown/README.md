# OfficeIMO.OneNote.Markdown

`OfficeIMO.OneNote.Markdown` is the shared semantic projection from offline `OfficeIMO.OneNote` models to Markdown text and `MarkdownDocument`. Reader, HTML, and PDF adapters consume this projection instead of implementing separate OneNote format logic.

## Install

```sh
dotnet add package OfficeIMO.OneNote.Markdown
```

```csharp
using OfficeIMO;
using OfficeIMO.OneNote;
using OfficeIMO.OneNote.Markdown;

OneNoteSection section = OneNoteSection.Load("Notes.one");
string markdown = section.ToMarkdown().ToMarkdown();
```

The projection covers the section and page hierarchy, rich text, lists, tables, links, attachments and math. `SaveAsMarkdown` writes UTF-8 to a path or a stream.

Current pages are projected by default. Conflict copies and historical page versions are explicit because including them can duplicate or expose superseded content:

```csharp
var options = new OneNoteMarkdownExportOptions {
    IncludeConflictPages = true,
    IncludeVersionHistory = true
};

string markdownWithHistory = section.ToMarkdown(options).ToMarkdown();
```

To Do tags become GitHub task-list items (`- [ ] Call back`, `- [x] Sent`), other tags show their symbol (`⭐ Important`), and highlight tags use `<mark>`. Each tagged line in a table cell stays on its own line. Pictures and ink are placeholders such as `\[Ink: Hello World\]` unless `AssetUriResolver` places them or `ImageExportMode = OfficeImageExportMode.Embedded` embeds them as data URIs; ink is drawn as SVG. `OneNoteFileExtractor.CreateAssetResolver` writes attachments and pictures to a folder, named by SHA-256, and links to them. Links to pages and sections in the same export point at anchors placed before their headings (`<a id="onenote-page-1"></a>`); set `LinkPagesWithinExport = false` to keep the `onenote:` addresses.

```csharp
var embedded = section.ToMarkdown(new OneNoteMarkdownExportOptions { ImageExportMode = OfficeImageExportMode.Embedded });
```

Projection normalizes OneNote/RichEdit vertical-tab and form-feed paragraph separators to line breaks. Unsupported control characters, Unicode noncharacters, and unpaired surrogate code units are replaced with `?` so Markdown, HTML, and PDF consumers receive valid text. The original OneNote model is not mutated.

Caller-created models are validated before projection. Cyclic or shared section groups, pages, and content elements fail with a bounded `OneNoteFormatException` instead of recursing indefinitely or expanding the same graph repeatedly. `MaxSectionGroupDepth` defaults to 32, while `MaxPageRelationshipDepth` and `MaxContentDepth` default to 128; all three can be tightened up to the hard ceiling of 256. Conflict and version relationships are validated only when their projection is requested.

The package has no Graph, GraphEssentialsX, COM, or installed-OneNote dependency.

## Targets and dependencies

- OfficeIMO dependencies: `OfficeIMO.OneNote`, `OfficeIMO.Markdown` and `OfficeIMO.Core`.
- External dependencies: none.
- License: MIT.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 0 | 1 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.OneNote.Markdown` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
