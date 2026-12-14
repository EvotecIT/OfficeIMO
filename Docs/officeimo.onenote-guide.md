# OfficeIMO.OneNote guide

This guide covers the `OfficeIMO.OneNote` API beyond the [package README](../Sources/OfficeIMO.OneNote/README.md), which shows installation and a quick start.

## Supported artifacts


| Artifact | Read | Create/write | Notes |
| --- | :---: | :---: | --- |
| Desktop `.one` revision store | Yes | Yes | Native MS-ONESTORE transaction, manifest, revision, and object graphs |
| FSSHTTP-encoded `.one` | Yes | Yes | Native MS-FSSHTTPB package-store cells and object streams |
| `.onetoc2` notebook table of contents | Yes | Yes | Section groups, sections, ordering, colors, and notebook metadata |
| `.onepkg` notebook export | Yes | Yes | Managed Cabinet package reader/writer with bounded expansion |
| Notebook directory | Yes | Yes | Root and nested `.onetoc2` files plus section files |

Both desktop and FSSHTTP `.one` inputs project into the same typed model. File-format logic stays in this package; Reader and conversion packages are thin consumers.

The `.onepkg` reader supports single Cabinet archives with uncompressed, MSZIP, or LZX folders through the shared `OfficeIMO.Core` Cabinet parser. It validates data-block checksums and bounds input, expanded folders, entry sizes, and entry counts. The shared reader also applies a 2 GiB decompression-work budget per package, with a minimum 32 KiB charge per data frame and larger charges for complete record bytes or MSZIP history replay. This processing bound is separate from expanded content; exceeding it reports `ONENOTE_CAB_WORK_LIMIT`. Quantum compression, cabinet sets, and split data blocks are unsupported. The package writer emits uncompressed Cabinet folders by default; set `OneNoteSaveOptions.PackageCompression` to `OneNotePackageCompression.MsZip` to compress them.

Encrypted current revisions, which password-protected sections use, are detected but not decrypted: MS-ONESTORE leaves their encryption undocumented. Reading fails with a `NotSupportedException` that names `ONENOTE_ENCRYPTED_CURRENT_REVISION`; OfficeIMO never substitutes an older plaintext revision for the encrypted current state.

A section protected by a sensitivity label that does not encrypt it is a compound file with the section in its `UnencryptedPackage` stream. The reader opens it and keeps the label metadata in `OneNoteSection.SensitivityLabelInfo`. The writer cannot apply the label, so saving such a section fails with `ONENOTE_WRITE_SENSITIVITY_LABEL` until you set `SensitivityLabelInfo` to null. A label that encrypts the section needs the rights-management service; reading fails with `ONENOTE_RIGHTS_PROTECTED`.

## Attachments in the onefiles folder

OneNote stores large attachments outside the section, in a `<section>_onefiles` folder next to the `.one` file, as `<id>.onebin` files. Loading a section by path reads them from that folder; set `OneNoteLoadOptions.ExternalFileFolder` when the folder is elsewhere. Notebook directories and `.onepkg` packages carry the folder with each section. An attachment whose file is missing keeps its name and metadata, has no payload, and adds the `ONENOTE_EXTERNAL_FILE_UNAVAILABLE` warning. An attachment file whose final target, links included, is outside the onefiles folder is not read, and neither is a onefiles folder that is itself a link elsewhere: the attachment keeps its metadata without a payload and the section reports `ONENOTE_EXTERNAL_FILE_REFUSED`. Set `OneNoteLoadOptions.ExternalFilePathFilter` to refuse further files the same way; the `officeimo_extract_onenote_files` MCP tool uses it to check every attachment file against the configured roots.

Writing keeps every payload inside the section unless `OneNoteSaveOptions.ExternalFileMinimumBytes` is set. With it, a section saved to a path, a notebook directory or a package stores payloads at least that large in the onefiles folder, as OneNote does.

`OneNoteFileExtractor.Extract` writes the attachments of a section or notebook, and optionally its pictures and recordings, to a folder. Each file is named by its SHA-256 and keeps its extension when that is up to 15 ASCII letters and digits (anything else, such as `.data-1`, is dropped), so an attachment on several pages is written once, and the result lists each file's name, original path, size, hash, section and page. `OneNoteFileExtractor.CreateAssetResolver` gives `AssetUriResolver` the same files, so HTML and Markdown link to them; HTML links also carry a `download` attribute with the original file name. The `officeimo onenote extract-files` command and the `officeimo_extract_onenote_files` MCP tool do the same from the command line or an agent.

## Read, edit, and save a section


Use `Create`, `Load`, `Save` and `ToBytes` on `OneNoteSection`. Path loads and successful path saves associate `FilePath` for `Save()`; stream operations leave caller streams open. `SourcePath` retains source or package-entry provenance independently of the associated filesystem path.

```csharp
using OfficeIMO.OneNote;

using OneNoteSection section = OneNoteSection.Load("Projects.one");
OneNotePage page = section.Pages[0];

var paragraph = new OneNoteParagraph();
paragraph.Runs.Add(new OneNoteTextRun { Text = "Added offline by OfficeIMO" });
page.DirectContent.Add(paragraph);

section.Save("Projects-updated.one");
```

New documents use the same model:

```csharp
using var section = OneNoteSection.Create("Planning.one");
section.Name = "Planning";
var page = new OneNotePage { Title = "Release checklist" };
var item = new OneNoteParagraph {
    List = new OneNoteListInfo { Ordered = false, Level = 0 }
};
item.Runs.Add(new OneNoteTextRun { Text = "Validate the packaged artifact" });
page.DirectContent.Add(item);
section.Pages.Add(page);

section.Save();
```

Writers validate their output by reading it back by default. A loaded `.one` or `.onetoc2` keeps its desktop or FSSHTTP physical encoding when saved; a new artifact defaults to the desktop revision store. Applications can select FSSHTTP output explicitly:

```csharp
var options = new OneNoteSaveOptions {
    StorageFormat = OneNoteStorageFormat.FileSynchronizationPackage
};

section.Save(options);
```

`OneNoteSaveOptions.StorageFormat` applies to native `.one` and `.onetoc2` payloads. Use `OneNotePackageWriter` for the Cabinet-based `.onepkg` container. The same options also provide tighter output, package-entry, section-group-depth, related-page-depth, and content-depth limits when needed.

## Reproducible native creation


Generated OneNote files normally receive fresh identities. Snapshot tests can supply an explicit identity namespace and UTC fallback clock:

```csharp
var reproducible = new OneNoteSaveOptions {
    IdentitySeed = Guid.Parse("10000000-0000-0000-0000-000000000001"),
    GeneratedTimestampUtc = new DateTime(2000, 1, 1, 0, 0, 0, DateTimeKind.Utc)
};
byte[] bytes = section.ToBytes(reproducible);
```

The same logical model, seed, timestamp and physical encoding produce repeatable generated identifiers and metadata. A supplied seed requires an explicit UTC timestamp. Existing or caller-assigned identities and creation times remain authoritative. Use a distinct seed for each logical artifact whose identities should be independent. This applies to generated `.one` and `.onetoc2` payloads; native editing, opaque preservation and other container contracts retain their own support qualifications.

## Notebooks and packages


```csharp
var notebook = new OneNoteNotebook { Name = "Offline notebook" };
notebook.Sections.Add(section);

OneNoteNotebookWriter.Write(notebook, "Offline notebook"); // directory + .onetoc2 + .one
OneNotePackageWriter.Write(notebook, "Offline notebook.onepkg");

OneNoteNotebook reopened = OneNotePackageReader.Read("Offline notebook.onepkg");
```

`OneNoteNotebookReader` opens a local `.onetoc2` file or a notebook directory containing a root TOC. A directory read prefers `Open Notebook.onetoc2` and accepts a single alternate TOC. Pass the file path when the folder has several alternate TOCs. `OneNotePackageReader` uses the same root selection for `.onepkg`. Both retain section-group and page/subpage hierarchy. An ambiguous section group's metadata stays visible with a diagnostic and prevents a native save.

Check `IsContentComplete` before saving a loaded notebook or section. Metadata-only reads, unread sections, unvisited section groups, and a source recycle bin excluded from the read make the model incomplete. Native notebook and package writers reject incomplete models. Re-open with all section content and groups included before saving. A standalone TOC stream can still be rewritten with `OneNoteTableOfContentsWriter` when its direct entries are complete.

Path saves stage the complete section, TOC, or package before replacing the destination. When a notebook directory is new, the writer publishes the completed directory in one move.

An existing empty notebook directory stays in place, keeping its identity, ownership, permissions, and inheritance rules. The writer serializes the whole notebook before creating files inside the directory, so an unwritable parent or an empty Unix mount point can still be used. The writer publishes the root TOC after closing every referenced file, without replacing any existing file. On Windows and on Unix filesystems that explicitly report that exclusive rename and hard links are unavailable, it creates the root TOC directly as the last file. Entries may become visible during the write. Open the notebook after the write returns. If publication fails, the writer removes the entries it can identify as its own and reports incomplete cleanup.

## Author ink and editable math


Ink and math use reusable models from `OfficeIMO.Drawing`; this package only maps those models to OneNote's native object graph and coordinate system.

```csharp
using OfficeIMO.Drawing;

var page = new OneNotePage { Title = "Ink and math" };
var ink = new OneNoteInk {
    Layout = new OneNoteLayout { X = 1.0, Y = 2.0 }
};
var stroke = new OfficeInkStroke {
    Color = OfficeColor.SteelBlue,
    Width = 0.04,
    Height = 0.04,
    Bias = OfficeInkBias.Handwriting,
    LanguageId = 1033,
    RecognizedText = "approved"
};
stroke.RecognitionAlternatives.Add("approved");
stroke.RecognitionAlternatives.Add("approve");
stroke.AddPoint(0.1, 0.2, 0.4)
      .AddPoint(0.8, 0.5, 1.0)
      .AddPoint(1.6, 0.25, 0.6);
ink.Ink.Add(stroke);
page.DirectContent.Add(ink);

var equation = OfficeMath.Fraction(
    OfficeMath.Row(OfficeMath.Identifier("x"), OfficeMath.Operator("+"), OfficeMath.Number("1")),
    OfficeMath.Radical(OfficeMath.Identifier("y")));
var mathParagraph = new OneNoteParagraph();
mathParagraph.AddMath(equation);
page.DirectContent.Add(mathParagraph);
```

The writer emits native stroke, pressure, pen-style, transparency, language, and handwriting-recognition objects. Loaded nested ink containers and unsupported packet dimensions are retained exactly while unchanged; edited supported strokes are re-encoded without applying native container scaling twice. Drawing owns highlighter effective opacity, so rendering and native transparency use the same visual result. When direct ink also contains undecodable strokes, its preserved native bounding box is retained and unioned with authored strokes; writing fails closed if that complete bound is unavailable. An edit that would relocate undecodable nested ink also fails closed. Structured math remains editable and can be projected to MathML, LaTeX, plain text, or the shared Drawing renderer. Native descriptor character fields reject multi-character or surrogate values rather than truncating them. A standalone `OneNoteMath` is an authoring convenience; its native canonical read shape is a paragraph containing one inline math run.

## Semantic coverage


The typed model covers:

- notebooks, section groups, sections, pages, and subpages;
- positioned outlines, rich text and run styles, lists, hyperlinks, and tables;
- images, printout/background images, OCR text and language, embedded files, recordings/media identity and duration, lazy payloads, and layout metadata;
- note tags, Outlook-style task tags, authors, timestamps, and revisions;
- conflict copies and version-history pages;
- editable ink strokes, pressure, pen style, transforms, language, and handwriting-recognition alternatives;
- editable inline and block math backed by the shared structured expression tree;
- hidden text runs, outline and table-cell indent distances, list spacing, locked table columns, and the icon OneNote shows for an attachment;
- diagnostics plus unknown objects, properties, roots, and relationships for loss-aware preservation.

Native picture dimensions are exposed as `Width` and `Height`. MS-ONE stores these properties as IEEE-754 floating-point counts of half-inch units, which the model keeps and converts at the `OfficeLength` properties; Reader converts them to pixels at 96 DPI when it emits asset metadata. Images can carry both the normal `PictureContainer` relationship and the newer `WebPictureContainer14` relationship. Reading prefers the normal payload and falls back to the web payload when necessary. A loaded image whose payload cannot be resolved still retains its native relationships and can survive an unrelated preservation write; explicitly canonicalizing such an image without a payload fails instead of inventing or silently dropping data.

Page width, height, margins, layout, paragraph spacing, exact line spacing, list spacing, image dimensions, indents, and table column widths are `OfficeLength` values; the file stores them in half-inch units. Named page sizes are written with their canonical dimensions and orientation; custom pages require both dimensions. Native tables require rectangular row topology and one width of at least one half-inch per column. An omitted width collection is normalized to one half-inch per column. Adjacent paragraph spacing collapses to the larger of the preceding `SpaceAfter` and following `SpaceBefore`, matching OneNote layout.

When a loaded section is edited, unsupported source structures are preserved unless the typed edit replaces or deletes their owning relationship. Known typed properties win over stale opaque values. Native `PageSeriesNode` objects can own several current pages; preservation writes keep contiguous members in that shared series shape and align cached page metadata by reference order instead of collapsing the series to one page. An insertion or move that splits the source series starts a new native series run, so preservation never overrides the caller's requested page order.

OneNote permits content directly below a page object. OfficeIMO reads that content through `OneNotePage.DirectContent`; on write it moves those elements into a canonical outline because that is the interoperable native shape. This is a structural normalization, not a content deletion.

## Page history

A section keeps the revisions of each page's content that the file still retains. `section.GetPageRevisions(page)` lists them in the order they were committed, with `IsCurrent` set on the one that produced the page's current content. `section.LoadPageRevision(page, revision)` reads the page as it was at that revision, as a separate copy without its conflict pages or version history. A revision that no longer holds the page fails with `ONENOTE_PAGE_REVISION_UNAVAILABLE`, and an encrypted revision fails closed. Sections created in code have no retained revisions.

```csharp
OneNoteSection section = OneNoteSection.Load("Notes.one");
OneNotePage page = section.Pages[0];
foreach (OneNoteRevision revision in section.GetPageRevisions(page)) {
    OneNotePage earlier = section.LoadPageRevision(page, revision);
    Console.WriteLine($"{revision.Id}: {earlier.Title}");
}
```

New notebooks, groups, sections, pages, and content receive their native logical identities on first serialization. The assigned identities remain on the typed model and are reused by later saves; physical transaction and file-version identifiers still change for each artifact.

## Note tags and To Do state

Each paragraph carries its tags in `OneNoteParagraph.Tags`, including paragraphs inside table cells. A `OneNoteTag` exposes:

- `Kind`, the built-in tag from the native action-item type (`ToDo`, `Important`, `Question`, `RememberForLater` and the rest of OneNote's gallery), or `Custom` and `OutlookTask`;
- `Name`, the stored label or the built-in name, so renamed and custom tags keep their own name;
- `Symbol`, a readable Unicode symbol for the icon (`☐`/`☑` for checkable tags), or null for tags that show only a highlight;
- `IsCheckable` and `IsCompleted` (always false for tags that cannot be checked);
- `Shape`, `HighlightColorArgb`, `TextColorArgb`, `DueUtc`, `CreatedUtc` and `CompletedUtc`.

```csharp
foreach (OneNoteParagraph paragraph in outline.Children.OfType<OneNoteParagraph>()) {
    foreach (OneNoteTag tag in paragraph.Tags) {
        Console.WriteLine($"{tag.Symbol} {tag.Name} ({tag.Kind}) done={tag.IsCompleted}");
    }
}
```

All color properties in the model are ARGB. Native files store COLORREF values; the reader converts them and the writer converts them back, so `0xFFFF0000` is red in both directions.

Semantic HTML renders a checkable tag as `<input type="checkbox" disabled>` (`checked` when done) inside a `span` with `data-onenote-tag` (the kind, such as `to-do`), `data-onenote-tag-name` and `data-onenote-tag-checked`. Other tags show their symbol in the same `span`, and highlight tags wrap the paragraph text in `<mark>`. Markdown writes To Do paragraphs as GitHub task-list items (`- [ ]` and `- [x]`), other tags as their symbol, and highlight tags as `<mark>`. Plain text uses `[ ]`, `[x]`, the symbol, or `[Name]`. Semantic PDF draws To Do items as check boxes and keeps other tag symbols; a tag whose symbol no available font covers is written as `[Name]` instead.

## Deliberate write boundaries


- The structured math API covers the expression kinds represented by `OfficeMathExpression`. Unknown source math objects remain available to the loss-aware preservation layer rather than being guessed or flattened.
- Typed ink authoring covers the native X/Y/pressure dimensions and pen properties represented by `OfficeInkStroke`. Unknown ink objects and properties remain opaque when they cannot be projected safely.
- MS-ONE task tags are always checkable. A task or explicit normal-tag shape that contradicts `IsCheckable` fails closed instead of silently changing the tag after a round trip.
- Encrypted or otherwise unsupported sections produce diagnostics; notebook readers can continue with other sections when configured to do so.

These fail-closed boundaries distinguish preservation from authoring support.

## Safety and streaming


`OneNoteLoadOptions` bounds input bytes, file-node and transaction counts, objects, properties, property nesting, distinct page-graph nodes, related-page depth, assets, and FSSHTTP stream objects. Notebook/package options additionally bound section-group depth, entry count, per-entry bytes, and total expanded bytes. Lazy binary payloads are materialized only when requested and still require a caller-provided byte limit.

Conflict and version-history object spaces are traversed once per section. Repeated or cyclic references in malformed page graphs are pruned to a bounded spanning tree so the loaded model remains safe to convert and rewrite.

Before writing or projecting, caller-created section-group, conflict/version, and nested-content relationships are checked for cycles, shared instances, and excessive depth. `MaxSectionGroupDepth` defaults to 32; `MaxPageRelationshipDepth` and `MaxContentDepth` default to 128. Writer and Markdown options accept values up to the hard safety ceiling of 256, and configured writer bounds are propagated into read-back validation. Direct Markdown, HTML, and PDF conversion validates conflict/version branches only when requested; Reader validates them unconditionally because it reports their counts in metadata. The required `Open Notebook.onetoc2` filename is reserved when section-group directories are allocated. Native list levels are limited to 0 through `OneNoteListInfo.MaxLevel` (254); the shared Markdown projection clamps out-of-range caller values to that representable range so Markdown, HTML, PDF, and Reader conversion cannot allocate arbitrary indentation.

`OneNoteSaveOptions.ValidateRoundTrip` is enabled by default. Section writes, including sections emitted inside `.onepkg`, are read back before bytes are returned. Validation covers page identity, order, conflict/version relationships, titles and core page metadata, outline and table hierarchy, rich-text run boundaries and formatting, and supported layout, media, and math metadata. It checks binary payload availability and known lengths. The external fixture tests compare SHA-256 hashes of resolved current-page payloads after a native edit and save.

Caller-owned streams stay open. Seekable read streams are restored to their original position. Async probe and Reader entry points support cancellation.

## Page rendering and image export


The OneNote package maps a page once to `OfficeDrawing`. The page mapper measures hard and soft rich-text wrapping, exact line spacing, tables and cell content, inline/block math, images, and ink against the final canvas width. Automatic canvases expand from those measured bounds. The shared Drawing engine then owns SVG and pixel output, so PNG, JPEG, TIFF, and lossless WebP do not have separate OneNote renderers.

```csharp
using OfficeIMO;
using OfficeIMO.OneNote;
using OfficeIMO.Drawing;

OfficeDrawing canvas = page.ToDrawing();

var imageOptions1 = new OneNotePageRenderingOptions();
imageOptions1.Scale = 1.5;
imageOptions1.Format = OfficeImageExportFormat.Png;
page.SaveAsImage("page.png", imageOptions1);

var imageOptions2 = new OneNotePageRenderingOptions();
imageOptions2.PageSelector = OfficePageSelector.Parse("1-3");
imageOptions2.Content = OneNotePageContent.All;
imageOptions2.MaxOutputWidth = 1600;
imageOptions2.MaxOutputHeight = 1200;
imageOptions2.Scale = 1.5;
imageOptions2.Format = OfficeImageExportFormat.Tiff;
notebook.SaveAsImages("Notebook pages", imageOptions2);
```

`SaveAsImages(folder, options)` and its async form return `OfficeConversionReport`. The options carry the output format, selection, deadlines, resource limits and file conflict policy. Use the `ToImages` consumer overloads to process each image with its sequence metadata and diagnostics.

The canvas includes positioned outlines, styled text, lists and tags, tables, images and printouts, ink, structured math, plus placeholders for attachments and recordings. Page and element RTL state flows into body, table, and inline-math alignment. `OneNotePageRenderingOptions` controls automatic page bounds, source-payload limits, the inherited `MaxRasterPixels` output allocation ceiling, fonts, background color, ink/math settings, and feature inclusion. `Content` (`OneNotePageContent` flags) selects title, image, ink, math, and attachment-placeholder content. The shared pre-allocation planner either reduces oversized PNG/JPEG/TIFF/WebP exports with `IMAGE_RASTER_SCALE_REDUCED` or throws `OfficeLimitExceededException`, according to `RasterOverflowBehavior`. Drawing directly decodes bounded PNG/APNG, JPEG, supported classic TIFF, uncompressed BMP, composited GIF, ordinary lossless VP8L WebP, and lossy VP8 WebP source pictures with optional raw or lossless-compressed alpha; set `ImageCodec` for animated WebP pixels and other unsupported variants or formats. Caller-codec use and visible decode fallbacks report the shared `IMAGE_SOURCE_*` diagnostic codes. Visual HTML lists these warnings in its `OfficeConversionReport`. Section and notebook batch exports follow native table-of-contents order for page selection and names; `PageSelector` accepts positions or page titles. `OneNoteNotebook.GetPageReferences()` and `OneNoteSection.GetPageReferences()` return the same ordered page list, with each page's section and display path.

## Conversion and Reader packages


- `OfficeIMO.OneNote.Markdown` owns the shared semantic Markdown/text projection.
- `OfficeIMO.OneNote.Html` offers semantic Markdown-backed HTML and position-preserving responsive SVG-page HTML.
- `OfficeIMO.OneNote.Pdf` offers semantic, selectable-text PDF and position-preserving visual PDF from the same Drawing canvas used by image export.
- `OfficeIMO.Reader.OneNote` emits page-aware chunks, hierarchy, tables, links, assets, metadata, hashes, diagnostics, and Markdown/text projections.

Semantic HTML embeds pictures as data URIs by default (set `OneNoteHtmlExportOptions.ProjectionOptions.ImageExportMode` to change that); Markdown does so when `OneNoteMarkdownExportOptions.ImageExportMode` is `Embedded`, and semantic PDF does by default. A caller's `AssetUriResolver` wins over embedding. Ink has no stored picture, so these outputs draw it: consecutive positioned ink objects, which OneNote stores one per stroke group, become one SVG drawing with the recognized text as its alt text. `OneNoteInk.ToSvg()` gives the same drawing directly. Links between notes (`onenote:` targets) stay links in semantic HTML and Markdown. When the linked page or section is part of the same export, the link points at an anchor within the output instead (`#onenote-page-1`), and the page or section heading gets that anchor. A link resolves by its page and section ids, or by its section file name and page title; set `LinkPagesWithinExport = false` to keep every `onenote:` address. Visual outputs and PDF link annotations keep only web and mail targets.

Conflict copies and version-history snapshots are opt-in in direct conversions through `OneNoteMarkdownExportOptions`. Reader reports their counts in structured metadata while keeping current pages as the default chunk surface.

Notebook readers exclude the `OneNote_RecycleBin` section group by default. Set `OneNoteNotebookReaderOptions.IncludeRecycleBin = true` to inspect it or prepare a complete native save when the source contains a recycle bin. When creating a recycle bin, mark the group with `IsRecycleBin = true`. The writer emits the canonical directory name and can write an empty recycle bin with its own table of contents.

## Compatibility evidence


The test corpus contains legally reusable Apache-2.0 fixtures for desktop and Microsoft 365/FSSHTTP encodings plus an MPL-2.0 real-world handwriting-recognition fixture. Tests cover native read/write round trips, decoded ink geometry and recognition, image formats, visual conversion, unknown-data preservation, deterministic corruption mutations, truncation, limits, package paths, and supported target frameworks. Generated desktop sections have also been opened, edited, saved, closed, and reopened with Microsoft OneNote during interoperability validation; OneNote is not required at runtime or in CI.

See the [current-state and capability matrix](../Docs/officeimo.onenote.current-state.md) for detailed boundaries and links to the Microsoft format specifications.
