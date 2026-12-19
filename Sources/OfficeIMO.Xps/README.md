# OfficeIMO.Xps

Read, create, edit, and save XPS and OpenXPS documents without Windows desktop APIs
or an external conversion process. The package references only `OfficeIMO.Core`.
`OfficeIMO.Xps.Pdf` provides the optional bridge to the existing PDF engine.

`XpsPage.AddPath`, `AddText` and `AddImage` return the created `XpsVisual`. Keep the page variable for sibling additions. A visual exposes its containing `Page`, detached `GetMarkup()` and validated `ReplaceMarkup()`. Page-wide markup replacement invalidates earlier handles.

## Install

```sh
dotnet add package OfficeIMO.Xps
```

## Read and convert

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Xps;

XpsDocument document = XpsDocument.Load("report.oxps");
XpsPage page = document.Pages[0];
string text = page.ExtractText();
File.WriteAllText("page-1.svg", page.ToSvg().Svg);
File.WriteAllBytes("page-1.png", page.ToImage(new OfficeImageExportOptions { Format = OfficeImageExportFormat.Png }).Bytes);
```

Coordinates are XPS units: 96 units per inch. Pages follow the native document
sequence, including multiple fixed documents and repeated page references.
Repeated references share a single editable page: editing that native part updates
all occurrences.
`ExtractText()` returns `UnicodeString` runs in markup order; it does not infer
paragraphs or recover missing Unicode from glyph IDs.

SVG export outlines embedded TrueType glyphs at their native positions, including
explicit glyph IDs, advances, offsets, clusters, and sideways runs. Sideways glyphs
use each font's vertical metrics, falling back to OS/2 or horizontal-header metrics;
page transforms can arrange these runs into vertical columns. Export does not
reshape printed text or substitute installed fonts. SVG navigation uses `page-N.svg` filenames
and `xps-` prefixes for native named targets; keep that naming when exporting a
whole document. The original native navigation remains in the saved XPS package.

Conversion is strict by default. A feature outside the supported rendering
profile throws rather than silently disappearing. To inspect a partial SVG and
its losses explicitly:

```csharp
XpsSvgResult result = page.ToSvg(new OfficeImageExportOptions { LossPolicy = OfficeLossPolicy.Report });
foreach (string diagnostic in result.Diagnostics)
    Console.WriteLine(diagnostic);
```

Drawing, image, and PDF conversion also enforce the shared engines' resource
limits and reject reported SVG import losses. See the [support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Xps/SUPPORT.md)
for the precise rendering and preservation boundaries.

## Create and edit

```csharp
using OfficeIMO;
using OfficeIMO.Xps;

XpsDocument document = XpsDocument.Create(new XpsCreateOptions { Format = XpsFormat.OpenXps });
string font = document.AddFont(File.ReadAllBytes("licensed-font.ttf"));
XpsPage page = document.AddPage(OfficePageSizes.Letter);
page.AddPath("M48,48 H768 V1008 H48 Z", OfficeColor.Parse("#F2F5FA"));
page.AddText("Quarterly report", font, OfficeLength.Points(21),
    OfficeLength.Pixels(72), OfficeLength.Pixels(112));
page.AddImage("chart.png", OfficeLength.Pixels(72), OfficeLength.Pixels(160),
    OfficeLength.Pixels(400), OfficeLength.Pixels(240));
document.Save("report.oxps");
```

Use `XpsFormat.Xps` for Microsoft's original dialect. File extensions do not
change dialects. Fonts are obfuscated by default. `AddFont` reads the font's OS/2
`fsType` licence and throws `ArgumentException` when it forbids embedding (Restricted
License without Preview & Print or Editable) or allows only bitmaps; when several
permissions are set, the least restrictive applies. `AddPath`, `AddText` and `AddImage`
take `OfficeLength` positions and sizes and `OfficeColor` paints; path geometry stays in
XPS units (1/96 inch). `AddImage` accepts a file path, stream or byte array, detects
PNG, JPEG, TIFF or JPEG XR from the content, embeds it as a package part and reuses
that part for identical bytes. Placement uses the image's declared resolution. For
native paints such as `ContextColor`, edit the visual's markup.

`GetMarkup()` returns a detached `XElement`. Edit it and call `ReplaceMarkup()`
to change an existing page, including native features outside the rendering
profile. This retains the format's XML rather than reconstructing it from a
rendered approximation. `AddPage()` appends to the last fixed document, including loaded packages.
`Documents` exposes the native document sequence. Each `XpsFixedDocument` supports
page insertion, removal, reordering, and transfer to another document in the same
package. Repeated references share their backing document or page.

```csharp
XpsDocument document = XpsDocument.Load("report.oxps");
XpsFixedDocument appendix = document.AddDocument();
document.Documents[0].MovePageTo(0, appendix, 0);
appendix.AddPage(OfficePageSizes.Letter);
document.MoveDocument(document.Documents.Count - 1, 0);
document.Save("reordered.oxps");
```

Moves preserve page-part identities, relative resource bases, and native reference
attributes and link targets. Known fixed-page navigation destinations are stabilized
when sequence edits would change their meaning. Removing a reference retains its
native parts; it does not delete resources. A link to a removed page remains an
explicit unresolved destination rather than redirecting to another page. Opaque
extension metadata is retained. Relationship-owned DocumentStructure parts keep
outline links and global story-fragment page numbers aligned with page insertion,
reordering and transfer. Removing the last reference to a page removes its story
references and any resulting empty story; outline links remain explicitly unresolved.
Native StoryFragments content is available through the logical-structure APIs below.
Unknown extension semantics remain preserved and are reported when reading structure.
Malformed known structure rejects the edit before any package state changes.

`AddResource()` adds a new part. `ReplaceResource()` replaces an existing resource's
encoded bytes while retaining its URI and content type; structural parts use their
own editing APIs. `GetPartBytes()` returns a copy, and replacement APIs copy caller
buffers.

## Native logical structure

`ReadLogicalStructure()` follows native DocumentStructure story references, including
references that return to an earlier page. It merges continued paragraphs, lists,
and tables across fragments, honoring `StoryBreak` boundaries and empty table-cell
placeholders. The resulting nodes retain named page references, list markers,
table-cell spans, and source page occurrences. It does not infer semantics for
pages without StoryFragments or invent Unicode text from glyph identifiers.

Resolved Path and Canvas references expose authored `AutomationProperties.Name`
and `AutomationProperties.HelpText` through `XpsNamedContent.AccessibilityName`
and `AccessibilityHelpText`. SVG retains them as `title` and `desc` metadata.
They describe graphics without adding painted text or changing `ExtractText()`.

```csharp
XpsLogicalStructure structure = document.ReadLogicalStructure();
foreach (XpsLogicalStory story in structure.Stories)
    foreach (XpsStructureNode block in story.Blocks)
        Console.WriteLine(block.Text);
foreach (string diagnostic in structure.Diagnostics)
    Console.WriteLine(diagnostic);
```

`ToOfficeDocumentModel()` projects the same native reading order into the shared
document model with physical page locations, links, list markers and tables:

```csharp
OfficeIMO.OfficeDocumentModel model = document.ToOfficeDocumentModel(new XpsDocumentModelOptions { SourceName = "report.oxps" });
foreach (var block in model.Blocks)
    Console.WriteLine($"Page {block.Location.PageNumber}: {block.Text}");
```

The [Reader adapter](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reader.Xps/README.md) adds bounded chunks, source
hashes and JSON transport. Optional SVG previews use the strict native renderer.
Authored graphic descriptions also appear as payload-free `graphic-description`
assets in the shared model, with the short name in `Title` and the name followed
by HelpText in `AltText`. Each asset retains its physical page location, including
descriptions on pages without native StoryFragments.

`page.ReadContentStructure()` reads a page's own fragments, including headers and
footers. `GetStoryFragmentsMarkup()` and
`fixedDocument.GetDocumentStructureMarkup()` return detached native XML.
Use their matching `Replace…Markup()` methods to create or replace the relationship-owned
parts. To rename page content and its structure references together, use
`page.ReplaceMarkup(pageMarkup, storyFragmentsMarkup)`. These edits validate known
references before committing; a failed edit leaves the package unchanged. A shared
StoryFragments replacement must remain valid for every page that owns it.

Native numeric story addresses use the documented payload-global interpretation;
see the [support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Xps/SUPPORT.md) for the specification ambiguity and qualification
boundary. Missing story addresses, unknown semantic extensions, and unresolved names
are reported through `Diagnostics` and `IsComplete`.

## Native brush rendering

Native page markup can use linear and radial gradients, PNG/JPEG image brushes,
and visual brushes containing paths, glyphs, or canvases. Image and visual brushes
map absolute viewboxes into viewports and support tiled and mirrored repetition.
Canvas, path, and glyph opacity masks use brush alpha. These features flow through
`ToSvg()`, `ToDrawing()`, image export, and the PDF bridge within the
[documented rendering limits](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Xps/SUPPORT.md). Conversion rejects unsupported drawing
features instead of silently dropping them.

## I/O and preservation

`Load` accepts paths, byte arrays, and readable streams, including non-seekable
streams. It reads from the current stream position and leaves caller streams
open. `XpsLoadOptions` bounds compressed input, expanded bytes, part count, page
count, and XML depth. Cancellation is accepted by loading and conversion APIs.
External resource URIs and XML DTDs are rejected; resources are never fetched.
Interleaved OPC pieces are assembled into bounded logical parts before parsing,
including relationship and content-type streams. Loading is materialized, not a
progressive streaming API. Saving writes conventional atomic ZIP parts.

Saving keeps the original dialect, opaque package parts, and native page markup.
It rebuilds ZIP packaging and content types; it does not preserve original ZIP
metadata or byte-identical XML serialization. Repeated saves of the same document
are deterministic on the same runtime. File saves stage and atomically replace
the destination. Stream saves leave the stream open and can leave partial output
if the destination fails or the operation is cancelled.

Digitally signed packages may be inspected, but saving them is rejected to avoid
presenting changed content with stale signatures. This package does not validate
signatures or decrypt protected packages.

Targets: .NET Standard 2.0, .NET 8, .NET 10, and .NET Framework 4.7.2 on Windows.

`Save(path)` associates the successfully written path; `Save()` uses that destination. `Save(stream)` leaves the stream open and keeps the associated path. `ToBytes()` returns native bytes without writing a destination. Loading from a path associates it; loading bytes or a stream leaves the document detached.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Create | 1 | 0 | 0 | 0 | 0 | 0 |
| Read | 1 | 0 | 0 | 0 | 0 | 0 |
| Edit | 1 | 0 | 0 | 0 | 0 | 0 |
| Preserve | 0 | 1 | 0 | 0 | 0 | 0 |
| Inspect | 1 | 0 | 0 | 0 | 0 | 0 |
| Export | 0 | 5 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Xps` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
