# OfficeIMO.DjVu

Read `.djvu` and `.djv` scanned documents, reuse stored text, and render pages with managed OfficeIMO codecs. No external decoder, native library, or executable is required. PDF export and Reader ingestion live in separate adapter packages.

## Install

```sh
dotnet add package OfficeIMO.DjVu
```

Reference the owning project from a source checkout:

```xml
<ProjectReference Include="../OfficeIMO/OfficeIMO.DjVu/OfficeIMO.DjVu.csproj" />
```

```csharp
using OfficeIMO.DjVu;

var document = DjVuDocument.Load("book.djvu");
var page = document.Pages[0];
var stored = page.GetText();
Console.WriteLine($"{page.Number}: {stored.Status}");
Console.WriteLine(stored.Text);

var rendered = page.Render(new DjVuRenderOptions { Dpi = 150 });
// rendered.Image is an owned OfficeRasterImage; use Core's image encoder to save it.
foreach (var diagnostic in rendered.Diagnostics)
    Console.WriteLine(diagnostic.Message);
```

`Pages` keeps source order. Page selection in adapters uses one-based source numbers. Text states are `Absent`, `Empty`, `Present`, and `Corrupt`; a malformed layer is reported separately from missing text. Zone byte offsets refer to the original UTF-8 text, while character offsets refer to the returned .NET string. Native rectangles use unrotated pixels with a bottom-left origin; `GetDisplayBounds` maps them to the rotated display view.

Byte inputs and options are copied. `Load(Stream)` reads from its current position, supports non-seekable streams, and leaves the stream open. A file handle is closed before `Load(string)` returns. The source hash and length describe the primary input, excluding resolved indirect components.

Indirect documents require a caller-supplied `DjVuLoadOptions.ComponentResolver`. Its component IDs are opaque: OfficeIMO does not interpret them as paths or URLs. Return bytes from an explicitly approved component map. Resolved bytes are copied and count toward the aggregate source limit; recursive includes and foreign component forms are rejected.

Encoded page images use the shared image export API with `DjVuImageExportOptions`:

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.DjVu;

OfficeConversionReport images = document.SaveAsImages("book-pages", new DjVuImageExportOptions {
    Format = OfficeImageExportFormat.Png,
    Scale = 150D / 96D,
    PageSelector = OfficePageSelector.Parse("1-3")
});
```

`Scale = 1` is 96 DPI whatever resolution the page declares, so a 300 DPI scan renders at a third of its native pixel size unless `Scale` is raised. `PageSelector` uses one-based page positions, `Rotation` controls display rotation, and `MaxRasterPixels` and `MaxWorkingBytes` bound each page. SVG output embeds the page raster.

`DjVuPage.Render` returns a raw raster for in-process use. It defaults to native DPI, applies display rotation, and returns an RGBA raster. `Region` selects an unrotated native rectangle before scaling and rotation. Read and render options bound input, expansion, page pixels, codec memory, symbols, and output; cancellation is observed during parsing and decoding. `DjVuRenderOptions.RenderTimeout` bounds one render and throws `OfficeImageExportTimeoutException`, which is distinct from caller cancellation. `ThrowIfLoss()` rejects reported rendering qualifications.

See the [support and independent evidence contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.DjVu/SUPPORT.md), [Reader adapter](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reader.DjVu/README.md), and [searchable PDF adapter](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.DjVu.Pdf/README.md).

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Export | 0 | 5 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.DjVu` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
