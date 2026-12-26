# OfficeIMO.Rtf.Markdown

`OfficeIMO.Rtf.Markdown` provides semantic conversion between `RtfDocument` and `MarkdownDocument`.

```csharp
using OfficeIMO;
using OfficeIMO.Rtf;
using OfficeIMO.Rtf.Markdown;

RtfDocument rtf = RtfDocument.Load("input.rtf");
var options = new RtfMarkdownExportOptions {
    ImagePathFactory = (image, index) => $"media/image-{index + 1}.{image.Format.ToString().ToLowerInvariant()}",
    ImageExporter = (image, _, path) => {
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.WriteAllBytes(path, image.ToBytes());
    }
};

OfficeConversionReport report = rtf.SaveAsMarkdown("output.md", options);
```

Footnotes and endnotes become Markdown footnote references and definitions. Tables, lists, rich inline formatting, links, and supported images have semantic mappings. Nested tables are flattened inside Markdown table cells; annotations become footnotes labelled `comment1`, `comment2` and so on, and shapes keep the text of their text box or WordArt. Headers and footers are omitted with a diagnostic.

Call `report.ThrowIfLoss()` to stop when a conversion reported loss, or set `LossPolicy = OfficeLossPolicy.Fail` to throw before the Markdown file is written. `ImageExporter` runs during the conversion, so pictures it saved stay on disk when the call throws. A picture that `ImageExporter` receives is not a loss.

The report lists a picture as loss when `ImageExporter` is not set, so the Markdown refers to a file that was not saved, when the picture has no image data, or when it is cropped, because Markdown shows the whole picture. Pictures in their own paragraph keep their size in the Markdown. Pictures inside text have no size there, nor does any picture with `Output.ImageRenderingMode = MarkdownImageRenderingMode.PortableMarkdown`, so the report lists those that the RTF shows larger or smaller than their own size.

`OfficeConverter` with `OfficeIMO.Workflows` saves the pictures itself when neither `ImagePathFactory` nor `ImageExporter` is set. They become files beside the Markdown file, named after it. Bitmaps are saved as PNG, or as BMP when they use a palette or compression. They are embedded instead when the Markdown goes to a stream or `FileConflict` is `Rename`.

Convert the other direction with `markdown.ToRtf(options)` or `markdown.SaveAsRtf(path, options)`. `ToMarkdown` returns the `MarkdownDocument` model; call its `ToMarkdown()` for text.

This bridge converts document meaning, not raw control words. Use `OfficeIMO.Rtf` lossless APIs when the original RTF syntax must remain exact.

## Install

```sh
dotnet add package OfficeIMO.Rtf.Markdown
```

## Dependency footprint

- **External:** None beyond the dependencies of its OfficeIMO format packages.
- **OfficeIMO:** `OfficeIMO.Rtf`, `OfficeIMO.Markdown`, and `OfficeIMO.Core` own parsing, semantic mapping, image export hooks, and loss reports.

See the [complete OfficeIMO package map](https://github.com/EvotecIT/OfficeIMO/blob/master/README.md) for related formats and conversion paths.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 2 | 0 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Rtf.Markdown` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
