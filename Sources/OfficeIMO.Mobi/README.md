# OfficeIMO.Mobi

Read unencrypted PalmDOC, Mobipocket and Kindle Format 8 ebooks, including
HUFF/CDIC-compressed books. The reader selects KF8 in dual-format files and
carries linked CSS, static SVG, embedded fonts and fixed-layout metadata into
EPUB. Write standalone, unencrypted AZW3 from EPUB for USB delivery.

Install the package from NuGet.

```sh
dotnet add package OfficeIMO.Mobi
```

```csharp
using OfficeIMO.Epub;
using OfficeIMO.Mobi;

MobiDocument book = MobiDocument.Load("book.azw3");
EpubPublication epub = book.ToEpub(new EpubConversionOptions {
    OnReport = report => Console.WriteLine($"{report.Diagnostics.Count} diagnostics")
});
epub.Save("book.epub");
```

DRM-protected input is refused. The report's diagnostics list source features
that cannot be carried forward.

`OfficeIMO.Reader.All` supplies the rich Reader projection. Workflows and the CLI
can write EPUB, PDF, HTML or Markdown.

```sh
officeimo convert book.mobi book.pdf
```

To create an AZW3, load the EPUB with its chapter markup and resources and call `SaveAsAzw3`.

```csharp
using OfficeIMO.Epub;
using OfficeIMO.Mobi;

EpubDocument epub = EpubDocument.Load("book.epub", new EpubLoadOptions { IncludeRawHtml = true, IncludeResourceData = true });
OfficeIMO.OfficeConversionReport report = epub.SaveAsAzw3("book.azw3");
```

The report lists conversion losses. Set `LossPolicy = OfficeLossPolicy.Fail` on `EpubAzw3ExportOptions` to reject a
conversion with reported loss before any bytes are written.

```sh
officeimo convert book.epub book.azw3
officeimo convert manuscript.md manuscript.azw3
```

PowerShell uses `Convert-OfficeDocument -Path book.epub -OutputPath book.azw3`.
For MCP, call `officeimo_convert` with `format: "azw3"` and an `.azw3` output
path. DOCX, Markdown and HTML can use the same AZW3 destination.

The Reader preset handles PalmDOC `.pdb` and Mobipocket `.prc` files by default.
Application handlers registered for either extension take precedence. MOBI
imports check the Palm database signature before reading text.

[Supported features and limits](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Mobi/SUPPORT.md)
