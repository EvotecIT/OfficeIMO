# OfficeIMO.Reader.DjVu

Project native DjVu stored text, word geometry, source pages, outlines, and optional page images into the shared Reader contract. The adapter uses `OfficeIMO.DjVu` in process.

## Install

```sh
dotnet add package OfficeIMO.Reader.DjVu
```

```xml
<ProjectReference Include="../OfficeIMO/OfficeIMO.Reader.DjVu/OfficeIMO.Reader.DjVu.csproj" />
```

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.DjVu;

var reader = new OfficeDocumentReaderBuilder()
    .AddDjVuHandler(new ReaderDjVuOptions {
        ImageMode = ReaderDjVuImageMode.MissingTextPages
    })
    .Build();
var result = reader.ReadDocument("book.djvu");
Console.WriteLine(result.Kind); // DjVu
```

`OfficeIMO.Reader.All` registers this handler with its default text-only policy. `ImageMode.None` avoids decoding images. `MissingTextPages` emits PNG assets for absent or empty text; `AllPages` emits every selected page. Assets default to 150 DPI and have per-page and aggregate limits. `PageNumbers` controls selection and order, preserving each native source page number. `ReaderOptions.LayoutTimeout` bounds the time spent rendering and PNG-encoding page images across one read; stored-text extraction is not counted. It throws `OfficeImageExportTimeoutException` when exceeded; a shorter `RenderOptions.RenderTimeout` still applies to each page. Text-only reads ignore it.

Stored text retains UTF-16 offsets, rotated geometry in PDF points, source identity, and the primary input hash. Its historical OCR engine is unknown, so the adapter does not invent recognition provenance. Absent and empty text produce explicit OCR candidates; corrupt text produces a parsing diagnostic. Executing OCR requires the separate Reader OCR contract and an explicitly supplied engine.

`ReadOptions.MaxTextCharacters` also bounds the aggregate text retained in projected word and paragraph blocks across the selected pages. The adapter checks this limit before copying each word, including overlapping text zones. Exceeding it raises `ReaderResourceLimitException` for both rich-document and chunk-only reads.

Reader stream ingestion follows the shared Reader convention: seekable input is read from the beginning and its original position is restored; non-seekable input is read from its current position. Streams remain open. The native `DjVuDocument.Load(Stream)` API instead reads from the current position for both stream kinds.

DjVu uses `ReaderInputKind.DjVu` (`28`) and transport schema v12. Older schemas remain available for their supported input kinds. The [native support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.DjVu/SUPPORT.md) defines the codec and indirect-document limits.

