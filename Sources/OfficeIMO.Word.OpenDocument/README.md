# OfficeIMO.Word.OpenDocument

`OfficeIMO.Word.OpenDocument` converts between the OfficeIMO Word and ODT object models. Conversion is explicit and returns a feature-mapping report so callers can inspect approximated, skipped, or unsupported source features.

```csharp
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;
using OfficeIMO.OpenDocument;

using WordDocument word = WordDocument.Load("input.docx");
OfficeConversionReport report = null!;
using OdtDocument odt = word.ToOpenDocument(new() { OnReport = r => report = r });
odt.Save("output.odt");

// The report is an OdfConversionReport with per-feature mappings.
foreach (OdfConversionMapping mapping in ((OdfConversionReport)report).Mappings) {
    Console.WriteLine($"{mapping.Feature}: {mapping.Status} ({mapping.Count})");
}
```

The adapter maps ordered body blocks, headings, paragraphs, alignment, indentation, spacing, shading, font family, common run formatting, hyperlinks, lists, tables and merges, embedded inline images, page layout, page breaks, bookmarks, default and first-page headers and footers, even-page Word headers and footers to ODT left-page variants, and body footnotes and endnotes. The header and footer mapping uses the first Word section and the first ODT master page. When ODT defines only one alternate story in a first-page or left-page pair, the missing story uses its default header or footer. Body notes retain their kind, inline reference order, and plain paragraph text through DOCX conversion. Bare Word `PAGE`, `NUMPAGES`, `DATE`, and `TIME` simple fields map to native ODT fields with cached display text, and the same basic ODT fields map back to Word. Mixed ODT text, spans, hyperlinks, images, fields, bookmarks, and note references are consumed in document order. Nested inline markup without an exact typed mapping is flattened with an explicit `inline-formatting` approximation.

ODT table cells retain paragraphs, headings, lists, and nested tables in source order when converted to Word. Paragraph formatting resolves family defaults after authored styles. `WordOpenDocumentConversionOptions.MaxTableRows`, `MaxTableColumns`, `MaxTableCells`, `MaxTableTextCharacters`, and `MaxTableDepth` reject excessive expansion before logical content inspection or target allocation. The cell and text budgets include repeated nested tables across the whole document. The text budget defaults to 16,000,000 characters; raise limits explicitly for trusted larger workloads. ODT-to-Word image copies share a 64 MiB aggregate `MaxTotalImageBytes` limit across body, tables, and headers/footers. Images beyond the limit are skipped and reported as conversion loss; raise the limit for trusted documents when every image must be retained.

ODT body and cell lists preserve unnumbered headers, continuation paragraphs within an item, and separate list boundaries. Ordered levels map decimal, Roman and alphabetic counters with literal prefixes, suffixes and tab, space or empty separators. An explicit reference can resume an earlier list in the same body or cell. Implicit continuation uses only the preceding list and requires matching style and depth. Item restarts begin a new Word numbering sequence. When the next counter exceeds 2,147,483,647, conversion reports the loss and restarts at one. If a formatted label exceeds the Word marker limit, conversion reports the loss and uses decimal numbering from that item. When the combined labels in the body and tables exceed 4,194,304 characters, the remaining items keep their text without numbering and conversion reports the loss. The reverse conversion retains the displayed starting number of each sequence. Item style overrides, items without a direct paragraph or heading, unresolved continuations, unsupported formats and composite counter patterns produce approximation reports and fail strict conversion. Heading levels beyond Word's nine outline levels are also reported as approximated, including headings inside cells.

DOCX-to-ODT conversion reports omitted nested tables as unsupported; strict loss policies reject that projection.

The report calls out omitted table and image-layout details as well as tracked changes, section-specific layout, later-section or inactive alternate headers and footers, page-number restarts, header/footer tables and other nonparagraph blocks, unsupported field instructions or properties, charts, content controls, and other source features that cannot be represented directly. ODT header and footer content marked `style:display="false"` remains hidden in Word and is reported as skipped content. First-page header/footer stories require ODF 1.4 for both package and flat XML output. Unsupported fields retain cached display text where available and report `fields` loss; lost direct formatting on Word field results is reported separately. Note body formatting and named paragraph styles are flattened with an explicit approximation; multiple ODT note-body paragraphs become one Word note paragraph. Custom Word marks and ODT citation labels are replaced by automatic numbering. Direct Word anchor formatting and styled, linked, or paragraph-formatted ODT references are reported as approximated when replaced by the destination's default reference. Authored Word note numbering, placement, and customized separators are reported as approximated because this conversion does not carry them into ODT. Repeated Word references to one note, ODT note configuration, notes in headers or footers, nested image or other nontext note body content, and block content inside Word notes are reported as unsupported. Use `ToOpenDocumentAsync` or `ToWordAsync` for evidence-bearing conversion, and set the options' `LossPolicy` to `OfficeLossPolicy.Fail` for strict workflows.

## Install

```sh
dotnet add package OfficeIMO.Word.OpenDocument
```

## Page images

The adapter renders ODT through its existing visual owner, retaining source conversion diagnostics. `ToImages`/`ToImagesAsync` return rich encoded results; `SaveAsImages`/`SaveAsImagesAsync` save them with shared limits, cancellation and file-conflict policy.

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;

using var source = OdtDocument.Load("input.odt");
var options = new WordImageExportOptions { Format = OfficeImageExportFormat.Png, Scale = 1.5 };
IReadOnlyList<OfficeImageExportResult> images = source.ToImages(options);
OfficeConversionReport saved = await source.SaveAsImagesAsync("pages", options);
```

See the [shared image options, selection and diagnostics](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.image-export.md).

## Dependency footprint

- **External:** None.
- **OfficeIMO:** `OfficeIMO.Word` and `OfficeIMO.OpenDocument`; the adapter only owns feature mapping and fidelity reports.

See the [complete OfficeIMO package map](https://github.com/EvotecIT/OfficeIMO/blob/master/README.md) for related formats and conversion paths.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 0 | 2 | 0 | 0 | 0 | 0 |
| Export | 0 | 5 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Word.OpenDocument` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
