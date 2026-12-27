# OfficeIMO.Word.OpenDocument

`OfficeIMO.Word.OpenDocument` converts between the OfficeIMO Word and ODT object models: `ToOdt`/`SaveAsOdt` with `WordOdtExportOptions` in one direction, `ToWord`/`SaveAsWord` with `OdtWordExportOptions` in the other. Conversion is explicit and returns a feature-mapping report so callers can inspect approximated, skipped, or unsupported source features.

```csharp
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;
using OfficeIMO.OpenDocument;
using OfficeIMO;

using WordDocument word = WordDocument.Load("input.docx");
OfficeConversionReport report = null!;
using OdtDocument odt = word.ToOdt(new() { OnReport = r => report = r });
odt.Save("output.odt");

// The report is an OdfConversionReport with per-feature mappings.
foreach (OdfConversionMapping mapping in ((OdfConversionReport)report).Mappings) {
    Console.WriteLine($"{mapping.Feature}: {mapping.Status} ({mapping.Count})");
}
```

The adapter maps ordered body blocks, headings, paragraphs, alignment, indentation, spacing, shading, font family, common run formatting, hyperlinks, lists, tables and merges, embedded inline images, page layout, page breaks, bookmarks, default and first-page headers and footers, even-page Word headers and footers to ODT left-page variants, and body footnotes and endnotes. Word-to-ODT conversion takes the page layout, headers and footers of the first section. ODT-to-Word conversion carries every page style. When ODT defines only one alternate story in a first-page or left-page pair, the missing story uses its default header or footer. Body notes retain their kind, inline reference order, and plain paragraph text through DOCX conversion. Bare Word `PAGE`, `NUMPAGES`, `DATE`, and `TIME` simple fields map to native ODT fields with cached display text, and the same basic ODT fields map back to Word. Mixed ODT text, spans, hyperlinks, images, fields, bookmarks, and note references are consumed in document order. Nested inline markup without an exact typed mapping is flattened with an explicit `inline-formatting` approximation.

ODT table cells retain paragraphs, headings, lists, and nested tables in source order when converted to Word. Paragraph formatting resolves family defaults after authored styles. `OdtWordExportOptions.MaxTableRows`, `MaxTableColumns`, `MaxTableCells`, `MaxTableTextCharacters`, and `MaxTableDepth` reject excessive expansion before logical content inspection or target allocation. The cell and text budgets include repeated nested tables across the whole document. The text budget defaults to 16,000,000 characters; raise limits explicitly for trusted larger workloads. ODT-to-Word image copies share a 64 MiB aggregate `MaxTotalImageBytes` limit across body, tables, and headers/footers. Images beyond the limit are skipped and reported as conversion loss; raise the limit for trusted documents when every image must be retained.

ODT body and cell lists preserve unnumbered headers, continuation paragraphs within an item, and separate list boundaries. Ordered levels map decimal, Roman and alphabetic counters with literal prefixes, suffixes and tab, space or empty separators. An explicit reference can resume an earlier list in the same body or cell. Implicit continuation uses only the preceding list and requires matching style and depth. Item restarts begin a new Word numbering sequence. When the next counter exceeds 2,147,483,647, conversion reports the loss and restarts at one. If a formatted label exceeds the Word marker limit, conversion reports the loss and uses decimal numbering from that item. When the combined labels in the body and tables exceed 4,194,304 characters, the remaining items keep their text without numbering and conversion reports the loss. The reverse conversion retains the displayed starting number of each sequence. Item style overrides, items without a direct paragraph or heading, unresolved continuations, unsupported formats and composite counter patterns produce approximation reports and fail strict conversion. Heading levels beyond Word's nine outline levels are also reported as approximated, including headings inside cells.

ODT-to-Word conversion also keeps text that Word stores differently:

- Tables, lists and sections in headers and footers become Word tables, lists and paragraphs.
- Tables of contents, indexes and bibliographies keep their stored entries as text that Word does not update. Numbered paragraphs become list items.
- Text boxes become Word text boxes with their size, place, wrapping, fill, border and formatted content, including lists and tables. A box that holds drawings, notes, comments or another box, or is anchored to a page after the first, joins the line as text.
- Shapes anchored to a page are placed in the text where the ODT stores them. Text inside a shape, or stored under an image, gets lines of its own in the paragraph.
- Comments become Word comments on the whole paragraph, with their author and date. Word has no comments in headers and footers, so comments there are reported as omitted.
- Formulas become Word equations, and ruby text becomes Word ruby text. ODT-to-PDF output shows the ruby text in parentheses after its base.
- Lists and tables in footnotes and endnotes become lines of text, with a marker for each list item and tabs between table cells.
- A paragraph or table that names another page style starts a Word section with the size, margins, borders, headers, footers and page number of that style. A page style that hands over to another one after its first page becomes a section with its own first page.
- Pictures inside text boxes are kept with the text of the box, and a table that starts a new page still does.
- Form controls show their current value or label as text.
- Hidden sections, hidden paragraphs, hidden text and text styles that hide text become Word hidden text. Scripts are left out and reported.

Both directions keep how a document looks:

- Paragraph and character formatting, including the named styles a document uses, tab stops, borders, line spacing and pagination. A converted ODT uses its own default font, size and spacing in Word instead of those of Word's template.
- Table column widths, alignment, cell borders, fills and margins, row heights and repeated heading rows. An ODT table without any formatting gets Word's plain grid.
- The page color of the first page style, which Word has once for the whole document, and the look LibreOffice gives headings and links without a style.
- List indents and bullets, numbers that show outer levels such as `1.2`, and numbered headings.
- The size and position of floating pictures, their titles and descriptions, and the header and footer distance.

DOCX-to-ODT conversion writes charts as pictures whose description lists the data, and comments as ODT comments.

These are not converted: page layout of later Word sections, a different paper size for the pages after the first one of an ODT page style, text columns, vertical text and diagonal borders in cells, cell spacing, the position of floating tables, and drop caps.

DOCX-to-ODT conversion keeps nested tables, and tables in the mapped headers and footers. It writes equations as text on one line, such as `(a)/(b)`, and reports them as approximated; strict loss policies reject that projection.

The report calls out omitted table details and text wrapping around pictures as well as tracked changes, section-specific layout, later-section or inactive alternate headers and footers, page-number restarts, unsupported field instructions or properties, charts that cannot be drawn, content controls, and other source features that cannot be represented directly. ODT header and footer content marked `style:display="false"` remains hidden in Word and is reported as skipped content. First-page header/footer stories require ODF 1.4 for both package and flat XML output. Unsupported fields retain cached display text where available and report `fields` loss; lost direct formatting on Word field results is reported separately. Note body formatting is flattened with an explicit approximation; multiple ODT note-body paragraphs become one Word note paragraph. Custom Word marks and ODT citation labels are replaced by automatic numbering. Direct Word anchor formatting and styled, linked, or paragraph-formatted ODT references are reported as approximated when replaced by the destination's default reference. Authored Word note numbering, placement, and customized separators are reported as approximated because this conversion does not carry them into ODT. Repeated Word references to one note, ODT note numbering, placement or separators that differ from the usual ones, notes in headers or footers, images and other nontext content of note bodies, and block content inside Word notes are reported as unsupported. Use `ToOdtAsync` or `ToWordAsync` for evidence-bearing conversion, and set the options' `LossPolicy` to `OfficeLossPolicy.Fail` for strict workflows.

## Install

```sh
dotnet add package OfficeIMO.Word.OpenDocument
```

## Page images

Page images of ODT documents come from `OfficeIMO.OpenDocument.Odt.Pdf`, which renders through the Word PDF engine. This package has no rendering dependency.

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

The complete rows for `OfficeIMO.Word.OpenDocument` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
