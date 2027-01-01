# OfficeIMO.Word.Pdf - Word/PDF conversion

[![nuget version](https://img.shields.io/nuget/v/OfficeIMO.Word.Pdf)](https://www.nuget.org/packages/OfficeIMO.Word.Pdf)
[![nuget downloads](https://img.shields.io/nuget/dt/OfficeIMO.Word.Pdf?label=nuget%20downloads)](https://www.nuget.org/packages/OfficeIMO.Word.Pdf)

Word-to-PDF conversion and paginated page images live in this adapter. It references the Word and PDF engines. [PDF-to-Word reconstruction](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Pdf.Word/README.md) lives in `OfficeIMO.Pdf.Word`.

Tables retain their source borders, fills, alignment, margins and header rules,
including theme-backed colors. A familiar Word style ID does not select a PDF
presentation preset. `WordImageExportOptions.LayoutOptions` uses the same source
layout as PDF export. Set `PdfOptions.DefaultTableStyle` explicitly to style
otherwise unstyled tables during conversion.

## Legacy DOC to PDF

Load binary DOC with the normal Word lifecycle, then convert the source document. Set `LossPolicy = OfficeLossPolicy.Fail` on the load options to reject known import loss before PDF rendering:

```csharp
using OfficeIMO;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;

using var document = WordDocument.Load("archive.doc", new WordLoadOptions { LossPolicy = OfficeLossPolicy.Fail });
OfficeConversionReport report = document.SaveAsPdf("archive.pdf");
foreach (OfficeDiagnostic finding in report.Diagnostics)
    Console.WriteLine($"{finding.Code}: {finding.Message}");
```

`OfficeConverter.Convert` combines source-load and PDF findings in one report. `LossPolicy = OfficeLossPolicy.Fail` in its conversion options rejects either stage before publication. Catch `OfficeConversionException` to inspect a rejected conversion's report.

## Install

```powershell
dotnet add package OfficeIMO.Word.Pdf
```

## Quick start

```csharp
using OfficeIMO;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;

using var document = WordDocument.Create("report.docx");
document.AddParagraph("PDF export").Style = WordParagraphStyle.Heading1;
document.AddParagraph("This document is exported through OfficeIMO.Pdf.");

document.SaveAsPdf("report.pdf");
```

## Examples

### Word for Windows and Word for Mac

Word for Windows and Word for Mac export slightly different PDF pages from the
same document. Both place text, borders and shading on a device grid, but the
grid is 1/600 inch on Windows and 1/300 inch on the Mac, and the markup pane
beside commented pages has different sizes and labels. By default an export
follows Word for Mac on macOS and Word for Windows on every other system.
Choose one to get the same pages everywhere:

```csharp
document.SaveAsPdf("report.pdf", new WordPdfExportOptions {
    WordEdition = WordPdfWordEdition.WordForWindows
});
```

Painted font sizes are whole grid steps, as in Word: 11 point text is written
as 11.04. Line breaks and page breaks use the document's own sizes.

### Comments and tracked changes

PDF export shows review markup the way Word's own PDF export does. When a
document has comments, each page is scaled down beside a markup pane: every
comment gets a balloon labelled `Commented [initials#]`, with replies below
their comment, a dotted connector to the commented text, and the commented
text tinted in the reviewer's colour. Resolved comments are faded. Tracked
insertions are underlined and deletions struck through in the reviewer's
colour, and a change bar in the left margin marks each revised line.
Documents without comments or revisions are unaffected.

`WordPdfExportOptions.Markup` picks the view:

| View | Result |
| --- | --- |
| `AllMarkup` (default) | Markup pane with comment balloons, revisions in the text, change bars |
| `Inline` | Revisions in the text and change bars, no pane; comments left out |
| `Final` | Revisions applied and comments left out |

```csharp
document.SaveAsPdf("final.pdf", new WordPdfExportOptions {
    Markup = WordPdfMarkupView.Final
});
```

The conversion report includes `tracked-revisions-projected` only when Final
omits revisions from a document that has tracked changes, with the number of
insertions, deletions and formatting changes. The other views draw tracked
formatting changes with their new formatting and report them as
`tracked-formatting-changes-not-shown`. The pane shows comments on body text;
comments in headers, footers and notes, and all comments in the other views,
are left out and reported as `comments-omitted` with their number. When the
balloons on a page are taller than the pane, their text is drawn smaller so
they all fit.

Equations are set as mathematics, inline on the baseline of their line or as
display equations. Their text can be extracted, with variables as mathematical
italic characters, and tagged output gives each one alternative text. Long
equations wrap where Word wraps them, also inside brackets that are wider than
the line. Each part keeps its own color. Equations in headers, footers, notes
and hyperlinks are set the same way. Word lets some equations run past the edge
of the page, such as a long list of arguments or a wide root. The PDF breaks or
shrinks those, so that they stay readable.

Typesetting needs an installed math font: the one the document names, when the
resource policy allows document fonts, or another such as Cambria Math or STIX
Two Math. Without one, or with a policy that uses no installed fonts such as
`PdfResourcePolicy.CreatePortableDeterministic()`, equations are written as
linear text such as `x=(-b±sqrt(b^(2)-4ac))/(2a)`. Equations that a shown
revision changes in part and those beside text boxes are always written that
way, and so are equations with characters the math font lacks or with a matrix
of more than 10,000 cells. The export reports `native-equation-linear-text`
with their number.

### Export with page and metadata options

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;

using var document = WordDocument.Load("proposal.docx");

var options = new WordPdfExportOptions {
    Orientation = OfficePageOrientation.Portrait,
    Margins = OfficeInsets.Uniform(OfficeIMO.OfficeLength.Centimeters(1.5)),
    PdfOptions = { Properties = { Title = "Customer proposal", Author = "Evotec" } },
    IncludePageNumbers = true,
    PageNumberFormat = "Page {current} of {total}"
};

document.SaveAsPdf("proposal.pdf", options);
```

### Field results

PDF export shows fields in the body as Word prints them: `PAGE`, `NUMPAGES`, `SECTION`, `SECTIONPAGES`, `PAGEREF`, `REF`, `SEQ` and `IF` fields get their current result with its number or text format. The document itself does not change. Set `KeepCachedFieldResults` to show the results stored in the document instead:

```csharp
document.SaveAsPdf("report.pdf", new WordPdfExportOptions { KeepCachedFieldResults = true });
```

A field keeps its stored result when the new one is not certain or is empty. That covers locked fields, bookmarks that are missing, empty or hold more than plain text, unknown switches, paragraph numbers (`REF \r`), an `IF` with a page number in it, `SECTIONPAGES` in a section that shares a page with another one, and words such as "above" or "second" in text that is not English. The report lists such fields as information, except locked ones. Page numbers also stay as stored, without a report, where their section has a number format that export does not write, such as `01`. Other kinds, such as formulas, `AUTHOR` and `MERGEFIELD`, and fields in notes show their stored result.

`DATE` and `TIME` fields show their stored result too. To refresh them for the PDF, in notes as well, set `DateTimeFields`:

```csharp
using OfficeIMO;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;

using var document = WordDocument.Load("report.docx");
document.SaveAsPdf("report.pdf", new WordPdfExportOptions {
    DateTimeFields = WordDateTimeFieldMode.Refresh
});
```

`DATE` and `TIME` use the current local clock during the refresh. Set `CurrentDateTime` on the export options when the export needs a fixed value. The refresh applies to the rendered copy; it does not change the Word document or the `.docx` file. `CREATEDATE` and `SAVEDATE` continue to use their cached results unless explicitly refreshed through the general Word field API.

Fields that display text need a cached result unless PDF export calculates them. When a recognized display field has no stored result, export reports `NativeFieldResultUnavailable` with warning severity and `LossKind = Omission`, so the conversion report's `HasLoss` is `true`. Explicitly stored empty results remain empty unless PDF export calculates the field. Hidden fields and instructions that produce no display text do not add this warning.

### Word-to-PDF layout

When a document turns on automatic hyphenation, words break by the language of their run, following the consecutive-line limit, the hyphenation zone, the rule for words in capitals and paragraphs that opt out. English (United States) and German have patterns; text in other languages is not hyphenated and is reported as `automatic-hyphenation-unavailable` with those languages. Documents in the current Word mode use a fixed quarter-inch zone, as Word does; the stored zone applies to documents in compatibility mode. Word has its own dictionaries, so it breaks some words at a different syllable. An added hyphen is stored as a soft hyphen, not as a character of the text: searching the PDF finds the whole word, and `PdfTextLayoutOptions.JoinSoftHyphensAcrossLines` joins it in extracted text.

Sections can align their pages to the top, center or bottom, or spread their paragraphs over the page. As in Word, a page with footnotes is neither centered nor moved to the bottom. Paragraphs in justified sections with several columns keep their own spacing, which is reported as `content-approximated`.

Page borders follow each section's sides, colors, widths, distances from the page or the text, and first-page rules. All line styles are drawn: single, compound, dotted, dashed, wavy and 3-D lines, with their shadows. Of the art borders, the plain geometric ones are drawn (the dashes, dots, squares, lines and wide lines, the checked bar, the checkers and the gray diamonds). Art borders made of pictures, such as apples or stars, are drawn as a thin line and reported as `content-approximated` with their names.

Line numbers follow a section's start, interval, distance, restart rule and the "line number" style. Tables, notes, text boxes, headers and footers are not counted, and neither are paragraphs that suppress line numbers.

Inline date pickers, drop-down lists and combo boxes retain their position among text in body paragraphs and table-cell paragraphs. Date pickers become editable PDF text fields; list and combo controls become editable PDF choice fields. Cached display runs retain their effective fonts, sizes, colors and ordinary line wrapping. The initial appearance uses that cached text, while the field keeps its logical date value or selected option. A missing date or choice cache can use the current logical display value. Combo boxes accept typed text, and a prompt or other text that is none of the choices leaves the field without a selected item. A list without items keeps its text and gets no field. Wrapped controls can have several widgets belonging to one logical field. Filling the field replaces its cached appearance without leaving the original text underneath. A control with an effective run highlight or background retains static text and reports `NativeInlineControlBackgroundStatic`: its background must paint beneath surrounding paragraph glyphs, while PDF widgets paint above page content.

Inline checkboxes retain their source position and line metrics. Their current appearance uses the cached glyph; the opposite state uses the declared checked or unchecked glyph and font when those can be represented by the available PDF fonts. Editing a PDF checkbox retains its fixed widget rectangle. The alternate glyph's measured paint, including overhangs and negative bearings, fits inside that rectangle without reflowing surrounding text. Its baseline stays fixed when the ink can fit around that baseline; a glyph extending across a baseline at the rectangle's edge moves inside the rectangle so it remains visible. An unavailable state uses the standard checkbox appearance and reports `NativeCheckBoxGlyphAppearanceUnavailable`. Font substitution can change the glyph's appearance or dimensions. Check boxes stored as symbols of Wingdings, Webdings or Symbol, and controls beside an equation, keep their place in the line too. Controls without a usable source run or display value and controls containing complex fields or equations retain the existing fallback paths. Checkboxes without cached content retain the standalone editable-field fallback. Controls in headers and footers are editable too, with one field for all pages that show the same header or footer. They stay static text in tagged files, in files made for a compliance profile, and where the export options set the font or alignment of headers and footers. This mapping does not make every Word content-control kind an editable PDF field.

Table borders follow the Word style and direct cell settings: `nil` suppresses a shared edge while `none` yields to the opposing border. Set `DefaultTableBorders = true` only when you want a fallback grid on otherwise borderless tables.

Collapsed borders and authored cell margins contribute to row spacing and page or column fitting. Ordinary flow tables clear their leading and trailing border paint; continued rows use the border clearance at their new frame, and repeated headers retain their source spacing. The text of a vertically merged cell fills the cell's part of each page or column and goes on beside the rows of the next one, also in tables that hold other tables. Short centered or bottom-aligned text stays together on the page where the cell starts.

In Word 2013 and later layout, a table with repeated header rows keeps those rows with the first fragment of the following row that can legally start a page. A long row splits instead of moving to the next page as a whole, and the header is never left alone at the bottom of a page. The same applies to tables that hold nested tables or other blocks. In earlier compatibility modes and native DOC, plain tables keep the header with the whole first row, and tables that hold other blocks can leave the header at the end of a page, as Word does, and repeat it on the next. The header rows of a nested table are not repeated when the nested table is split. When a row is too tall for one page, the header is repeated above each part of it. A page without room for the header and a part that follows the paragraph rules of the row shows the part alone, as in Word. On a page too short for all rules, a cell paragraph is separated from the next one before a single line is left behind.

Shaded headings paint their paragraph fill behind the heading lines, between the paragraph indents, and keep their outline entry, tag, links and keep-with-next behaviour.

Set `cell.TextDirection` to `WordTextDirection.TopToBottomRightToLeft` or `WordTextDirection.BottomToTopLeftToRight` to export Latin cell text with a quarter turn. Borders and padding retain their physical page axes, and inline pictures remain upright at their authored size. Automatic turned text rows use paragraph-mark size and line spacing instead of increasing their height with the visible run font; exact row heights retain their source box. Automatic column widths use the visible text's cross-axis line box. A turned cell's text, objects and links are consumed on its first row fragment when a neighboring cell continues onto another page. Flow, column and canvas tables share the resolved text shrink scale.

East Asian vertical glyph layout and exact automatic sizing for cells with hidden end marks or embedded objects remain outside the qualified mapping. Font metrics and source compatibility settings can still affect absolute cell geometry.

Inline pictures in table cells retain their position among the paragraph's text, including multiple pictures in one run. Their authored display dimensions and alternative descriptions pass to the shared PDF layout; exact-height lines can clip them. Mixed picture runs retain visible text, and hidden runs suppress their pictures in body content, tables, headers and footers. Nested-table frames use the bounded inline-table profile below.

Picture crops, rotation and horizontal or vertical mirroring pass through the shared PDF image style in body paragraphs, table cells, headers and footers. Supported inline pictures in footnote and endnote paragraphs use the same image-style projection. Supported floating pictures retain those transforms at their resolved page anchors. Crop coordinates select the source image before the display transform; the authored layout box continues to determine line and table spacing. Negative crop outsets and collapsed source rectangles report `NativeImageCropApproximated` and fit the complete source to the authored frame. Floating pictures inside notes and unsupported drawing effects remain outside the supported note profile.

SVG pictures, stored with an `asvg:svgBlip` part beside their PNG fallback, are drawn as PDF vector content at their placed size with the same crop and transforms. Each distinct drawing is written once and shared by its placements. An SVG part the PDF writer cannot read exports the stored PNG fallback, and SVG paint the vector writer cannot express is rasterized at the placed size; both report `svg-image-raster-fallback`. Pictures with a click hyperlink keep it as a PDF link over the picture frame, whether inline, placed in document flow or floating at their anchor.

Ordinary inline DrawingML pictures in body paragraphs retain their authored display frame, including pictures wider or taller than the text area and image-only paragraphs. Paragraph alignment and surrounding text determine placement; the page boundary clips paint outside the page. A tall picture line can move to a fresh page or column, where a picture taller than the available frame retains its size. Exact-height body lines clip the picture paint to their paragraph segment without applying that picture clip to adjacent text. Inline charts are cut the same way. Shapes, groups and text boxes show whole above an exact-height line, as in Word, and old-style VML shapes hang down from its top unless their anchor is locked. In a table cell, every object is cut at the cell, and VML shapes stand on the line there. Pictures in table cells, text boxes, picture content controls, equation paragraphs and running stories retain their separate sizing and fallback paths.

Ordinary mixed-text running paragraphs retain inline picture order and the text baseline. Exact-height lines clip DrawingML picture paint to the paragraph fragment, without clipping the following text or changing the image's nominal dimensions. Supported rectangular inline VML pictures retain their full paint on the same line. Image carriers can therefore paint differently even in documents with the same compatibility mode. Grouped, floating, cropped or effected VML and VML inside cells or text boxes retain their existing fallback profile.

Ordinary underlining includes spaces between words. Word's explicit *underline words only* style continues to leave those spaces clear.

Word positional tabs retain left, center and right alignment relative to margins or paragraph indents, including running headers and footers with page fields. Center and right tabs align the complete field up to the next tab or line break, including spaces and formatting changes, so labels such as `Footer Right` stay aligned as a phrase.

Custom tab stops combine document paragraph defaults, paragraph styles, numbering levels and direct formatting. A more specific declaration replaces the alignment and leader at the same position; a clear suppresses the inherited stop. Direct paragraph numbering supplies its level's tabs before paragraph styles; inherited numbering supplies them after the style declarations. Body, table-cell, note and running-story paragraphs use the same effective tab resolution.

Effective bar tabs draw vertical rules at their source positions without advancing text. Supported paragraph flow retains rules in body text, headings, table cells, notes and running stories, including empty paragraph marks. Rules use each line's resolved height and applied paragraph spacing. Native vertical endpoints and device rounding remain approximate and report `NativeParagraphBarTabApproximated`. Content projections that omit an effective rule report `NativeParagraphBarTabOmitted` as omission loss. Cleared declarations and bars replaced by a higher-priority tab produce neither paint nor a bar-loss warning.

Explicit paragraph tab stops retain their source positions when a hanging first line starts before the continuation indent. Stops at or before the continuation text frame remain available while they are ahead of the current cursor; following lines skip stops they have already passed. This applies to body, note and table-cell paragraphs. A hanging indent also supplies an implicit stop at the continuation text origin. Older compatibility layout suppresses that stop when `DoNotUseIndentAsNumberingTabStop` (`noTabHangInd`) is enabled; Word 2013-or-later layout ignores the stored flag. Default tab intervals retain their separate behavior.

Word text extraction honors `xml:space`: leading and trailing XML whitespace is significant only when the text node declares `preserve`. PDF export omits insignificant text-node edges. Internal spaces, non-breaking spaces, explicit tabs and line breaks retain their meaning in the Word model. Reading text and exporting PDF leave the source XML unchanged; text authored through the Word APIs preserves supplied spaces. PDF export preserves source-significant spaces by default; explicit whitespace options can select a different policy.

Font sizes preserve half-point values, including 10.5 pt. When the run and its styles omit a size, conversion honors the document default. An existing `docDefaults` element without a size uses Word's 10 pt fallback; a document without `docDefaults` uses 12 pt. OfficeIMO-created documents declare an 11 pt default and retain that size.

Each text run resolves its font through its own formatting, character style, paragraph style, table style, and document defaults. A preceding run's explicit font does not change the font of an unformatted sibling. This also applies to source page fields in headers and footers.

Document-wide bold, italic, underline, strikethrough, capitalization, baseline and text-color defaults apply when higher-priority formatting does not declare a value. Direct formatting and style resets, including automatic text color, stop that inheritance. Small capitals retain full-size original capitals and smaller capitals for lowercase text, including styled body text, table cells and running headers or footers. Their effective sizes participate in wrapping and hyperlink placement.

Supplying an empty `PdfCreateOptions` object, metadata, or header/footer presentation settings preserves the document's inherited body font and size. Registering a reusable named font family makes it available to matching text without selecting a different body font. Generated headers and page numbers retain their explicitly selected fonts, including when the body embeds a font with the same standard-font alias. Explicit PDF body-font and default-size assignments retain their precedence. Rendering profiles keep the same distinction between document typography and presentation overrides.

Run character width (`w:w`) and tracking (`w:spacing`) flow through document,
table, paragraph and character styles, with direct formatting and explicit resets
taking precedence. Body text, list markers, table cells, hyperlinks and header/footer
paragraphs, including generated page fields, retain the effective values. Width scaling preserves font height;
tracking remains an advance in page points. Font substitution can still change
exact line endings and glyph appearance.

Table cells with Fit Text (`w:tcFitText`) fill the cell's text width line by line
without changing font height: longer lines are condensed with character width
scaling and shorter lines are spread with character spacing, replacing any authored
character width and spacing on those lines. Lines ending in Hebrew, Arabic or another
connected script are widened with character width scaling so their letters stay joined,
and so is a line with a single visible character.
Each visible paragraph in the cell fits on its own. Lines containing tabs or inline
objects keep their authored layout. Text beside a nested table fits the same way,
while the nested cells follow their own setting.

Run kerning (`w:kern`) inherits through document, paragraph, character, and table styles. A positive minimum font size enables kerning at that size and above; zero disables it. Compatible Latin text runs retain pair kerning across color and link changes in paragraphs, table cells, headers, and footers. Font or size changes, disabled kerning, and text separators end that boundary. Numbering labels retain their unkerned advances, including labels with a numbering-level or paragraph-mark kerning setting. Their measurement and rendering use the same feature settings.

### Preserve document fonts

Balanced conversion embeds subsets of installed document fonts by default. Word, Excel and PowerPoint use the same policy. On macOS, discovery includes fonts supplied by installed Microsoft Office applications. Missing Calibri and Cambria prefer Carlito and Caladea; Arial, Times New Roman and Courier New prefer the corresponding Liberation family. Aptos uses a close installed sans-serif alternative. Further installed alternatives precede the final PDF standard-font fallback. Substitution diagnostics name the requested and selected families; compatible-family selection expresses intent, not proof of identical font-version metrics.

The Word font table can declare alternate names through `w:altName`. When the requested family is unavailable, conversion first tries the complete alternate value as a literal family name, as Word does, including commas or backslashes in that name. If that family is unavailable, parsed alternate candidates retain their declared order before the general substitution policy. Explicit caller mappings and an available primary family retain precedence. The report keeps the original requested family and identifies the selected replacement.

For repeatable Windows/Linux typography, supply the same font files through [`PdfOptions` named families and substitutions](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.pdf-guide.md#supply-document-font-families). Register every family needed by the document, including the required bold and italic faces, and pass those options through `WordPdfExportOptions.PdfOptions`. A missing font can change title widths, line wrapping, header clearance and page count even when an image anchor or right-aligned tab remains at the same position.

The conversion report's `font-embedding-cost` entries record each emitted font program's original, subset and compressed stream sizes. These are font-program payload bytes; PDF dictionaries and character maps add further overhead. No font files are bundled with this package.

For host-independent conversion, provide a fixed rendering profile or select the portable policy:

```csharp
using OfficeIMO;
using OfficeIMO.Word.Pdf;
var options = new WordPdfExportOptions {
    PdfOptions = { ResourcePolicy = OfficeIMO.Pdf.PdfResourcePolicy.CreatePortableDeterministic() }
};
document.SaveAsPdf("portable.pdf", options);
```

Both system-font and document-font embedding must be allowed to discover installed document families. `PdfOptions.FontFamily` selects a conversion-wide default. Local-file and remote-resource access remain separate policy settings.

### Table of contents page numbers from the same layout

Field updates can take their page numbers from the PDF layout. Pass the export options to `WithPdfLayoutPagination` so the table of contents, `PAGEREF`, `NUMPAGES` and body `PAGE` fields use the same fonts, substitutions, fallbacks and resource policy as the PDF:

```csharp
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;

var fonts = new PdfCreateOptions()
    .RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Carlito",
        File.ReadAllBytes("fonts/Carlito-Regular.ttf"),
        File.ReadAllBytes("fonts/Carlito-Bold.ttf"),
        File.ReadAllBytes("fonts/Carlito-Italic.ttf"),
        File.ReadAllBytes("fonts/Carlito-BoldItalic.ttf")))
    .RegisterFontFamilySubstitution("Calibri", "Carlito", PdfFontFamilySubstitutionImpact.Compatible);
fonts.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic();
var pdfOptions = new WordPdfExportOptions { PdfOptions = fonts };

using var document = WordDocument.Load("report.docx");
document.UpdateFields(new WordFieldUpdateOptions { UpdateTablesOfContents = true }.WithPdfLayoutPagination(pdfOptions));
document.Save();
document.SaveAsPdf("report.pdf", pdfOptions);
```

Body `PAGE` fields take the page of their own line. Header and footer `PAGE` fields are drawn per page during export and keep their stored result, and `SECTIONPAGES` still counts explicit breaks. Fields whose text can change the layout, such as `DOCVARIABLE` and `REF`, are updated before the layout runs.

The field update lays the document out exactly as `SaveAsPdf` does with the same options, so the table of contents lists the pages the headings have in that PDF. With a policy that keeps installed fonts out, such as the portable policy above, the page numbers are the same on every host. `GetEstimatedPageCount(pdfOptions)` returns the page count of the same layout.

PDF export draws the stored entries of a table of contents, with their current page numbers, when they carry `PAGEREF` fields and the document does not ask Word to rebuild fields on open; otherwise it generates the table from the document, as Word shows it after that rebuild. The switches of the field decide what it lists: headings and styles with an outline level (`\o`), paragraphs with a level of their own (`\u`), the styles that `\t` names and TC fields (`\f`, of type C unless it names another), also in table cells and at the anchor of a text box. Entries of numbered headings start with their number at a tab stop. `\n` leaves out page numbers and `\p` sets the text before them. Headers, notes, hidden text and tracked deletions are not listed. An index or a list of captions always shows its stored entries.

### Page images with PDF pagination

Render the conversion result when PNG, JPEG or SVG pages must share the PDF's line breaks, tables, fonts and pagination:

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Word.Pdf;

OfficeConversionReport report = null!;
using var conversion = document.ToPdf(new() { OnReport = r => report = r });
conversion.Save("document.pdf", new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
conversion.SaveAsImages("pages", new PdfImageExportOptions { Scale = 1.5 });
```

Set `PdfImageExportOptions.Format` to select JPEG or SVG, or call `conversion.ToImages(options)` for in-memory `OfficeImageExportResult` pages, with the rendering findings passed to `OnReport`; each page exposes its encoded payload through `Bytes`. The shared PDF renderer projects the laid-out pages into Drawing scenes and reports rendering diagnostics; the earlier conversion report describes Word-to-PDF findings. It does not lay out the Word document again or shorten paragraphs with an ellipsis. Managed PDF rendering still has the [PDF renderer's supported-feature limits](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Pdf/README.md).

High-resolution nearest-neighbour pictures can exceed the SVG rectangle-vectorization budget. Use PNG or JPEG for those pages until bounded SVG image fallback is supported.

`document.ToImage(options)` and `ToImages(...)` use this same layout and page renderer. Set `options.Format` to select PNG, JPEG, TIFF, WebP or SVG. `SaveAsImage(pathOrStream, options)` and `SaveAsImages(folder, options)` return `OfficeConversionReport`. `ToImage` returns `OfficeImageExportResult` with encoded `Bytes`, dimensions and `CreateReport()` for fidelity findings. `ToImageAsync` and `ToImagesAsync` return the image or list in `Value` and the fidelity report in `Report`. `LossPolicy = OfficeLossPolicy.Fail` rejects loss before writing an image, and `FileConflict` controls an existing destination file. Set `WordImageExportOptions.LayoutOptions` when sharing customized conversion settings. The forward Word page adapter and options live in `OfficeIMO.Word`; PDF-to-Word import lives in `OfficeIMO.Pdf.Word`.

For noncontiguous batches, set `WordImageExportOptions.PageSelector = OfficePageSelector.Parse("3,1,3")`. Images and visual snapshots retain that order, including repeated pages, and apply output-count limits to the selection. Single-page operations render the one selected page, or the first page when no selector is set; a selector with several pages throws. `SaveAsImages(folder, options)` and `SaveAsImagesAsync(folder, options)` write pages in order without keeping earlier payloads. These image APIs are provided by `OfficeIMO.Word.Pdf` in the `OfficeIMO.Word` namespace.

SmartArt is drawn from the drawing that Office stores with the diagram, through the reader that PowerPoint and Excel exports use, in PDF and in Word page images. Body text, table cells, headers and footers show its shapes, pictures, gradients, outlines, shadows, background and text at their places, and the text stays text. A diagram that was edited, has another size or has no stored drawing is laid out by the layout definition in the file, with text in the size that fits. Where a definition cannot be followed, the stored shapes show the new labels in a size that fits, and a drawing made for a larger frame is made smaller. Glows, soft edges, reflections, bevels, compound outlines and pattern details are left out. These differences are reported as `native-smart-art-persisted-layout`. Without shapes for all nodes, such a diagram keeps an approximate process, cycle, hierarchy or list layout, reported as `native-smart-art-layout-approximated`.

Positioned tables in ordinary document flow preserve page, margin, or text anchors, explicit offsets, and text clearances. Following paragraphs use the available space on both sides of the table, wherever a word fits, and return to full width below it. A line that would reach past the page bottom beside the table moves to the next page, and a paragraph that keeps its lines together, or keeps with the next block, moves with it. As in Word, a floating table is placed and wrapped by its outside edges: half of its outer left and right border beyond the grid, or 0.75pt to the right of a table with no right border, with at least 0.5pt between the table and the text. The first row's left border places the table, and text clears the widest outer border on each side across all rows, whether it comes from the table, a cell or the table style. Headings, lists, images, and other structured blocks move below an intersecting table. Positioned tables in multi-column sections retain an approximation warning.

Section columns use the shared PDF flow engine for equal and unequal widths, continuous section transitions and final-page balancing. Balancing counts the lines that each column wraps to its own width and the pictures that text wraps around in any column. Paragraph keep, widow and spacing settings remain active inside the column frame. Tables split at row or supported cell-content boundaries, and repeated headers stay with their first body row. Signed table indentation is retained during DOCX/native DOC authoring and left-aligned PDF placement; an explicit zero indent overrides inherited table-style indentation. Centered and right-aligned inline tables ignore the authored left indent.

Inline tables with collapsed borders outside a containing table cell retain the horizontal placement rules of their Word compatibility mode. Legacy left and right alignment uses the first cell's leading margin to place the grid, including cell margin overrides. Centered tables keep the grid centered. Modern Word layout aligns the outside border edge with the body frame. These translations preserve column widths and continuation indents. Tables using an explicitly configured PDF default style retain that style's presentation placement.

Automatic tables with automatic cell widths size their columns from unwrapped content and cell padding, within the available page or column frame. A stored grid alone does not impose a preferred table width. An automatic-width cell in a later row can grow an earlier absolute column preference to fit its text and inline pictures. A following absolute cell restores wrapping at the authored preference while retaining unbreakable content minimums. An omitted cell width follows the automatic path; `nil` retains the cached grid preference. An authored absolute table width retains its frame even beyond the text area and counts cell spacing once. Within that frame, absolute cell preferences shrink through the space between their preferred widths and content minimums, then grow proportionally when the preferences fit. Automatic cells absorb the space remaining after absolute preferences are satisfied. Percentage table and cell preferences retain their sizing constraints.

Fixed tables retain their authored width even when it extends beyond the page or column text area. Absolute and percentage table widths take precedence over the stored grid; a fixed table with automatic width uses its grid. Percentage widths reserve the effective outer border paint before scaling the text area. Outside a containing table cell, legacy-layout tables with collapsed borders also include the effective first and last cell margins in the percentage reference frame; modern-layout and separated-border tables use their own frame rules. Table styles, direct table settings and cell overrides supply those margins. An unstyled, left-aligned legacy percentage table uses the first cell margin as its default text indent; a resolved table style or explicit indent retains its own value, including zero. These rules also apply to tables in headers and footers.

A declared fixed width includes outer cell spacing, and very narrow cells retain their margins, border paint and minimum text frame. Merged-cell width and margin constraints apply to the combined span while retaining unequal underlying columns. Fixed tables expand when their effective margins require a larger text frame. Center and right alignment preserve the resulting position across the text-area edges instead of narrowing the columns.

Tables with an absolute cell-spacing declaration retain an outer perimeter and separate cell borders, including table shading in positive gaps and different border colors, widths and supported patterns. An explicit zero retains separate border geometry; omitting spacing uses collapsed borders. The frame follows table alignment, indentation, merged cells, page and column continuation, and repeating headers. Cells in a row share the effective top and bottom margins, and minimum row heights reserve those margins and border paint. Exact row heights retain partially visible text through clipping inside the cell borders; minimum heights allow content to grow. Set `table.StyleDetails.CellSpacing` in twips to author the spacing. An imported explicit automatic or percentage spacing value clears inherited spacing and uses collapsed borders. Floating tables and nested table layout remain subject to the native engine's supported paths.

Ordinary inline nested tables retain inner columns, borders, shading and the source order of surrounding paragraphs in body text and supported note tables. Percentage widths resolve against the containing cell's actual padded frame. Each cell resumes its own remaining content when a row continues onto another page, so completed neighboring cells do not repeat. A structural empty cell-end paragraph after an inner table does not add a blank line; visible following text and additional authored blank paragraphs retain their spacing. A paragraph marked to stay together moves intact when it fits a complete cell frame; a paragraph taller than that frame can continue across pages.

Nested tables use the resolved cell frame in both legacy and modern compatibility modes. Their percentage widths include their own separate-border spacing. When fully authored cell widths exceed a nested percentage frame, the grid compresses while retaining physical cell margins and borders, including when automatic table layout is selected. Automatic columns retain their content sizing.

Before layout, PDF export checks the body, headers, footers and notes, including unused stories. Each story can contain up to 512 nested XML elements and up to 128 nested content controls. Deeper markup raises `InvalidDataException`.

Tables can be nested up to 48 levels deep, and deeper nesting is refused. Nested tables work in text columns, merged cells, rows of exact height, headers and footers. A floating nested table takes its place in the cell, and the text of the cell runs beside or below it. A containing table keeps the flattened fallback and reports `NativeNestedTableLayoutApproximated` when it holds a page-note reference, when a cell with a nested table has turned text, or when the export options shrink its text or add a caption. Unsupported note profiles use the note-placement diagnostics described below.

For unspaced tables, a physical exact row box includes Word's largest effective bottom cell margin. Each row of a vertically merged cell contributes the margins and horizontal borders of its own cell. Direct cell values override conditional table-style padding, including an explicit zero that clears an inherited margin.

Paragraph border spacing positions the border outside the text frame without adding horizontal text padding. Borders spanning columns or pages keep their side strokes; their top belongs to the first fragment and their bottom to the last. Native DOC compatibility can produce different fragment capacities from modern DOCX. These mappings preserve the supported source settings; font substitution and unsupported layout features can still change pagination.

Line spacing follows document defaults, table styles, paragraph styles and direct formatting, including built-in headings. A line break adds no height of its own font to a line of text it ends; a line that holds only a break takes the break's font. Automatic spacing uses the effective paragraph and run fonts after substitution or embedding; exact and minimum spacing retain their point units. Rich body and table paragraphs use their own font size during measurement and pagination. A large run on another line or a large paragraph mark does not impose a minimum font size on every rich line. At the same point size, a taller typeface enlarges the lines where it appears. Literal tabs and line endings inside `w:t` and visible `w:delText` print as spaces. A CRLF pair counts as one space. Use `w:tab`, `w:br` or `w:cr` for tab stops and breaks. Authored line breaks retain their run formatting, so larger blank lines can expand minimum spacing. Exact spacing keeps a fixed advance; minimum spacing can expand for larger runs or inline elements. An authored line value without a rule uses automatic spacing. A rule without a numeric line value inherits the complete spacing pair. When the effective hierarchy declares no line value, empty paragraphs use the effective font's natural line height in body content, table cells, headers and footers. Font substitution can still change line advances. Exact-height clipping for other objects and exact Word pagination remain limited.

OOXML leaves omitted document paragraph defaults to the application. Declare document or paragraph spacing when reproducible layout across different applications and profiles is required.

These spacing policies apply to `Both` and `Distribute` paragraph alignment. Other justification modes retain their existing fallback alignment.

Justified Word paragraphs expand ordinary spaces using preferred shares from each source space's measured advance, then share the remaining expansion per source space. This applies to paragraph fragments continued on another page or in a footnote. The source `doNotExpandShiftReturn` setting controls expansion at an explicit line break. Distributed paragraphs include explicit-break and final lines. They expand ordinary spaces first, then use the resolved font's available average advance for preferred expansion between shaped grapheme clusters, then share the remaining expansion equally. Missing average metrics leave those cluster boundaries for the final equal share. Combining sequences and shaped ligatures stay intact. Tabs keep their anchors in either mode; only word separators in the final left-tab field expand. Word justification uses the same source-space weights in that field as in an otherwise equivalent indented paragraph. Body, table-cell and supported note paragraphs share these policies.

Imported justified paragraphs can also compress eligible ordinary spaces by up to one quarter of each space's natural measured advance. The allowance follows each source space's font and size and adjusts spacing without scaling glyphs. Whole-word admission includes words split across formatting runs before deciding whether they fit. Nonbreaking spaces and tab advances do not supply this compression allowance.

For word justification in a fixed line frame, line fitting compares expanding the preceding legal word break with compressing the complete next-word candidate, relative to each alternative's source-space budget. A feasible compressed candidate can still wrap at the earlier break. The comparison is limited to whole words that fit within the known fresh-line width. PDF paragraphs without Word spacing enabled, character distribution and dynamically changing line frames retain their existing break selection.

These spacing and break-selection rules do not guarantee the same line membership or pagination as Word. Exact behavior across wider font, compatibility and layout profiles remains a qualification limit, even when source fonts are available. Font substitution introduces a separate source of metric differences.

Paragraphs with exact, automatic or minimum line spacing retain top, center, bottom and baseline font alignment for each text run and numbering label. Automatic and minimum lines include the aligned runs when calculating their font box. Alignment inherits independently of the spacing value through document defaults, paragraph styles and table styles, including conditional table styles. Embedded font device metrics preserve the relative positioning of mixed font sizes. Absolute line positions and accumulated spacing in long paragraphs can still differ from Word. Automatic line spacing in paragraphs mixing Latin and East Asian fonts has a measured remaining difference in line height and following-text placement, even when both fonts are available and the glyphs share a baseline. Native DOC saving carries document-default alignment into the style hierarchy.

Automatic spacing reserves the final line's font box at a page or column boundary while retaining the full distance between successive baselines. Paragraphs, headings, lists and floating-table text flow use this boundary measurement, including kept paragraphs that fit the frame. Exact spacing retains its fixed advance between baselines. Minimum spacing retains its full height requirement.

Section line grids constrain automatic and minimum line boxes and position their baselines within the expanded height. Exact spacing retains its authored height. Grid snapping follows document defaults, table styles, paragraph styles and direct overrides; table paragraphs also honor the `adjustLineHeightInTable` compatibility setting. Before and after paragraph spacing expressed in hundredths of a line uses the active section grid pitch, including paragraphs that disable snapping, or a 12-point unit when no line grid is active. Inherited line-unit spacing takes precedence over point-valued spacing. The first body paragraph retains its spacing before at the document start; normal page breaks suppress that spacing at the next page start. Character-grid placement remains limited.

Numbered and bulleted paragraphs retain their collapsed before/after spacing when grouped into PDF lists. Contextual spacing follows each paragraph's setting and style identity, including lists that change this setting between items. A suppressed trailing space still participates in the next paragraph's spacing calculation. The same calculation applies to body paragraphs and paragraphs inside table cells.

Numbering labels contribute their font ascent to the first line while the body text supplies its descent. Large labels enlarge that line without changing the font metrics of wrapped continuation lines. Multiple line spacing scales the body metrics and retains the label's additional ascent. Automatic spacing below one line also reduces the body ascent used to place the baseline. Empty numbered items, including items containing only spaces or tabs, retain the paragraph mark's font and size. A trailing manual line break retains its final paragraph-mark line in body and table paragraphs. Label font selection respects the document's registered font families, including families assigned to different PDF font slots.

Ordinary text and field results inherit hidden visibility from direct formatting, character styles, paragraph styles and document run defaults, in that order. An explicit visible setting overrides a hidden inherited setting. Paragraph marks inherit paragraph-style and document visibility independently of the text runs. Empty paragraphs retain a blank line when their paragraph mark is visible, including paragraphs whose text runs are all hidden. Their line metrics use the paragraph mark and inherited typography. A hidden mark removes the empty line and its paragraph spacing; an explicit visible mark overrides inherited hidden visibility. An image, shape or inline group rendered in paragraph flow reserves its object height once; a following empty paragraph retains its own blank line. Adjacent text paragraphs in the body, columns, block content controls and individual table cells join across hidden paragraph marks. Joined text uses the first paragraph's alignment and spacing before, the final paragraph's spacing after, and each source run's own inherited typography. Lists, headings, decorated paragraphs, explicit page or column breaks, and object paragraphs retain separate boundaries and emit a warning. Cell joining also retains boundaries when an explicit PDF table style supplies unresolved paragraph typography. Joining in headers and footers remains limited.

A referenced header or footer part with no child content reserves an implicit line using the default paragraph's font, line-height, mark-visibility and spacing-before settings; its spacing after is omitted. An explicit empty paragraph keeps its own spacing. Referenced stories retain their distance from the page edge even when hidden paragraph marks remove their line boxes. A missing story reserves no additional space. These distinctions apply to default, first-page and even-page stories. Equations, charts, shapes and pictures follow the same hidden formatting; an equation is left out when all of it is hidden. Oversized ordinary stories retain an approximate text fallback; exact native clipping, wrapping and placement remain outside that fallback's qualified mapping.

Text wraps around pictures in body paragraphs, table cells, headers and footers as in Word. `Square` wrapping uses both sides of a picture on the same line, or only its left, right or largest side; `TopAndBottom` clears the full text frame. `Tight` and `Through` follow the picture's outline, and `Through` also fills gaps inside it. Text keeps the anchor's distances and the picture's effect extent clear; without stored distances it stays 9pt away at the sides. Text also keeps clear of the corners of a turned picture, where Word covers it if the file stores no room for them. Floating pictures in text boxes, footnotes and endnotes stand in their line of text, as in the PDF files that Word writes. Paragraph-relative pictures move with their paragraph, including footer text that grows upward. Crop, horizontal and vertical flips, foreground/behind-text placement and source depth order remain attached to the picture.

Non-wrapping picture anchors retain resolvable page, margin or paragraph positions without reserving their full paint height as flowing story content; the anchor paragraph still contributes its own line. In a section with several columns, positions measured from the column follow the column that the paragraph reaches. Inline pictures retain their measured line height. The bounded source profile and remaining fallback cases are listed under [current limits](#current-limits).

Empty referenced stories retain their source paragraph geometry when PDF header or footer presentation options are configured. Visible sibling variants and generated page numbers keep their configured typography and physical-margin positioning. A body paragraph can retain its header and place one line beside an expanded footer when that line fits within the physical bottom margin. Imported exact-height body paragraphs also retain their header geometry when the first line extends beyond that margin: each fresh page or column admits one line at its authored baseline. A line taller than the physical column body frame continues on a new physical page; a continuous column section moves past existing page content before admitting such a line. Lines that fit the frame retain ordinary column continuation and widow/orphan rules. Lists, tables, decorated containers and ordinary PDF paragraphs keep their existing flow bounds.

With generated page numbers enabled, text-free first-page and even-page footers remain blank, including childless parts, empty paragraphs, and hidden-only content. A missing default footer uses the normal page-number projection without reserving a source-story frame. Visible sibling PAGE and SECTIONPAGES fields keep their source numbering and do not gain a second generated number.

Later sections inherit omitted default, first-page, and even-page header/footer references from preceding sections. An explicit blank part stops that inheritance. Compatible continuous sections sharing the same effective stories remain on one page. Their SECTIONPAGES fields retain each source section's page count, including pages shared at a continuous boundary. The section at the physical page start owns that page's running fields, including an empty initial section. First-page variants follow the first physical page of a section; odd/even variants and their text or image watermarks follow the displayed page number, including numbering restarts. A missing even-page header suppresses the default header's watermark when the document enables separate odd/even stories.

In single-column paragraph flow, a continuous change between existing ordinary default headers retains the current physical page's header and applies the resolved replacement to the next physical page. The replacement can wrap and reserve its own body space on that later page. This profile requires unchanged paper size, body margins, header/footer distances, numbering and footer, without first/even variants, notes, tables or complex body/story content. A changed-story transition outside this profile uses a separate physical section and reports `NativeContinuousSectionPaginationApproximated`.

Missing table margin sides retain Word's standard zero vertical and 5.4-point horizontal padding. Document table styles, direct table margins and individual cell overrides retain their precedence, including explicit zero values; configured PDF defaults supply missing sides when selected. Unnamed tables use the document's default table style. The built-in `TableNormal` and `NormalTable` definitions contribute no authored child formatting, matching Word's treatment of those definitions as style bases. Native DOC saving resolves custom default table styles and materializes effective padding without changing the source XML.

Object-only paragraphs retain direct and inherited spacing before and after their flow objects, collapsing that spacing with adjacent paragraphs. Hidden shapes with a resolved flow height reserve that height without drawing the shape. Positioned-shape placement remains subject to the renderer's supported anchor and wrapping mappings.

### Export to bytes or streams

An otherwise empty authored section retains its section-mark paragraph line, including inherited spacing, font size and mark visibility. A section terminator following ordinary text adds no separate line. Conversion preserves the source XML in both cases.

```csharp
using OfficeIMO;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;

using var document = WordDocument.Load("invoice.docx");

using var pdf = document.ToPdf();
byte[] pdfBytes = pdf.ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

using var stream = File.Create("invoice.pdf");
document.SaveAsPdf(stream);
```

### Optimize images during PDF export

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;

using var document = WordDocument.Load("input.docx");
using var converted = document.ToPdf(new WordPdfExportOptions {
    PdfOptions = new PdfCreateOptions {
        ImageOptimization = new PdfImageOptimizationOptions {
            Enabled = true,
            Mode = OfficeImageOptimizationMode.DownsampleAndRecompress,
            TargetDpi = 144,
            JpegQuality = 85
        }
    }
});
converted.Save("output.pdf", new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
```

PDF image optimization is opt-in and leaves Word source media unchanged. `Downsample` uses the final source-image placement, including crop/fit expansion; `Recompress` retains pixels and re-encodes JPEGs; `DownsampleAndRecompress` applies both. The shared managed codecs handle static PNG/JPEG/BMP/GIF/TIFF/WebP input. Multi-frame/page payloads and unsupported formats remain outside static optimization. Candidates that would grow or remove metadata are preserved by default; `AllowMetadataLoss` permits reported loss or intentional stripping. Explicit metadata policies also apply when no pixel reduction is needed. The PDF layout report records optimization decisions and warns when metadata is removed. This export policy is separate from the lossless optimizer for existing PDFs.

### Capture conversion warnings without throwing away the report

```csharp
using OfficeIMO;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;

using var document = WordDocument.Load("complex-document.docx");
var options = new WordPdfExportOptions {
    DefaultTableBorders = true
};

OfficeConversionReport report = document.SaveAsPdf("complex-document.pdf", options);
foreach (OfficeDiagnostic finding in report.Diagnostics) {
    Console.WriteLine($"{finding.Code}: {finding.Message}");
}
```

## What it exports

- Paragraphs, headings, rich runs, links, bookmarks, page breaks, lists, and common spacing/indentation settings, including hanging and legal negative left/right indents. Built-in Word heading levels 1–9 use the same level mapping as the table of contents in body and column flow. PDF bookmarks follow the outline levels of the text: headings, paragraphs with a level of their own and paragraphs whose style sets or inherits one, also in text boxes. The bookmark of a numbered heading starts with its number. As in Word, headings in table cells and text in headers, footers and notes get no bookmark. Set `WordPdfExportOptions.PdfOptions.TaggedStructureMode` to `PdfTaggedStructureMode.CatalogMarkers` to retain explicit numeric levels during PDF reading and editable Word import, including skipped levels. Tagged PDF uses standard-compatible role mappings for levels 7–9. Untagged output retains the bookmark hierarchy, whose nesting depth cannot identify skipped numeric levels.
- Word-authored text bullets use portable marker characters. Picture bullets are drawn at the size and place Word gives them. A picture that can't be read, and one in a header or footer with nested text boxes, becomes a text bullet, reported as `native-picture-bullet-text-fallback` with the source picture-bullet identifier.
- Word sections, page size, orientation, margins, columns, headers, footers, page numbers, and document background color.
- Tables with common Word table styling, repeated headers, cell fills, borders, alignment, merged cells, and rich text in cells.
- Tables in headers and footers retain their cell widths, borders, paragraph flow and supported text direction. The selected default, first-page or even-page story controls body reservation using the authored distance from the page edge. PAGE, SECTIONPAGES and NUMPAGES fields retain their individual number styles and are calculated during pagination, including fields without cached results. Form controls stand in their line of text there and are editable, except in tagged files and files made for a compliance profile.
- Paragraph-aligned images, selected shapes, text boxes, content controls, simple form controls, footnote/endnote markers, and table-of-contents links where supported by the first-party PDF path.
- DrawingML groups of supported preset shapes retain nested child coordinates and scaling. Non-wrapping groups behind text preserve page- or margin-relative positions and paragraph-relative vertical anchors. Paragraph anchors follow pagination, columns, and floating-table clearance; list paragraphs retain both their marker and the group.

- `InFrontOfText` images with explicit page-relative offsets inside the page bounds, including supported source crops, rotation and mirroring. Images follow the first page of their anchor paragraph or heading, including section columns, and paint over text and other flow content without reserving their height in the document flow. Overlapping foreground images follow `WordImage.ZOrder`; images with equal values retain document order.
- Per-operation conversion findings through `OfficeConversionReport.Diagnostics`.

Section gutters reserve space at the left, right, or top of the body frame according to the document settings. Mirrored margins swap the left and right body margins on even visible page numbers, including section numbering restarts. Margin-relative shape groups follow that frame; page-relative groups retain their absolute coordinates. A top gutter uses the same horizontal margins on both page sides, matching Word. An explicit `WordPdfExportOptions.Margins` replaces the authored margins, gutter, and mirroring.

Internal links work for bookmarks in body text, table cells, text boxes, notes, headers and footers. A link to a header or footer goes to the first page that shows it. Links to missing or unprojected destinations keep their visible text, formatting and tabs, and report `NativeBookmarkTargetMissing` or `NativeBookmarkTargetUnprojected` as an omission. Examples are bookmarks in a header that no page shows and, for PDF/UA-2, in any header or footer, because they are not part of the tagged content. `ThrowIfLoss()` rejects these results when every navigation target must be preserved.

Header/footer stories containing tables or SECTIONPAGES fields use the shared bounded PDF flow engine. SECTIONPAGES counts physical pages in the section independently of visible numbering and restarts. Headers and footers never create pages. As in Word 2013 and later, a header and a footer stay whole while they take up to 80% of the page together. Otherwise each one shows at most 40% of the page, cut after a line or row or inside a tall picture or row; documents in an older layout show half of the page. The body stays where the whole header or footer leaves it. If no line fits there, it starts below the part of the header that shows, where Word can cover or drop it. A cut is reported as information with `header-footer-page-bounds-clipped`. Exact text metrics, overflow in very short turned cells, floating table positioning and nested table frames remain subject to the native renderer's limits.

Percentage-width tables in the body, headers and footers use the document's compatibility mode. With collapsed borders, legacy layout includes the effective outer cell margins in the percentage reference frame; Word 2013-or-later layout uses the content frame. Direct and inherited cell margins and table indents retain their precedence. Floating and nested table layout remains subject to the limits above.

Simple DrawingML text boxes with an explicit rectangular preset in a running paragraph retain their page anchors when every square-wrap exclusion clears the surrounding text. This path preserves fractional relative sizing, text insets, solid fill and outline, keeps the surrounding text in one paragraph, and sorts boxes within each paragraph by depth, retaining source order at equal depth, without adding their height to the header or footer reservation. Boxes in different paragraphs qualify only when their depth order agrees with paragraph order. Hidden hosting runs do not contribute boxes to placement or approximation diagnostics. Multiple visible boxes in the same header or footer story require explicit overlap permission on every anchor, including boxes in different paragraphs; mutually exclusive variants are assessed separately. Each peer must satisfy the same simple content, style and geometry guards. Inner paragraph borders or shading, multiple text columns, warped text, DrawingML effects, 3D styling, unresolved theme paint and unsupported outline styling retain the explicitly warned mixed-content route. Rich text must fit the padded frame using the shared canvas font and line-spacing measurements. Foreground boxes qualify only when their visible text, fill and stroke clear a conservative body paint envelope, including upward ink from fixed or proportional lines, negative indents and lower-page overflow. Decorated text, including highlighted or underlined spaces, uses its full inner clipping frame for this check. Foreground placement remains approximate when the body contains unassessed drawings, tables, lists or framed paragraphs, or content whose ink cannot be measured, such as note references, fields or decorations. Non-rectangular, custom or missing DrawingML geometry, selected VML boxes, asymmetric effective mirrored margins, clipped text, foreground body overlap, rotated boxes, intersecting wrapping, unsupported peers and nested boxes retain the bounded mixed-content fallback.

Visible shadow, outline, emboss and imprint effects on text also use the warned route. Inherited combinations of these effects remain approximate when their final paint is uncertain; an explicit direct off value disables the corresponding effect.

Mixed text-box flow retains direct text around peer and nested boxes in source order, including equations, note references, supported sibling drawings, and PAGE and SECTIONPAGES results in running stories. Paragraph image limits apply across its segments, and before/after spacing is applied once. Mixed and object-only text boxes using bounded flow report `NativeMixedTextBoxLayoutApproximated` because anchored positioning, shape geometry, wrapping and pagination are approximated. Keep settings apply to the resulting flow blocks; whole-source-paragraph grouping across boxes remains approximate. Nested flow supports up to sixteen text-box levels; deeper content fails with a clear limit error.

Floating text boxes anchored in table cells of the body, headers and footers, including nested tables, keep their position, size, paragraphs, fill, outline and text wrapping. In headers and footers, page fields in them show the number of each page. Headers and footers place the same boxes in cells as outside tables: plain rectangles with solid or picture fills and simple outlines. Text boxes in line with the text of a cell or a body paragraph stand on their line as in Word, with their size, fill, outline and paragraphs. A line or row of exact height cuts their fill, and text that is not seen in a box of fixed size stays readable in the PDF. Other boxes in cells, such as rotated boxes, boxes in cells with turned text, boxes with several columns, vertical text, notes or nested boxes, and boxes that only have a VML version, keep their visible text as part of the cell text and report `NativeMixedTextBoxLayoutApproximated`, so `ThrowIfLoss()` can reject them. Hidden hosting runs do not contribute a warning.

For imported groups with unsupported DrawingML geometry, fixed-position export uses the document's VML fallback when available and reports `NativeShapeGroupVmlFallback`. Supported groups with other wrapping or anchor modes are placed in document flow with `NativeShapeGroupFlowed`; groups that cannot be rendered report `NativeShapeGroupUnsupported`. Arbitrary custom geometry, rotation, flips, foreground stacking, and exact text wrapping around groups remain limited.

Next-page section starts create a new page. Odd/even starts without a numbering restart insert a blank page when the continuing page number has the wrong parity; with a restart they advance a conflicting number to the next matching one instead. With facing pages (mirror margins or different odd and even headers), a blank page keeps odd numbers on right-hand pages, including after a next-page restart. The first paragraph of a new-page section keeps its space before, reduced by the previous section's last space after; after a page break or when text flows onto a new page or column, the space before is dropped. Compatible continuous sections share a page.

Paragraph frames (`w:framePr`) in the body, headers and footers are placed like Word's frames: horizontally against the margin, page or column with `xAlign` or an `x` offset, and vertically against the following paragraph, the margin or the page with `yAlign` or a `y` offset. Consecutive paragraphs with the same frame share it. An authored width and an exact or minimum height apply; otherwise the frame fits its text. Frame lines keep the section's line grid. Following text wraps beside the frame with its `hSpace` and `vSpace` clearance, runs underneath it with `wrap="none"`, and continues below it with `wrap="notBeside"`. A frame placed against the margin or the page stays on that page and moves up when it would run past the edge. A paragraph whose frame has `yAlign="inline"` stays in the text. A frame in a header or footer does not change the story's height. A drop cap sits at the start of the paragraph after it, which wraps beside the cap for the lines it spans, including a short paragraph followed by another, and moves to the next page with that paragraph; a margin drop cap hangs in the margin beside the text, `hSpace` further out. Raised and lowered text (`w:position`) moves its glyphs from the baseline. Frames inside table cells, notes, text boxes and multi-column sections; frames that start a page or hold a page or column break; framed body headings placed against the text; and frames whose paragraphs carry visible shading, borders, charts, SmartArt, shapes, text boxes, floating pictures, embedded objects, equations, note references that the page can't show as footnotes or, in the body, page-number fields are still drawn as ordinary paragraphs. So are frames on a section mark, in a section with line numbering, or inside a field that spans paragraphs, and frames whose paragraphs are right-to-left, keep with the next paragraph, keep their lines together, carry an outline level, use automatic spacing, or hold hidden text, content controls or header and footer hyperlinks. These are drawn as ordinary paragraphs and reported with `native-paragraph-frame-flattened`. Embedded page breaks preserve text, run formatting, hyperlinks and explicit bookmark targets on both sides of the break, including consecutive blank pages. Fields spanning paragraphs retain their result visibility through page and column splits; hidden field instructions and their breaks do not create pages. A section mark without body content retains its editable formatting and anchors without adding a blank body line or an extra page. Column layout and changes in page geometry remain subject to the native layout engine's supported paths.

Footnote and endnote reference labels preserve decimal, Roman and letter formats, starting numbers, continuous numbering and section restarts. As in Word, a continuous section adds its own start number to the count of all earlier notes. Word's letter-note sequence continues as `aa`, `bb`, `cc` after `z`. A zero DOCX starting number displays `0` for decimal notes and a blank first label for Roman or letter notes, then continues at `1`, `i` or `a` in the selected case. References retain their source position and styling; note-body reference marks use the same label.

Footnotes appear on the page containing their reference, including references in split or merged table rows, repeated header rows, turned cells, floating tables, frames and bordered or shaded paragraphs. A repeated header row shows its marks on every page and its notes on the first. In Word 2013-or-later layout, a page that starts with text columns spreads its notes over the columns below one line, and a page that starts with single-column text keeps its notes at full width, also below columns further down. Notes with a number of columns of their own use that number, which the first setting on a page decides. In the layout of Word 2010 or earlier each column keeps the notes of its own text below a line of its own, and a section after such columns starts on a new page. Ordinary note paragraphs retain run formatting, indentation, tabs, spacing, justification, pictures and links. Paragraph shading and border groups use decorated PDF panels; numbered and bulleted paragraphs retain their list markers. Paragraph, list and panel keep constraints participate in page fitting and continuation. Hidden paragraph marks use the same paragraph-joining rules as body text. A complete complex field deleted in a single tracked change can keep its cached text on the reference page. Markup view shows the deleted result and final view omits it. Other complete fields keep their cached result. Incomplete fields still use the section fallback. Anchored drawings, floating tables and text boxes share the page with its notes, and a note that continues in a column or on a page of another width wraps again. Notes reserve space before following body text and continue across pages when needed. Explicit section placement selects page-bottom or beneath-text notes. An omitted section position defaults to page-bottom, independently of the document-level position. Text after a page break typed in the text starts above the last part of a continued note, as in Word. In the layout of Word 2010 or earlier this also holds for paragraphs that start on a new page; in later layout these, and always new-page section boundaries, wait until pending notes are finished. Native controls qualify content, reference order, page partition and placement separately; font substitution can change line wrapping and pagination.

Supported footnote and endnote stories can contain inline tables, including nested tables, between note paragraphs. Cell formatting and horizontal spans use the shared table layout. Flat tables additionally support text-only vertical merges with flexible body rows that allow page breaks. Rows can continue across pages, with each logical cell resuming its remaining content independently. Header styling is retained, but note-table headers do not repeat on continuation pages; ordinary body tables retain their own header-repetition settings. Conversion reads these note tables without adding missing optional properties to the source document.

Footnote separator selection follows the document's registered story identifiers and declared story types. An explicitly registered empty story stays empty. A missing loaded separator uses an implicit paragraph resolved through the document's styles and fonts without changing the source document. Word 2013-or-later compatibility layout reuses the ordinary separator on continued pages; earlier layout uses the continuation-separator story. Registered continuation notices retain their text, typography and spacing, and appear after notes only when note content continues to another page. Earlier compatibility layout also reserves the notice's measured space on complete and final note pages, including a short note that never continues; those pages do not paint the notice.

Separator paragraphs retain their text, typography, spacing and rule marks. An ordinary separator mark fills up to two inches of the remaining line; a continuation mark fills the remaining line. Their bands use the resolved source font's decoration metrics, including double strikethrough and single, double, thick, dotted, dashed and wavy underlines. Missing principal rule metrics report `NativeFootnoteSeparatorMarkOmitted`. Borders around the mark, unsupported additional decoration patterns or missing underline metrics report `NativeFootnoteSeparatorDecorationOmitted` while retaining the principal rule.

Notes with tables that do not fit, or wide pictures, where they would continue in a narrower column or section, floating tables inside cells with references, floating note tables and other unsupported note profiles retain the section-flow fallback and report `NativeFootnotePlacementApproximated`. Nested note tables use the same cell and width limits as body nested tables. Row and cell block-control wrappers remain outside this profile. Non-text content lost through the fallback reports `NativeFootnoteContentOmitted`. Use the conversion report to enforce your loss policy. Wider font and decoration profiles and exact paragraph geometry remain qualification limits; the native controls do not establish exact layout for every note profile.

Endnotes retain rich text, paragraph decorations, lists, keep constraints, inline pictures, links and supported inline and nested tables. Their reference marks stay among the source run children. The first fragment follows the selected section-end or document-end placement. Later fragments continue in document flow with the distinct continuation-separator story in both supported compatibility profiles. Registered empty stories remain empty, and unregistered notice stories supply no content. A continuation notice is painted only when note content continues to another page. Unsupported continuation profiles report `NativeEndnoteContinuationApproximated`; unsupported endnote content retains its visible text in section flow and reports `NativeEndnoteContentApproximated`.

Without a selected continuation notice, later endnote fragments can use the full body height while their measured separator occupies otherwise unused bottom margin. This allowance stops at the physical page edge and does not enter an accepted page-footnote region or a selected footer. The first fragment and notice-bearing stories retain their separate space reservations. Exact paragraph-end spacing and legacy notice placement remain native-layout qualification limits.

Placement follows the document-wide setting: section-end notes follow their section, and document-end notes follow the final section, including notes referenced in earlier sections. An omitted document-wide position means document-end; section-level endnote positions are ignored as they are in Word. The existing `AddEndnoteProperties(position: ...)` methods update placement for the whole document, preserving section numbering during a position-only edit. `EndnoteSettings.Position` reports the effective document placement. Native DOC import and save preserve that setting. Exact native endnote section transitions, separators and continuation behavior are not qualified for every document profile. Endnotes of a section with text columns fill its columns. Their continuation line is not drawn on later pages. A section can leave its endnotes to the next section.

Footnote numbers that restart on every page follow the pages of the PDF. The layout repeats until the numbers stay, at most three times, and reports `footnote-numbers-unstable` when they still move. Word 2013-or-later layout starts each page at 1; earlier layout uses the start number. Continuous numbers after a restart count all earlier notes of the document. Notes in the section-flow fallback, and endnotes that ask for a restart on every page, keep counting and report `NativeNotePageRestartApproximated`. Other numbering formats use decimal labels and report `NativeNoteNumberFormatUnsupported`.

For PDF export, a trailing manual page break honors `CompatibilitySettings.SplitPageBreakAndParagraphMark` in older Word layout. An enabled setting carries the paragraph mark's line height and after spacing onto the next page. Word 2013 compatibility mode ignores the stored setting. Native DOC import selects the legacy enabled behavior; its DOCX projection keeps the same layout. Text following the break continues in its existing paragraph without an extra mark line.

## Options and diagnostics

Word export preserves source-significant leading and repeated spaces in paragraphs
and table cells. When spaces reach the end of a line, their excess is discarded
before the next word rather than creating additional blank lines. Trailing spaces
do not shift centered or right-aligned text.

The converter selects `PdfTextWhitespaceMode.Preserve` unless the supplied
`PdfCreateOptions` explicitly sets a whitespace policy. Set `TextWhitespaceMode` to
`Collapse` to normalize flow spacing, or to `Preformatted` for literal spacing.
The converter clones your options before export and leaves the original settings unchanged.

Use `WordPdfExportOptions` when callers need to override page geometry, metadata, page-number behavior, font family, table-border fallback, profile presets, or text fallback policy. `PdfOptions.TextFallbacks` uses the shared `PdfTextFallbackFeatures` enum. The balanced resource default enables installed fonts but denies arbitrary local and remote reads; use `PdfResourcePolicy.CreatePortableDeterministic()` for reproducible or untrusted conversion and `CreateTrustedHost()` only when local or remote resource access is intentional. Profiles do not inject page numbers; set `IncludePageNumbers = true` explicitly when generated numbering is desired. Use `ToPdf(options)` or the report returned by `SaveAsPdf()` when diagnostics matter; unsupported Word features and preserved header/footer overflow become actionable operation results instead of mutable option state. Available embeddable Word families use shared named PDF resources and are not limited to three compatibility slots. Unavailable or non-embeddable families fall back to a mapped PDF font with an explicit warning.

## Current limits

- Text wraps as a rectangle around an outline of more than 4096 points. A picture whose wrapping is missing or invalid, or whose outline has fewer than three points, and wrapped pictures in table cells with turned text or other unsupported content, are placed in the flow of the text.
- Unsupported picture wrapping reports `NativeAnchoredImageWrapApproximated` when preserved in document or table-cell flow, or in a bounded header/footer projection. Unresolved non-wrapping anchors retain `NativeAnchoredImageFlowed`. Mixed text-box stories and caller-configured running-story presentation retain their existing projection limits. Statically known picture bounds outside the physical page report `NativeAnchoredImageClipped` as an omission; paragraph-relative vertical clipping depends on resolved layout.
- This package does not try to be a full Word renderer with perfect Microsoft Word parity or a fixed-layout PDF-to-DOCX recreation engine.
- Editable PDF-to-Word import reconstructs parser-supported logical objects. Complex or unsupported PDF image streams, interactive controls, unresolved destinations, and remote or cross-document navigation actions are not reconstructed as native Word objects. Visual pages preserve rendered appearance as images within the managed renderer's support and configured limits. Open reconstruction work is tracked in the repository [roadmap](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Roadmap/pdf.md#pdf-to-office-and-html).

Use `OfficeIMO.Pdf` for direct PDF layout and manipulation. PowerShell workflows are available through [PSWriteOffice](https://github.com/EvotecIT/PSWriteOffice).

## Startup time

Most of a process's first conversion is spent compiling the converter's code.
Applications that convert once per process, such as command-line tools and
serverless functions, can publish with ReadyToRun:

```xml
<PropertyGroup>
  <PublishReadyToRun>true</PublishReadyToRun>
</PropertyGroup>
```

On an Apple M4, the first conversion of a long document with tracked
changes and comments dropped from about 3.5 s to 2.0 s in a new process.
Long-running services gain little, because later conversions run from
compiled code either way.

## Related packages

- [OfficeIMO.Word](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Word/README.md) - Word document model.
- [OfficeIMO.Pdf](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Pdf/README.md) - PDF creation, reading, and manipulation engine.
- [OfficeIMO.Html.Pdf](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Html.Pdf/README.md) - HTML/PDF bridge built on OfficeIMO converters.

## Targets and license

- Targets: `netstandard2.0`, `net10.0`.
- License: MIT.
- Repository: [EvotecIT/OfficeIMO](https://github.com/EvotecIT/OfficeIMO)

## Dependency footprint

- **External:** None beyond the dependencies of its OfficeIMO format packages; no browser, native renderer, or commercial PDF SDK.
- **OfficeIMO:** `OfficeIMO.Word`, `OfficeIMO.Pdf`, and `OfficeIMO.Core` own the source model, PDF engine, mapping, and reports.

See the [complete OfficeIMO package map](https://github.com/EvotecIT/OfficeIMO/blob/master/README.md) for related formats and conversion paths.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 1 | 0 | 0 | 0 | 0 | 0 |
| Export | 5 | 0 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Word.Pdf` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
