# OfficeIMO.Word guide

This guide covers the `OfficeIMO.Word` API beyond the common tasks in the [package README](../Sources/OfficeIMO.Word/README.md), which also shows installation. Exact coverage and limits are in the [compatibility matrix](../Sources/OfficeIMO.Word/COMPATIBILITY.md).

## Charts


Charts are native, editable Word charts with their data in an embedded workbook. Name the category and value properties, or pass selectors with `OfficeSeries`:

```csharp
using OfficeIMO.Drawing;
using OfficeIMO;
using OfficeIMO.Word;

Week[] trend = [new("W1", 20, 18), new("W2", 45, 40), new("W3", 70, 66), new("W4", 92, 85)];

using var document = WordDocument.Create("Trend.docx");
document.AddHeading("Completion by week", level: 1);
document.AddChart(OfficeChartType.Line, OfficeChartData.From(trend, nameof(Week.Label), nameof(Week.Planned), nameof(Week.Complete)));
document.AddChart(OfficeChartType.ColumnClustered, OfficeChartData.From(trend, t => t.Label,
    OfficeSeries.From(trend, t => t.Complete, "Complete")),
    new OfficeChartOptions { Title = "Complete (%)", Width = OfficeLength.Centimeters(14) });
document.Save();

record Week(string Label, int Planned, int Complete);
```

### Chart images

Render each native chart on its own, without the page around it. Scheme colours and series without explicit colours resolve against the document's theme, taking its accents in series order the way Word does:

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Word;

using var document = WordDocument.Load("report.docx");
int number = 0;
foreach (WordChart chart in document.AllCharts) {
    OfficeImageExportResult png = chart.ToImage(new OfficeChartImageExportOptions { Scale = 2 });
    File.WriteAllBytes($"chart-{++number}.png", png.Bytes);
}

document.Charts[0].SaveAsImage("first.svg", new OfficeChartImageExportOptions {
    Format = OfficeImageExportFormat.Svg, Width = 576, Height = 336
});
```

`document.AllCharts` lists every chart: the body, then each section's headers and footers, then footnotes and endnotes. `document.Charts` keeps listing only the body, like `Images` and `Tables`. `OfficeChartImageExportOptions` is the same type for Word, Excel and PowerPoint charts. Without `Width` and `Height` the chart keeps its frame size. The result carries the encoded `Bytes`, `Format`, `Width`, `Height` and rendering `Diagnostics`; `SaveAsImage` returns an `OfficeConversionReport`. A chart the shared renderer cannot draw throws `NotSupportedException` with the reason, and `TryGetOfficeSnapshot(out snapshot)` checks first without throwing. Both work for charts in loaded documents as well as charts built in the same session.

## Headers, footers and images


```csharp
using OfficeIMO;
using OfficeIMO.Word;

using var document = WordDocument.Create("Letter.docx");
document.PageSetup.Header.AddParagraph("Northwind Traders");
document.PageSetup.Footer.AddParagraph("Page ").AddPageNumber(new WordPageNumberOptions { IncludeTotalPages = true });

document.AddImage("logo.png", width: OfficeLength.Centimeters(4));
document.AddParagraph("Dear customer,");
document.Save();
```

## Edit an existing document


```csharp
using OfficeIMO.Word;

using var document = WordDocument.Load("Status.docx");
int replaced = document.ReplaceAll("Northwind", "Contoso");
document.AddParagraph($"Updated on {DateTime.Today:d}; {replaced} replacements.");
document.Save("Status-updated.docx");
```

`Find` and `ReplaceAll` match ordinally and ignore case by default; pass `new OfficeTextSearchOptions { MatchCase = true }` or `WholeWords = true` to change that. `Find` returns a `WordSearchResult` with the matching paragraphs per document part, the match count and each match as a `WordRange`, for both literal text and a `Regex`.

### Text ranges

A `WordRange` is a span of text that can start and end inside runs and cross paragraphs, in the body, tables, headers, footers, footnotes and endnotes. Get one from a search hit, a bookmark (`bookmark.GetRange()`) or a paragraph (`paragraph.GetRange(start, length)`, extended with `ExtendTo`). Read `Text`, then replace, format, bookmark, comment on or link it:

```csharp
using System.Text.RegularExpressions;
using OfficeIMO.Word;

using var document = WordDocument.Load("Contract.docx");

// Regex replace with group substitution, a callback, or formatted content.
document.ReplaceAll(new Regex(@"(\d{2})/(\d{2})/(\d{4})"), "$3-$2-$1");
document.ReplaceAll(new Regex(@"\bTBD\b"), match => "to be confirmed");
document.ReplaceAll(new Regex(@"\[(.+?)\]\((.+?)\)"),
    (match, p) => p.AddHyperlink(match.Groups[1].Value, new Uri(match.Groups[2].Value), new WordHyperlinkOptions { ApplyStyle = true }));

WordRange amount = document.Find("1,000 EUR").Ranges[0];
amount.AddBookmark("Amount");                   // spans exactly "1,000 EUR"; REF fields show it
amount.AddComment(c => c.AddText("Confirm with ").AddText("finance").Bold(), "Przemysław", "PK");
document.Bookmarks.First(b => b.Name == "Amount").Text = "2,500 EUR";

foreach (WordRange hit in document.Find("OfficeIMO").Ranges) hit.Format(run => run.Bold());
document.Find("officeimo.com").Ranges[0].AddHyperlink(new Uri("https://officeimo.com"));
document.Save();
```

`Replace(string)` gives the new text the formatting of the first replaced character; `Replace(p => ...)` inserts formatted text, hyperlinks, images or fields. Replacing a range moves the ranges after it, so search hits can be replaced in order. Edits that could damage the document throw `InvalidOperationException` and change nothing: field results, tracked changes, equations, drawings, footnote references, part of a content control, paragraph joins across a table or section break, and comments in headers or footers. Regex `ReplaceAll` checks every match before replacing any.

`Save()` writes to the path the document was created or loaded with; `Save(path)` writes a copy and keeps working on it. For files from outside your organization, load with `WordLoadOptions.UntrustedDefaults`, which rejects macros, embedded objects, ActiveX and external relationships before parsing.

For notes in `Footnotes` and `Endnotes`, `TextParagraphs` returns visible text per
top-level paragraph, retaining blank paragraphs, whitespace, tabs and cached
field results without field instructions. It returns a fresh text snapshot,
or `null` when the referenced ordinary note body cannot be resolved. `Paragraphs`
returns live run handles for formatting and editing: several handles can belong
to one paragraph, so its `Count` is not the note's paragraph count. Editing a
handle updates the note; `document.Inspect()` provides rich semantic snapshots.

Loading and conversion keep the source appearance. To restyle a document deliberately, apply a shared theme before saving or exporting:

```csharp
using OfficeIMO;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;

using var document = WordDocument.Load("Notes.docx");
document.ApplyTheme(OfficeTheme.Boardroom);
document.Save("Notes-styled.docx");
document.SaveAsPdf("Notes-styled.pdf");
```

`ApplyTheme` changes typography, paragraph rhythm and table decoration on the loaded model. It preserves content, semantic emphasis, code and symbol fonts, section geometry, table widths and merged cells. Table headers follow declared header rows. Word uses light-page theme defaults, including for `Dark`: an existing solid page background becomes white, while background images remain attached. Changed fonts, sizes and padding can change wrapping and pagination. The same themed model can use the existing PDF, HTML and image exporters.

## Styles and theme


`document.Styles` lists, creates, changes and removes the document's own paragraph, character and table styles. Changes edit the style definition in place, so everything that uses the style follows:

```csharp
using OfficeIMO;
using OfficeIMO.Word;

using var document = WordDocument.Create("Report.docx");
document.Theme.Color(OfficeColorRole.Accent1, OfficeColor.Parse("#0B5394"));
document.Theme.MajorFont = "Georgia";

WordStyle heading = document.Styles.GetOrAdd(WordParagraphStyle.Heading1);
heading.ThemeColor = OfficeColorRole.Accent1;   // follows later theme changes
heading.ThemeFont = WordThemeFont.Major;

WordStyle note = document.Styles.AddParagraphStyle("Note", "Note");
note.IndentStart = OfficeLength.Centimeters(1);
note.ParagraphFillColor = OfficeColor.Parse("#FFF2CC");
WordStyle term = document.Styles.AddCharacterStyle("Term", "Key Term");
term.Bold = true;

document.AddParagraph("Results").ApplyStyle(heading);
document.AddParagraph("Unaudited. ").ApplyStyle(note).AddText("Draft").ApplyCharacterStyle(term);
document.Save();
```

New styles are based on the default style of their type; set `BasedOnStyleId`, `NextStyleId` and `LinkedStyleId` to build chains. Formatting properties return what the style itself declares, and `null` inherits. `AddTableStyle` creates table styles with `SetTableBorders` and per-region formatting from `GetTableRegion` (header row, banding and so on). `Remove` falls content back to the default style and rebases dependent styles.

Reading styles does not parse the whole styles part, which in Word-authored files is often hundreds of kilobytes of table and latent styles. Each style's identifier, name, type, base, next and linked styles are read once per document, and a style's formatting is parsed only when something reads it. Inspection, `WordDocumentComparer`, the Markdown, HTML, PDF and ODT converters and legacy `.doc` saving read styles this way in any document whose style definitions have no unsaved changes. `Count` and `Contains` do too, and in a document opened read-only so do the indexer and `Get`; listing every style reads every definition:

```csharp
using var document = WordDocument.Load("Report.docx", new WordLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
WordStyle quote = document.Styles["Quote"];
Console.WriteLine($"{quote.Name} is based on {quote.BasedOnStyleId ?? "nothing"} and linked to {quote.LinkedStyleId ?? "nothing"}");
```

`Styles.Import(source, conflictMode)` copies styles from another loaded document or `.dotx` template, together with the styles they depend on and the lists they number with. A style matches by type and name, then by identifier, so localized built-in styles map onto their counterparts. `WordStyleConflictMode` keeps the target's style, overwrites it or imports a renamed copy; the returned `WordStyleImportReport` lists each outcome. `document.Theme.Import(source)` copies a document's theme. Text, borders and shading that select a theme colour or theme font follow theme changes in Word, PDF and HTML output, and the RGB and font names Word caches beside them are updated too. Text that names a font or colour directly, such as the Aptos body font of a new document, keeps it.

`EmbedFont(path)` embeds a TrueType or OpenType file in the document, and `EmbedFont(path, styleId)` also adds a paragraph style that uses it. The font's OS/2 `fsType` licence is checked first, the least restrictive way when several permissions are set: a font that forbids embedding or allows only bitmaps throws `ArgumentException`, while Preview & Print, Editable and installable fonts are embedded, as Word embeds them. For a collection, every face must allow embedding.

## Combine the edits of two people

`MergeChanges` takes the version both people started from and the other changed copy, and returns a new document with the changes of both. The three inputs stay as they are.

```csharp
using var original = WordDocument.Load("Plan.docx");
using var anna = WordDocument.Load("Plan-Anna.docx");
using var ben = WordDocument.Load("Plan-Ben.docx");

try {
    using WordDocument merged = anna.MergeChanges(original, ben);
    merged.Save("Plan-Merged.docx");
} catch (OfficeMergeConflictException exception) {
    foreach (OfficeMergeConflict conflict in exception.Conflicts)
        Console.WriteLine($"{conflict.Location}: {conflict.Local} or {conflict.Incoming}");
}
```

A paragraph, table cell, note or comment both changed is a conflict, and so is text both added at the same place. The exception lists every conflict, so one person can decide them all at once. In PowerShell, use `Merge-OfficeDocumentChange`.

## Merge and split documents


`AppendDocument` adds another document's content at the end, with the styles, lists, images, hyperlinks, headers, footers, footnotes, endnotes and comments it uses. List, note, comment, bookmark, drawing and content-control identifiers are renumbered so nothing collides with the destination, and a list never continues one of the destination's lists. The appended content starts in its own section with its own page setup and headers.

```csharp
using var pack = WordDocument.Load("Cover.docx");
using var chapter = WordDocument.Load("Chapter.docx");
pack.AppendDocument(chapter, new WordDocumentMergeOptions {
    StyleConflictMode = WordStyleConflictMode.Rename   // the default: appended text keeps its look
});
pack.Save("Pack.docx");
```

When a source style has the same name as a destination style but a different definition, `WordStyleConflictMode.Rename` copies it as `Heading1_0` / `heading 1_0`, `KeepTarget` formats the appended text with the destination's style, and `Overwrite` replaces the destination's definition. `WordMergeSectionMode.UseDestinationSections` continues the appended content in the destination's last section instead.

`SplitBySection` and `SplitByHeading` cut a document into new documents. Each piece keeps the page setup and headers in effect where its content sits, and only the styles, lists, images, notes and comments it uses:

```csharp
using var report = WordDocument.Load("Report.docx");
IReadOnlyList<WordDocument> chapters = report.SplitByHeading(level: 1);
for (int i = 0; i < chapters.Count; i++) {
    using WordDocument chapter = chapters[i];
    chapter.Save($"Chapter{i + 1}.docx");
}
```

## Before sharing


```csharp
using OfficeIMO;
using OfficeIMO.Word;

using var document = WordDocument.Load("Proposal.docx");
OfficeHiddenDataReport removed = document.RemoveHiddenData(new OfficeHiddenDataOptions {
    TrackedChanges = OfficeTrackedChangesAction.AcceptAll
});
OfficeAccessibilityReport accessibility = document.FixAccessibility(new WordAccessibilityFixOptions {
    Title = "Proposal", Language = "en-US", MarkTableHeaderRows = true
});
foreach (OfficeAccessibilityFinding finding in accessibility.Findings) Console.WriteLine($"{finding.Severity} {finding.Code} at {finding.Location}");
document.Save("Proposal-shared.docx");
```

`InspectHiddenData()` reports properties, comments, tracked changes, reviewer names, hidden text, variables, custom XML, image GPS and other metadata without changing anything; `RemoveHiddenData` removes the selected categories and reports what happened to each item. Hidden text and tracked changes are only changed when you ask. Provenance, such as Content Credentials and an image's AI-generated declaration, is reported and kept unless you add `OfficeHiddenDataKinds.Provenance`; `WordDocument.RemoveProvenance(inputPath, outputPath)` removes only provenance from a file. `InspectAccessibility()` checks alternative text, headings, tables, links, contrast, floating objects, blank-paragraph spacing, title and language. The [hidden data matrix](../Docs/officeimo.hidden-data-support-matrix.md) and the [Word guide](../Docs/officeimo.word-guide.md#accessibility-checks) list every rule.

## Convert


Conversions are called on the document and return an `OfficeConversionReport` that lists anything the target could not carry:

```csharp
using OfficeIMO;
using OfficeIMO.Markdown;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.Markdown;
using OfficeIMO.Word.Pdf;

using var document = WordDocument.Load("Status.docx");

OfficeConversionReport pdf = document.SaveAsPdf("Status.pdf");
if (pdf.HasLoss) {
    foreach (OfficeDiagnostic diagnostic in pdf.Diagnostics) Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
}

document.SaveAsHtml("Status.html");
MarkdownDocument markdown = document.ToMarkdown();
File.WriteAllText("Status.md", markdown.ToMarkdown());

using WordDocument fromMarkdown = MarkdownDocument.Parse("# Notes\n\n- First\n- Second").ToWord();
fromMarkdown.Save("Notes.docx");
```

## Tables from objects

`AddTable` takes any `IEnumerable<T>`: columns come from public properties, the header row repeats on every page and numbers are right-aligned. `OfficeTableOptions` picks, orders and renames columns:

```csharp
using OfficeIMO;
using OfficeIMO.Word;

Milestone[] milestones = [new("Discovery", "Product", "Done"), new("Pilot", "Operations", "At risk")];

using var document = WordDocument.Create("Milestones.docx");
var options = new OfficeTableOptions { Name = "Milestones", Order = { "Status", "Name" } };
options.Exclude.Add("Owner");
options.HeaderRenames["Name"] = "Milestone";
document.AddTable(milestones, options);
document.Save();

record Milestone(string Name, string Owner, string Status);
```

## Inspection without image copies

`Inspect(includeImageBytes: false, cancellationToken)` keeps the
native semantic document and image descriptors while leaving their `Bytes` null.
The ordinary parameterless snapshot still includes embedded image bytes.
`WordLoadOptions.AllowLegacyProjection = false` rejects binary DOC before its
picture/model projection; the default continues to support that import.

`InspectEmbeddedPayloads(options, cancellationToken)` inventories inert package,
OLE and ActiveX descriptors and provides selected bounded `OpenRead(ordinal)`
streams. `OpenEmbeddedPayload(id, maxBytes, cancellationToken)` is the direct
single-payload convenience API. Streams are complete, read-only and caller-owned;
they survive disposal of the Word document. Keep the document open while
requesting a read. The [Core payload contract](officeimo.core-guide.md#bounded-embedded-payload-reads)
defines count, member, aggregate and cumulative work limits, unknown lengths and
optional hashing. `InspectVbaProjectMetadata()` inventories the part and signature
relationship without reading binary module content; `ModuleInspectionRequested`
distinguishes this from full VBA metadata inspection.

If OfficeIMO saves you time, please consider supporting the work through [GitHub Sponsors](https://github.com/sponsors/PrzemyslawKlys) or [PayPal](https://paypal.me/PrzemyslawKlys). PowerShell users should use [PSWriteOffice](https://github.com/EvotecIT/PSWriteOffice) for the PowerShell-facing experience.

## Table style, headers and section settings

Count-based tables use `WordTableStyle.TableGrid`, with borders around every
cell and no inferred repeating header. Columns fit the section's text area.
Pass `WordTableStyle.OfficeIMOModern` explicitly for a tinted header, horizontal
rules and alternating body rows. Typed tables select it through
`new WordTableOptions { Style = WordTableStyle.OfficeIMOModern }`.
Only Modern tables infer theme-based alignment for plain numeric values;
explicit alignment and rich text retain their formatting. Loaded tables and
PDF/image conversions retain the source style.

Loading and saving a document preserves its style catalogue. Creating or
restyling content adds the selected built-in style and its required base or
linked styles, without replacing authored definitions. Merging copies the
styles used by the imported content and their dependencies. Unused table
presets are not added to the document's style gallery. `WordLoadOptions.OverrideStyles`
opts into the full table catalogue and replaces matching table, note, header/footer,
`NoList` and registered custom definitions. Other authored styles, such as `Heading1`,
remain unchanged.

Native DOC output uses a 16-colour palette for borders and table-cell fills.
Saving an RGB colour that needs approximation throws `OfficeConversionException`
with a `word-doc-color-approximated` report. Accept it with `WordSaveOptions.LossPolicy = OfficeLossPolicy.Report`;
DOCX retains the original RGB colours. Paragraph fills keep their exact RGB value
in DOC, as Word writes them, and an automatic fill or text colour still overrides
an inherited one.

Page size, margins, orientation and running content belong to a section's
`PageSetup`; `document.PageSetup` is the first section's setup. `Header` and
`Footer` create the default parts on first use. `FirstPageHeader` and
`EvenPageHeader` (and their footers) enable `DifferentFirstPage` or
`DifferentOddAndEvenPages` when they create the story. `GetHeader(type)` and
`GetFooter(type)` return an existing story or `null` without creating one:

```csharp
WordPageSetup setup = document.PageSetup;
setup.Header.AddParagraph("Quarterly report");
setup.Footer.AddParagraph("Internal use");
```

`AddPageNumbering` returns editable settings for the document's first section.
`FootnoteSettings` and `EndnoteSettings` expose the note numbering of the first
section on the document, and of each section on `WordSection`:

```csharp
var numbering = document.AddPageNumbering(startNumber: 1);
numbering.NumberingFormat = WordNumberFormat.UpperRoman;
var notes = document.FootnoteSettings;
notes.StartNumber = 1;
notes.NumberingRestart = WordNoteNumberRestart.EachSection;
```

`SetVbaProjectBytes(bytes or stream)` attaches a `vbaProject.bin` payload,
`GetVbaProjectBytes()` reads it back, `GetVbaProject()` returns its modules as an
editable `OfficeVbaProject`, and `RemoveVbaProject()` removes it. Reading and
attaching a project never executes its code.

## Editable list levels

`AddListLevel` returns the attached `WordListLevel`. Its indents use physical lengths; numbering and bullet changes stay on that level.

```csharp
using OfficeIMO;
using OfficeIMO.Word;

using var document = WordDocument.Create();
WordList list = document.AddCustomList();
WordListLevel level = list.AddListLevel(1, WordListLevelKind.BulletSquareSymbol, "Arial");
level.IndentStart = OfficeLength.Centimeters(1.25);
level.HangingIndent = OfficeLength.Points(18);
list.AddItem("Review the deployment");
document.Save("custom-list.docx");
```

## Printed reports

`WordPaperStyle` applies shared typography, page chrome, covers, metric strips and quiet tables. Configure its colors, fonts and table density once, then use the same style across reports:

```csharp
using OfficeIMO;
using OfficeIMO.Word;

using var document = WordDocument.Create("assessment.docx");
var paper = new WordPaperStyle { TableFontSize = global::OfficeIMO.OfficeLength.Points(9) };
var cover = paper.AddCover(document, "ASSESSMENT", "Domain assessment", "Example fixture");
var chrome = paper.AddPageChrome(document, "Domain assessment", "Example reports", "example.test");
var table = document.AddTable(2, 2);
paper.SetCellText(table.Rows[0].Cells[0], "Hostname");
paper.SetCellText(table.Rows[0].Cells[1], "Status");
paper.SetCellText(table.Rows[1].Cells[0],
    WordPaperText.WithIdentifierBreaks("mail.example.test", '.', '-'));
paper.SetCellText(table.Rows[1].Cells[1], "Pass");
paper.ApplyTable(table);
paper.FitTableColumnsToHeaders(table, 70, 30);
paper.ApplyTypography(document);
document.Save();
```

`WordPaperText.WithIdentifierBreaks(value)` adds invisible breaks at Latin case/digit boundaries; the separator overload above keeps hostname labels intact. Use `RemoveOptionalBreaks` when exporting plain text. For count charts, `chart.PaperStyle().CountAxis()` applies paper typography and a whole-number value axis.

Run width and tracking are readable and writable on `WordParagraph`:

```csharp
var text = document.AddParagraph("Condensed text");
text.CharacterScale = 75; // Percentage, from 1 through 600.
text.CharacterSpacing = OfficeLength.Points(0.5);
```

Set `CharacterScale` to 100 for an explicit normal-width override, or to `null`
to remove the direct setting and restore style inheritance. DOCX and supported
native DOC round trips retain run width and tracking in body text, tables, links,
headers, footers and notes. Native DOC also preserves character width in paragraph
styles and document defaults, including explicit normal-width overrides.

`WordHyperlink.Tooltip` and `TargetFrame` retain hyperlink descriptions and target
windows through DOCX and supported native DOC conversions. External links and
internal bookmark links preserve these settings in body text, tables, headers,
footers and notes. Adjacent links can retain different descriptions or targets.
Native DOC saving rejects line breaks in tooltip or target-window metadata;
these values remain supported in DOCX.

When a Word file comes from an untrusted source, pass the bounded load profile before parsing it:

```csharp
using var incoming = WordDocument.Load("upload.docx", WordLoadOptions.UntrustedDefaults);
```

This profile rejects macros, embedded payloads, ActiveX, and external relationships. Ordinary load options retain compatibility with documents containing those parts; `PackageSecurity` can be set explicitly for a different policy. Without it, a load refuses only a package that unpacks to more than 1 GiB and more than 200 times its size.

Capture structural observations from the exact loader input when an inspection
workflow needs to retain original-package evidence:

```csharp
using OfficeIMO;
using OfficeIMO.Word;

using var document = WordDocument.Load("review.docx", new WordLoadOptions {
    AccessMode = OfficeDocumentAccessMode.ReadOnly,
    PackageSecurity = new OfficePackageSecurityOptions { MaxPackageBytes = 64L * 1024 * 1024 },
    CaptureSourcePackageSecurity = true
});
Console.WriteLine(document.SourcePackageSecurityReport?.ContainerKind);
Console.WriteLine(document.SourcePackageSecurityScope);
var loadedSafety = document.InspectContentSafety();
```

The captured report remains source evidence after model edits; it is not a report
of a later save. `SourcePackageSecurityScope` identifies the source container,
including an encrypted outer container when that load route supplies it. Loaded
content-safety inspection examines the current model without reopening or saving
the file. Package findings describe bounded structure and policy, not signature
validity or a guarantee that content is safe. Capture is opt-in and does not replace
the load policy or native import limits.

Create and edit content through the document object model:

```csharp
using OfficeIMO;
using OfficeIMO.Word;

using var document = WordDocument.Create("report.docx");

document.AddParagraph("Quarterly report").Style(WordParagraphStyle.Heading1);
document.AddParagraph("Created with OfficeIMO.Word.");
document.AddCallout(OfficeCalloutKind.Info, "Review", "Check the quarterly totals.");
document.AddCodeBlock("return total;", "csharp");

document.Save();
```

## Shapes and lines

`AddShape` creates a DrawingML shape. Supply `OfficeLength` values for its
dimensions, `StrokeWidth` and optional offsets. A shape with a `Left` or `Top`
offset floats on the page. For a legacy inline rectangle, rounded rectangle,
ellipse or line, set `WordShapeOptions.Vml` to `true` and omit both offsets.

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Word;

using var document = WordDocument.Create("shapes.docx");
var shape = document.AddShape(OfficePresetShapeType.RoundRectangle,
    OfficeLength.Centimeters(4), OfficeLength.Points(36),
    new WordShapeOptions { FillColor = OfficeColor.Parse("#DDEEFF") });
shape.Left = OfficeLength.Points(18);
shape.Top = OfficeLength.Points(24);
shape.StrokeWidth = OfficeLength.Points(1);

document.AddParagraph().AddShape(OfficePresetShapeType.Ellipse,
    OfficeLength.Inches(1), OfficeLength.Centimeters(1),
    new WordShapeOptions { Left = OfficeLength.Points(36), Top = OfficeLength.Points(72) });
document.AddParagraph().AddLine(OfficeLength.Zero, OfficeLength.Zero,
    OfficeLength.Centimeters(4), OfficeLength.Zero, OfficeColor.Blue);
document.Save();
```

## Paragraph formatting and inheritance

`AddPageNumber(new WordPageNumberOptions { IncludeTotalPages = true })` uses its source run's typography for both page fields and the separator. Font family, size and colour can be set before or after adding the fields; unrelated runs keep their own formatting.

For paper tables, call `WordPaperStyle.FitTableColumnsToHeaders(table, relativeWidths)` after populating and styling the header. It fits the requested column ratios within the table/container width while reserving each header's longest word plus padding. Hyphenated labels stay intact. It requires rectangular, unmerged rows and throws if the header minima cannot fit; call it before merging note rows and again after changing page geometry or header typography.

`WordTableOfContents.TitleParagraph` exposes the existing contents heading for ordinary paragraph styling and pagination. For example, set its `Style` to `WordParagraphStyle.Heading2` and `PageBreakBefore` to `true` to begin a dedicated contents page. Refreshing entries retains the authored heading, and PDF conversion honors its paragraph formatting.

Set `paragraph.LineSpacing` to `OfficeLineSpacing.Multiple(1.5)` for one and a half lines, `OfficeLineSpacing.Exact(OfficeLength.Points(18))` for a fixed height or `OfficeLineSpacing.AtLeast(OfficeLength.Points(18))` for a minimum height.

Paragraph pagination controls support explicit on, off, and inherited values. Use the nullable `*Override` properties to disable a setting enabled by a paragraph style, or set them to `null` to remove direct formatting:

```csharp
var paragraph = document.AddParagraph("Continue on this page");
paragraph.PageBreakBeforeOverride = false;
paragraph.KeepWithNextOverride = true;
paragraph.KeepLinesTogetherOverride = null;
paragraph.AvoidWidowAndOrphanOverride = true;
paragraph.ContextualSpacing = true;
paragraph.OutlineLevel = 9; // Body text; heading levels 1-9 use values 0-8.
```

`WordStyle`, from `document.Styles`, exposes the same controls without the `Override` suffix. `ContextualSpacing`, `SuppressLineNumbers`, `SuppressAutoHyphens`, and `MirrorIndents` are nullable on both paragraphs and styles. These values survive DOCX and supported native DOC saves, including explicit false values. Existing Boolean pagination properties keep their previous behavior; use the nullable properties when style inheritance matters.

`OutlineLevel` returns directly authored formatting. Word fixes the effective outline level of paragraphs using built-in Heading1–Heading9 styles to the corresponding heading level, even if a different direct value is stored.

PDF conversion honors an explicit `PageBreakBeforeOverride = false` even when the paragraph's style starts paragraphs on a new page. It also follows line-number and hyphenation suppression. Storing mirrored indentation or outline levels does not establish PDF rendering support for those features; see the [Word PDF conversion contract](../Sources/OfficeIMO.Word.Pdf/README.md) and [native DOC limits](../Docs/officeimo.word.legacy-doc-compatibility.md).

`document.CompatibilitySettings.SplitPageBreakAndParagraphMark` controls the blank line after a manual page break that ends a paragraph. In older Word layout, enabling it moves the paragraph mark and its line height onto the next page. DOCX retains both explicit values; Word 2013 compatibility mode ignores the stored option during layout. Native DOC import uses the legacy enabled behavior and retains that layout when saved as DOCX. Native DOC saving rejects an explicitly disabled value; save as DOCX to retain it.

`document.CompatibilitySettings.DoNotUseIndentAsNumberingTabStop` controls whether a list's paragraph indent acts as an implicit numbering tab stop. In Word 2003, 2007 and 2010 compatibility modes, enabling it lets an explicit or default numbering tab determine the first line while continuation lines retain the paragraph indent. An explicit tab before the continuation indent is honored in every compatibility mode. Ordinary numbered headers and footers use the same paragraph layout as body content. For stories without tables or SECTIONPAGES fields, text boxes or indents outside either available text frame retain the bounded text layout; exact numbering-tab geometry in those stories remains a fidelity limitation. Tables and SECTIONPAGES fields select the shared flow engine and retain its documented limits. Word 2013 compatibility mode ignores the stored flag during PDF layout. DOCX retains explicit true and false values. Native DOC imports project their effective legacy behavior as enabled; native DOC saving rejects an explicitly disabled value. Save as DOCX when that stored value must be retained.

## Page sizes and orientation

Set a section's paper preset and orientation through `PageSetup.Size`:

```csharp
using OfficeIMO;
using OfficeIMO.Word;

var page = document.Sections[0].PageSetup.Size;
page.PaperSize = WordPaperSize.Tabloid;
page.Orientation = OfficePageOrientation.Landscape;
OfficePageSize dimensions = OfficePageSizes.Tabloid;
```

Presets include Letter, Legal, Statement, Executive, A3–A6, JIS B4/B5, Tabloid, C sheet, and number 9, number 10, DL, C5, C4, B5 and Monarch envelopes. `WordPaperSize.B5` retains its established JIS dimensions of 182 × 257 mm; `EnvelopeB5` measures 176 × 250 mm. The shared `OfficePageSizes` catalog owns physical dimensions.

`Width` and `Height` expose custom dimensions as nullable `OfficeLength` values. Changing `Orientation` swaps those dimensions. The preset getter recognizes matching dimensions when a producer omits the optional printer code, with a one-twip tolerance for unit rounding. Native DOC retains physical dimensions and orientation; its imported page settings do not carry the DOCX printer code. PDF conversion preserves stored width and height, including a wide custom page without an orientation flag, and supports explicit export orientation overrides.

Set `section.PageSetup.Margins.Gutter = OfficeLength.Points(18)` to reserve binding space. `document.Settings.GutterAtTop` places that space above the body; otherwise `section.RtlGutter` selects the right edge and the default is the left edge. `document.Settings.MirrorMargins` stores the document's facing-page margin setting. These settings survive DOCX and supported native DOC saves. Present on/off XML elements without a `val` attribute remain enabled. The [PDF conversion contract](../Sources/OfficeIMO.Word.Pdf/README.md) describes rendering support separately.

Page dimensions, section margins, paragraph indentation and before/after spacing, cell padding, and `WordTableRow.Height`/`MinimumHeight` accept `OfficeLength`. DOCX stores these values as whole twips, so fractional values round when assigned. A null indentation, spacing or cell-padding value removes the direct override.

```csharp
using OfficeIMO;
using OfficeIMO.Word;

using var document = WordDocument.Create("physical-layout.docx");
var section = document.Sections[0];
section.PageSetup.Size.Width = OfficeLength.Inches(8.5);
section.PageSetup.Size.Height = OfficeLength.Inches(11);
section.PageSetup.Margins.Left = OfficeLength.Centimeters(2.5);
var paragraph = document.AddParagraph("A measured paragraph");
paragraph.FirstLineIndent = OfficeLength.Inches(0.5);
paragraph.SpacingAfter = OfficeLength.Points(8);
var row = document.AddTable(1, 1).Rows[0];
row.MinimumHeight = OfficeLength.Points(20);
row.Cells[0].PaddingLeft = OfficeLength.Millimeters(2);
document.Save();
```

`document.AddSection(WordSectionBreakType.OddPage)` returns the new section. Its `BreakType` property gets or changes how that section starts relative to the preceding section; the preceding section retains its own start type. `AddSection()` starts on the next page and continues page numbering. Set a new section's numbering restart explicitly when needed. All five start types survive DOCX and supported native DOC saves.

## Section columns

Set `ColumnCount` and nullable `ColumnsSpace` for equal-width columns, for example `section.ColumnsSpace = OfficeLength.Points(36)`. Setting it to `null` omits the stored gap; layout uses a 36-point default. The gap rounds to whole twips at storage (36.03 points becomes 721 twips, or 36.05 points). The property retains its signed 32-bit twip storage range; native DOC saving accepts equal-column gaps only from zero through 65535 twips.

Set `ColumnDefinitions` to author or inspect individual widths and following gaps as `OfficeLength` values:

```csharp
var section = document.Sections[0];
section.ColumnDefinitions = new[] {
    new WordSectionColumn(OfficeLength.Points(100), OfficeLength.Points(20)),
    new WordSectionColumn(OfficeLength.Points(300), OfficeLength.Zero)
};
OfficeLength firstWidth = section.ColumnDefinitions[0].Width;
```

The property takes a snapshot, rounds lengths to whole twips and synchronizes the column count. Widths must round to a positive 32-bit twip value; gaps must be non-negative and round within the same integer range. Replace the definitions to change an explicit layout's count; an empty list restores equal widths while retaining the count and default spacing.

An omitted `SpaceAfter` has an effective gap of zero for unequal columns. `ColumnsSpace` applies to equal-width columns. DOCX retains the omitted individual value; native DOC writes its effective zero explicitly.

DOCX preserves these settings. Native DOC preserves indexed widths and individual gaps, with up to 44 columns, widths from 718 through 32767 twips and gaps from zero through 32767 twips. Saving a layout outside those native limits fails before creating output. Invalid or incomplete native indexed records produce an import diagnostic. PDF column flow is described separately in the [conversion contract](../Sources/OfficeIMO.Word.Pdf/README.md).

## Hidden text

`WordParagraph.Hidden` controls the current run, including hyperlink and inline content-control runs. Set it to `true` to hide the text, `false` to override a hidden style, or `null` to remove the direct setting and inherit. The getter reports the directly authored value. Hidden text remains in the document; PDF export omits it according to the effective formatting. DOCX preserves the direct setting, and native DOC preserves supported hidden formatting.

```csharp
var run = document.AddParagraph("Internal reference");
run.Hidden = true;
run.Hidden = false; // Explicitly visible, even under a hidden style.
run.Hidden = null;  // Restore inheritance.
```

Native DOC saving supports field display runs with one effective formatting set. Equivalent runs can use different direct settings, such as an omitted hidden setting and an explicit visible setting. A field whose display runs have different effective formatting, including visibility inherited from a paragraph or table style, raises `NotSupportedException`.

## Paragraph tab stops

Use `AddTabStop` to configure a paragraph's explicit tab positions in twentieths of a point. `ClearTabStops()` removes those local stops without changing paragraph spacing, alignment, or inherited defaults.

```csharp
var paragraph = document.AddParagraph("Label\t12.50");
document.Settings.DecimalSymbol = ".";
paragraph.ClearTabStops().AddTabStop(OfficeLength.Inches(1), WordTabAlignment.Decimal);
```

`Settings.DecimalSymbol` stores the DOCX document's decimal separator. It accepts one noncontrol Unicode character; assigning `null` removes the explicit setting. OfficeIMO PDF export uses that separator for body and table decimal tabs, so grouping punctuation in values such as `1,234.56` does not become the alignment anchor. Other applications also apply their locale and language handling when rendering decimal tabs.

## Comments on table cells

`AddCellComments` adds root comments across tables in one batch. The cell's direct paragraphs form the anchor range; cell values remain unchanged.

```csharp
using var document = WordDocument.Create();
var table = document.AddTable(2, 2);
table.Rows[1].Cells[0].Paragraphs[0].Text = "Review this value";

var comments = document.AddCellComments(new[] {
    new WordCellComment(table.Rows[1].Cells[0], "Reviewer", "R",
        "Check the source figure.", DateTime.UtcNow)
});
comments[0].AddReply("Editor", "E", "Checked.");
comments[0].MarkResolved();
document.Save("review.docx");
```

Targets must be attached cells in this document's body. Empty cells, empty comment text and empty author names are supported. A null creation date leaves the timestamp unspecified. Line feeds, tabs and whitespace are preserved; carriage returns, U+2028 and invalid XML characters are rejected instead of silently normalized. `WordCellComment.CanPreserveText` checks the plain-text contract before importing content. Invalid input and cancellation before batch application do not add comments. Cancellation is checked during enumeration and preparation; once application starts, the batch finishes without cancellation checks between anchors.

Appending comments to older DOCX files assigns missing paragraph identities to existing roots before adding modern metadata. Existing replies and resolved states retain their own comment associations.

## What it does

- Creates, loads, edits, saves, and appends `.docx` documents.
- Opens supported Word 97-2003 `.doc` files through the normal `WordDocument.Load(...)` path and projects them into the regular OfficeIMO Word model.
- Writes native `.doc` files for the currently supported simple-document subset, with preflight checks that block unsupported content before saving.
- Converts supported `.doc` and `.docx` files with `OfficeIMO.OfficeConverter.Convert(...)`, using the same import diagnostics and save preflight as normal load/save workflows.
- Works with paragraphs, runs, styles, sections, headers, footers, page numbers, tables, images, hyperlinks, bookmarks, fields, footnotes, endnotes, content controls, charts, shapes, and document protection.
- Applies optional shared package-security policy before parsing Open XML or compound DOC files, and preflights read, edit, template, render, and save capabilities.
- Inspects and manages VBA and embedded package/OLE/ActiveX payload bytes without executing active content.
- Creates and validates cross-platform OPC XML package signatures and managed VBA legacy, agile, and V3 signatures through an explicitly supplied `IOfficeSecurityProvider`; structural inspection remains provider-free.
- Exports document page ranges as managed PNG, JPEG, TIFF, WebP or SVG pages through `ToImages(...)` and `SaveAsImages(...)`.
- Charts are created with their data by `AddChart(type, data, options)` and changed with `UpdateData(data)`, `Legend(...)`/`HideLegend()`, `CategoryAxisTitle`/`ValueAxisTitle`, `DataLabels`/`SetSeriesDataLabels` and the series and point color methods, the same members Excel and PowerPoint charts use.
- Keeps Office automation out of the runtime path, making it suitable for services, scheduled jobs, CI, desktop apps, and automation hosts.
- Uses one object model for paragraphs, tables, lists, charts, images, and content blocks.
- Uses `OfficeIMO.Drawing` for shared colors, image metadata, page rendering, and the reusable math expression tree.

Native `.doc` lists retain supported numbering definitions, marker formatting, abstract starts and per-instance restarts through the normal load/save API. Missing or malformed native list definitions appear in `LegacyDocUnsupportedFeatures` as `Numbering` losses and block normal saving. The [DOC compatibility contract](../Docs/officeimo.word.legacy-doc-compatibility.md) describes supported levels and numbering limits.

The List Paragraph style retains contextual spacing and its supported paragraph formatting in native DOC, including when the style is used only in a header or footer.

Advanced drawing, structured comparison, field evaluation, and evidence boundaries are documented in [Word advanced editing and evidence contracts](../Docs/officeimo.word-advanced-contracts.md). The contracts distinguish persisted drawing geometry from desktop Word layout, detected relocation from native move revisions, and supported legacy DOC writing from arbitrary DOC authoring.

For untrusted files, capability preflight, binary DOC/XLS/XLSB loss policies,
macro and embedded-payload handling, and the executable compatibility corpus,
see the [Word and Excel interoperability guide](../Docs/officeimo.word-excel-interoperability.md).

## Examples

The quick start shows the smallest useful document. These examples show the kinds of document work that belong in `OfficeIMO.Word` itself.

### Paragraphs and runs

```csharp
var paragraph = document.AddParagraph("Status: ");
paragraph.AddText("Approved").Bold = true;
paragraph.AddText(" on ");
paragraph.AddText(DateTime.Today.ToString("yyyy-MM-dd")).Italic = true;
```

`KerningMinimumFontSize` controls the minimum font size at which a run uses kerning.
Set it to `null` to inherit the threshold or `0` to disable kerning. Values from `0` to
`1638` points round to the nearest half point and persist in DOCX and supported native DOC content.
The property reads the run's explicit threshold; an inherited value reads as `null`.

```csharp
var title = document.AddParagraph("AV typography");
title.FontFamily = "Arial";
title.FontSize = global::OfficeIMO.OfficeLength.Points(24);
title.KerningMinimumFontSize = global::OfficeIMO.OfficeLength.Points(8);
```

### Footnotes and endnotes

Add notes to body paragraphs, including paragraphs in table cells:

```csharp
document.AddParagraph("A statement with supporting detail.")
    .AddFootnote("The supporting detail.");

var cell = document.AddTable(1, 1).Rows[0].Cells[0];
cell.Paragraphs[0].Text = "A statement in a table.";
cell.Paragraphs[0].AddEndnote("Additional background.");
```

The document and section `Footnotes` and `Endnotes` collections include references in nested tables and follow their body source order. Each collected note retains its own reference, including when several references share a run. Edit its `Paragraphs` or call `Remove()` to change the selected note while preserving sibling references and surrounding text. `AddFootnote` rejects header and footer paragraphs before changing the document.

### Tables with structure

`table.Rows[0].AddCell()` appends a cell and returns the attached `WordTableCell` for editing.

```csharp
var table = document.AddTable(3, 3);
table.Rows[0].Cells[0].Paragraphs[0].Text = "Area";
table.Rows[0].Cells[1].Paragraphs[0].Text = "Owner";
table.Rows[0].Cells[2].Paragraphs[0].Text = "Status";
table.RepeatHeaderRow = true;
table.Style = WordTableStyle.TableGrid;

table.Rows[1].Cells[0].Paragraphs[0].Text = "Documents";
table.Rows[1].Cells[1].Paragraphs[0].Text = "Operations";
table.Rows[1].Cells[2].Paragraphs[0].Text = "Ready";

table.MergeCells(row: 2, column: 0, rowSpan: 1, columnSpan: 3);
table.Rows[2].Cells[0].Paragraphs[0].Text = "Generated by OfficeIMO.Word";
```

Use `table.Rows[0].MinimumHeight = OfficeLength.Points(20)` to set a minimum height that grows with cell content. `Height` sets an exact physical height; setting either property replaces the other constraint. Setting `MinimumHeight` to null removes a minimum constraint while preserving an exact height.

Table-level shading uses `table.StyleDetails.ShadingFillColor`, `ShadingColor` and `ShadingPattern`, with `OfficeColor` values. These settings read and write direct table formatting, including imported tables without a named style. For example, set `ShadingFillColor = OfficeColor.Parse("80C0FF")` for the fill and `ShadingPattern = WordShadingPattern.Clear`. With positive cell spacing, the table fill colors the gaps between cells. Set `ShadingFillColor` or `ShadingPattern` to null to remove direct shading and restore style inheritance. Clearing `ShadingColor` retains the fill and pattern. Cell shading remains independent through `table.Rows[row].Cells[column]`; table gap formatting does not replace cell-style colors.

DOCX retains table-level shading. Native DOC saving accepts clear shading patterns and Word 97–2003 palette colors; it rejects visible table gap shading when cell spacing is positive. Zero spacing or an automatic gap fill addresses the spacing restriction; unsupported patterns and colors still require changes before saving as DOC. Cell fills retain their own direct, conditional and ordinary style precedence, including automatic fills that clear a lower-priority color.

### Headers and footers

```csharp
document.PageSetup.Header.AddParagraph("Internal report");
document.PageSetup.Footer.AddParagraph()
    .AddText("Page ")
    .AddPageNumber();
```

### Images

```csharp
var paragraph = document.AddParagraph();
var image = paragraph.AddImage("logo.png", width: OfficeLength.Pixels(160), height: OfficeLength.Pixels(64));
```

`WordImage.Crop` selects a source rectangle without resizing the displayed frame. Each value is the fraction to remove from that edge. This example removes 10% from the left and 5% from the right.

```csharp
image.Crop = new OfficeImageSourceCrop(left: 0.1, top: 0, right: 0.05, bottom: 0);
```

Set `image.Crop` to `OfficeImageSourceCrop.None` to restore the full source. Imported negative margins read as zero. Word-to-PDF reports `NativeImageCropApproximated` when it approximates source outsets.

Use `image.Clone(destinationParagraph)` to copy an image to another paragraph,
header, footer, or document. The destination owns its image relationships and fresh DrawingML
identifiers. Cloning preserves VML shapes and their referenced definitions, and remaps
embedded SVG extension resources along with the primary image.

Managed page previews and PDF export prefer an embedded SVG, including Word's
`asvg:svgBlip` extension. If the SVG is unavailable or uses unsupported features,
the renderer uses the image's bitmap fallback when one is present. SVG support
uses the shared managed drawing engine; images with neither a supported vector
nor a usable fallback remain visible in conversion diagnostics.

Optimize embedded images before saving a separate copy:

```csharp
using OfficeIMO.Drawing;
using OfficeIMO.Word;

using var document = WordDocument.Load("input.docx");
var options = new WordImageOptimizationOptions {
    Mode = OfficeImageOptimizationMode.DownsampleAndRecompress,
    TargetDpi = 144,
    JpegQuality = 85
};
WordImageOptimizationReport report = document.OptimizeImages(options);
document.Save("optimized.docx");
Console.WriteLine($"{report.OptimizedCount} images changed; {report.BytesSaved} media bytes saved.");
```

`AnalyzeImageOptimization(options)` evaluates the same candidates without changing media; it also works on a read-only document. Reports contain one item per unique media part, original/final dimensions and encoded sizes, reference counts, candidate metadata evidence, and preservation reasons. `RequiredStagedBytes` gives the combined original/candidate bytes needed to apply the proposed replacements; preserved parts do not consume that budget. Measure whole-file savings after saving: ZIP compression and document normalization can change that result.

`Downsample` is the default mode. `Recompress` retains pixel dimensions and explicitly re-encodes JPEGs at the selected quality; `DownsampleAndRecompress` combines both. PNG, JPEG, single-page TIFF, and static WebP retain their media type. BMP and static GIF candidates use PNG carriers while keeping drawing relationship IDs. Larger candidates remain unchanged by default. Animated/multi-page images, unsupported vectors, unreferenced media, and unsafe placement geometry are preserved. Linked images are counted without fetching them.

The inventory visits all package stories and XML media references, including body paragraphs, tables, headers, footers, notes, comments, DrawingML, and VML. Shared media uses the greatest pixel demand across its placements; crop edges increase that demand. Cropping remains editable and hidden crop pixels remain in the image. Tile fills, unresolved group transforms, relative sizing, and other unknown placements block downsampling for the shared part; explicit same-size recompression can still apply.

Candidates are staged before mutation, with cooperative cancellation and rollback. Default limits are 32 MiB per encoded image, 128 MiB of staged originals/candidates, and 10,000 package parts. Metadata loss, including deliberate `Strip` or selective removal, blocks replacement unless `AllowMetadataLoss` is explicit. Signed packages block mutation unless `SignatureMutationPolicy` is set to `RemoveInvalidatedSignatures` or `PreserveSignatureMarkup`; saving that package also requires the same policy on `WordSaveOptions`. `CompressionQuality` records Word's compression-state hint; use `OptimizeImages` to change the encoded bytes.

For supported legacy DOC inline pictures, optimization uses the same projected media API and native save preflight. The [legacy compatibility guide](../Docs/officeimo.word.legacy-doc-compatibility.md) describes the supported subset. The [workflow runner](officeimo.workflows-guide.md#optimize-embedded-word-images) provides source-preserving file and batch publication.

### Hyperlinks and bookmarks

```csharp
document.AddParagraph("Jump target").AddBookmark("target-section");
document.AddParagraph()
    .AddHyperlink("Open project site", new Uri("https://github.com/EvotecIT/OfficeIMO"));
document.AddParagraph()
    .AddBookmarkLink("Jump inside document", "target-section", new WordHyperlinkOptions { ApplyStyle = true });
```

`AddBookmark` on a paragraph marks a position. To bookmark, comment on or link text that is already in the document, including part of a run or several paragraphs, use a [text range](officeimo.word-guide.md#text-ranges).

### Fields and table of contents

```csharp
document.AddParagraph("Chapter 1").Style = WordParagraphStyle.Heading1;
document.AddParagraph("Section 1.1").Style = WordParagraphStyle.Heading2;
WordField contents = document.Paragraphs[0].AddField(WordFieldType.TOC);
contents.UpdateField = true;
contents.Paragraph.Style = WordParagraphStyle.Normal;
```

`UpdateFields()` evaluates the full deterministic field subset in the body, headers, footers, footnotes and endnotes, and returns a `WordFieldUpdateReport` with the outcome of each field it found there. Fields inside comments are not scanned, and `PAGE` fields outside the body, such as page numbers in headers and footers, are reported as skipped and keep their stored result for Word to refresh. Options narrow or extend the refresh. By default it leaves tables of contents as they are and does not change `Settings.UpdateFieldsOnOpen`: a table of contents added with OfficeIMO asks Word to rebuild it on open until it is regenerated with `UpdateTablesOfContents` (a locked table of contents, or `UpdateFieldsOnOpen` set by the caller, keeps that request), and one in a loaded document may not, so set `document.Settings.UpdateFieldsOnOpen = true` to have Word rebuild it. Locked fields keep their stored results. To write final entries without Word, regenerate them and take page numbers from OfficeIMO's own page layout, the engine behind PDF conversion:

```csharp
document.UpdateFields(new WordFieldUpdateOptions {
    UpdateTablesOfContents = true
}.WithPdfLayoutPagination());
```

Each table of contents becomes a complete TOC field with one hyperlinked entry per heading and a `PAGEREF` page number, and the document is no longer flagged to update fields on open. Reference `OfficeIMO.Word.Pdf` and add `using OfficeIMO.Word.Pdf;` for `WithPdfLayoutPagination()`. This explicit engine selection lays out a copy of the document, so it costs about as much as a PDF conversion; without it, `PAGEREF`, `NUMPAGES` and body `PAGE` fields use explicit page and section breaks. Pass the PDF export options, `WithPdfLayoutPagination(pdfOptions)`, when the application supplies its own fonts: the page numbers then come from the same layout as `SaveAsPdf` with those options, including font registrations, substitutions and the resource policy ([example](../Sources/OfficeIMO.Word.Pdf/README.md#table-of-contents-page-numbers-from-the-same-layout)). Headings are paragraphs with `Heading1`-`Heading9` styles, heading styles copied by a merge (such as `heading 1_0`), or outline levels from the paragraph or its style.

`TablesOfContentsOnly` regenerates the tables of contents the same way but refreshes only the fields inside them, their `PAGEREF` page numbers, and leaves every other field result as it is.

### Append documents

`AppendDocument` copies another document's body together with the styles, lists, images, hyperlinks, headers, footers, footnotes, endnotes and comments it uses. List, note, comment, bookmark, drawing and content-control ids are renumbered, and bookmarks whose names already exist are renamed along with the hyperlinks and fields that target them.

```csharp
using var pack = WordDocument.Load("cover.docx");
foreach (string brief in briefs) {
    using var source = WordDocument.Load(brief);
    pack.AppendDocument(source);
}

pack.UpdateFields(new WordFieldUpdateOptions { TablesOfContentsOnly = true }.WithPdfLayoutPagination());
pack.Save("pack.docx");
```

Refresh only the tables of contents after appending. A full field update evaluates `DOCPROPERTY`, `TITLE`, `AUTHOR` and the other property fields in the appended content against the pack's own properties, so each brief would show the cover's values instead of its own.

`StyleConflictMode` decides what happens when a source style matches a destination style by name (or id) but is defined differently. Matching styles with the same definition are shared, and styles the destination lacks are copied, in every mode:

- `Rename` (default) keeps the appended content looking as it did: the source style is copied under a new id and name, such as `Heading1_0` / `heading 1_0`, and the appended paragraphs, runs, tables and lists point to it. Styles that number paragraphs with a list are always copied. When the document defaults differ, the source's root paragraph styles take a copy of the source defaults, and paragraphs without a style name the source default style explicitly.
- `KeepTarget` formats the appended content with the destination's definition.
- `Overwrite` replaces the destination's definition with the source one, so destination content using the style changes too.

`SectionMode` decides how page setup is kept:

- `KeepSourceSections` (default) closes the destination's last section with a section break, so each part keeps its page size, margins, orientation, headers and footers.
- `UseDestinationSections` continues the appended content in the destination's last section and drops the source section breaks.

Content after a source section break keeps its own page setup. A source section without its own header or footer would otherwise inherit the destination's last one, so it gets an empty one instead.

### Split documents

`SplitBySection()` returns one new document per section; `SplitByHeading(level)` starts a new document at every top-level paragraph whose heading level is `level` or higher, with any text before the first heading as its own piece. Headings are recognised by the outline level of the paragraph or its style chain, or by a `heading N` style name.

```csharp
using var handbook = WordDocument.Load("handbook.docx");
IReadOnlyList<WordDocument> chapters = handbook.SplitByHeading(level: 1);
for (int i = 0; i < chapters.Count; i++) {
    using WordDocument chapter = chapters[i];
    // A piece before the first heading may hold only a table or a picture.
    string title = chapter.Paragraphs.FirstOrDefault(p => !string.IsNullOrWhiteSpace(p.Text))?.Text ?? $"Part {i + 1}";
    chapter.Save(Path.Combine("chapters", $"{i + 1:D2} {title}.docx"));
}
```

Each piece is a copy of the source package with the rest of the body removed, so settings, theme, fonts and document properties carry over. The section the piece ends in closes it, and headers and footers the first section inherited in the source are written into it. Styles, lists, images, hyperlinks, embedded objects, headers, footers, footnotes, endnotes and comments the piece no longer uses are removed. Bookmarks and comment ranges cut by a piece boundary are dropped, and a complex field cut by a boundary is closed or loses its trailing marks so every piece opens cleanly; tables of contents keep their entries until fields are updated. The source document is not changed.

### Plain DOCX templates

Use ordinary `{{Name}}` placeholders when a Word-authored layout should bind directly to an application model. Scalar placeholders retain the formatting of the first template run, while repeated and conditional marker paragraphs can surround paragraphs, lists, or tables.

```csharp
using var document = WordDocument.Load("invoice-template.docx");

var values = new Dictionary<string, object?> {
    ["Customer"] = new Dictionary<string, object?> { ["Name"] = "Northwind Traders" },
    ["Lines"] = new object[] {
        new Dictionary<string, object?> { ["Description"] = "Assessment", ["Amount"] = 1200m },
        new Dictionary<string, object?> { ["Description"] = "Implementation", ["Amount"] = 3400m }
    },
    ["Portal"] = new WordTemplateHyperlink("Open invoice", new Uri("https://example.com/invoices/42"))
};

WordTemplateResult result = WordTemplate.Apply(document, values).EnsureComplete();
document.Save("invoice-42.docx");
```

Inside the DOCX, use `{{Customer.Name}}` for values and put block markers on their own paragraphs:

```text
{{#each Lines}}
{{Description}} — {{Amount}}
{{/each Lines}}
```

The dictionary overload is trimming and NativeAOT safe. A POCO overload is available for convenience and is annotated because it reflects over public properties. See the [template guide](https://officeimo.com/docs/word/templates/) for conditions, nested blocks, images, diagnostics, and the executable proof workflow.

### Mail merge fields

```csharp
var merge = document.AddParagraph();
merge.AddText("Customer: ");
merge.AddField(new WordFieldBuilder(WordFieldType.MergeField)
    .AddInstruction("CustomerName"));

var totalField = new WordFieldBuilder(WordFieldType.MergeField)
    .AddInstruction("OrderTotal")
    .Format(WordFieldFormat.Arabic);
merge.AddField(totalField);
```

For a strict merge, use the structured result rather than assuming every field was bound:

```csharp
WordMailMergeExecutionReport report = WordMailMerge.Execute(
    document,
    new Dictionary<string, string> {
        ["CustomerName"] = "Ada Lovelace",
        ["OrderTotal"] = "1234.5"
    });

report.EnsureComplete();
```

The report distinguishes merged fields, missing values, and unsupported formatting. `ExecuteBatch(...)` retains the same evidence for every output record.

### OPC package signatures

```csharp
using OfficeIMO.Security;
using OfficeIMO.Word;

IOfficeSecurityProvider security = OfficeSecurityProvider.Default;
OfficePackageSigningResult signing = WordDocument.SignPackage("report.docx", security, signingCertificate);
if (!signing.Succeeded) Console.WriteLine(string.Join(Environment.NewLine, signing.Details));

OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures("report.docx", security);
```

OPC package signing does not sign VBA code. `SignPackage(...)` throws only for caller errors and reports every other
failure in the result, leaving the file unchanged. `ValidateSignatures(...)` takes a path or a stream, so a document
saved to memory can be validated before it is written out; it checks digests, signature math, signer trust and RFC 3161
timestamps. `InspectSignatures()` remains available without `OfficeIMO.Security`; it describes the loaded document's
signature markup and does not claim digest, signature, or certificate trust. Excel, PowerPoint and Visio use the same
methods and result types.

Saving a signed document is blocked by default with `WordSignatureSavePolicyException`, because the rewritten
package invalidates existing signatures. Set `WordSaveOptions.SignatureMutationPolicy` to
`OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures` to drop the signature parts and the application
signature flag, or to `PreserveSignatureMarkup` to keep the now-untrusted markup, for example before re-signing.
Excel and PowerPoint use the same option on `ExcelSaveOptions` and `PowerPointSaveOptions`.

```csharp
using WordDocument document = WordDocument.Load("report.docx");
document.AddParagraph("Edited after signing");
document.Save(new WordSaveOptions {
    SignatureMutationPolicy = OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures
});
```

### VBA macro-project signatures

Signature parts in saved `.docm` and `.dotm` files can be inspected on every
supported platform without executing VBA:

```csharp
OfficeVbaSignatureInfo signatures =
    OfficeIMO.OfficeDocument.Inspect("automation.docm", new OfficeIMO.OfficeInspectOptions {
        IncludeContent = false, VbaSignatures = new OfficeVbaSignatureInspectionOptions()
    }).VbaSignatures!;
```

Managed VBA signing and content-binding validation work on every supported
platform through `SignVbaProject(...)` and `ValidateVbaSignatures(...)`, the same
methods Excel and PowerPoint use. Signing blocks existing OPC package signatures
by default (`OfficeVbaSigningOptions.AllowPackageSignatureInvalidation`),
clears existing VBA signatures, creates and verifies the legacy, agile, and V3
profiles, proves that `vbaProject.bin` and the source package did not change
concurrently, and atomically replaces the package only after final validation.
When both signature kinds are needed, sign the VBA project first and the OPC
package last:

```csharp
using System.Security.Cryptography.X509Certificates;
using OfficeIMO.Security;
using OfficeIMO.Word;

IOfficeSecurityProvider security = OfficeSecurityProvider.Default;
var options = new OfficeVbaSigningOptions();
options.CmsVerification.CertificateValidation.RevocationMode =
    X509RevocationMode.Online;

OfficeVbaSigningResult signing = WordDocument.SignVbaProject(
    "automation.docm",
    security,
    signingCertificate,
    options);

OfficeVbaSignatureValidationResult validation =
    WordDocument.ValidateVbaSignatures("automation.docm", security, options);
```

The caller supplies the certificate and `IOfficeSecurityProvider`; OfficeIMO
does not discover or persist private keys. Validation combines managed MS-OVBA
content binding with CMS signature, caller-controlled certificate-chain,
revocation, and RFC 3161 timestamp policy. Set
`ValidateWithWindowsSipWhenAvailable` only when a registered Microsoft Office
SIP should provide an additional differential check. Microsoft Office, SignTool,
and `offclearsig.exe` are not runtime dependencies. OfficeIMO does not execute VBA.

### VBA source editing

`GetVbaProject()` returns a detached [native VBA model](officeimo.core-guide.md#native-vba-projects),
or `null` when the document has no project. Apply edits explicitly:

```csharp
using OfficeIMO;
using OfficeIMO.Word;

using var document = WordDocument.Load("automation.docm");
OfficeVbaProject project = document.GetVbaProject()!;
project.SetModuleSource("Helpers",
    "Public Function Value() As Long\r\nValue = 73\r\nEnd Function\r\n");
document.VbaProject(project);
document.Save("updated.docm");
```

To create a project without a seed file, use `OfficeVbaProject.Create()`, add
standard/class modules, and pass it to `SetVbaProject`. Word supplies the required
`ThisDocument` identity and supplementary VBA data when absent. Existing
supplementary data and opaque designer content are preserved. Document classes
from another Office host are rejected. Source editing adds no runtime dependency.

Changes to a signed VBA project require
`new OfficeVbaEditOptions { RemoveSignatures = true }`; unchanged projects
retain signatures. Re-sign after editing. `Macros` reports logical directory
names for valid projects, and `RemoveMacro` uses the shared native editor for
standard/class modules. Host document/designer removal and protected-project
mutation are rejected.

### Content controls

```csharp
document.FillContentControlValues(new Dictionary<string, object?> {
    ["Name"] = "Ada Lovelace",
    ["Approved"] = true,
    ["DueDate"] = DateTime.Today
});

IReadOnlyDictionary<string, object?> values = document.ExtractContentControlValues();
document.ValidateContentControlValues(values).EnsureValid();
```

Form filling respects content-control locks. A supplied value for a control with
`contentLocked` or `sdtContentLocked` causes `FillContentControlValues` to throw
`InvalidOperationException` before applying any form values. Validation reports
`WordContentControlFormIssueKind.LockedControl` for the same target. Omit locked
fields from the map when filling the editable fields of a form.

An `sdtLocked` control remains fillable because that lock only prevents deleting
the control. Replacing a picture or repeating section also rejects locked nested
controls that would be removed. Direct control setters remain authoring APIs for
intentional document edits.

### Word XML interchange

Use `WordDocument.Load` to open Word Flat OPC and Word 2003 XML. The XML content
identifies the format. Flat OPC reconstructs the Open XML package, including
document and template parts. The import preserves XML part roots and their
namespace bindings. Import rejects sources containing package signature parts
with `NotSupportedException`. XML declarations, processing instructions and
comments outside part roots do not travel through the standalone XML representation.

Word 2003 XML projects named paragraph, character and table styles, their
inheritance and font defaults, rich run formatting, paragraph spacing, indents,
tabs and borders into an editable document. Tables retain their grid, widths,
cell spans, row settings, shading and borders. Embedded raster pictures retain
their bytes and VML geometry; hyperlinks use native package relationships.
Headers and footers have their own parts and image relationships. Inline footnotes
and endnotes retain their body anchors, reference suppression, multiple paragraphs,
blank paragraphs, rich text, tables, pictures and hyperlinks in native note parts.
Use `Footnotes`, `Endnotes` and `Inspect()` to read the notes, and edit their live
paragraph runs before saving DOCX. Literal custom marks stay in their source
positions; import does not infer missing reference text. Custom-reference appearance
is unqualified and reports `WORDML2003_NOTE_REFERENCE_APPROXIMATION`, which strict
load rejects while permissive import retains the note content and suppression.
Nested notes, notes in headers or footers, special separator types and unsupported
note settings remain
reported losses. Section page sizes, margins, columns and document grids retain
their supported native values.

Ordinary list definitions and instances become editable numbering through the
same list model used by DOCX. The native Word reference qualifies decimal and
bullet markers, two-level numbering, continuation across plain paragraphs and
separate restarts. Start overrides, direct and style bindings, and supported
level fonts, indents and tabs retain their native numbering properties.
Unsupported picture bullets and legacy declarations, and unresolved list
bindings, remain reported losses. Invalid identifiers and duplicate definitions,
instances or levels are rejected.

The load report records unsupported elements and formatting attributes, including
unsupported list definitions, floating text frames, non-picture drawings, active
content and unsupported document settings. `WordLoadOptions.LossPolicy = OfficeLossPolicy.Fail` rejects
sources that require those omissions. Import never retrieves linked resources.
Legacy enumeration spellings map to native values. An unsupported value omits
its containing property and appears in the load report.

```csharp
OfficeConversionReport report = null!;
using var document = WordDocument.Load("source.xml", new() { OnReport = r => report = r });
report.ThrowIfLoss();
document.SaveCopy("converted.docx");
```

Word XML input is detached from the source. Save to an explicit Word destination.
For a standalone XML consumer, call `ExportFlatOpc` on the Word document.

```csharp
using var document = WordDocument.Load("report.docx");
File.WriteAllBytes("report.xml", document.ExportFlatOpc());
```

The lower of `WordLoadOptions.MaxInputBytes` and `MaxLegacyInputBytes` limits
Word XML input (512 MiB by default). The package made from it has the same limit,
but never less than 64 MiB. Flat OPC
export follows the signed-document save policy and emits clear XML. Set the save
password explicitly to null to export an encrypted source as clear XML.

### Legacy DOC files

```csharp
using OfficeIMO;
using OfficeIMO.Word;
using OfficeIMO.Word.Legacy;

using WordDocument document = WordDocument.Load("legacy-input.doc");
document.Save("converted-output.docx");

DocWriteAssessment assessment = document.AssessLegacyDocWrite();
if (assessment.IsSupported) {
    document.Save("legacy-output.doc");
}

OfficeIMO.OfficeConverter.Convert("legacy-input.doc", "converted-output.docx");
OfficeIMO.OfficeConverter.Convert("openxml-input.docx", "legacy-output.doc");

OfficeIMO.OfficeConversionReport importReport = null!;
using WordDocument imported = WordDocument.Load("legacy-input.doc",
    new WordLoadOptions { LossPolicy = OfficeLossPolicy.Fail, OnReport = report => importReport = report });
imported.Save("converted-output.docx");
foreach (OfficeIMO.OfficeDiagnostic diagnostic in importReport.Diagnostics)
    Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
```

Legacy `.doc` support is first-party and dependency-free at runtime. The reader
projects supported paragraphs, formatting, styles, tables, sections, headers,
footers, bookmarks, fields, notes, comments, revisions, and inline pictures into
the normal `WordDocument` model. Native writing preflights the destination subset;
supported inline pictures retain inset crops and can use `OptimizeImages` before
saving. Default fonts and Normal style formatting are materialized in the native
stylesheet.

Floating drawings, unsupported image effects and transforms, embedded objects,
and other unprojected legacy content are diagnosed or blocked. File optimization
workflows refuse to publish incomplete legacy projections. Set
`OnReport` on `WordLoadOptions` to review
import diagnostics, and call `report.ThrowIfLoss()` before saving when any
reported loss must block output. Normal saves block unsupported or preserve-only
legacy content; set `LossPolicy = OfficeLossPolicy.Report` on `WordSaveOptions` only after reviewing
and accepting that loss.
See [DOC and DOCX compatibility](../Docs/officeimo.word.legacy-doc-compatibility.md)
for the current capability matrix and safety contract. Use the
[migration guide](Migration/3.5-and-earlier.md#legacy-doc-and-xls-api-changes) for canonical API replacements.

### Import additional legacy word-processing formats

`WordDocument.Load` also opens selected WordPerfect, WordStar, Ami Pro, Lotus Word Pro, Microsoft Works/Write, and Word for DOS sources. It recognizes them by content when the input is not a Word package, Word XML or binary DOC file, so ordinary DOCX loads are unchanged. No additional package is required. The readers are part of `OfficeIMO.Word` and start no other application. Set `AllowLegacyProjection = false` to refuse these families.

```csharp
using OfficeIMO;
using OfficeIMO.Word;
using OfficeIMO.Word.Legacy;

using WordDocument document = WordDocument.Load("archive.wpd", new WordLoadOptions {
    LegacyImport = { RequireStructured = false, FormatHint = WordProcessorFormat.WordPerfect },
    OnReport = report => {
        foreach (OfficeDiagnostic diagnostic in report.Diagnostics) {
            Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
        }
    }
});
foreach (WordParagraph paragraph in document.Paragraphs) Console.WriteLine(paragraph.Text);

document.Save("archive.docx");
```

The import never saves back to these source formats, executes macros or embedded code, activates embedded objects, or resolves external links. The document it returns is not associated with the source file, so saving needs an explicit `.docx` destination. The load report starts with a `legacy-word-processor-imported` diagnostic naming the detected profile and whether recovery was structured or salvage, followed by feature-level findings; `LossPolicy = OfficeLossPolicy.Fail` refuses a lossy import. `FormatHint` selects the family for a weak or damaged signature, and `RequireStructured` rejects salvage recovery. Existing Word converter packages can export the document to ODT, HTML, Markdown, or PDF.

#### Profile coverage

| Family/profile | Quality | Recovered today | Explicit boundary |
| --- | --- | --- | --- |
| WordStar 3-7 character streams | Structured | hard and soft returns, paragraphs, common inline formatting, page breaks, selected dot commands, bounded notes/comments, paragraph-style names, and inert graphics references | printer/font/color/style-library sequences and unrecognized dot commands are reported; text-marker lists are identified as inferred |
| Ami Pro SAM 4 | Structured | style definitions, paragraphs, basic character styles, fonts, RGB color, alignment, spacing, page-break and keep properties, and source style names | the current structured profile is ASCII-only; code pages, frames, equations, images, tables, and additional inline tags remain open |
| Weak WordStar or non-SAM4 Ami Pro input with an explicit hint | Salvage | bounded text and paragraphs | a hint selects the family but does not upgrade weak input to structured quality |
| WordPerfect 5.x records | Structured | prefix directories and fonts, paragraph and character records, basic formatting, rectangular tables and widths, anchored footnotes/endnotes, headers/footers, page breaks and explicit geometry | merged/nested tables and tables inside running stories are rejected; source style libraries, fields, advanced cell formatting, and graphics are reported as loss |
| WordPerfect 6.x records | Structured | typed prefix packets and fonts, paragraphs, basic formatting and RGB color, rectangular tables and widths, anchored notes, headers/footers, page breaks and explicit geometry; basic cached WPG1 vectors as inline PNG images | merged/nested tables are rejected; style libraries, lists, fields, other WPG profiles, and floating box layout are reported as loss; WPG1 lines, polylines, polygons, rectangles and unrotated ellipses use solid fills/strokes and an explicit palette or the first sixteen default colors |
| Weak or other WordPerfect profiles | Salvage | bounded document-area text, paragraphs, offsets, and active-content marker inventory | weak input does not gain structured quality from its extension or a format hint |
| Lotus Word Pro LWP | Salvage | bounded text plus compound-content safety inventory | document zones, styles, notes, tables, graphics, and layout are not yet reconstructed |
| Microsoft Works word 2-8 | Salvage | bounded text and paragraphs plus compound-content safety inventory where applicable | formatting, fields, notes, tables, images, and layout are not yet reconstructed |
| Microsoft Write WRI | Salvage | bounded text and paragraph runs | formatting runs, objects, headers, footers, and layout are not yet reconstructed |
| Microsoft Word for DOS 4-6 | Salvage | bounded text and paragraphs | formatting, annotations, objects, and layout are not yet reconstructed |

`Structured` means the input passed the documented profile grammar, not that conversion is lossless. Inspect the diagnostics passed to `OnReport`, or set `LossPolicy = OfficeLossPolicy.Fail` on `WordLoadOptions` when salvage recovery, inert content, or any known approximation must fail the workflow. Detection combines stable signatures and validated grammar with an optional source name; resource limits and cancellation apply before and during parsing.

WordPerfect 5 and 6 use separate record grammars. Encrypted documents and malformed record gates, references, or table grids fail import. Deleted WordPerfect 6 undo text is excluded. Basic WPG1 vectors are rasterized at 96 DPI. `Limits.MaxResourceBytes` bounds graphics bytes and `Limits.MaxImagePixels` bounds total generated pixels across body and referenced stories. The five attributed WordPerfect fixtures and WPG1 fixture in `Sources/OfficeIMO.LegacyImport.Tests/Fixtures/WordPerfect` provide independent source evidence; specification-built tests cover tables, notes, malformed input, and shared budgets. Complete source-format preservation and pixel-identical layout are outside these profiles.

### Protection

```csharp
using OfficeIMO.Word;

document.Settings.Protect(new WordProtectionOptions {
    Type = WordDocumentProtectionType.ReadOnly,
    Password = "owner-password"
});
```

### Editable equations from the shared math model

```csharp
using OfficeIMO.Drawing;
using OfficeIMO.Word;

OfficeMathExpression equation = OfficeMath.Fraction(
    OfficeMath.Superscript(OfficeMath.Identifier("x"), OfficeMath.Number("2")),
    OfficeMath.Number("2"));

WordEquation wordEquation = document.AddEquation(equation);
wordEquation.Paragraph.AddText(" is editable Word math.");
```

`WordDocument.AddEquation(...)` and `WordParagraph.AddEquation(...)` map the shared expression directly to native OMML. Existing equations expose `ToExpression()`, `SetExpression(...)`, and `ToDrawing(...)`; `WordMathMarkup` converts between OMML and `OfficeMathExpression`. The adapter covers matrices and multi-column equation arrays, left/right scripts, centered limits, skewed fractions, delimiter lists, n-ary operators, and decorations. Display-equation replacement retains `oMathParaPr` presentation metadata. Shared `Stack` and `StretchStack` nodes fail closed because OMML has no lossless equivalent; use `OfficeMath.EquationArray(...)` explicitly if that alternate layout is acceptable. The reusable AST stays in `OfficeIMO.Drawing`, while Word owns only the OMML adapter.

Authored operator form and side-spacing metadata retained from MathML also fail
with `NotSupportedException`; editable OMML does not preserve that presentation
contract. Keep the MathML and use the shared renderer when those values must
survive, or explicitly choose an editable projection without them.
`WordDocument.AddEquation(...)` checks the expression before adding a paragraph.

### Convert Word content

PDF export lives in `OfficeIMO.Word.Pdf` and uses the first-party managed PDF engine. HTML and Markdown conversion use their adjacent adapter packages.

```csharp
using OfficeIMO.Word.Html;
using OfficeIMO.Word.Markdown;
using OfficeIMO.Word.Pdf;

string html = document.ToHtml();
using var markdownDocument = document.ToMarkdown(new WordMarkdownExportOptions());
string markdown = markdownDocument.ToMarkdown();
document.SaveAsPdf("report.pdf");
```

## Editable charts from shared data

New charts use the shared Modern fonts, gridlines, line widths and bar spacing.
Line series without an explicit marker choice show markers only for fewer than
three points; explicit visibility and point styling take precedence. Data-only
updates retain existing marker formatting.

Use `WordDocument.AddChart(OfficeChartType, OfficeChartData, ...)` or the corresponding
`WordParagraph.AddChart(...)` overload to create a native chart
with an embedded Excel worksheet. `WordChart.UpdateData(data)` updates its caches and
worksheet together, keeping the chart type, drawing dimensions, title, name, and alternative text.
The chart type carries the bar direction, grouping and 3-D shape, and series and slice colors go
on `OfficeSeries.Color` and `PointColors`. `Legend(position)` and `HideLegend()` show or remove the
legend, `CategoryAxisTitle(...)` and `ValueAxisTitle(...)` title the axes of either axis group and
their `...TextStyle(...)` methods format those titles. New charts have no data labels; `DataLabels(template)` turns them on for the whole chart and `SetSeriesDataLabels(...)` for one series or one point, by index or by name, with the same `OfficeChartDataLabelTemplate` Excel and PowerPoint charts take. Series and point indexes are zero-based in plot order.
Existing embedded packages must be XLSX; updates reject other package formats before changing
native data or package bytes.
External or unresolved workbook links also reject the update; embed an XLSX
workbook before replacing chart data.
Formula-linked titles, axis titles and custom labels retain their cached text as
native rich text; custom error bars retain cached numeric values as literals.
Updates reject uncached bindings and unqualified workbook-linked extensions
before changing the chart or worksheet.
Native axes retain their referenced identity, and compatible repeated layers
retain separate formatting when they share an axis pair. Repeated layers of
the same family and axis group with different axis pairs reject shared updates.
The shared writer supports column and bar grouping variants, line and area grouping variants,
pie, doughnut, radar, scatter, and bubble charts, and the 3-D column, bar, line, area and pie
kinds. A 3-D kind cannot be mixed with other kinds or use the secondary axis. Supported category combinations use each
series' `ChartType` and `AxisGroup`; scatter, bubble, horizontal bars, pie, doughnut, and radar
have the combination restrictions enforced by the shared chart contract.
For scatter and bubble charts, a series' `ChartType` must match the chart kind
or be omitted.

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Word;

using WordDocument document = WordDocument.Create();
var data = new OfficeChartData(new[] { "Pass", "Could not evaluate", "Fail" }, new[] {
    new OfficeSeries("Status", new[] { 8d, 2d, 1d }) {
        PointStyles = new OfficeChartPointStyle?[] {
            new OfficeChartPointStyle(fillColor: OfficeColor.Parse("#008000")),
            new OfficeChartPointStyle(noFill: true, outlineColor: OfficeColor.Black, outlineWidth: OfficeLength.Points(2)),
            new OfficeChartPointStyle(fillColor: OfficeColor.Parse("#C00000"))
        }
    }
});
WordChart chart = document.AddChart(OfficeChartType.Doughnut, data, new OfficeChartOptions {
    Title = "Status",
    Width = OfficeLength.Pixels(360),
    Height = OfficeLength.Pixels(240)
});
chart.Name = "Status distribution";
chart.RadialLayout(new OfficeChartRadialLayout(firstSliceAngleDegrees: 90, doughnutHolePercent: 70));
chart.AltText = "Eight passed, two could not be evaluated, and one failed.";
document.Save("status.docx");
```

Omitting point styles preserves existing native overrides during a data update; supply an
explicit array containing null entries to clear those points' fill and outline overrides.
`chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot)` reads supported two-dimensional
charts into the shared Drawing contract, including numeric X coordinates, bubble sizes,
category combinations, secondary-axis assignments, native plotting order, and point styles.
Word page images and Markdown SVG fallbacks use this projection. PDF uses it for bubble and
combination charts; its existing single-family route retains its separate cached-data limits.
Secondary value axes retain their own linear bounds, major/minor tick units and appearance, numeric label format, and title.
Use `chart.SecondaryValueAxis(new OfficeChartValueAxisLayout(minimum: 0, maximum: 1,
majorUnit: 0.2, numberFormat: "0%").WithTitle("Completion rate"))` on a chart with a secondary series.
Independent secondary colours, line styles and gridlines, and logarithmic or reversed scales still reject this snapshot.

Snapshots preserve chart and plot surfaces, primary axes and gridlines, radial geometry,
uniform body fonts, separate chart-title and axis-title fonts, uniform text size, style and
colour for titles, legends and axes, and basic data-label content,
separator, number format, and position. Mixed body fonts, per-point or series-specific labels,
best-fit radial leader lines, unsupported radial label positions, unsupported effects, and unrepresented outlines return false
without changing the native document. Native authoring remains available for these charts.
Outside-end radial leader lines are supported when they can be placed without crossing another doughnut ring.
Deleted axes suppress their lines. Primary tick-label placement (next to the axis, low, high or none),
automatic, minimum, maximum and explicit axis crossings, and value-axis display units are preserved: a
category axis crossing at zero runs along the zero line with its labels beside it, as in Office. Empty
cells keep the chart's blank-cell setting (gaps, connected lines or zero), and a title without text
shows the single series name, or Office's English "Chart Title" placeholder for an English chart with
several series. Nonstandard axis arrangements,
title shape fills or unsupported legend fills,
manual axis-title layouts, unsupported numeric formats, and nondefault bar spacing
require a richer projection and return false. Analytical overlays, empty, unequal or nonnumeric value caches,
inverted patterns and gradients, unresolved native style presets, per-entry legend text,
multiline, rotated or aligned text layouts, hierarchical categories of radial charts, visible secondary category axes,
category-label skipping, offsets or non-centered alignment, rounded chart frames, non-box bar shapes,
bar connector lines, chart drawing overlays, nondefault cross-between geometry, and nonidentity Word color-scheme mappings also reject projection. Visible-only
charts reject hidden rows or columns in their referenced workbook ranges; unrelated hidden cells do not affect the snapshot. Literal charts remain supported.
Pie and doughnut snapshots preserve supported per-slice explosion offsets in native charts and static exports.
Header and footer charts use relationships owned
by their containing story, including when the same relationship ID exists in the document body.

Category and scatter snapshots retain supported native line and marker appearance.
Call `snapshot.Data.Series[index].ToOfficeSeries()` to obtain the shared series,
including connecting-line visibility, stroke width and dash, marker shape and
size, marker outlines, and point overrides. Word page images and Markdown chart
drawings use that same series. Unqualified native dashes, curved lines, distinct
marker and connecting-line colours, unresolved automatic marker symbols, or unfilled marker treatments reject the
managed snapshot rather than changing their appearance. Cached projections are
bounded to 10,000 positions per Word cache and 100,000 positions across a chart.
Point overrides use a separate 1,000,000-record limit that counts stale and duplicate
records. Native series retain their plotting order. Gradients, custom or compound
outlines, and per-point marker overrides reject static projection. Supported filled
series outlines are inherited by points; explicit point outlines take precedence.
Picture markers reject static projection. Visible inherited markers require an explicit supported series symbol.
Small authored chart canvases retain explicit font, stroke and marker sizes; quality reports identify cramped or overflowing content.
PDF and page-image export skip a chart they cannot draw exactly and report the reason. Set
`ChartRendering.Fidelity` on `WordPdfExportOptions` or `WordImageExportOptions` to `OfficeChartFidelity.BestEffort`
to draw the closest approximation instead; each approximation is reported as a `chart-approximation` warning.

Category discovery checks all populated series before generating fallback labels.
The longest available category cache supplies labels, and shorter series retain
their positions with zero padding. Marker-only plots use the marker fill; a
marker fill cannot replace an unresolved connecting-line colour in a static export.

`RadialLayout` reads native pie rotation and doughnut hole size. `RadialLayout(...)`
updates an existing two-dimensional pie or doughnut chart. These settings survive
save/reopen, data updates, snapshots, managed images, PDF, and chart projections to Markdown.
Rotation is clockwise from the top (0–360 degrees); hole size is 10–90 percent.

## Native doughnut charts

`AddChart(OfficeChartType.Doughnut, data, options)` creates an editable native doughnut chart
with a 50-percent hole and its values in an embedded workbook. Replace the slices later with
`chart.UpdateData(data)`.

```csharp
var data = new OfficeChartData(new[] { "Pass", "Could not evaluate", "Fail" },
    new[] { new OfficeSeries("Checks", new[] { 8d, 2d, 1d }) });
WordChart chart = document.AddChart(OfficeChartType.Doughnut, data, new WordChartOptions {
    Title = "Status", Width = OfficeLength.Pixels(360), Height = OfficeLength.Pixels(180)
});
chart.SetDataPointStyle(0, 1,
    new OfficeIMO.OfficeChartPointStyle(noFill: true,
        outlineColor: OfficeIMO.OfficeColor.Black, outlineWidth: OfficeIMO.OfficeLength.Points(2)));
```

## Individual chart point styles

Use `chart.SetDataPointStyle(seriesIndex, pointIndex, style)` to apply an
`OfficeIMO.OfficeChartPointStyle` to a native Word chart. Solid fill, explicit no-fill,
outlines with optional joins, and seven hatch patterns are supported without changing
the chart values.
Passing null clears the point's fill and outline overrides.

Native save/reopen, chart snapshots, managed images, PDF export, and Markdown SVG chart
fallbacks carry supported point styles. Pie legend swatches follow their slices.
Static area charts use the opaque series fill, honor an explicit no-outline series,
and report unsupported per-point styling. Imported native point overrides remain
in the editable chart package.
See the [shared style example](officeimo.core-guide.md#style-individual-chart-points).

## SmartArt in headers and footers

Create diagrams through a paragraph in the containing story:

```csharp
WordSmartArt diagram = document.PageSetup.Header.AddParagraph()
    .AddSmartArt(OfficeDiagramKind.Process);
diagram.SetNodeText(0, "Review");
WordSmartArtNode approval = diagram.AddNode("Approve");
approval.Text = "Approve and publish";
```

Use `PageSetup.Footer` for a footer. `Nodes` exposes attached nodes in diagram order; a node retains its identity when moved and its text remains editable after reloading. DOCX diagram data, layout, colours,
quick style and any cached drawing use relationships owned by that header or
footer. Reopening and editing resolve those local relationships independently
of diagrams in the body, even when relationship IDs are reused.

PDF and page images repeat the diagram with the containing story. Supported
cached preset geometry is used when present; unsupported appearance still
carries the [SmartArt projection limits](../Sources/OfficeIMO.Word.Pdf/README.md#page-images-with-pdf-pagination).

## Managed image export

Word pages use the shared Word-to-PDF layout and Drawing renderer and can be returned as PNG, JPEG, TIFF, lossless WebP, or SVG without Office automation:

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Word;

byte[] webp = document.ToImage(new WordImageExportOptions {
    Format = OfficeImageExportFormat.Webp, Scale = 1.5
}).Bytes;

var options = new WordImageExportOptions {
    Format = OfficeImageExportFormat.Jpeg,
    PageSelector = OfficePageSelector.Parse("1"),
    MaxOutputWidth = 1600,
    MaxOutputHeight = 1200
};
options.RasterEncoding.Jpeg.Quality = 90;
OfficeConversionReport report = document.SaveAsImage("page-1.jpg", options);

document.SaveAsImages("pages",
    new WordImageExportOptions { PageSelector = OfficePageSelector.Parse("1-3") });
```

`ToImage` and `SaveAsImage` render the page chosen by `PageSelector`, or the first page when no selector is set; a selector that names several pages throws. `SaveAsImages(folder, options)` and `SaveAsImagesAsync(folder, options)` write pages in order without keeping earlier payloads.

Image export shares Word-to-PDF pagination, line breaks, fonts, headings and table borders. Paragraphs and cells flow across pages without preview ellipsis. `WordImageExportOptions.LayoutOptions` accepts the same `WordPdfExportOptions` as PDF conversion. For PDF and images from one conversion, use the [page-image route](../Sources/OfficeIMO.Word.Pdf/README.md#page-images-with-pdf-pagination).

`OfficeIMO.Word` owns the Word page adapter and references the first-party managed `OfficeIMO.Pdf` layout and page renderer. No Office installation or external conversion executable is required. `CreateVisualSnapshots()` exposes the resulting Drawing scenes and `TextSpans` with page text geometry.

The document package owns Word pagination and diagnostics; `OfficeIMO.Drawing` owns sizing, pixels, and encoding. The same fit limit applies to SVG and raster output.

## Content provenance

Add the `OfficeIMO` front-door package for the shared inspection entry point.

Inspect C2PA and AI-specific IPTC metadata in the package and its supported embedded images, then remove only the selected carriers:

```csharp
using OfficeIMO.Provenance;
using OfficeIMO.Word;

OfficeProvenanceReport report = OfficeIMO.OfficeDocument.Inspect("input.docx", new OfficeIMO.OfficeInspectOptions { IncludeContent = false, Provenance = new OfficeProvenanceOptions() }).Provenance!;
OfficeProvenanceRemovalResult result = WordDocument.RemoveProvenance("input.docx", "clean.docx");
```

Mutation of a signed package is blocked by default. Set `SignatureMutationPolicy = OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures` only when removing the now-invalid package signature is intentional. Optional cryptographic C2PA verification is provided by `OfficeIMO.Security`.

When the document is already in memory, inspect its encoded package bytes directly. This overload validates the package and inspects supported provenance without accessing the filesystem:

```csharp
using OfficeIMO.Word;
using OfficeIMO.Provenance;

static OfficeProvenanceReport InspectUploadedWord(byte[] packageBytes) =>
    OfficeIMO.OfficeDocument.Inspect(new MemoryStream(packageBytes), "upload.docx",
        new OfficeIMO.OfficeInspectOptions { IncludeContent = false, Provenance = new OfficeProvenanceOptions() }).Provenance!;
```

## Concealed-content inspection and cleanup

`OfficeDocument.Inspect(path, new OfficeInspectOptions { ContentSafety = new OfficeContentSafetyOptions() }).ContentSafety` reports native/inherited hidden runs, deleted revisions, tiny or zero-geometry text, explicit low contrast, comments/notes, alternative text, and exact Unicode evidence. Pass reviewed finding IDs to `WordDocument.RemoveSelectedContent(...)`; the package is reopened after cleanup, and signed-document mutation fails closed by default. These findings describe ingestion risk, not AI authorship.

## Hidden data and personal information

`InspectHiddenData()` lists properties, comments, tracked changes, reviewer identities, hidden text, document variables, RSIDs, custom XML, image metadata, printer settings and template references. `RemoveHiddenData(options)` removes the selected categories and reports each item's outcome. The [hidden data support matrix](officeimo.hidden-data-support-matrix.md) lists what each category covers and what stays.

## Accessibility checks

`InspectAccessibility()` checks the document body and returns an `OfficeAccessibilityReport`, the same report type as the PowerPoint checker, so one list, `EnsureCompliant()` gate and `ToJson()` output cover both formats. Each finding's `Location` reads `Document`, `Paragraph 12` or `Table 2`; `LocationIndex` is the zero-based paragraph and `ObjectId` and `ObjectName` identify a drawing. `WordAccessibilityOptions.Profile` takes `OfficeAccessibilityPolicyProfile.Default` or `Strict`. The rules:

| Code | Rule | Severity |
| --- | --- | --- |
| `accessibility-missing-document-title` | The package has no title | Error |
| `accessibility-missing-language` | No default language in the document defaults or the Normal style | Error |
| `accessibility-missing-alternative-text` | An image, shape, chart, SmartArt graphic or VML picture has no description or title and is not marked decorative. Text-box shapes with text are skipped | Error |
| `accessibility-heading-level-skipped` | A heading is more than one level below the previous heading | Warning (Error in `Strict`) |
| `accessibility-missing-headings` | 20 or more paragraphs of text and no headings | Warning (Error in `Strict`) |
| `accessibility-missing-table-header` | A data table with more than one row does not mark its first row as a header row | Error |
| `accessibility-layout-table` | A single-row table, a table holding a nested table, or a borderless table holding images. `IsHeuristic` is true and the severity stays Warning | Warning |
| `accessibility-link-text-missing`, `accessibility-unclear-link-label` | A hyperlink has no text, or text such as "click here", "here", "more" or a bare URL | Error |
| `accessibility-low-contrast` | Text with an explicit colour is below 4.5:1 (3:1 for 18 pt, or 14 pt bold) against its highlight, run, paragraph or cell shading, or the page colour. `MeasuredValue` and `RequiredValue` carry the ratios | Error |
| `accessibility-floating-object` | A drawing is anchored instead of inline with text | Warning (Error in `Strict`) |
| `accessibility-blank-paragraph-spacing` | Two or more consecutive empty body paragraphs | Warning (Error in `Strict`) |

Text with automatic colour is not checked, because Word picks a readable colour for it. `FixAccessibility(new WordAccessibilityFixOptions { Title = ..., Language = ..., MarkTableHeaderRows = true })` applies only the safe fixes: a missing title, a missing default language, and a header row on data tables that do not look like layout tables. It returns a fresh report.

## Forward-only DOCX writing

Use `WordDocument.CreateWriter` to write a new DOCX as content arrives. It takes a path or a writable stream, including streams that cannot seek. Call `Complete` to finalize the package.

```csharp
using var writer = WordDocument.CreateWriter("inventory.docx");
foreach (string line in inventoryLines) {
    writer.WriteParagraph(line, cancellationToken: cancellationToken);
}
writer.Complete(cancellationToken: cancellationToken);
```

The writer supports formatted runs, rectangular text tables, inline PNG and JPEG images, sections with primary text headers and footers, paragraph styles, and single-level lists. Reuse an image handle when inserting the same asset. Paragraphs and table rows are consumed in order. Part relationships, running stories, styles, lists and image sources take memory in proportion to the number of declarations, which is bounded by the writer options.

Path output is staged and published on successful completion. A caller-owned stream can contain an incomplete package after cancellation or an error. Use `WordDocument` for operations that edit earlier content or load an existing package.

### Desktop Word and large-document evidence

Word 16.0.20625.20142 opened the mixed-content test document with `OpenAndRepair=false`. The test checks formatted text including complex-script emphasis, two consecutive tables, inline images, list numbering, two sections, and both running stories through Word COM.

The table reports median write time and peak process working set across three fresh child processes per case. Both paths wrote the same text sequence to disk with default compression on Windows x64 build 26300, .NET 10.0.15 and an AMD Ryzen 9 9950X3D2. Validation reread every paragraph after measuring each write.

| Paragraphs | WordDocument peak (MiB) | Writer peak (MiB) | WordDocument time (ms) | Writer time (ms) |
| ---: | ---: | ---: | ---: | ---: |
| 10,000 | 60.45 | 38.62 | 63.54 | 10.44 |
| 100,000 | 128.69 | 38.81 | 305.74 | 77.49 |
| 1,000,000 | 808.78 | 40.00 | 1326.61 | 470.38 |

```powershell
dotnet run -c Release -f net10.0 --project Sources/OfficeIMO.Word.Benchmarks -- evidence --streaming --repeat 3 --json word-streaming.json
```
