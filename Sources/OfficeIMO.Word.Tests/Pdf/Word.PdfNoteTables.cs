using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_NoteTableRetainsSourceOrderCellStylesListsImagesAndLinks(bool endnote) {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        OpenXmlCompositeElement note = AddRichNoteFixture(source, endnote);
        note.RemoveAllChildren();
        WordList list = source.AddList(WordListStyle.Numbered);
        WordParagraph[] items = new[] { "NOTEBEFORE", "CELLITEMONE", "CELLITEMTWO", "NOTEAFTER" }
            .Select(text => list.AddItem(text)).ToArray();
        W.Paragraph[] paragraphs = items.Select(item => (W.Paragraph)item.Xml().CloneNode(true)).ToArray();
        string[] itemTexts = items.Select(item => item.Text).ToArray();
        WordPartXml.EditBody(source, body => {
            foreach (W.Paragraph paragraph in body.Elements<W.Paragraph>().Where(paragraph => itemTexts.Contains(paragraph.InnerText)).ToList())
                paragraph.Remove();
        });
        paragraphs[0].InsertAfter(NoteBodyMarker(endnote), paragraphs[0].ParagraphProperties!);
        W.Table table = CreateNoteTable(new[] {
            new[] { "CELLHEADER", "OPPOSITEHEADER" }, new[] { "", "IMAGELEFT" }
        }, repeatHeader: true);
        table.GetFirstChild<W.TableProperties>()!.TableStyle = new W.TableStyle { Val = "NoteCellTypography" };
        table.GetFirstChild<W.TableProperties>()!.TableLook = new W.TableLook { FirstRow = true };
        W.TableCell[] cells = table.Elements<W.TableRow>().Last().Elements<W.TableCell>().ToArray();
        cells[0].RemoveAllChildren<W.Paragraph>();
        cells[0].Append(paragraphs[1], paragraphs[2]);
        note.Append(paragraphs[0], table, paragraphs[3]);
        W.Paragraph cellImageParagraph = cells[1].Elements<W.Paragraph>().Single();
        var linkParagraph = new W.Paragraph();
        cells[1].Append(linkParagraph);
        cells[1].Append(new W.Paragraph(new W.Hyperlink(RichNoteRun("CELLANCHORLINK")) { Anchor = "NoteTableAnchor" }));
        CommitRichNote(source, endnote, note);
        RichNoteParagraph(source, endnote, note, paragraphs[3], paragraphs[3].Elements<W.Run>().First()).AddBookmark("NoteTableAnchor");
        WordParagraph imageParagraph = RichNoteParagraph(source, endnote, note, cellImageParagraph);
        using (var pixels = new MemoryStream(OfficeIMO.Tests.Pdf.PdfPngTestImages.CreateRgbPng((byte)0, (byte)180, (byte)80)))
            imageParagraph.AddText(string.Empty).AddImage(pixels, OfficeIMO.OfficeLength.Pixels(24), OfficeIMO.OfficeLength.Pixels(16), new OfficeIMO.Word.WordImageOptions { FileName = "note-table.png" });
        RichNoteParagraph(source, endnote, note, linkParagraph).AddHyperlink("CELLLINK", new Uri("https://example.test/note-table"));
        WordPartXml.EditStyles(source, styles => styles.Append(new W.Style(
            new W.StyleName { Val = "Note cell typography" },
            new W.TableStyleProperties(new W.RunPropertiesBaseStyle(
                new W.RunFonts { Ascii = ManagedTextShapingTestAssets.FamilyName, HighAnsi = ManagedTextShapingTestAssets.FamilyName },
                new W.Color { Val = "803040" }, new W.FontSize { Val = "26" })) { Type = W.TableStyleOverrideValues.FirstRow }) {
                Type = W.StyleValues.Table, StyleId = "NoteCellTypography" }));
        Assert.Empty(source.ValidateDocument());

        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        string original = WordPartXml.Document(document).OuterXml + LoadedNoteTableNotes(document, endnote).OuterXml + WordPartXml.Styles(document).OuterXml;
        WordPdfExportOptions options = FootnoteDiagnosticOptions();
        options.PdfOptions = (new PdfCreateOptions().RegisterNamedFontFamily(new PdfEmbeddedFontFamily(
            ManagedTextShapingTestAssets.FamilyName,
            ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(Enumerable.Range(32, 95).ToArray())))).KeepingResourcesOf(options.PdfOptions);
        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(options);
        for (int serialization = 0; serialization < 2; serialization++) {
            byte[] bytes = result.ToBytes();
            using var pdf = PdfPigDocument.Open(bytes);
            string text = Regex.Replace(string.Concat(pdf.GetPages().Select(page => page.Text)), @"\s+", string.Empty);
            foreach (string token in new[] { "NOTEBEFORE", "CELLHEADER", "OPPOSITEHEADER", "CELLITEMONE", "CELLITEMTWO", "IMAGELEFT", "CELLLINK", "CELLANCHORLINK", "NOTEAFTER" })
                Assert.Single(Regex.Matches(text, token));
            foreach (string item in new[] { endnote ? "1.iNOTEBEFORE" : "1.1NOTEBEFORE", "2.CELLITEMONE", "3.CELLITEMTWO", "4.NOTEAFTER" })
                Assert.Contains(item, text, StringComparison.Ordinal);
            Assert.True(text.IndexOf("NOTEBEFORE", StringComparison.Ordinal) < text.IndexOf("CELLHEADER", StringComparison.Ordinal));
            Assert.True(text.IndexOf("CELLITEMTWO", StringComparison.Ordinal) < text.IndexOf("NOTEAFTER", StringComparison.Ordinal));
            var letters = pdf.GetPages().SelectMany(page => page.Letters).ToArray();
            var left = FindRichNoteToken(letters, "CELLHEADER");
            var right = FindRichNoteToken(letters, "OPPOSITEHEADER");
            Assert.True(right[0].StartBaseLine.X > left[left.Length - 1].EndBaseLine.X);
            Assert.Equal(left[0].StartBaseLine.Y, right[0].StartBaseLine.Y, 3);
            Assert.All(left.Concat(right), letter => {
                Assert.Contains("OfficeIMO", letter.FontName, StringComparison.OrdinalIgnoreCase);
                Assert.Equal(13D, letter.PointSize, 3);
                Assert.Equal(128D / 255D, letter.Color.ToRGBValues().Item1, 3);
            });
            PdfImagePlacement image = Assert.Single(PdfImageExtractor.ExtractImagePlacements(bytes));
            Assert.Equal(18D, image.Width, 3);
            Assert.Equal(12D, image.Height, 3);
            PdfDocumentInfo navigation = PdfInspector.Inspect(bytes);
            Assert.Contains(navigation.LinkAnnotations, link => link.Uri == "https://example.test/note-table");
            Assert.Contains(navigation.LinkAnnotations, link => link.DestinationName == "NoteTableAnchor");
            Assert.Single(navigation.NamedDestinations, destination => destination.Name == "NoteTableAnchor");
            Assert.Single(navigation.NamedDestinations, destination => destination.Name.StartsWith(
                endnote ? "OfficeIMO.Endnote." : "OfficeIMO.Footnote.", StringComparison.Ordinal));
            Assert.DoesNotContain(result.Warnings, warning => warning.Code is
                "native-footnote-placement-approximated" or "native-endnote-content-approximated" or "native-nested-table-layout-approximated");
            Assert.Equal(original, WordPartXml.Document(document).OuterXml + LoadedNoteTableNotes(document, endnote).OuterXml + WordPartXml.Styles(document).OuterXml);
        }
        Assert.Empty(document.ValidateDocument());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_LoadedNoteTableWithOmittedOptionalPropertiesPreservesSourceXml(bool endnote) {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        OpenXmlCompositeElement note = AddRichNoteFixture(source, endnote);
        note.RemoveAllChildren();
        // Row and cell properties are optional; the table retains its required
        // empty tblPr. Conversion must not provision editing defaults to read it.
        note.Append(new W.Paragraph(NoteBodyMarker(endnote), RichNoteRun("BEFOREBARETABLE")),
            new W.Table(new W.TableProperties(),
                new W.TableGrid(new W.GridColumn { Width = "1800" }, new W.GridColumn { Width = "1800" }),
                new W.TableRow(new W.TableCell(new W.Paragraph(RichNoteRun("BARELEFT"))),
                    new W.TableCell(new W.Paragraph(RichNoteRun("BARERIGHT"))))),
            new W.Paragraph(RichNoteRun("AFTERBARETABLE")));
        // An explicit false override is valid note flow, not an authored page break.
        note.GetFirstChild<W.Paragraph>()!.ParagraphProperties =
            new W.ParagraphProperties(new W.PageBreakBefore { Val = false });
        CommitRichNote(source, endnote, note);
        Assert.Empty(source.ValidateDocument());
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        OpenXmlCompositeElement loadedNotes = LoadedNoteTableNotes(document, endnote);
        W.Table loadedTable = Assert.Single(loadedNotes.Descendants<W.Table>());
        W.TableProperties loadedProperties = Assert.IsType<W.TableProperties>(loadedTable.GetFirstChild<W.TableProperties>());
        Assert.Empty(loadedProperties.ChildElements);
        Assert.All(loadedTable.Elements<W.TableRow>(), row => Assert.Null(row.TableRowProperties));
        Assert.All(loadedTable.Descendants<W.TableCell>(), cell => Assert.Null(cell.TableCellProperties));
        // The notes part is read back as markup, so compare it independent of serializer spacing.
        string original = LoadedNoteTableNotesXml(document, endnote);
        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(FootnoteDiagnosticOptions());
        Assert.Equal(original, LoadedNoteTableNotesXml(document, endnote));
        for (int serialization = 0; serialization < 2; serialization++) {
            byte[] bytes = result.ToBytes();
            using var pdf = PdfPigDocument.Open(bytes);
            var letters = pdf.GetPages().SelectMany(page => page.Letters).ToArray();
            var left = FindRichNoteToken(letters, "BARELEFT");
            var right = FindRichNoteToken(letters, "BARERIGHT");
            FindRichNoteToken(letters, "BEFOREBARETABLE");
            FindRichNoteToken(letters, "AFTERBARETABLE");
            Assert.Equal(left[0].StartBaseLine.Y, right[0].StartBaseLine.Y, 3);
            Assert.True(right[0].StartBaseLine.X > left[left.Length - 1].EndBaseLine.X);
            Assert.DoesNotContain(result.Warnings, warning => warning.Code is
                "native-footnote-placement-approximated" or "native-endnote-content-approximated");
            Assert.Equal(original, LoadedNoteTableNotesXml(document, endnote));
        }
        Assert.Empty(document.ValidateDocument());
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void SaveAsPdf_NoteTableHeaderRetainsStylingWithoutRepeatingBodyPolicy(bool inNote, bool endnote) {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        string[][] rows = new[] { new[] { "TABLEHEADLEFT", "TABLEHEADRIGHT" } }.Concat(
            Enumerable.Range(1, 18).Select(row => new[] { $"R{row:000}LEFT", $"R{row:000}RIGHT" })).ToArray();
        W.Table table = CreateNoteTable(rows, repeatHeader: true);
        foreach (W.Run run in table.Elements<W.TableRow>().First().Descendants<W.Run>())
            run.RunProperties = new W.RunProperties(new W.Bold(), new W.FontSize { Val = "20" });
        if (inNote) {
            OpenXmlCompositeElement note = AddRichNoteFixture(source, endnote);
            note.RemoveAllChildren();
            note.Append(new W.Paragraph(NoteBodyMarker(endnote), RichNoteRun("NOTESTART")), table,
                new W.Paragraph(RichNoteRun("NOTEEND")));
            CommitRichNote(source, endnote, note);
        } else {
            source.AddParagraph("BODYSTART");
            WordPartXml.EditBody(source, body => body.InsertBefore(table, body.Elements<W.SectionProperties>().Single()));
        }
        Assert.Empty(source.ValidateDocument());
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        string original = WordPartXml.Document(document).OuterXml + WordPartXml.Footnotes(document)?.OuterXml + WordPartXml.Endnotes(document)?.OuterXml;
        WordPdfExportOptions options = FootnoteDiagnosticOptions();
        options.PageSize = new OfficePageSize(OfficeIMO.OfficeLength.Points(360D),OfficeIMO.OfficeLength.Points(260D));
        options.Margins = OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(30D));
        options.PdfOptions = (new PdfCreateOptions { TaggedStructureMode = PdfTaggedStructureMode.CatalogMarkers }).KeepingResourcesOf(options.PdfOptions);
        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(options);
        for (int serialization = 0; serialization < 2; serialization++) {
            byte[] bytes = result.ToBytes();
            using var pdf = PdfPigDocument.Open(bytes);
            Assert.True(pdf.NumberOfPages > 1);
            string text = string.Concat(pdf.GetPages().Select(page => page.Text));
            int headerCount = Regex.Matches(text, "TABLEHEADLEFT").Count;
            if (inNote) Assert.Equal(1, headerCount);
            else Assert.True(headerCount > 1, "The ordinary body table retains its authored repeated header.");
            Assert.Equal(headerCount, Regex.Matches(text, "TABLEHEADRIGHT").Count);
            var firstPage = pdf.GetPages().First(page => page.Text.Contains("TABLEHEADLEFT", StringComparison.Ordinal));
            Assert.All(FindRichNoteToken(firstPage.Letters.ToArray(), "TABLEHEADLEFT"), letter => {
                Assert.Contains("Bold", letter.FontName, StringComparison.OrdinalIgnoreCase);
                Assert.Equal(10D, letter.PointSize, 3);
            });
            PdfTaggedContentInfo tagged = Assert.IsType<PdfTaggedContentInfo>(PdfInspector.Inspect(bytes).TaggedContent);
            Assert.Contains(tagged.StructureElements, element => element.StructureType == "TH");
            foreach (string token in rows.Skip(1).SelectMany(row => row)) Assert.Single(Regex.Matches(text, token));
            Assert.DoesNotContain(result.Warnings, warning => warning.Code == "native-footnote-placement-approximated");
            Assert.Equal(original, WordPartXml.Document(document).OuterXml + WordPartXml.Footnotes(document)?.OuterXml + WordPartXml.Endnotes(document)?.OuterXml);
        }
    }

    [Theory]
    [InlineData("positioned")]
    [InlineData("rotated")]
    public void SaveAsPdf_UnsupportedFootnoteTableProfileRetainsTextAndLossDiagnostic(string profile) {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        OpenXmlCompositeElement note = AddRichNoteFixture(source, endnote: false);
        W.Table table = CreateNoteTable(new[] { new[] { "UNSUPPORTEDTABLETEXT", "OTHERCONTENT" } }, repeatHeader: false);
        if (profile == "positioned") table.GetFirstChild<W.TableProperties>()!.AddChild(new W.TablePositionProperties {
            HorizontalAnchor = W.HorizontalAnchorValues.Margin, VerticalAnchor = W.VerticalAnchorValues.Text,
            TablePositionX = 0, TablePositionY = 0 }, true);
        else table.Descendants<W.TableCell>().First().TableCellProperties!.Append(new W.TextDirection { Val = W.TextDirectionValues.TopToBottomRightToLeft });
        note.Append(table);
        CommitRichNote(source, false, note);
        Assert.Empty(source.ValidateDocument());
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        string original = WordPartXml.Footnotes(document)!.OuterXml;
        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(FootnoteDiagnosticOptions());
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        string text = string.Concat(pdf.GetPages().Select(page => page.Text));
        Assert.Contains("UNSUPPORTEDTABLETEXT", text, StringComparison.Ordinal);
        Assert.Single(result.Warnings, warning => warning.Code == "native-footnote-placement-approximated");
        Assert.True(result.HasLoss);
        Assert.Equal(original, WordPartXml.Footnotes(document)!.OuterXml);
    }

    private static OpenXmlCompositeElement LoadedNoteTableNotes(WordDocument document, bool endnote) =>
        endnote ? WordPartXml.Endnotes(document)! : WordPartXml.Footnotes(document)!;

    private static string LoadedNoteTableNotesXml(WordDocument document, bool endnote) =>
        System.Xml.Linq.XElement.Parse(LoadedNoteTableNotes(document, endnote).OuterXml).ToString(System.Xml.Linq.SaveOptions.DisableFormatting);

    private static W.Table CreateNoteTable(IEnumerable<string[]> rows, bool repeatHeader) {
        var table = new W.Table(new W.TableProperties(new W.TableWidth { Type = W.TableWidthUnitValues.Pct, Width = "5000" },
            new W.TableBorders(new W.TopBorder { Val = W.BorderValues.Single, Size = 4U }, new W.LeftBorder { Val = W.BorderValues.Single, Size = 4U },
                new W.BottomBorder { Val = W.BorderValues.Single, Size = 4U }, new W.RightBorder { Val = W.BorderValues.Single, Size = 4U },
                new W.InsideHorizontalBorder { Val = W.BorderValues.Single, Size = 4U }, new W.InsideVerticalBorder { Val = W.BorderValues.Single, Size = 4U }),
            new W.TableLayout { Type = W.TableLayoutValues.Fixed }),
            new W.TableGrid(new W.GridColumn { Width = "3000" }, new W.GridColumn { Width = "3000" }));
        foreach (string[] row in rows) {
            var nativeRow = new W.TableRow();
            if (repeatHeader && !table.Elements<W.TableRow>().Any()) nativeRow.Append(new W.TableRowProperties(new W.TableHeader()));
            foreach (string text in row) nativeRow.Append(new W.TableCell(new W.TableCellProperties(
                    new W.TableCellWidth { Type = W.TableWidthUnitValues.Dxa, Width = "3000" }),
                new W.Paragraph(new W.ParagraphProperties(new W.SpacingBetweenLines {
                    Before = "0", After = "0", Line = "240", LineRule = W.LineSpacingRuleValues.Exact }),
                    RichNoteRun(text))));
            table.Append(nativeRow);
        }
        return table;
    }
}
