using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void SaveAsPdf_OutlineFollowsTheOutlineLevelsOfTheText() {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        WordPartXml.EditStyles(source, styles => styles.Append(
            new W.Style(new W.StyleName { Val = "Chapter" }, new W.StyleParagraphProperties(new W.OutlineLevel { Val = 0 })) { Type = W.StyleValues.Paragraph, StyleId = "Chapter" },
            new W.Style(new W.StyleName { Val = "Part of chapter" }, new W.BasedOn { Val = "Chapter" }) { Type = W.StyleValues.Paragraph, StyleId = "Part" }));
        source.AddParagraph("Styled chapter").Edit(p => p.ParagraphProperties = new W.ParagraphProperties(new W.ParagraphStyleId { Val = "Chapter" }));
        source.AddParagraph("Direct level").OutlineLevel = 1;
        source.AddParagraph("Inherited level").Edit(p => p.ParagraphProperties = new W.ParagraphProperties(new W.ParagraphStyleId { Val = "Part" }));
        WordParagraph body = source.AddParagraph("Part shown as body text");
        body.Edit(p => p.ParagraphProperties = new W.ParagraphProperties(new W.ParagraphStyleId { Val = "Part" }));
        body.OutlineLevel = 9;
        source.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text("Heading in a cell").Style = WordParagraphStyle.Heading2;
        WordParagraph split = source.AddParagraph("Before the break");
        split.Style = WordParagraphStyle.Heading1;
        split.Edit(p => p.Append(new W.Run(new W.Break { Type = W.BreakValues.Page }), new W.Run(new W.Text("and after it"))));
        source.AddList(WordListStyle.Headings111).AddItem("Numbered").Style = WordParagraphStyle.Heading1;

        PdfDocumentInfo info = PdfInspector.Inspect(ReloadToPdf(source));

        Assert.Equal(new[] {
            "Styled chapter [Direct level]", "Inherited level [Heading in a cell]", "Before the break and after it", "1 Numbered"
        }, info.Bookmarks.Select(Describe));
        Assert.Equal(new int?[] { 1, 1, 1, 2 }, info.Bookmarks.Select(item => item.PageNumber));

        static string Describe(PdfBookmarkItem item) => item.Title +
            (item.Children.Count == 0 ? string.Empty : " [" + string.Join(", ", item.Children.Select(Describe)) + "]");
    }

    [Theory]
    [InlineData("table")]
    [InlineData("textbox")]
    [InlineData("header")]
    [InlineData("footer")]
    public void SaveAsPdf_LinksReachBookmarksOutsideTheBodyText(string owner) {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        source.AddParagraph(string.Empty).AddBookmarkLink("OPEN", "Target");
        source.AddPageBreak();
        WordParagraph target = owner switch {
            "table" => source.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text("TARGET"),
            "textbox" => source.AddParagraph(string.Empty).AddTextBox("TARGET", new WordTextBoxOptions { Wrapping = WordTextWrapping.InFrontOfText }).Paragraphs[0],
            "header" => source.PageSetup.Header.AddParagraph("TARGET"),
            _ => source.PageSetup.Footer.AddParagraph("TARGET")
        };
        target.AddBookmark("Target");

        byte[] bytes = ReloadToPdf(source);

        PdfDocumentInfo info = PdfInspector.Inspect(bytes);
        Assert.Equal("Target", Assert.Single(info.LinkAnnotations).DestinationName);
        PdfNamedDestination destination = Assert.Single(info.NamedDestinations, item => item.Name == "Target");
        // A header is on every page; the link goes to the first one.
        Assert.Equal(owner is "header" or "footer" ? 1 : 2, destination.PageNumber);
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        double baseline = FindRichNoteToken(pdf.GetPage(destination.PageNumber!.Value).Letters.ToArray(), "TARGET")[0].StartBaseLine.Y;
        Assert.InRange(destination.DestinationTop!.Value - baseline, 5D, 20D);
    }

    private static byte[] ReloadToPdf(WordDocument source) {
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(FootnoteDiagnosticOptions());
        byte[] bytes = result.ToBytes();
        Assert.DoesNotContain(result.Warnings, item => item.Code.StartsWith("native-bookmark-target", StringComparison.Ordinal));
        return bytes;
    }
}
