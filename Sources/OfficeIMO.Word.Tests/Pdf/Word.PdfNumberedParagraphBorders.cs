using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // A numbered paragraph or heading draws its borders, starting at the number, and keeps their space.
    [Theory]
    [InlineData(null)]
    [InlineData("Heading1")]
    public void SaveAsPdf_NumberedParagraphDrawsItsBorder(string? styleId) {
        (double[] Lines, double? Rule, double Number) plain = NumberedBorderLines(styleId, false), bordered = NumberedBorderLines(styleId, true);
        Assert.Null(plain.Rule);
        Assert.Equal(plain.Lines[1], bordered.Lines[1], 1);
        // 3 points of space and a line of 1.5 points.
        Assert.Equal(plain.Lines[1] - plain.Lines[2] + 4.5D, bordered.Lines[1] - bordered.Lines[2], 1);
        Assert.InRange(bordered.Rule!.Value, bordered.Number - 1.5D, bordered.Number + 1.5D);
    }

    private static (double[] Lines, double? Rule, double Number) NumberedBorderLines(string? styleId, bool border) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("FIRST");
        WordParagraph item = document.AddList(WordListStyle.Headings111).AddItem("ITEM");
        item.Edit(p => {
            W.ParagraphProperties properties = p.ParagraphProperties!;
            properties.ParagraphStyleId = styleId == null ? null : new W.ParagraphStyleId { Val = styleId };
            properties.Indentation = new W.Indentation { Left = "720", Hanging = "360" };
            if (border) properties.ParagraphBorders = new W.ParagraphBorders(new W.BottomBorder { Val = W.BorderValues.Single, Size = 12, Space = 3, Color = "auto" });
        });
        document.AddParagraph("LAST");
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        var page = pdf.GetPage(1);
        var words = page.GetWords().ToList();
        double[] lines = new[] { "FIRST", "ITEM", "LAST" }.Select(text => words.Single(word => word.Text == text).Letters[0].StartBaseLine.Y).ToArray();
        double? rule = page.Paths.Select(path => path.GetBoundingRectangle()).Where(bounds => bounds is { Width: > 200D, Height: < 3D })
            .Select(bounds => (double?)bounds!.Value.Left).SingleOrDefault();
        return (lines, rule, words.Single(word => word.Text.StartsWith("1", StringComparison.Ordinal)).Letters[0].StartBaseLine.X);
    }
}
