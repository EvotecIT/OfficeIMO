using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // A drawing can be placed from the page's left or right margin strip: an offset starts at the strip's left edge
    // and an alignment stays inside the strip.
    [Theory]
    [InlineData("leftMargin", "<wp:posOffset>2540000</wp:posOffset>", 200D)]
    [InlineData("rightMargin", "<wp:posOffset>127000</wp:posOffset>", 612D - 72D + 10D)]
    [InlineData("leftMargin", "<wp:align>right</wp:align>", 72D - 40D)]
    [InlineData("rightMargin", "<wp:align>center</wp:align>", 612D - 72D + 16D)]
    public void SaveAsPdf_HeaderDrawingIsPlacedFromAMarginStrip(string strip, string position, double expected) {
        using WordDocument document = WordDocument.Create();
        document.PageSetup.Margins.Left = document.PageSetup.Margins.Right = OfficeIMO.OfficeLength.Points(72);
        document.PageSetup.Header.AddParagraph("HEADING").Edit(p => {
            p.ParagraphProperties = new W.ParagraphProperties(new W.SpacingBetweenLines { Before = "1200", After = "600" });
            W.Drawing drawing = RunningGroupDrawing(0, 200, 40, 20, "<wp:wrapNone/>", RunningGroupBar, horizontal: position);
            drawing.Descendants<DW.HorizontalPosition>().Single().RelativeFrom = strip == "leftMargin"
                ? DW.HorizontalRelativePositionValues.LeftMargin : DW.HorizontalRelativePositionValues.RightMargin;
            p.Append(new W.Run(drawing));
        });
        document.AddParagraph("BODY");

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        var page = pdf.GetPage(1);
        Assert.Equal(expected, Assert.Single(page.Paths, path => path.IsFilled).GetBoundingRectangle()!.Value.Left, 1);
        // The header keeps its own layout around the drawing.
        Assert.InRange(page.GetWords().Single(word => word.Text == "HEADING").Letters[0].StartBaseLine.Y, 792D - 36D - 75D, 792D - 36D - 60D);
    }
}
