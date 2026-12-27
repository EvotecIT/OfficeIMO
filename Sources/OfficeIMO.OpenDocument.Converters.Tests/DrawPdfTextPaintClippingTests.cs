using OfficeIMO.OpenDocument;
using OfficeIMO.OpenDocument.Odg.Pdf;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class DrawPdfTextPaintClippingTests {
    [Theory]
    [InlineData("underline")]
    [InlineData("double")]
    [InlineData("wave")]
    [InlineData("background")]
    public void CompletePaintShrinksIntoAFixedFrameWhenRequested(string kind) {
        foreach (double height in new[] { 11D, 20D }) {
            var source = Create(height, "ABC"); var shape = source.Pages[0].Shapes[0];
            var paragraph = shape.Paragraphs[0];
            if (kind == "background") paragraph.BackgroundColor = OfficeColor.Parse("#FFE080");
            else {
                paragraph.Underline = true;
                if (kind == "double") paragraph.UnderlineStyle = OfficeTextDecorationStyle.Double;
                if (kind == "wave") paragraph.UnderlineStyle = OfficeTextDecorationStyle.Wavy;
            }
            shape.TextFitMode = OdfTextFitMode.ShrinkToFit;
            Verify(source, "ABC");
        }
    }

    private static OdgDocument Create(double height, string text) {
        var source = OdgDocument.Create();
        var shape = source.AddPage().Shapes.AddTextBox(new OfficeRect(OfficeLength.Points(20), OfficeLength.Points(30),
            OfficeLength.Points(180), OfficeLength.Points(height)), text);
        SetCaptionFont(shape.Paragraphs[0]); shape.WrapText = false;
        shape.TextVerticalAlignment = OdfTextAreaVerticalAlignment.Top;
        shape.TextPadding = new OfficeInsets(OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(0));
        return source;
    }

    private static void SetCaptionFont(OdfTextParagraph paragraph) {
        paragraph.FontFamily = "Helvetica"; paragraph.FontSize = OfficeLength.Points(12); paragraph.LineSpacing = OfficeLineSpacing.Exact(OfficeLength.Points(4));
    }

    private static void Verify(OdgDocument source, string marker) {
        string[] before = Xml(source); var result = source.ConvertToPdfWithEvidence(null, default);
        var report = Assert.IsType<OdfConversionReport>(Assert.Single(result.SourceConversionReports));
        Assert.False(report.Mappings.Any(m => m.Feature.EndsWith(":text-clipped", StringComparison.Ordinal)
            && m.Status == OdfConversionMappingStatus.Unsupported));
        Assert.Contains(marker, PdfDocument.Load(new System.IO.MemoryStream(source.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }))).ExtractText());
        Assert.Equal(before, Xml(source));
    }
    private static string[] Xml(OdgDocument source) => new[] { source.GetXml("content.xml").ToString(), source.GetXml("styles.xml").ToString() };
}
