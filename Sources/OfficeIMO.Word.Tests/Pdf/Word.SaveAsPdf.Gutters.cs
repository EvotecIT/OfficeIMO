using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(false, false, WordFileFormat.Docx)]
    [InlineData(false, false, WordFileFormat.Doc)]
    [InlineData(false, true, WordFileFormat.Docx)]
    [InlineData(false, true, WordFileFormat.Doc)]
    [InlineData(true, false, WordFileFormat.Docx)]
    [InlineData(true, false, WordFileFormat.Doc)]
    [InlineData(true, true, WordFileFormat.Docx)]
    [InlineData(true, true, WordFileFormat.Doc)]
    public void SaveAsPdf_PageGutterChangesTheBodyFrameInItsAuthoredDirection(bool atTop, bool onRight, WordFileFormat format) {
        var baseline = RenderGutterMarkers(atTop, onRight, format, 0);
        var gutter = RenderGutterMarkers(atTop, onRight, format, 400);
        Assert.Equal(atTop || onRight ? 0D : 20D, gutter.Left - baseline.Left, 3);
        Assert.Equal(!atTop && onRight ? -20D : 0D, gutter.Right - baseline.Right, 3);
        Assert.Equal(atTop ? -20D : 0D, gutter.Top - baseline.Top, 3);
    }

    [Fact]
    public void SaveAsPdf_ExplicitMarginOverrideReplacesTheAuthoredGutter() {
        var options = new WordPdfExportOptions { IncludePageNumbers = false, Margins = PdfCore.PdfPageMargins.Uniform(OfficeIMO.OfficeLength.Points(30)) };
        var baseline = RenderGutterMarkers(false, false, WordFileFormat.Docx, 0, options);
        var gutter = RenderGutterMarkers(true, true, WordFileFormat.Docx, 400, options);
        Assert.Equal(baseline, gutter);
    }

    [Fact]
    public void SaveAsPdf_TopGutterLeavesBodySpaceWhenHeadersExpand() {
        using WordDocument document = WordDocument.Create();
        document.Sections[0].PageSetup.Size.PageSize = WordPageSize.Letter;
        document.Sections[0].PageSetup.Margins.Gutter = global::OfficeIMO.OfficeLength.Points(72D);
        document.Settings.GutterAtTop = true;
        _ = document.PageSetup.Header;
        for (int index = 0; index < 100; index++) {
            document.PageSetup.Header.AddParagraph("Header " + index);
        }
        document.AddParagraph("BodyMarker");

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var page = pdf.GetPage(1);
        Assert.Contains("BodyMarker", page.Text);
        Assert.True(FindWordStartY(page, "BodyMarker") > checked((int?)(document.Sections[0].PageSetup.Margins.Bottom?.ToTwips())) / 20D);
    }

    private static (double Left, double Right, double Top) RenderGutterMarkers(bool atTop, bool onRight,
        WordFileFormat format, uint gutter, WordPdfExportOptions? options = null) {
        using WordDocument document = WordDocument.Create();
        WordSection section = document.Sections[0];
        section.PageSetup.Margins.Left = global::OfficeIMO.OfficeLength.Points(40D); section.PageSetup.Margins.Right = global::OfficeIMO.OfficeLength.Points(70D);
        section.PageSetup.Margins.Top = global::OfficeIMO.OfficeLength.Points(55D); section.PageSetup.Margins.Bottom = global::OfficeIMO.OfficeLength.Points(65D);
        section.PageSetup.Margins.Gutter = global::OfficeIMO.OfficeLength.Points((gutter) / 20D);
        document.Settings.GutterAtTop = atTop; section.RtlGutter = onRight;
        foreach (string marker in new[] { "LeftMarker", "RightMarker" }) {
            var paragraph = document.AddParagraph(marker);
            paragraph.FontFamily = "Arial"; paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(12);
            paragraph.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            if (marker == "RightMarker") paragraph.ParagraphAlignment = WordParagraphAlignment.Right;
        }
        using var source = new MemoryStream(document.ToBytes(format));
        using WordDocument loaded = WordDocument.Load(source);
        using PdfPigDocument pdf = PdfPigDocument.Open(loaded.ToPdf(options ?? new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(1, pdf.NumberOfPages);
        var page = pdf.GetPage(1);
        return (FindWordStartX(page, "LeftMarker"), FindWordStartX(page, "RightMarker"), FindWordStartY(page, "LeftMarker"));
    }
}
