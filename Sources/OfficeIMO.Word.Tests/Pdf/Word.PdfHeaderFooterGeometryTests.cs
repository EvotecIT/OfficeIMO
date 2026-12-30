using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfCore = OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_InlineRunningPictureRetainsItsSizeAndReservesBodySpace(bool footer) {
        using WordDocument document = WordDocument.Create();
        _ = document.PageSetup.Header;
        WordSection section = document.Sections[0];
        section.PageSetup.Size.Width = global::OfficeIMO.OfficeLength.Points(612D);
        section.PageSetup.Size.Height = global::OfficeIMO.OfficeLength.Points(792D);
        section.PageSetup.Margins.Top = global::OfficeIMO.OfficeLength.Points(72D);
        section.PageSetup.Margins.Bottom = global::OfficeIMO.OfficeLength.Points(72D);
        section.PageSetup.Margins.Left = section.PageSetup.Margins.Right = global::OfficeIMO.OfficeLength.Points(72D);
        section.PageSetup.Margins.HeaderDistance = section.PageSetup.Margins.FooterDistance = global::OfficeIMO.OfficeLength.Points(36D);
        WordHeaderFooter story = footer ? section.PageSetup.Footer : section.PageSetup.Header;
        if (footer) section.PageSetup.Footer.Edit(document, root => root.RemoveAllChildren());
        else section.PageSetup.Header.Edit(document, root => root.RemoveAllChildren());
        AddRunningGeometryPicture(story.AddParagraph(), 624, 416);
        var body = document.AddParagraph(string.Join("\n", Enumerable.Repeat("BodyMarker", 25)));
        body.FontFamily = "Arial";
        body.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        body.SpacingBefore = body.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        body.LineSpacing = global::OfficeIMO.OfficeLineSpacing.Multiple(1);

        byte[] bytes = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var placements = PdfCore.PdfDocument.Load(bytes).Images.GetPlacements();
        Assert.NotEmpty(placements);
        foreach (var page in pdf.GetPages()) {
            var image = Assert.Single(placements, placement => placement.PageNumber == page.Number);
            Assert.Equal(468D, image.Width, 2);
            Assert.Equal(312D, image.Height, 2);
            // The document's 1.08 line spacing leaves its leading under the picture. Word places it 37.06 pt above the page end.
            if (footer) Assert.InRange(image.Y, 36.8D, 37.3D);
            else Assert.Equal(444D, image.Y, 2);
            var words = page.GetWords().Where(word => word.Text == "BodyMarker").ToArray();
            Assert.NotEmpty(words);
            Assert.All(words, word => {
                if (footer) Assert.True(word.BoundingBox.Bottom >= image.Y + image.Height - .01D);
                else Assert.True(word.BoundingBox.Top <= image.Y + .01D);
            });
        }
    }

    [Fact]
    public void SaveAsPdf_InlineHeaderPictureReservesOnlyTheActiveVariantHeight() {
        using WordDocument document = WordDocument.Create();
        _ = document.PageSetup.Header;
        document.PageSetup.DifferentFirstPage = true;
        document.PageSetup.DifferentOddAndEvenPages = true;
        WordSection section = document.Sections[0];
        section.PageSetup.Size.Width = global::OfficeIMO.OfficeLength.Points(612D);
        section.PageSetup.Size.Height = global::OfficeIMO.OfficeLength.Points(792D);
        section.PageSetup.Margins.Top = section.PageSetup.Margins.Bottom = global::OfficeIMO.OfficeLength.Points(72D);
        section.PageSetup.Margins.Left = section.PageSetup.Margins.Right = global::OfficeIMO.OfficeLength.Points(72D);
        section.PageSetup.Margins.HeaderDistance = global::OfficeIMO.OfficeLength.Points(36D);
        WordHeader[] headers = { section.PageSetup.FirstPageHeader, section.PageSetup.EvenPageHeader, section.PageSetup.Header };
        double[] heights = { 48D, 96D, 416D };
        for (int index = 0; index < headers.Length; index++) {
            headers[index].Edit(document, root => root.RemoveAllChildren());
            AddRunningGeometryPicture(headers[index].AddParagraph(), 96D, heights[index]);
            WordParagraph paragraph = document.AddParagraph("VariantBody");
            paragraph.PageBreakBefore = index > 0;
            paragraph.FontFamily = "Arial";
            paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(12);
            paragraph.SpacingBefore = paragraph.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        }
        byte[] bytes = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Assert.Equal(3, pdf.NumberOfPages);
        var placements = PdfCore.PdfDocument.Load(bytes).Images.GetPlacements();
        double[] bodyBaselines = new double[3];
        for (int index = 0; index < heights.Length; index++) {
            var image = Assert.Single(placements, placement => placement.PageNumber == index + 1);
            Assert.Equal(heights[index] * .75D, image.Height, 2);
            var body = Assert.Single(pdf.GetPage(index + 1).GetWords(), word => word.Text == "VariantBody");
            Assert.True(body.BoundingBox.Top <= image.Y + .01D);
            bodyBaselines[index] = body.Letters[0].StartBaseLine.Y;
        }
        Assert.True(bodyBaselines[0] > bodyBaselines[1]);
        Assert.True(bodyBaselines[1] > bodyBaselines[2]);
    }

    [Fact]
    public void SaveAsPdf_ProjectedHeaderPictureReportsPhysicalPageClipping() {
        using WordDocument document = WordDocument.Create();
        AddRunningGeometryPicture(document.Sections[0].PageSetup.Header.AddParagraph(), 96, 1200);
        document.AddParagraph("BodyMarker");
        var result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions {
            IncludePageNumbers = false,
            // An explicit projection typography override keeps the bounded
            // header-image path. Its oversized source box must report clipping.
            PdfOptions = new PdfCore.PdfCreateOptions { PageSetup = { Header = { FontSize = global::OfficeIMO.OfficeLength.Points(10D) } } }
        });
        byte[] bytes = result.ToBytes();
        Assert.NotEmpty(bytes);
        Assert.Contains(result.Warnings, warning => warning.Code == "header-footer-page-bounds-clipped" && warning.Source == "Header");
    }

    [Fact]
    public void SaveAsPdf_ProjectedLongHeaderAndFooterTextStaysOnThePage() {
        string text = string.Join(" ", Enumerable.Range(1, 50).Select(number => $"w{number:000}"));
        using WordDocument document = WordDocument.Create();
        document.Settings.FontFamily = "Arial";
        document.Sections[0].PageSetup.Header.AddParagraph(text);
        document.Sections[0].PageSetup.Footer.AddParagraph(text);
        document.AddParagraph("BodyMarker");
        using var output = new MemoryStream();
        // A typography override in the export options keeps the plain header and footer path.
        PdfCore.PdfCreateOptions pdfOptions = WordPdfTestFonts.CreateOptions();
        pdfOptions.PageSetup.Header.FontSize = pdfOptions.PageSetup.Footer.FontSize = OfficeLength.Points(10D);
        document.SaveAsPdf(output, new WordPdfExportOptions { LossPolicy = OfficeLossPolicy.Fail, PdfOptions = pdfOptions });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(output.ToArray());
        var page = pdf.GetPage(1);
        var words = page.GetWords().Where(word => word.Text.StartsWith("w", StringComparison.Ordinal)).ToArray();
        Assert.Equal(100, words.Length);
        Assert.All(words, word => Assert.True(word.BoundingBox.Left >= 0D && word.BoundingBox.Right <= page.Width && word.BoundingBox.Bottom >= 0D && word.BoundingBox.Top <= page.Height));
    }

    private static void AddRunningGeometryPicture(WordParagraph paragraph, double width, double height) {
        byte[] png = OfficeRasterImageEncoder.Encode(new OfficeRasterImage(8, 8, OfficeColor.Black), OfficeImageExportFormat.Png);
        using var image = new MemoryStream(png);
        paragraph.SpacingBefore = paragraph.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        paragraph.AddImage(image, OfficeIMO.OfficeLength.Pixels(width), OfficeIMO.OfficeLength.Pixels(height), new OfficeIMO.Word.WordImageOptions { FileName = "running-picture.png" });
    }
}
