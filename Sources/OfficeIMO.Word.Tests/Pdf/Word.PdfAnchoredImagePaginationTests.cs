using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public sealed class PdfAnchoredImagePaginationTests {
    [Theory]
    [InlineData(false, "bottom")]
    [InlineData(true, "bottom")]
    [InlineData(false, "top")]
    [InlineData(true, "top")]
    [InlineData(false, "panel")]
    [InlineData(true, "panel")]
    [InlineData(false, "heading")]
    [InlineData(true, "heading")]
    public void EmptyPictureControlRetainsImageAndDecoration(bool columns, string decoration) {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-anchor-control-" + Guid.NewGuid().ToString("N") + ".png");
        try {
            File.WriteAllBytes(path, OfficeIMO.Drawing.OfficeRasterImageEncoder.Encode(
                new OfficeIMO.Drawing.OfficeRasterImage(20, 20, OfficeIMO.OfficeColor.Black), OfficeIMO.OfficeImageExportFormat.Png));
            using WordDocument word = WordDocument.Create();
            var section = word.Sections[0];
            section.PageSetup.Size.Width = global::OfficeIMO.OfficeLength.Points(300D); section.PageSetup.Size.Height = global::OfficeIMO.OfficeLength.Points(300D);
            if (columns) { section.ColumnCount = 2; section.ColumnsSpace = global::OfficeIMO.OfficeLength.Points(6); }
            var anchor = word.AddParagraph();
            var control = anchor.AddPictureControl(path, OfficeLength.Pixels(24), OfficeLength.Pixels(24));
            var image = control.Image!;
            image.WrapText = WordTextWrapping.InFrontOfText;
            image.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
            image.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;
            image.HorizontalPositionOffset = OfficeIMO.OfficeLength.Emus(10 * 12700); image.VerticalPositionOffset = OfficeIMO.OfficeLength.Emus(10 * 12700);
            if (decoration == "top") {
                anchor.Borders.TopStyle = WordBorderStyle.Single;
                anchor.Borders.TopColor = OfficeColor.Parse("FF0000");
                anchor.Borders.TopSize = OfficeLength.Points(2);
            } else {
                anchor.Borders.BottomStyle = WordBorderStyle.Single;
                anchor.Borders.BottomColor = OfficeColor.Parse("FF0000");
                anchor.Borders.BottomSize = OfficeLength.Points(2);
            }
            if (decoration == "panel") anchor.ParagraphFillColor = OfficeColor.Parse("E6F2FF");
            if (decoration == "heading") anchor.Style(WordParagraphStyle.Heading1);
            var pdf = PdfCore.PdfDocument.Load(word.ToPdf().ToBytes());
            var placement = Assert.Single(pdf.Images.GetPlacements());
            Assert.Equal(10, placement.X, 3);
            var rendered = pdf.Render.Pages(new PdfCore.PdfImageExportOptions { Scale = 72 / 96D, PageSelector = OfficePageSelector.From(placement.PageNumber) });
            Assert.True(OfficePngReader.TryDecode(rendered[0].Bytes, out var bitmap));
            byte[] pixels = bitmap!.GetPixels();
            Assert.True(Enumerable.Range(0, pixels.Length / 4).Any(index => pixels[index * 4] > 200 && pixels[index * 4 + 1] < 40 && pixels[index * 4 + 2] < 40), "The red paragraph border must remain visible.");
            if (Environment.GetEnvironmentVariable("OFFICEIMO_PDF_VISUAL_OUTPUT") is { Length: > 0 } output) {
                Directory.CreateDirectory(output);
                File.WriteAllBytes(Path.Combine(output, $"control-{decoration}-{columns}.png"), rendered[0].Bytes!);
            }
        } finally { File.Delete(path); }
    }

    [Theory]
    [InlineData(false, "paragraph")]
    [InlineData(true, "paragraph")]
    [InlineData(false, "heading")]
    [InlineData(true, "heading")]
    [InlineData(false, "panel")]
    [InlineData(true, "panel")]
    [InlineData(false, "list")]
    [InlineData(true, "list")]
    [InlineData(false, "split")]
    [InlineData(true, "split")]
    [InlineData(false, "keepnext")]
    [InlineData(true, "keepnext")]
    [InlineData(false, "multiple")]
    [InlineData(true, "multiple")]
    public void ForegroundImageFollowsAnchorParagraphToItsFirstPage(bool columns, string kind) {
        using WordDocument word = WordDocument.Create();
        var section = word.Sections[0];
        section.PageSetup.Size.Width = global::OfficeIMO.OfficeLength.Points(300D);
        section.PageSetup.Size.Height = global::OfficeIMO.OfficeLength.Points(300D);
        if (columns) { section.ColumnCount = 2; section.ColumnsSpace = global::OfficeIMO.OfficeLength.Points(6); }
        for (int index = 0; index < 16; index++) {
            var filler = word.AddParagraph("Filler " + index);
            filler.FontSize = global::OfficeIMO.OfficeLength.Points(12);
            filler.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
        }
        var anchor = kind == "list" ? word.AddList(WordListStyle.Bulleted).AddItem(string.Empty) : word.AddParagraph();
        anchor.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        anchor.Edit(p => p.ParagraphProperties ??= new ParagraphProperties());
        if (kind != "split") anchor.Edit(p => p.ParagraphProperties.KeepLines = new KeepLines());
        if (kind == "keepnext") anchor.Edit(p => p.ParagraphProperties.KeepNext = new KeepNext());
        if (kind == "heading") anchor.Style(WordParagraphStyle.Heading1);
        if (kind == "panel") anchor.ParagraphFillColor = OfficeColor.Parse("E6F2FF");
        byte[] bytes = OfficeIMO.Drawing.OfficeRasterImageEncoder.Encode(
            new OfficeIMO.Drawing.OfficeRasterImage(20, 20, OfficeIMO.OfficeColor.Black), OfficeIMO.OfficeImageExportFormat.Png);
        using var stream = new MemoryStream(bytes);
        var image = anchor.AddImage(stream, OfficeIMO.OfficeLength.Pixels(24), OfficeIMO.OfficeLength.Pixels(24), new OfficeIMO.Word.WordImageOptions { FileName = "anchored.png", Wrapping = WordTextWrapping.InFrontOfText });
        image.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
        image.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;
        image.HorizontalPositionOffset = OfficeIMO.OfficeLength.Emus(10 * 12700);
        image.VerticalPositionOffset = OfficeIMO.OfficeLength.Emus(10 * 12700);
        if (kind == "multiple") {
            using var secondStream = new MemoryStream(bytes);
            var second = anchor.AddText(string.Empty).AddImage(secondStream, OfficeIMO.OfficeLength.Pixels(24), OfficeIMO.OfficeLength.Pixels(24), new OfficeIMO.Word.WordImageOptions { FileName = "second.png", Wrapping = WordTextWrapping.InFrontOfText });
            second.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
            second.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;
            second.HorizontalPositionOffset = OfficeIMO.OfficeLength.Emus(40 * 12700);
            second.VerticalPositionOffset = OfficeIMO.OfficeLength.Emus(10 * 12700);
        }
        anchor.AddText("ANCHOR TEXT " + string.Join(" ", Enumerable.Repeat("wrapped text", kind == "split" ? 80 : 4))).FontSize = global::OfficeIMO.OfficeLength.Points(12);
        word.AddParagraph("Following paragraph");
        var result = word.ConvertToPdfWithEvidence(new WordPdfExportOptions { Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(30)) });
        var pdf = PdfCore.PdfDocument.Load(result.Value.ToBytes());
        var anchorPage = Assert.Single(pdf.Reader.Pages(), page => pdf.Reader.Text(OfficePageSelector.From(page.PageNumber)).Contains("ANCHOR"));
        var placements = pdf.Images.GetPlacements();
        Assert.Equal(kind == "multiple" ? 2 : 1, placements.Count);
        Assert.All(placements, item => Assert.Equal(anchorPage.PageNumber, item.PageNumber));
        var placement = placements[0];
        if (!columns && kind == "paragraph") Assert.True(anchorPage.PageNumber > 1, "The fixture must force the anchor onto a later page.");
        Assert.Equal(anchorPage.PageNumber, placement.PageNumber);
        Assert.Equal(10, placement.X, 3);
        Assert.Equal(272, placement.Y, 3);
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "native-anchored-image-flowed");
        if (kind == "split") Assert.True(pdf.Reader.Pages().Count > anchorPage.PageNumber);
        if (Environment.GetEnvironmentVariable("OFFICEIMO_PDF_VISUAL_OUTPUT") is { Length: > 0 } output) {
            Directory.CreateDirectory(output);
            pdf.Save(Path.Combine(output, $"anchor-{kind}-{columns}.pdf"));
            foreach (var page in pdf.Render.Pages(new PdfCore.PdfImageExportOptions { Scale = 96 / 96D, PageSelector = OfficePageSelector.From(anchorPage.PageNumber) }))
                File.WriteAllBytes(Path.Combine(output, $"anchor-{kind}-{columns}-{page.PageNumber}.png"), page.Bytes!);
        }
    }

    [Fact]
    public void ParagraphImageLimitRejectsExcessImagesBeforePdfRendering() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph();
        byte[] bytes = OfficeIMO.Drawing.OfficeRasterImageEncoder.Encode(
            new OfficeIMO.Drawing.OfficeRasterImage(2, 2, OfficeIMO.OfficeColor.Black),
            OfficeIMO.OfficeImageExportFormat.Png);
        using (var first = new MemoryStream(bytes)) paragraph.AddImage(first, OfficeIMO.OfficeLength.Pixels(10), OfficeIMO.OfficeLength.Pixels(10), new OfficeIMO.Word.WordImageOptions { FileName = "first.png" });
        using (var second = new MemoryStream(bytes)) paragraph.AddText(string.Empty).AddImage(second, OfficeIMO.OfficeLength.Pixels(10), OfficeIMO.OfficeLength.Pixels(10), new OfficeIMO.Word.WordImageOptions { FileName = "second.png" });

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => word.ConvertToPdfWithEvidence(
            new WordPdfExportOptions { MaxImagesPerParagraph = 1 }));
    }
}
