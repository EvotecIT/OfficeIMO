using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordPictureBulletExportTests {
    // Measured in a PDF saved by Word: two points lower than the text, in the proportions of the picture.
    [Theory]
    [InlineData(3D, 2D)]
    [InlineData(11D, 9D)]
    [InlineData(24D, 22D)]
    public void PdfDrawsTheBulletPictureAtTheSizeWordDoes(double fontSize, double height) {
        using WordDocument document = CreateList(out WordList list);
        AddItem(list, "Harbour", fontSize);

        byte[] pdf = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes();

        PdfImagePlacement picture = Assert.Single(PdfImageExtractor.ExtractImagePlacements(pdf));
        Assert.Equal(height, picture.Height, 1);
        Assert.Equal(height * 2D, picture.Width, 1);
        using var read = UglyToad.PdfPig.PdfDocument.Open(pdf);
        UglyToad.PdfPig.Content.Letter first = read.GetPage(1).Letters.First(letter => letter.Value == "H");
        Assert.Equal(first.StartBaseLine.Y, picture.Y, 0);
        Assert.True(picture.X + picture.Width <= first.StartBaseLine.X);
    }

    [Fact]
    public void HtmlShowsTheBulletPictureOnItsListOnly() {
        using WordDocument document = CreateList(out WordList list);
        AddItem(list, "Small", 11D);
        AddItem(list, "Large", 24D);

        string page = document.ToHtml();
        string fragment = document.ToHtml(new WordHtmlExportOptions { DocumentOutput = { Shell = OfficeHtmlShell.Fragment } });

        foreach (string html in new[] { page, fragment }) {
            string[] pictures = Regex.Matches(html, "data:image/svg\\+xml;base64,([A-Za-z0-9+/=]+)").Cast<Match>()
                .Select(match => Encoding.UTF8.GetString(Convert.FromBase64String(match.Groups[1].Value))).ToArray();
            Assert.Equal(2, pictures.Length);
            Assert.Contains("width=\"18pt\" height=\"9pt\"", pictures[0], StringComparison.Ordinal);
            Assert.Contains("width=\"44pt\" height=\"22pt\"", pictures[1], StringComparison.Ordinal);
        }
    }

    [Fact]
    public void AListBelowAPictureListKeepsItsOwnBullets() {
        using WordDocument document = CreateList(out WordList list);
        list.AddItem("Harbour");
        WordList inner = document.AddList(WordListStyle.Bulleted);
        inner.AddItem("Quay", 1);

        string html = document.ToHtml();

        Assert.Single(Regex.Matches(html, "list-style-image:url").Cast<Match>());
        Assert.Contains("list-style-image:none", html, StringComparison.Ordinal);
    }

    [Fact]
    public void ImagesShowTheBulletPicture() {
        using WordDocument document = CreateList(out WordList list);
        AddItem(list, "Harbour", 24D);

        OfficeImageExportResult image = document.ToImage(new WordImageExportOptions { Format = OfficeImageExportFormat.Png });

        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Code.Contains("picture-bullet"));
        byte[] pixels = OfficeRasterImage.Load(image.Bytes).PixelBuffer;
        int red = 0;
        for (int offset = 0; offset < pixels.Length; offset += 4)
            if (pixels[offset] > 200 && pixels[offset + 1] < 60 && pixels[offset + 2] < 60) red++;
        Assert.True(red > 500);
    }

    private static WordDocument CreateList(out WordList list) {
        var pixels = new byte[64 * 32 * 4];
        for (int offset = 0; offset < pixels.Length; offset += 4) {
            pixels[offset] = 224;
            pixels[offset + 3] = 255;
        }
        WordDocument document = WordDocument.Create();
        using var picture = new MemoryStream(OfficeRasterImage.FromOwnedRgba32(64, 32, pixels).ToBytes(OfficeImageExportFormat.Png));
        list = document.AddPictureBulletList(picture);
        return document;
    }

    private static void AddItem(WordList list, string text, double fontSize) {
        WordParagraph item = list.AddItem(text);
        item.FontSize = OfficeLength.Points(fontSize);
        // The bullet takes the size of the paragraph mark.
        item.Edit(paragraph => (paragraph.ParagraphProperties ??= new ParagraphProperties()).AddChild(
            new ParagraphMarkRunProperties(new FontSize { Val = (fontSize * 2D).ToString(System.Globalization.CultureInfo.InvariantCulture) }), true));
    }
}
