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

    [Fact]
    public void AListBelowAnItemWithAPictureKeepsItsOwnBullets() {
        using WordDocument document = CreateList(out WordList list);
        list.AddListLevel(2, 'o', "Arial", null);
        list.AddItem("Quay", 1);
        list.AddItem("Harbour");
        list.AddItem("Pier", 1);

        string html = document.ToHtml();

        // The picture is on the item, so the list below the item has to turn it off.
        Assert.Matches("(?s)<li class=\"word-picture-bullet-1\">Harbour<ul[^>]*list-style-image:none", html);
    }

    [Fact]
    public void HtmlImageLimitsCountThePicturesWritten() {
        using WordDocument document = CreateList(out WordList list);
        AddItem(list, "Small", 11D);
        AddItem(list, "Large", 24D);
        AddItem(list, "Small again", 11D);
        document.AddParagraph("Between");
        AddItem(list, "Small later", 11D);
        string picture = Regex.Match(document.ToHtml(), "data:image/svg\\+xml;base64,([A-Za-z0-9+/=]+)").Groups[1].Value;
        int bytes = Convert.FromBase64String(picture).Length;

        // The limit has room for one picture: a page writes the small one once for all its items, a fragment on each list.
        string page = document.ToHtml(new WordHtmlExportOptions { MaxTotalEmbeddedImageBytes = bytes, LossPolicy = OfficeLossPolicy.Report });
        string fragment = document.ToHtml(new WordHtmlExportOptions { MaxTotalEmbeddedImageBytes = bytes, LossPolicy = OfficeLossPolicy.Report,
            DocumentOutput = { Shell = OfficeHtmlShell.Fragment } });

        Assert.Equal(2, Regex.Matches(page, "<ul[^>]*word-picture-bullet-1").Count);
        Assert.Single(Regex.Matches(page, "list-style-image:none").Cast<Match>());
        Assert.Single(Regex.Matches(fragment, "list-style-image:url").Cast<Match>());
    }

    [Fact]
    public void PdfDrawsABulletPictureUsedOnlyInANote() {
        using WordDocument document = CreateList(out WordList list);
        AttachToList(document.AddParagraph("Body").AddFootnote("Note").Paragraphs!.Last(), list);

        byte[] pdf = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes();

        Assert.Single(PdfImageExtractor.ExtractImagePlacements(pdf));
    }

    [Fact]
    public void AVeryThinBulletPictureDoesNotStopTheExport() {
        using WordDocument document = CreateList(out WordList list, width: 1, height: 200_000);
        list.AddItem("Harbour");

        Assert.Single(PdfImageExtractor.ExtractImagePlacements(document.ToPdf().ToBytes()));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AHeaderDrawsTheBulletPictureOrReportsItsText(bool nestedTextBoxes) {
        using WordDocument document = CreateList(out WordList list);
        AttachToList(document.PageSetup.Header.AddParagraph("Harbour"), list);
        // Nested text boxes keep the header on the path that writes text only.
        if (nestedTextBoxes)
            document.PageSetup.Header.AddParagraph().AddTextBox("Outer", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square })
                .Paragraphs[0].AddTextBox("Inner", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        document.AddParagraph("Body");

        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false });
        byte[] pdf = result.ToBytes();

        Assert.Equal(nestedTextBoxes ? 0 : 1, PdfImageExtractor.ExtractImagePlacements(pdf).Count);
        Assert.Equal(nestedTextBoxes, result.Warnings.Any(warning => warning.Code == "native-picture-bullet-text-fallback"));
    }

    [Fact]
    public void AMetafileBulletPictureIsShownAndItsOmissionReportedOnce() {
        // A complete EMF of 20 by 20 units with one rectangle and a flood fill, which is left out.
        var words = new int[39];
        words[0] = 1; words[1] = 88; words[4] = 20; words[5] = 20; words[8] = 530; words[9] = 530;
        words[10] = 0x464D4520; words[11] = 0x00010000; words[12] = words.Length * 4; words[13] = 4; words[14] = 1;
        words[18] = 1000; words[19] = 1000; words[20] = 265; words[21] = 265;
        words[22] = 43; words[23] = 24; words[26] = 20; words[27] = 20;
        words[28] = 53; words[29] = 24;
        words[34] = 14; words[35] = 20; words[38] = 20;
        var emf = new byte[words.Length * 4];
        Buffer.BlockCopy(words, 0, emf, 0, emf.Length);
        using WordDocument document = WordDocument.Create();
        using var picture = new MemoryStream(emf);
        WordList list = document.AddPictureBulletList(picture);
        AddItem(list, "Harbour", 11D);
        AddItem(list, "Quay", 24D);

        var html = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions { LossPolicy = OfficeLossPolicy.Report });
        PdfDocumentConversionResult pdf = document.ConvertToPdfWithEvidence();

        Assert.DoesNotContain(html.Report.Diagnostics, diagnostic => diagnostic.Code == "picture-bullet-text-fallback");
        Assert.Equal(2, Regex.Matches(html.Value, "list-style-image:url").Count);
        Assert.Single(html.Report.Diagnostics, diagnostic => diagnostic.Code == "word-image-metafile-approximated");
        pdf.ToBytes();
        Assert.DoesNotContain(pdf.Warnings, warning => warning.Code == "native-picture-bullet-text-fallback");
    }

    private static void AttachToList(WordParagraph item, WordList list) =>
        item.Edit(paragraph => (paragraph.ParagraphProperties ??= new ParagraphProperties()).NumberingProperties = new NumberingProperties(
            new NumberingLevelReference { Val = 0 }, new NumberingId { Val = list.NumberId }));

    private static WordDocument CreateList(out WordList list, int width = 64, int height = 32) {
        var pixels = new byte[width * height * 4];
        for (int offset = 0; offset < pixels.Length; offset += 4) {
            pixels[offset] = 224;
            pixels[offset + 3] = 255;
        }
        WordDocument document = WordDocument.Create();
        using var picture = new MemoryStream(OfficeRasterImage.FromOwnedRgba32(width, height, pixels).ToBytes(OfficeImageExportFormat.Png));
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
