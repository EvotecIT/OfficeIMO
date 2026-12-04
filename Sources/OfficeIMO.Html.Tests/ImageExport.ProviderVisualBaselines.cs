using OfficeIMO.Html.Pdf;
using System.IO.Compression;
using OfficeIMO.Drawing;
using OfficeIMO.Email;
using OfficeIMO.Epub;
using OfficeIMO.Epub.Image;
using OfficeIMO.Html;
using OfficeIMO.OneNote;
using OfficeIMO.PowerPoint;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

[Trait("Category", "ImageExportVisualGate")]
public sealed class ImageExportProviderVisualBaselineTests {
    private const string UpdateVariable = "OFFICEIMO_UPDATE_IMAGE_EXPORT_BASELINES";
    private const string PortableFontFamily = "Carlito";
    private static readonly Lazy<byte[]> PortableRegularFont = new(() => LoadPortableFont("Carlito-Regular.ttf"));
    private static readonly Lazy<byte[]> PortableBoldFont = new(() => LoadPortableFont("Carlito-Bold.ttf"));

    [Fact]
    public void ManagedProvidersMatchApprovedPremiumRasterBaselines() {
        AssertBaseline("word-premium-page.png", RenderWord());
        AssertBaseline("powerpoint-premium-slide.png", RenderPowerPoint());
        AssertBaseline("html-premium-card.png", RenderHtml());
        AssertBaseline("onenote-premium-page.png", RenderOneNote());
        AssertBaseline("email-premium-message.png", RenderEmail());
        AssertBaseline("epub-premium-chapter.png", RenderEpub());
    }

    [Fact]
    public void VisualBaselineOracleRejectsInvalidPngContainerIntegrity() {
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White));
        png[29] ^= 0x01;

        Assert.Throws<InvalidOperationException>(() =>
            VisualBaselineTestSupport.DecodePng(png, "Corrupt visual baseline."));
    }

    private static byte[] RenderWord() {
        using var stream = new MemoryStream();
        using WordDocument document = WordDocument.Create(stream);
        document.PageSetup.Size.Width = global::OfficeIMO.OfficeLength.Points(360D);
        document.PageSetup.Size.Height = global::OfficeIMO.OfficeLength.Points(216D);
        document.PageSetup.Margins.Type = WordMargin.Narrow;
        document.AddParagraph("Quarterly delivery brief")
            .SetFontSize(global::OfficeIMO.OfficeLength.Points(22))
            .SetBold()
            .SetFontFamily(PortableFontFamily)
            .SetColor(OfficeColor.FromRgb(30, 64, 175));
        document.AddParagraph("Polished previews with predictable output.")
            .SetFontFamily(PortableFontFamily);
        using (var image = new MemoryStream(CreateVisualBadge())) {
            document.AddParagraph().AddImage(image, "delivery-status.png", OfficeIMO.OfficeLength.Pixels(120), OfficeIMO.OfficeLength.Pixels(40), options: new OfficeIMO.Word.WordImageOptions { Wrapping = WordImageTextWrapping.InLineWithText, AltText = "Delivery status visualization" });
        }
        var options = new WordImageExportOptions {
            Format = OfficeImageExportFormat.Png,
            MaximumOutputWidth = 360,
            MaximumOutputHeight = 360
        };
        options.Fonts.Add(PortableFontFamily, PortableRegularFont.Value);
        options.Fonts.Add(PortableFontFamily, PortableBoldFont.Value, OfficeFontStyle.Bold);
        return document.ToImage(options).Bytes;
    }

    private static byte[] RenderPowerPoint() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.SetSize(OfficeIMO.OfficeLength.Points(480),OfficeIMO.OfficeLength.Points(270));
        PowerPointSlide slide = presentation.AddSlide();
        slide.BackgroundColor = OfficeColor.Parse("F8FAFC");
        PowerPointTextBox title = slide.AddTextBox("Delivery dashboard",global::OfficeIMO.OfficeLength.Points(28),global::OfficeIMO.OfficeLength.Points(22),global::OfficeIMO.OfficeLength.Points(300),global::OfficeIMO.OfficeLength.Points(34));
        title.FontSize = global::OfficeIMO.OfficeLength.Points(24);
        title.Bold = true;
        title.FontFamily = PortableFontFamily;
        title.Color = OfficeColor.Parse("1E3A8A");
        PowerPointTextBox status = slide.AddTextBox("On track",global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(88),global::OfficeIMO.OfficeLength.Points(170),global::OfficeIMO.OfficeLength.Points(64));
        status.FontSize = global::OfficeIMO.OfficeLength.Points(18);
        status.Bold = true;
        status.FontFamily = PortableFontFamily;
        status.Color = OfficeColor.Parse("166534");
        PowerPointTextBox evidence = slide.AddTextBox("Evidence ready",global::OfficeIMO.OfficeLength.Points(260),global::OfficeIMO.OfficeLength.Points(88),global::OfficeIMO.OfficeLength.Points(170),global::OfficeIMO.OfficeLength.Points(64));
        evidence.FontSize = global::OfficeIMO.OfficeLength.Points(18);
        evidence.Bold = true;
        evidence.FontFamily = PortableFontFamily;
        evidence.Color = OfficeColor.Parse("155E75");
        slide.AddShape(OfficePresetShapeType.RoundRectangle, OfficeIMO.OfficeLength.Points(28), OfficeIMO.OfficeLength.Points(178), OfficeIMO.OfficeLength.Points(174), OfficeIMO.OfficeLength.Points(46))
            .Fill(OfficeColor.Parse("DBEAFE"))
            .Stroke(OfficeColor.Parse("2563EB"), global::OfficeIMO.OfficeLength.Points(1D));
        using (var image = new MemoryStream(CreateVisualBadge())) {
            slide.AddImage(
                image,
                OfficeImageFormat.Png,
                global::OfficeIMO.OfficeLength.Points(260),
                global::OfficeIMO.OfficeLength.Points(178),
                global::OfficeIMO.OfficeLength.Points(150),
                global::OfficeIMO.OfficeLength.Points(50));
        }
        var options = new PowerPointImageExportOptions();
        options.Fonts.Add(PortableFontFamily, PortableRegularFont.Value);
        options.Fonts.Add(PortableFontFamily, PortableBoldFont.Value, OfficeFontStyle.Bold);
        return slide.ToImage(options).Bytes;
    }

    private static byte[] CreateVisualBadge() {
        var image = new OfficeRasterImage(150, 50, OfficeColor.FromRgb(239, 246, 255));
        var canvas = new OfficeRasterCanvas(image);
        canvas.FillRectangle(8, 8, 92, 14, OfficeColor.FromRgb(37, 99, 235));
        canvas.FillRectangle(8, 28, 128, 14, OfficeColor.FromRgb(16, 185, 129));
        canvas.FillRectangle(106, 8, 30, 14, OfficeColor.FromRgb(251, 191, 36));
        return OfficePngWriter.Encode(image);
    }

    private static byte[] RenderHtml() {
        const string html = """
            <style>
              body{font:16px Carlito,sans-serif;background:#eef2ff;color:#172554;padding:24px}
              article{background:white;border:1px solid #c7d2fe;border-radius:12px;padding:24px}
              h1{color:#1d4ed8;margin:0 0 12px}.badge{color:#166534;background:#dcfce7;padding:5px 9px}
            </style>
            <article><span class='badge'>Ready</span><h1>Premium export</h1><p>One rendering contract for polished document previews.</p></article>
            """;
        HtmlConversionDocument document = HtmlConversionDocument.Parse(html);
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            MaximumOutputWidth = 360,
            MaximumOutputHeight = 360
        };
        AddPortableFonts(options.Fonts);
        return document.ToImage(OfficeImageExportFormat.Png, options).Bytes;
    }

    private static byte[] RenderOneNote() {
        var page = new OneNotePage {
            Title = "Research canvas",
            PageSize = OneNotePageSize.IndexCard
        };
        var outline = new OneNoteOutline {
            Layout = new OneNoteLayout { X = 0.4D, Y = 2.1D, Width = 4.8D }
        };
        var paragraph = new OneNoteParagraph();
        var introduction = new OneNoteTextRun { Text = "Key finding: " };
        introduction.Style.FontFamily = PortableFontFamily;
        paragraph.Runs.Add(introduction);
        var emphasized = new OneNoteTextRun { Text = "shared contracts keep previews consistent." };
        emphasized.Style.Bold = true;
        emphasized.Style.ColorArgb = 0xFF1D4ED8;
        emphasized.Style.FontFamily = PortableFontFamily;
        paragraph.Runs.Add(emphasized);
        outline.Children.Add(paragraph);
        page.Outlines.Add(outline);
        var imageOptions1 = new OneNotePageRenderingOptions();
        imageOptions1.DefaultFont = new OfficeFontInfo(PortableFontFamily, 11D);
        imageOptions1.Fonts.Add(PortableFontFamily, PortableRegularFont.Value);
        imageOptions1.Fonts.Add(PortableFontFamily, PortableBoldFont.Value, OfficeFontStyle.Bold);
        imageOptions1.MaximumOutputWidth = 360;
        imageOptions1.MaximumOutputHeight = 360;
        imageOptions1.Format = OfficeImageExportFormat.Png;
        return page.ToImage(imageOptions1).Bytes;
    }

    private static byte[] RenderEmail() {
        var email = new EmailDocument {
            Subject = "Design review approved",
            From = new EmailAddress("studio@example.com", "Studio"),
            Date = new DateTimeOffset(2026, 8, 9, 9, 30, 0, TimeSpan.Zero)
        };
        email.Recipients.Add(new EmailRecipient(
            EmailRecipientKind.To,
            new EmailAddress("reader@example.com", "Reader")));
        email.Body.Html = "<div style='font-family:Carlito,sans-serif'><h2 style='color:#1d4ed8'>Approved</h2><p>The image export review is ready for delivery.</p></div>";
        var options = new EmailImageExportOptions {
            MaximumOutputWidth = 360,
            MaximumOutputHeight = 360,
            DefaultFontFamily = PortableFontFamily
        };
        AddPortableFonts(options.Fonts);
        return email.ToImage(OfficeImageExportFormat.Png, options).Bytes;
    }

    private static byte[] RenderEpub() {
        using var package = new MemoryStream(CreateEpub());
        EpubDocument book = EpubDocument.Load(
            package,
            new EpubLoadOptions { IncludeRawHtml = true });
        var options = new EpubImageExportOptions {
            MaximumOutputWidth = 360,
            MaximumOutputHeight = 360
        };
        AddPortableFonts(options.Fonts);
        return Assert.Single(book.ToImages(OfficeImageExportFormat.Png, options)).Bytes;
    }

    private static byte[] CreateEpub() {
        using var output = new MemoryStream();
        using (var archive = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
            Write(archive, "mimetype", "application/epub+zip", CompressionLevel.NoCompression);
            Write(
                archive,
                "META-INF/container.xml",
                "<?xml version=\"1.0\"?><container xmlns=\"urn:oasis:names:tc:opendocument:xmlns:container\" version=\"1.0\"><rootfiles><rootfile full-path=\"OEBPS/content.opf\" media-type=\"application/oebps-package+xml\"/></rootfiles></container>");
            Write(
                archive,
                "OEBPS/content.opf",
                "<?xml version=\"1.0\"?><package xmlns=\"http://www.idpf.org/2007/opf\" version=\"3.0\" unique-identifier=\"id\"><metadata xmlns:dc=\"http://purl.org/dc/elements/1.1/\"><dc:identifier id=\"id\">premium</dc:identifier><dc:title>Premium chapter</dc:title></metadata><manifest><item id=\"chapter\" href=\"chapter.xhtml\" media-type=\"application/xhtml+xml\"/></manifest><spine><itemref idref=\"chapter\"/></spine></package>");
            Write(
                archive,
                "OEBPS/chapter.xhtml",
                "<?xml version=\"1.0\"?><html xmlns=\"http://www.w3.org/1999/xhtml\"><head><title>Visual systems</title><style>body{font-family:Carlito;color:#172554}h1{color:#1d4ed8}</style></head><body><h1>Visual systems</h1><p>Premium output, predictable contracts, and portable rendering.</p></body></html>");
        }
        return output.ToArray();
    }

    private static void Write(
        ZipArchive archive,
        string path,
        string value,
        CompressionLevel compression = CompressionLevel.Optimal) {
        ZipArchiveEntry entry = archive.CreateEntry(path, compression);
        using Stream stream = entry.Open();
        byte[] bytes = System.Text.Encoding.UTF8.GetBytes(value);
        stream.Write(bytes, 0, bytes.Length);
    }

    private static void AssertBaseline(string fileName, byte[] actualPng) {
        string baselineDirectory = Path.Combine(GetProjectRoot(), "VisualBaselines", "ImageExportProviders");
        string baselinePath = Path.Combine(baselineDirectory, fileName);
        if (string.Equals(Environment.GetEnvironmentVariable(UpdateVariable), "1", StringComparison.Ordinal)) {
            Directory.CreateDirectory(baselineDirectory);
            File.WriteAllBytes(baselinePath, actualPng);
            return;
        }

        Assert.True(File.Exists(baselinePath), "Missing image-export visual baseline: " + baselinePath);
        OfficeRasterImage expected = VisualBaselineTestSupport.DecodePng(
            File.ReadAllBytes(baselinePath),
            "Image-export visual baseline is not a supported PNG file.");
        VisualRasterComparison comparison = VisualBaselineTestSupport.CompareRasterImages(
            OfficePngWriter.Encode(expected),
            actualPng,
            channelTolerance: 6,
            allowedDifferentPixels: Math.Max(4, expected.Width * expected.Height / 100),
            maximumMeanAbsoluteError: 2D,
            maximumRootMeanSquareError: 14D,
            maximumMeanLuminanceError: 3D);
        Assert.True(
            comparison.Passed,
            fileName + " changed: " + comparison.DifferentPixels + " pixels differ; max channel delta " + comparison.MaxChannelDelta + ".");
    }

    private static string GetProjectRoot() =>
        Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.Html.Tests");

    private static byte[] LoadPortableFont(string fileName) {
        DirectoryInfo repositoryRoot = Directory.GetParent(GetProjectRoot())
            ?? throw new DirectoryNotFoundException("Could not locate the OfficeIMO repository root.");
        string fontPath = Path.Combine(
            repositoryRoot.FullName,
            "Website",
            "Apps",
            "OfficeIMO.Web.Converter",
            "Assets",
            "Fonts",
            fileName);
        return File.ReadAllBytes(fontPath);
    }

    private static void AddPortableFonts(OfficeFontFaceCollection fonts) {
        fonts.Add(PortableFontFamily, PortableRegularFont.Value, OfficeFontStyle.Regular);
        fonts.Add(PortableFontFamily, PortableBoldFont.Value, OfficeFontStyle.Bold);
    }
}
