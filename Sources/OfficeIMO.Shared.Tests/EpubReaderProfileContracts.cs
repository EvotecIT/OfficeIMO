using OfficeIMO.Drawing;
using OfficeIMO.Epub;
using System.IO.Compression;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Shared.Tests;

public sealed class EpubReaderProfileContracts {
    private static readonly XNamespace Xhtml = "http://www.w3.org/1999/xhtml";

    [Theory]
    [InlineData(EpubVersion.Epub2)]
    [InlineData(EpubVersion.Epub3)]
    public void KoboLocationsPreserveTextFormattingAnchorsAndExistingLocations(EpubVersion version) {
        using var book = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Weather", Version = version });
        string picture = string.Empty;
        if (version == EpubVersion.Epub3) {
            book.AddResource("map", "EPUB/map.png", "image/png", OfficeRasterImageEncoder.Encode(
                new OfficeRasterImage(2, 2), OfficeImageExportFormat.Png));
            picture = "<p><picture><source srcset='map.png'/><img src='map.png' alt='Map'/></picture></p>";
        }
        book.AddChapter("c", "EPUB/season.xhtml", "Season", "<h1 id='kobo.1.1'>Season</h1>" +
            "<p id='start'>Rain. Wind! <em>雪。晴れ。</em> <a href='#start'>Return</a></p>" + picture);
        book.Navigation(new[] { new EpubNavigationEntry("Season", "EPUB/season.xhtml#start") });
        XDocument original = book.GetContentXml("c");
        var options = new EpubSaveOptions { ReaderProfile = EpubReaderProfile.Kobo };

        EpubWriteResult result = book.Write(options);
        using var output = EpubPublication.Load(new MemoryStream(result.Bytes));
        XElement body = output.GetContentXml("c").Root!.Element(Xhtml + "body")!;
        XElement originalBody = original.Root!.Element(Xhtml + "body")!;
        Assert.Equal(originalBody.Value, body.Value);
        Assert.True(XNode.DeepEquals(original, book.GetContentXml("c")));
        Assert.Equal("book-inner", (string?)body.Element(Xhtml + "div")?.Element(Xhtml + "div")?.Attribute("id"));
        var locations = body.Descendants(Xhtml + "span").Where(span => (string?)span.Attribute("class") == "koboSpan").ToArray();
        Assert.Contains(locations, span => (string?)span.Attribute("id") == "kobo.1.2");
        Assert.Equal(new[] { "雪。", "晴れ。" }, body.Descendants(Xhtml + "em").Single().Elements().Select(span => span.Value));
        if (version == EpubVersion.Epub3) {
            var responsive = Assert.Single(body.Descendants(Xhtml + "picture"));
            Assert.Equal(new[] { "source", "img" }, responsive.Elements().Select(element => element.Name.LocalName));
            Assert.Equal("koboSpan", (string?)responsive.Parent?.Attribute("class"));
        }
        Assert.Equal("#start", (string?)body.Descendants(Xhtml + "a").Single().Attribute("href"));
        Assert.Equal(locations.Select(span => (string?)span.Attribute("id")).Distinct().Count(), locations.Length);
        Assert.Contains("EPUB/season.xhtml", result.Report.RegeneratedEntries);
        Assert.Equal(output.GetResourceBytes("c"), ReadAgain(output.Write(options).Bytes));

        static byte[] ReadAgain(byte[] bytes) {
            using var publication = EpubPublication.Load(new MemoryStream(bytes));
            return publication.GetResourceBytes("c");
        }
    }

    [Theory]
    [InlineData(EpubReaderProfile.EInkCompact, 1080, 13)]
    [InlineData(EpubReaderProfile.EInkLarge, 1440, 18)]
    public void EInkBoundsImagePixelsAndAppliesGrayscaleAndStylesOnOutputOnly(EpubReaderProfile profile, int width, int height) {
        using var book = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Weather" });
        byte[] source = OfficeRasterImageEncoder.Encode(
            new OfficeRasterImage(1600, 20, OfficeColor.FromRgba(255, 0, 0, 128)), OfficeImageExportFormat.Png);
        book.AddResource("map", "EPUB/map.png", "image/png", source);
        book.AddChapter("c", "EPUB/chapter.xhtml", "Chapter", "<p><img src='map.png' alt='Weather map'/></p>");
        EpubWriteResult result = book.Write(new EpubSaveOptions { ReaderProfile = profile, GrayscaleImages = true });
        using var output = EpubPublication.Load(new MemoryStream(result.Bytes));

        Assert.True(OfficeRasterImageDecoder.TryDecode(output.GetResourceBytes("map"), out OfficeRasterImage? image));
        Assert.Equal((width, height), (image!.Width, image.Height));
        Assert.Equal(OfficeColor.FromRgba(54, 54, 54, 128), image.GetPixel(10, 5));
        Assert.Contains("max-width: 100%", output.GetContentXml("c").Descendants(Xhtml + "style").Single().Value);
        Assert.Equal("map.png", (string?)output.GetContentXml("c").Descendants(Xhtml + "img").Single().Attribute("src"));
        Assert.Equal(source, book.GetResourceBytes("map"));
        Assert.Contains(result.Report.Diagnostics, finding => finding.Code == "EPUB_READER_IMAGE_OPTIMIZED" && finding.Location == "EPUB/map.png");
    }

    [Fact]
    public void EInkKeepsInBoundsGrayscaleJpegBytes() {
        using var book = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Weather" });
        byte[] source = OfficeRasterImageEncoder.Encode(
            new OfficeRasterImage(64, 32, OfficeColor.FromRgba(96, 96, 96, 255)), OfficeImageExportFormat.Jpeg);
        var metadata = OfficeImageMetadata.Read(source);
        metadata.SetExifValue(OfficeExifTag.Orientation, (ushort)6);
        source = OfficeImageMetadata.Apply(source, metadata);
        book.AddResource("map", "EPUB/map.jpg", "image/jpeg", source);
        book.AddChapter("c", "EPUB/chapter.xhtml", "Chapter", "<p><img src='map.jpg' alt='Map'/></p>");

        EpubWriteResult result = book.Write(new EpubSaveOptions {
            ReaderProfile = EpubReaderProfile.EInkCompact, GrayscaleImages = true
        });
        using var output = EpubPublication.Load(new MemoryStream(result.Bytes));

        Assert.Equal(source, output.GetResourceBytes("map"));
        Assert.DoesNotContain(result.Report.Diagnostics, finding => finding.Code == "EPUB_READER_IMAGE_OPTIMIZED");
    }

    [Fact]
    public void EInkBoundsDisplayDimensionsOfAnExifRotatedJpeg() {
        using var book = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Weather" });
        byte[] source = OfficeRasterImageEncoder.Encode(
            new OfficeRasterImage(360, 1200, OfficeColor.Red), OfficeImageExportFormat.Jpeg);
        var metadata = OfficeImageMetadata.Read(source);
        metadata.SetExifValue(OfficeExifTag.Orientation, (ushort)6);
        book.AddResource("map", "EPUB/map.jpg", "image/jpeg", OfficeImageMetadata.Apply(source, metadata));
        book.AddChapter("c", "EPUB/chapter.xhtml", "Chapter", "<p><img src='map.jpg' alt='Map'/></p>");

        byte[] bytes = book.Write(new EpubSaveOptions { ReaderProfile = EpubReaderProfile.EInkCompact }).Bytes;
        using var output = EpubPublication.Load(new MemoryStream(bytes));
        Assert.True(OfficeRasterImageDecoder.TryDecode(output.GetResourceBytes("map"), out OfficeRasterImage? map));
        Assert.Equal((1080, 324), (map!.Width, map.Height));
    }

    [Fact]
    public void Epub2VendorFixedLayoutKeepsTheCanvasAndRejectsKoboReflow() {
        using var book = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Weather", Version = EpubVersion.Epub2 });
        book.AddChapter("c", "EPUB/chapter.xhtml", "Chapter", "<p>Weather chart</p>");
        using var source = new MemoryStream();
        book.Save(source);
        using (var zip = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true))
        using (var writer = new StreamWriter(zip.CreateEntry("META-INF/com.kobobooks.display-options.xml").Open())) {
            writer.Write("<display_options><platform name='*'><option name='fixed-layout'>true</option></platform></display_options>");
        }
        source.Position = 0;
        using var imported = EpubPublication.Load(source);

        Assert.Throws<NotSupportedException>(() => imported.Write(new EpubSaveOptions { ReaderProfile = EpubReaderProfile.Kobo }));
        EpubWriteResult eInk = imported.Write(new EpubSaveOptions { ReaderProfile = EpubReaderProfile.EInkLarge });
        using var output = EpubPublication.Load(new MemoryStream(eInk.Bytes));
        Assert.Equal(imported.GetResourceBytes("c"), output.GetResourceBytes("c"));
        Assert.Contains(eInk.Report.Diagnostics, finding => finding.Code == "EPUB_READER_STYLESHEET_SKIPPED");
    }

    [Theory]
    [InlineData("en", false)]
    [InlineData("zh-Hant", true)]
    public void KindlePreflightDistinguishesDeliveryErrorsFromAdvisoryFindings(string language, bool hasErrors) {
        using var book = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Weather", Language = language });
        book.AddResource("thin", "EPUB/thin.png", "image/png", OfficeRasterImageEncoder.Encode(
            new OfficeRasterImage(1, 4), OfficeImageExportFormat.Png));
        book.AddChapter("c", "EPUB/chapter.xhtml", "Chapter", "<p><img src='thin.png' alt='Map'/></p>");

        EpubWriteResult result = book.Write(new EpubSaveOptions { ReaderProfile = EpubReaderProfile.SendToKindle });
        var report = Assert.IsType<EpubPreflightReport>(result.Report.ReaderPreflight);

        Assert.Contains(report.Checks, check => check.IsAdvisory &&
            check.Diagnostics.Any(finding => finding.Code == "EPUB_KINDLE_IMAGE_ONE_PIXEL"));
        Assert.Equal(hasErrors, report.HasErrors);
    }

    [Fact]
    public void KindlePreflightRetainsIndependentEvidenceWhenAChapterContainsABrokenLink() {
        using var book = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Weather", Language = "zh-Hant" });
        book.AddResource("bad-font", "EPUB/empty.ttf", "font/ttf", Array.Empty<byte>());
        book.AddResource("tracking", "EPUB/thin.png", "image/png", OfficeRasterImageEncoder.Encode(
            new OfficeRasterImage(1, 4), OfficeImageExportFormat.Png));
        book.AddStylesheet("book-css", "EPUB/book.css", "@media screen { p { width: inherit } }");
        book.AddChapter("c", "EPUB/chapter.xhtml", "Chapter",
            "<p style='background-image:linear-gradient(red, blue)'><a href='#missing'>Missing</a></p>", new[] { "book-css" });

        var checks = book.Preflight(new EpubSaveOptions { ReaderProfile = EpubReaderProfile.SendToKindle }).Checks;
        AssertCheck("language", "EPUB_KINDLE_LANGUAGE_UNLISTED", false);
        AssertCheck("local-links", "EPUB_KINDLE_BROKEN_LINK", true);
        AssertCheck("font-container", "EPUB_KINDLE_FONT_FORMAT", true);
        AssertCheck("css-patterns", "EPUB_KINDLE_CSS_INHERITED_DIMENSION", true);
        AssertCheck("css-patterns", "EPUB_KINDLE_CSS_LINEAR_GRADIENT", true);
        AssertCheck("image-dimensions", "EPUB_KINDLE_IMAGE_ONE_PIXEL", true);
        Assert.Equal(EpubPreflightStatus.NotChecked, checks.Single(check => check.Code == "send-to-kindle-web-size").Status);
        Assert.Equal(EpubPreflightStatus.NotChecked, checks.Single(check => check.Code == "send-to-kindle-image-maximum").Status);

        void AssertCheck(string name, string finding, bool advisory) {
            var check = checks.Single(item => item.Code == "send-to-kindle-" + name);
            Assert.Equal(EpubPreflightStatus.Failed, check.Status);
            Assert.Equal(advisory, check.IsAdvisory);
            Assert.NotNull(check.SourceUrl);
            Assert.Contains(check.Diagnostics, item => item.Code == finding);
        }
    }
}
