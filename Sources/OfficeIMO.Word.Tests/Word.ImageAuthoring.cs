using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordImageAuthoringTests {
    private static byte[] Gif => Convert.FromBase64String("R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7");

    [Fact]
    public void ImageHyperlinkKeepsNeighboringTextOutsideTheLink() {
        using var document = WordDocument.Create();
        var paragraph = document.AddParagraph("Before");
        using var source = new MemoryStream(Gif);
        var image = paragraph.AddImage(source, OfficeIMO.OfficeLength.Pixels(32), OfficeIMO.OfficeLength.Pixels(32), new OfficeIMO.Word.WordImageOptions { FileName = "sample.gif" });
        paragraph.AddText("After");
        image.Hyperlink = new Uri("https://example.com/image");
        image.MaxWidth(OfficeLength.Pixels(16));

        using var stream = new MemoryStream(document.ToBytes());
        using var package = WordprocessingDocument.Open(stream, false);
        var main = package.MainDocumentPart!;
        var link = Assert.Single(main.Document!.Descendants<Hyperlink>());
        Assert.Empty(link.Descendants<Text>());
        Assert.Single(link.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
        Assert.Equal(new[] { "Before", "After" }, main.Document!.Descendants<Text>().Select(text => text.Text));
        Assert.Equal(new Uri("https://example.com/image"), Assert.Single(main.HyperlinkRelationships).Uri);
        Assert.Equal(16d, (image.Width?.ToPixels()));
        Assert.Equal(32d, (image.Height?.ToPixels()));
        Assert.True(source.CanRead);
    }

    [Fact]
    public void ImageStaysAsAddedWhenTheCallerReusesItsBuffer() {
        byte[] buffer = Gif;
        using var document = WordDocument.Create();
        using var source = new MemoryStream(buffer, 0, buffer.Length, writable: true, publiclyVisible: true) { Position = 2 };
        document.AddImage(source, options: new WordImageOptions { FileName = "sample.gif" });
        Array.Clear(buffer, 0, buffer.Length);

        Assert.Equal(2, source.Position);
        using var package = WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false);
        using Stream image = Assert.Single(package.MainDocumentPart!.ImageParts).GetStream();
        using var stored = new MemoryStream();
        image.CopyTo(stored);
        Assert.Equal(Gif, stored.ToArray());
    }

    [Fact]
    public void DocumentImageOptionsPreserveMetadataAndEmbeddedReading() {
        using var document = WordDocument.Create();
        using var source = new MemoryStream(Gif);
        var image = document.AddImage(source, OfficeLength.Pixels(32), OfficeLength.Pixels(16), new WordImageOptions {
            FileName = "sample.gif", AltTextTitle = "Sample", AltText = "An embedded sample",
            MaxWidth = OfficeLength.Pixels(24), Alignment = OfficeAlignment.Center
        });
        Assert.Equal("Sample", image.AltTextTitle);
        Assert.Equal("An embedded sample", image.AltText);
        Assert.Equal(OfficeAlignment.Center, image.Paragraph.Alignment);
        Assert.Equal(24d, (image.Width?.ToPixels()));
        Assert.Equal(Gif, image.ToBytes());
        using (Stream embedded = image.OpenRead()) Assert.Equal(Gif.Length, embedded.Length);
        Assert.True(source.CanRead);
    }

    [Fact]
    public void ImageHyperlinkScreenTipRoundTripsWithTheLink() {
        using var document = WordDocument.Create();
        using var source = new MemoryStream(Gif);
        var image = document.AddParagraph().AddImage(source, OfficeLength.Pixels(32), OfficeLength.Pixels(32), new WordImageOptions { FileName = "sample.gif", Hyperlink = new Uri("https://example.com/map") });
        Assert.Null(image.HyperlinkTooltip);
        image.HyperlinkTooltip = "Open the map";

        using var saved = new MemoryStream(document.ToBytes());
        using var reloaded = WordDocument.Load(saved);
        var link = Assert.Single(reloaded.Hyperlinks);
        Assert.Equal("Open the map", link.Tooltip);
        Assert.Equal(new Uri("https://example.com/map"), link.Uri);
        var linked = Assert.Single(link.Runs).Image!;
        Assert.Equal("Open the map", linked.HyperlinkTooltip);
        linked.HyperlinkTooltip = null;
        Assert.Null(link.Tooltip);

        using var plainSource = new MemoryStream(Gif);
        var plain = reloaded.AddParagraph().AddImage(plainSource, OfficeLength.Pixels(8), OfficeLength.Pixels(8), new OfficeIMO.Word.WordImageOptions { FileName = "plain.gif" });
        Assert.Throws<InvalidOperationException>(() => plain.HyperlinkTooltip = "No link");
    }
}
