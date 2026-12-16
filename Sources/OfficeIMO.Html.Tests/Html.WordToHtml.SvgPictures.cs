using AngleSharp.Dom;
using AngleSharp.Html.Parser;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests;

public class HtmlWordToHtmlSvgPictures {
    private const string SvgOpen = "<svg xmlns=\"http://www.w3.org/2000/svg\" xmlns:xlink=\"http://www.w3.org/1999/xlink\" width=\"10\" height=\"10\"";

    [Theory]
    [InlineData(SvgOpen + "><script>alert(1)</script><rect width=\"10\" height=\"10\"/></svg>", "script")]
    [InlineData(SvgOpen + " onload=\"alert(1)\"><rect width=\"10\" height=\"10\" onclick=\"alert(2)\"/></svg>", "onload")]
    [InlineData(SvgOpen + "><foreignObject width=\"10\" height=\"10\"><div xmlns=\"http://www.w3.org/1999/xhtml\"><iframe src=\"https://example.invalid/\"></iframe></div></foreignObject></svg>", "foreignObject")]
    [InlineData(SvgOpen + "><a href=\"javascript:alert(1)\"><rect width=\"5\" height=\"5\"/></a><a xlink:href=\"javascript:alert(2)\"><rect x=\"5\" width=\"5\" height=\"5\"/></a></svg>", "javascript:")]
    public void EmbeddedSvgPictureIsAnImageDataUriSoItsMarkupNeverReachesThePage(string svg, string hostileMarkup) {
        using var document = WordDocument.Create();
        AddSvg(document, svg, "Company logo");

        string html = document.ToHtml();

        Assert.DoesNotContain(hostileMarkup, html, StringComparison.OrdinalIgnoreCase);
        IDocument page = new HtmlParser().ParseDocument(html);
        Assert.Empty(page.Body!.QuerySelectorAll("svg"));
        IElement image = Assert.Single(page.QuerySelectorAll("img"));
        Assert.Equal("Company logo", image.GetAttribute("alt"));
        Assert.Equal("40", image.GetAttribute("width"));
        Assert.Equal("30", image.GetAttribute("height"));
        Assert.Contains("aspect-ratio:40/30", image.GetAttribute("style"), StringComparison.Ordinal);
        Assert.Equal(svg, DecodeSvgDataUri(image.GetAttribute("src")!));
    }

    [Fact]
    public void TwoSvgPicturesSharingAnIdKeepTheirIdsOutOfThePage() {
        const string svg = SvgOpen + "><defs><linearGradient id=\"a\"><stop offset=\"0\" stop-color=\"red\"/></linearGradient></defs>" +
            "<rect width=\"10\" height=\"10\" fill=\"url(#a)\"/></svg>";
        using var document = WordDocument.Create();
        AddSvg(document, svg, "First");
        AddSvg(document, svg, "Second");

        IDocument page = new HtmlParser().ParseDocument(document.ToHtml());

        Assert.Null(page.GetElementById("a"));
        Assert.Equal(new[] { svg, svg }, page.QuerySelectorAll("img").Select(image => DecodeSvgDataUri(image.GetAttribute("src")!)));
    }

    [Fact]
    public void ReplacingAPngWithSvgSavesAnSvgFile() {
        using var document = WordDocument.Create();
        document.AddParagraph().AddImage(Path.Combine(RepositoryTestPaths.Find(), "Assets", "OfficeIMO.png"));
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(SvgOpen + "><rect width='10' height='10'/></svg>"));
        Assert.Single(document.Images).ReplaceImage(stream, "replacement.svg");
        string folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try {
            document.SaveAsHtml(Path.Combine(folder, "page.html"), new WordHtmlExportOptions { ImageExportMode = OfficeImageExportMode.Files });
            var page = new HtmlParser().ParseDocument(File.ReadAllText(Path.Combine(folder, "page.html")));
            string source = Assert.Single(page.QuerySelectorAll("img")).GetAttribute("src")!;
            Assert.Equal("page.assets/image1.svg", source);
            Assert.Equal(stream.ToArray(), File.ReadAllBytes(Path.Combine(folder, source)));
        } finally {
            Directory.Delete(folder, recursive: true);
        }
    }

    private static void AddSvg(WordDocument document, string svg, string altText) {
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(svg));
        document.AddParagraph().AddImage(stream, "picture.svg", OfficeIMO.OfficeLength.Pixels(40), OfficeIMO.OfficeLength.Pixels(30),
            new WordImageOptions { AltText = altText });
    }

    private static string DecodeSvgDataUri(string source) {
        const string prefix = "data:image/svg+xml;base64,";
        Assert.StartsWith(prefix, source, StringComparison.Ordinal);
        return Encoding.UTF8.GetString(Convert.FromBase64String(source.Substring(prefix.Length)));
    }
}
