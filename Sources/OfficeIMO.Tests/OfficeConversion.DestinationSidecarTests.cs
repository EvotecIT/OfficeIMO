using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Jupyter.Html;
using OfficeIMO.Markdown;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.Markdown;

namespace OfficeIMO.Tests;

/// <summary>A file conversion writes its sidecars and links as a save to the same destination would.</summary>
public sealed class OfficeConversionDestinationSidecarTests {
    private static readonly string Images = Path.Combine(RepositoryTestPaths.Find(), "Assets", "Images", "Others");

    [Fact]
    public async Task DocumentsSharingAnImageFolderLinkTheirOwnPictures() {
        using var scope = new TestDirectory();
        string images = Path.Combine(scope.Root, "images");
        var pictures = new Dictionary<string, string> { ["first"] = "Logo-evotec-2.png", ["second"] = "Logo-evotec-3.png" };
        foreach (var (name, picture) in pictures) {
            string input = CreateWordWithPicture(scope.Root, name, picture);
            await OfficeConverter.ConvertAsync(input, Path.Combine(scope.Root, name + ".html"), new OfficeConversionOptions {
                WordHtml = new WordHtmlExportOptions { ImageExportMode = OfficeImageExportMode.Files, ImageDirectory = images }
            });
        }

        var links = new List<string>();
        foreach (var (name, picture) in pictures) {
            string link = Assert.Single(ImageLinks(File.ReadAllText(Path.Combine(scope.Root, name + ".html"))));
            links.Add(link);
            Assert.Equal(File.ReadAllBytes(Path.Combine(Images, picture)), File.ReadAllBytes(Resolve(scope.Root, link)));
        }
        Assert.NotEqual(links[0], links[1]);
    }

    [Fact]
    public async Task ImagesInANestedFolderAreLinkedRelativeToTheHtmlFile() {
        using var scope = new TestDirectory();
        string input = CreateWordWithPicture(scope.Root, "report", "Logo-evotec-2.png");
        string output = Path.Combine(scope.Root, "site", "report.html");
        await OfficeConverter.ConvertAsync(input, output, new OfficeConversionOptions {
            WordHtml = new WordHtmlExportOptions { ImageExportMode = OfficeImageExportMode.Files, ImageDirectory = Path.Combine(scope.Root, "site", "media", "pictures") }
        });

        string link = Assert.Single(ImageLinks(File.ReadAllText(output)));
        Assert.False(Path.IsPathRooted(link));
        Assert.Equal(File.ReadAllBytes(Path.Combine(Images, "Logo-evotec-2.png")), File.ReadAllBytes(Resolve(Path.GetDirectoryName(output)!, link)));
    }

    [Fact]
    public async Task ImageFilesWithoutAFolderGoToTheAssetsFolderBesideTheOutput() {
        using var scope = new TestDirectory();
        string input = CreateWordWithPicture(scope.Root, "report", "Logo-evotec-2.png");
        string output = Path.Combine(scope.Root, "report.html");
        await OfficeConverter.ConvertAsync(input, output, new OfficeConversionOptions {
            WordHtml = new WordHtmlExportOptions { ImageExportMode = OfficeImageExportMode.Files }
        });

        string link = Assert.Single(ImageLinks(File.ReadAllText(output)));
        string image = Resolve(scope.Root, link);
        Assert.Equal(Path.Combine(scope.Root, "report.assets"), Path.GetDirectoryName(image));
        Assert.Equal(File.ReadAllBytes(Path.Combine(Images, "Logo-evotec-2.png")), File.ReadAllBytes(image));
    }

    [Fact]
    public async Task ChartFallbacksOfDocumentsSharingAFolderDoNotCollide() {
        using var scope = new TestDirectory();
        string charts = Path.Combine(scope.Root, "charts");
        var titles = new Dictionary<string, string> { ["first"] = "Revenue", ["second"] = "Costs" };
        foreach (var (name, title) in titles) {
            string input = Path.Combine(scope.Root, name + ".docx");
            using (var document = WordDocument.Create(input)) {
                document.AddChart(OfficeChartType.BarClustered,
                    new OfficeChartData(new List<string> { "Q1", "Q2" }, new[] { new OfficeSeries(title, new double[] { 10, 20 }) { Color = OfficeColor.CornflowerBlue } }),
                    new OfficeChartOptions { Title = "Chart", Width = OfficeLength.Pixels(400), Height = OfficeLength.Pixels(240) });
                document.Save();
            }
            await OfficeConverter.ConvertAsync(input, Path.Combine(scope.Root, name + ".md"), new OfficeConversionOptions {
                WordMarkdown = new WordMarkdownExportOptions { VisualFallbackMode = WordMarkdownVisualFallbackMode.SvgFile, VisualFallbackDirectory = charts }
            });
        }

        var links = new List<string>();
        foreach (var (name, title) in titles) {
            string link = Assert.Single(Regex.Matches(File.ReadAllText(Path.Combine(scope.Root, name + ".md")), @"\]\(([^)]+\.svg)\)")).Groups[1].Value;
            links.Add(link);
            Assert.Contains(title, File.ReadAllText(Resolve(scope.Root, link)), StringComparison.Ordinal);
        }
        Assert.NotEqual(links[0], links[1]);
        Assert.Equal(2, Directory.GetFiles(charts, "*.svg").Length);
    }

    [Theory]
    [InlineData(".docx")]
    [InlineData(".pptx")]
    [InlineData(".md")]
    [InlineData(".pdf")]
    [InlineData(".ipynb")]
    public async Task AnExternalStylesheetIsWrittenBesideTheHtmlFile(string extension) {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Root, "source" + extension), output = Path.Combine(scope.Root, "page.html");
        var options = new OfficeConversionOptions();
        static void External(OfficeHtmlDocumentOptions document) => document.DefaultStyles = OfficeHtmlStyleDelivery.ExternalFile;
        switch (extension) {
            case ".docx":
                using (var document = WordDocument.Create(input)) { document.AddParagraph("Styled"); document.Save(); }
                options.WordHtml = new WordHtmlExportOptions(); External(options.WordHtml.DocumentOutput);
                break;
            case ".pptx":
                using (var deck = PowerPointDocument.Create(input)) { deck.AddSlide().AddTextBox("Styled"); deck.Save(); }
                options.PowerPointHtml = new PowerPointHtmlExportOptions(); External(options.PowerPointHtml.DocumentOutput);
                break;
            case ".md":
                File.WriteAllText(input, "# Styled\n\nText");
                options.MarkdownHtml = new MarkdownHtmlExportOptions { DocumentOutput = { Shell = OfficeHtmlShell.Document } }; External(options.MarkdownHtml.DocumentOutput);
                break;
            case ".pdf":
                using (var pdf = PdfDocument.Create()) {
                    pdf.Compose(builder => builder.Content(content => content.Paragraph("Styled")));
                    File.WriteAllBytes(input, pdf.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
                }
                options.PdfHtml = new PdfHtmlExportOptions(); External(options.PdfHtml.DocumentOutput);
                break;
            case ".ipynb":
                File.WriteAllText(input, """{"nbformat":4,"nbformat_minor":5,"metadata":{},"cells":[{"id":"styled","cell_type":"markdown","metadata":{},"source":"# Styled"}]}""");
                options.JupyterHtml = new JupyterHtmlExportOptions(); External(options.JupyterHtml.HtmlOptions.DocumentOutput);
                break;
        }
        options.LossPolicy = OfficeLossPolicy.Report;

        await OfficeConverter.ConvertAsync(input, output, options);

        Assert.Contains("href=\"page.css\"", File.ReadAllText(output), StringComparison.Ordinal);
        Assert.True(File.Exists(Path.Combine(scope.Root, "page.css")));
    }

    [Fact]
    public async Task TheRouteOutputLimitCountsImageFilesUnderTheConverter() {
        using var scope = new TestDirectory();
        string input = CreateWordWithPicture(scope.Root, "report", "Logo-evotec-3.png");
        string output = Path.Combine(scope.Root, "report.html"), images = Path.Combine(scope.Root, "images");
        long picture = new FileInfo(Path.Combine(Images, "Logo-evotec-3.png")).Length;
        var options = new OfficeConversionOptions {
            MaxOutputBytes = 100 * picture,
            WordHtml = new WordHtmlExportOptions { ImageExportMode = OfficeImageExportMode.Files, ImageDirectory = images, MaxOutputBytes = picture }
        };

        var error = await Assert.ThrowsAsync<OfficeConversionException>(() => OfficeConverter.ConvertAsync(input, output, options));

        Assert.Equal("MaxOutputBytes", Assert.IsType<OfficeLimitExceededException>(error.InnerException).LimitName);
        Assert.False(File.Exists(output));
        Assert.False(Directory.Exists(images));
    }

    private static string CreateWordWithPicture(string folder, string name, string picture) {
        string path = Path.Combine(folder, name + ".docx");
        using var document = WordDocument.Create(path);
        document.AddParagraph().AddImage(Path.Combine(Images, picture), OfficeLength.Pixels(40), OfficeLength.Pixels(40));
        document.Save();
        return path;
    }

    private static IEnumerable<string> ImageLinks(string html) =>
        Regex.Matches(html, "<img[^>]*\\ssrc=\"([^\"]+)\"").Select(match => System.Net.WebUtility.HtmlDecode(match.Groups[1].Value));

    private static string Resolve(string folder, string link) =>
        Path.GetFullPath(Path.Combine(folder, Uri.UnescapeDataString(link).Replace('/', Path.DirectorySeparatorChar)));

    private sealed class TestDirectory : IDisposable {
        internal string Root { get; } = Path.Combine(Path.GetTempPath(), "officeimo-destination-sidecars-" + Guid.NewGuid().ToString("N"));
        internal TestDirectory() => Directory.CreateDirectory(Root);
        public void Dispose() => Directory.Delete(Root, true);
    }
}
