using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Access;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.TestAssets;

namespace OfficeIMO.Workflows.Tests;

public sealed class AccessReportWorkflowTests {
    [Fact]
    public void DirectHtmlRejectsTextThatWouldLoseCharacters() {
        var error = Assert.Throws<ReportException>(() =>
            AccessReportWorkflow.ToFixedHtml(Pages(AccessFileFormat.Accdb, "A\u0001B")));
        Assert.Equal("REPORT_FIXED_HTML_TEXT", error.Code);
        Assert.Equal("Page 1", error.Location);
    }

    private static PdfEmbeddedFontFamily Font() =>
        new("Report Test", ManagedTextShapingTestAssets.CreateFont(Enumerable.Range(32, 95).ToArray()));

    private static IEnumerable<AccessReportPage> Pages(AccessFileFormat format, string first = "First", bool numbered = false) {
        using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
        model.Tables.Add("Items").Columns.Add("Title", AccessDataType.ShortText, 32);
        using var database = model.BuildApplication();
        var layout = new AccessDesign("Items", 5000, numbered ? 500 : 1000)
            .TextBox("Item", database.Tables["Items"].Columns["Title"], 0, 0, 4500, 400);
        if (numbered)
            layout.PageSections(100, 400).CalculatedTextBox("Counter", AccessExpression.Parse("=\"Sheet\" & [Page] & \"/\" & [Pages]"),
                0, 0, 2000, 400, AccessSection.PageFooter);
        var report = database.Reports.Add("Listing", layout);
        var rows = new[] { new AccessRowValues { ["Title"] = first }, new AccessRowValues { ["Title"] = "Second" } };
        var settings = new AccessReportPageSettings(6000, 1800, 400, 400, 400, 400);
        foreach (var page in report.PrepareReport().Paginate("Items", rows, CultureInfo.InvariantCulture,
            new DateTime(2026, 1, 1), settings)) yield return page;
    }

    [Theory]
    [InlineData(AccessFileFormat.Mdb)]
    [InlineData(AccessFileFormat.Accdb)]
    public void PreparedPagesExportAfterSourceDisposalWithoutReevaluation(AccessFileFormat format) {
        int passes = 0;
        IEnumerable<AccessReportPage> ReadOnce() {
            Assert.Equal(1, ++passes);
            foreach (var page in Pages(format, numbered: true)) yield return page;
        }
        var result = AccessReportWorkflow.Prepare(ReadOnce(), Font(), maxPages: 2);
        Assert.Equal(2, result.PageCount);
        Assert.Empty(result.DatasetNames);
        Assert.Equal(ReportOutputs.Pdf | ReportOutputs.Png | ReportOutputs.FixedHtml, result.Outputs);
        Assert.Throws<ReportException>(() => result.CopyData("Items"));

        using var buffer = new MemoryStream();
        result.SaveAsPdf(buffer);
        using var saved = PdfDocument.Load(buffer.ToArray());
        var text = saved.Read().Text;
        Assert.Contains("Sheet1/2", text);
        Assert.Contains("Sheet2/2", text);
        Assert.Contains("Second", text);
        var images = result.ToPagePngs(144);
        Assert.Equal(2, images.Count);
        Assert.Equal(new[] { "Page 1", "Page 2" }, images.Select(image => image.Name));
        Assert.Equal(new int?[] { 0, 1 }, images.Select(image => image.SequenceIndex));
        Assert.All(images, image => {
            Assert.Equal(2, image.SequenceCount);
            Assert.Equal(600, image.Width);
            Assert.Equal(180, image.Height);
            Assert.Empty(image.Diagnostics);
        });
        using var selected = new MemoryStream();
        result.SavePageAsPng(2, selected, 144);
        Assert.Equal(images[1].Bytes, selected.ToArray());
        Assert.False(images[0].Bytes.SequenceEqual(images[1].Bytes));
        Assert.Equal(1, passes);
    }

    [Fact]
    public void PreparationChecksBoundsAndStopsBeforeRequestingAnotherPageOnCancellation() {
        var font = Font();
        Assert.Throws<ArgumentException>(() => AccessReportWorkflow.Prepare(Array.Empty<AccessReportPage>(), font));
        Assert.Throws<InvalidOperationException>(() =>
            AccessReportWorkflow.Prepare(Pages(AccessFileFormat.Mdb), font, maxPages: 1));
        using var stop = new CancellationTokenSource();
        IEnumerable<AccessReportPage> Interrupted() {
            var first = Pages(AccessFileFormat.Accdb).First();
            stop.Cancel();
            yield return first;
            throw new InvalidOperationException("Read past cancellation.");
        }
        Assert.Throws<OperationCanceledException>(() =>
            AccessReportWorkflow.Prepare(Interrupted(), font, cancellationToken: stop.Token));
    }

    [Theory]
    [InlineData(AccessFileFormat.Mdb)]
    [InlineData(AccessFileFormat.Accdb)]
    public void PdfPreservesAccessPaginationAndSearchableText(AccessFileFormat format) {
        using var document = AccessReportWorkflow.CreatePdf(Pages(format, numbered: true), Font(), maxPages: 2);
        using var saved = PdfDocument.Load(document.ToBytes());
        Assert.Equal(2, saved.Inspect().PageCount);
        var text = saved.Read().Text;
        Assert.Contains("First", text);
        Assert.Contains("Second", text);
        Assert.Contains("Sheet1/2", text);
        Assert.Contains("Sheet2/2", text);
        Assert.True(text.IndexOf("Sheet1/2", StringComparison.Ordinal) < text.IndexOf("Second", StringComparison.Ordinal));
        Assert.True(text.IndexOf("First", StringComparison.Ordinal) < text.IndexOf("Second", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(AccessFileFormat.Mdb)]
    [InlineData(AccessFileFormat.Accdb)]
    public void FixedHtmlKeepsEachPagesTextAndClipsLocal(AccessFileFormat format) {
        const string title = "A&B</text><script>1</script>";
        var html = AccessReportWorkflow.ToFixedHtml(Pages(format, title, numbered: true), maxPages: 2);
        Assert.DoesNotContain("<script", html);
        Assert.DoesNotContain("img-src", html);
        var body = XElement.Parse(html.Substring(html.IndexOf("<body>", StringComparison.Ordinal))
            .Replace("</html>", ""));
        var sections = body.Elements("section").ToArray();
        Assert.Equal(new[] { title + "Sheet1/2", "SecondSheet2/2" }, sections.Select(section => section.Value));
        var ids = new HashSet<string>();
        foreach (var section in sections) {
            var svg = section.Elements().Single();
            Assert.Equal("300pt", svg.Attribute("width")?.Value);
            Assert.Equal("90pt", svg.Attribute("height")?.Value);
            var clips = svg.Descendants().Attributes("id").Select(id => id.Value).ToArray();
            Assert.NotEmpty(clips);
            foreach (var clip in clips) {
                Assert.True(ids.Add(clip));
                Assert.Contains(svg.Descendants(), element => element.Attribute("clip-path")?.Value == $"url(#{clip})");
            }
        }
    }

    [Fact]
    public void PreparedReportCountsRepeatedImagesAndStopsAtTheFirstOverBudgetPage() {
        using var model = AccessDocument.Create(new AccessCreateOptions { Format = AccessFileFormat.Accdb });
        model.Tables.Add("Items").Columns.Add("Title", AccessDataType.ShortText, 32);
        using var app = model.BuildApplication();
        var image = new OfficeRasterImage(320, 320);
        var random = new Random(37);
        for (int y = 0; y < image.Height; y++)
            for (int x = 0; x < image.Width; x++)
                image.SetPixel(x, y, OfficeColor.FromRgb((byte)random.Next(256), (byte)random.Next(256), (byte)random.Next(256)));
        var report = app.Reports.Add("Listing", new AccessDesign("Items", 5000, 5400)
            .TextBox("Item", app.Tables["Items"].Columns["Title"], 0, 0, 4000, 400)
            .EmbeddedImage("Picture", image, 0, 500));
        var page = report.PrepareReport().Paginate("Items", new[] { new AccessRowValues { ["Title"] = "Example" } },
            CultureInfo.InvariantCulture, new DateTime(2026, 1, 1), new AccessReportPageSettings(6000, 6600, 400, 400, 400, 400)).Single();
        var bytes = page.CreateDrawing().Images.Single().Bytes;
        int allowed = 64 * 1024 * 1024 / bytes.Length;
        Array.Clear(bytes, 0, bytes.Length);
        var next = page.CreateDrawing().Images.Single().Bytes;
        Assert.Equal(image.GetPixels(), OfficeRasterImageDecoder.Decode(next).GetPixels());
        var font = Font();
        Assert.Equal(allowed, AccessReportWorkflow.Prepare(Enumerable.Repeat(page, allowed), font).PageCount);
        int requested = 0;
        IEnumerable<AccessReportPage> Overflow() {
            while (requested <= allowed) {
                requested++;
                yield return page;
            }
            throw new Exception("Read beyond the first oversized page.");
        }
        Assert.Throws<InvalidOperationException>(() => AccessReportWorkflow.Prepare(Overflow(), font));
        Assert.Equal(allowed + 1, requested);
    }

    [Fact]
    public void FixedHtmlAllowsEmbeddedReportPixelsWithoutExternalImageSources() {
        using var model = AccessDocument.Create(new AccessCreateOptions { Format = AccessFileFormat.Accdb });
        model.Tables.Add("Items").Columns.Add("Title", AccessDataType.ShortText, 32);
        using var app = model.BuildApplication();
        var logo = new OfficeRasterImage(16, 16);
        for (int y = 0; y < 16; y++)
            for (int x = 0; x < 16; x++) logo.SetPixel(x, y, OfficeColor.FromRgb(20, 70, 120));
        var report = app.Reports.Add("Listing", new AccessDesign("Items", 5000, 1000)
            .TextBox("Item", app.Tables["Items"].Columns["Title"], 0, 0, 4000, 400)
            .EmbeddedImage("Logo", logo, 4200, 0, AccessSection.Detail));
        var rows = new[] { new AccessRowValues { ["Title"] = "Example" } };
        var pages = report.PrepareReport().Paginate("Items", rows, CultureInfo.InvariantCulture,
            new DateTime(2026, 1, 1), new AccessReportPageSettings(6000, 1800, 400, 400, 400, 400));
        var html = AccessReportWorkflow.ToFixedHtml(Pages(AccessFileFormat.Mdb).Concat(pages));
        Assert.Contains("default-src 'none'; style-src 'unsafe-inline'; img-src data:\"", html);
        var body = XElement.Parse(html.Substring(html.IndexOf("<body>", StringComparison.Ordinal)).Replace("</html>", ""));
        var href = body.Descendants().Single(e => e.Name.LocalName == "image").Attribute("href")!.Value;
        const string prefix = "data:image/png;base64,";
        Assert.StartsWith(prefix, href);
        var decoded = OfficeRasterImageDecoder.Decode(Convert.FromBase64String(href.Substring(prefix.Length)));
        Assert.Equal(logo.GetPixels(), decoded.GetPixels());
    }

    [Theory]
    [InlineData(AccessFileFormat.Mdb, 1, 400, 120)]
    [InlineData(AccessFileFormat.Accdb, 1.5, 600, 180)]
    public void ImagesPreservePaperSizeSelectionAndRepeatedPages(AccessFileFormat format, double scale, int width, int height) {
        var pages = Pages(format).ToArray();
        var options = new AccessReportImageOptions {
            FontFamily = "Test", Scale = scale, PageSelector = OfficePageSelector.Parse("2,1,2")
        };
        options.Fonts.Add("Test", ManagedTextShapingTestAssets.CreateFont(Enumerable.Range(32, 95).ToArray()));
        var images = AccessReportWorkflow.ToImages(pages, options);
        Assert.Equal(new[] { "Page 2", "Page 1", "Page 2" }, images.Select(i => i.Name));
        Assert.Equal(images[0].Bytes, images[2].Bytes);
        Assert.All(images, image => {
            Assert.Equal(OfficeImageExportFormat.Png, image.Format);
            Assert.InRange(Math.Abs(image.DpiX - 96 * scale), 0, 0.02);
            Assert.InRange(Math.Abs(image.DpiY - 96 * scale), 0, 0.02);
            Assert.Equal(width, image.Width);
            Assert.Equal(height, image.Height);
            Assert.Empty(image.Diagnostics);
            Assert.Equal(3, image.SequenceCount);
        });
    }

    [Fact]
    public async Task RepeatedPagesSaveAsDistinctFilesInSelectorOrder() {
        var pages = Pages(AccessFileFormat.Accdb).ToArray();
        var options = new AccessReportImageOptions {
            PageSelector = OfficePageSelector.Parse("2,1,2"), MaxDegreeOfParallelism = 2,
            Format = OfficeImageExportFormat.Svg
        };
        options.Fonts.Add("Arial", ManagedTextShapingTestAssets.CreateFont(Enumerable.Range(32, 95).ToArray()));
        var folder = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
        try {
            var report = await AccessReportWorkflow.SaveAsImagesAsync(pages, folder, options);
            Assert.Equal(3, report.ItemsWritten);
            var contents = Directory.GetFiles(folder, "*.svg").Select(File.ReadAllText).ToArray();
            Assert.Equal(3, contents.Length);
            Assert.Equal(2, contents.Count(svg => svg.Contains("Second")));
            Assert.Single(contents, svg => svg.Contains("First"));
            var order = new List<string>();
            await AccessReportWorkflow.ToImagesAsync(pages, (result, token) => {
                order.Add(result.Name!);
                return Task.CompletedTask;
            }, options);
            Assert.Equal(new[] { "Page 2", "Page 1", "Page 2" }, order);
        } finally {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public void ImageConsumerSeesOnlyAcceptedPagesAndCanCancel() {
        var pages = Pages(AccessFileFormat.Mdb).ToArray();
        var options = new AccessReportImageOptions { MaxTotalRasterPixels = 400 * 120 };
        Assert.Throws<ArgumentException>(() => AccessReportWorkflow.ToImages(pages, options));
        options.Fonts.Add("Arial", ManagedTextShapingTestAssets.CreateFont(Enumerable.Range(32, 95).ToArray()));
        var accepted = new List<OfficeImageExportResult>();
        var error = Assert.Throws<OfficeImageExportBatchLimitException>(() =>
            AccessReportWorkflow.ToImages(pages, accepted.Add, options));
        Assert.Equal(nameof(options.MaxTotalRasterPixels), error.LimitName);
        Assert.Equal("Page 1", Assert.Single(accepted).Name);
        accepted.Clear();
        using var cancellation = new CancellationTokenSource();
        Assert.ThrowsAny<OperationCanceledException>(() => AccessReportWorkflow.ToImages(pages, image => {
            accepted.Add(image);
            cancellation.Cancel();
        }, options, cancellation.Token));
        Assert.Single(accepted);
    }

    [Fact]
    public void PageLimitAndCancellationStopCompositionWithoutReturningAPartialDocument() {
        Assert.Throws<InvalidOperationException>(() => AccessReportWorkflow.ToFixedHtml(Pages(AccessFileFormat.Mdb), maxPages: 1));
        Assert.Throws<ArgumentException>(() => AccessReportWorkflow.ToFixedHtml(Array.Empty<AccessReportPage>()));
        Assert.Throws<OperationCanceledException>(() => AccessReportWorkflow.ToFixedHtml(Pages(AccessFileFormat.Mdb),
            cancellationToken: new CancellationToken(true)));
        var font = Font();
        Assert.Throws<InvalidOperationException>(() => AccessReportWorkflow.CreatePdf(Pages(AccessFileFormat.Mdb), font, maxPages: 1));
        Assert.Throws<ArgumentException>(() => AccessReportWorkflow.CreatePdf(Array.Empty<AccessReportPage>(), font));
        using var cancellation = new CancellationTokenSource();
        IEnumerable<AccessReportPage> CancelAfterFirst() {
            yield return Pages(AccessFileFormat.Accdb).First();
            cancellation.Cancel();
        }
        Assert.Throws<OperationCanceledException>(() => AccessReportWorkflow.CreatePdf(CancelAfterFirst(), font,
            cancellationToken: cancellation.Token));
    }
}
