using System.Xml.Linq;
using OfficeIMO.Access;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;

namespace OfficeIMO.Workflows.Tests;

public sealed class AccessReportExportTests {
    [Fact]
    public void HtmlReportsCharactersItCannotWriteAndFailsByDefault() {
        var pages = Pages(AccessFileFormat.Accdb, "A\u0001B").ToArray();
        var error = Assert.Throws<OfficeConversionException>(() => pages.ToHtml());
        Assert.Equal("Page 1", Assert.Single(error.Report.Diagnostics).Location);
        pages.ToHtml(new AccessHtmlExportOptions { LossPolicy = OfficeLossPolicy.Report }, out var report);
        Assert.True(report.HasLoss);
    }

    [Fact]
    public void EveryFormatLimitsControlsAndTextAcrossPages() {
        var pdf = new AccessPdfExportOptions { Font = Font() };
        var images = new AccessImageExportOptions { FontFamily = "Report Test" };
        images.Fonts.Add("Report Test", Font().Regular);
        void Rejected(string limit, Func<IEnumerable<AccessReportPage>> pages) {
            Assert.Contains(limit, Assert.Throws<InvalidOperationException>(() => pages().ToPdf(pdf)).Message);
            Assert.Contains(limit, Assert.Throws<InvalidOperationException>(() => pages().ToHtml()).Message);
            Assert.Contains(limit, Assert.Throws<InvalidOperationException>(() => pages().ToImages(images)).Message);
        }

        var longText = Pages(AccessFileFormat.Accdb, new string('x', 4096)).First();
        Rejected("text characters", () => Enumerable.Repeat(longText, 4_000_000 / 4096 + 1));

        var dense = DensePage(400);
        Rejected("controls", () => Enumerable.Repeat(dense, 251));
        Assert.Single(new[] { dense }.ToImages(images));
    }

    private static AccessReportPage DensePage(int controls) {
        using var model = AccessDocument.Create();
        model.Tables.Add("Items").Columns.Add("Title", AccessDataType.ShortText, 32);
        var layout = new AccessDesign("Items", Pt(250), Pt(50));
        for (int i = 0; i < controls; i++) layout.Label("Label" + i, "x", At(i % 40 * 6, i / 40 * 4, 5, 3));
        return model.Reports.Add("Dense", layout).CreateUnboundReportPage(
            new AccessReportPageSettings(new OfficePageSize(Pt(300), Pt(90)), Pt(20)));
    }

    private static OfficeLength Pt(double value) => OfficeLength.Points(value);
    private static AccessBounds At(double left, double top, double width, double height) => AccessBounds.Points(left, top, width, height);

    private static PdfEmbeddedFontFamily Font() =>
        new("Report Test", ManagedTextShapingTestAssets.CreateFont(Enumerable.Range(32, 95).ToArray()));

    private static IEnumerable<AccessReportPage> Pages(AccessFileFormat format, string first = "First", bool numbered = false) {
        using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
        model.Tables.Add("Items").Columns.Add("Title", AccessDataType.ShortText, 32);
        var layout = new AccessDesign("Items", Pt(250), Pt(numbered ? 25 : 50))
            .TextBox("Item", model.Tables["Items"].Columns["Title"], At(0, 0, 225, 20));
        if (numbered)
            layout.PageSections(Pt(5), Pt(20)).CalculatedTextBox("Counter", AccessExpression.Parse("=\"Sheet\" & [Page] & \"/\" & [Pages]"),
                At(0, 0, 100, 20), AccessSection.PageFooter);
        var report = model.Reports.Add("Listing", layout);
        var rows = new[] { new AccessRowValues { ["Title"] = first }, new AccessRowValues { ["Title"] = "Second" } };
        var settings = new AccessReportPageSettings(new OfficePageSize(Pt(300), Pt(90)), Pt(20));
        foreach (var page in report.PrepareReport().Paginate(rows, settings)) yield return page;
    }

    [Theory]
    [InlineData(AccessFileFormat.Mdb)]
    [InlineData(AccessFileFormat.Accdb)]
    public void PdfStreamsEachPageOnce(AccessFileFormat format) {
        int passes = 0;
        IEnumerable<AccessReportPage> ReadOnce() {
            Assert.Equal(1, ++passes);
            foreach (var page in Pages(format, numbered: true)) yield return page;
        }
        using var buffer = new MemoryStream();
        var report = ReadOnce().SaveAsPdf(buffer, new AccessPdfExportOptions { Font = Font(), MaxPages = 2 });
        Assert.Equal(2, report.ItemsWritten);
        Assert.Equal(1, passes);
        using var saved = PdfDocument.Load(buffer.ToArray());
        var text = saved.Read().Text;
        Assert.Contains("Sheet1/2", text);
        Assert.Contains("Sheet2/2", text);
        Assert.Contains("Second", text);
    }

    [Theory]
    [InlineData(AccessFileFormat.Mdb)]
    [InlineData(AccessFileFormat.Accdb)]
    public void PdfPreservesAccessPaginationAndSearchableText(AccessFileFormat format) {
        using var document = Pages(format, numbered: true).ToPdf(new AccessPdfExportOptions { Font = Font() });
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
        var html = Pages(format, title, numbered: true).ToHtml(new AccessHtmlExportOptions { Title = "Q&A" });
        Assert.DoesNotContain("<script", html);
        Assert.Contains("<title>Q&amp;A</title>", html);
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
    public void ExportCountsRepeatedImagesAndStopsAtTheFirstOverBudgetPage() {
        using var model = AccessDocument.Create(new AccessCreateOptions { Format = AccessFileFormat.Accdb });
        model.Tables.Add("Items").Columns.Add("Title", AccessDataType.ShortText, 32);
        var image = new OfficeRasterImage(320, 320);
        var random = new Random(37);
        for (int y = 0; y < image.Height; y++)
            for (int x = 0; x < image.Width; x++)
                image.SetPixel(x, y, OfficeColor.FromRgb((byte)random.Next(256), (byte)random.Next(256), (byte)random.Next(256)));
        var report = model.Reports.Add("Listing", new AccessDesign("Items", Pt(250), Pt(270))
            .TextBox("Item", model.Tables["Items"].Columns["Title"], At(0, 0, 200, 20))
            .EmbeddedImage("Picture", image, Pt(0), Pt(25)));
        var page = report.PrepareReport().Paginate(new[] { new AccessRowValues { ["Title"] = "Example" } },
            new AccessReportPageSettings(new OfficePageSize(Pt(300), Pt(330)), Pt(20))).Single();
        var bytes = page.CreateDrawing().Images.Single().Bytes;
        int allowed = 64 * 1024 * 1024 / bytes.Length;
        Array.Clear(bytes, 0, bytes.Length);
        var next = page.CreateDrawing().Images.Single().Bytes;
        Assert.Equal(image.GetPixels(), OfficeRasterImageDecoder.Decode(next).GetPixels());
        var options = new AccessPdfExportOptions { Font = Font() };
        int requested = 0;
        IEnumerable<AccessReportPage> Overflow() {
            while (requested <= allowed) {
                requested++;
                yield return page;
            }
            throw new Exception("Read beyond the first oversized page.");
        }
        Assert.Throws<InvalidOperationException>(() => Overflow().ToPdf(options));
        Assert.Equal(allowed + 1, requested);
    }

    [Fact]
    public void FixedHtmlAllowsEmbeddedReportPixelsWithoutExternalImageSources() {
        using var model = AccessDocument.Create(new AccessCreateOptions { Format = AccessFileFormat.Accdb });
        model.Tables.Add("Items").Columns.Add("Title", AccessDataType.ShortText, 32);
        var logo = new OfficeRasterImage(16, 16);
        for (int y = 0; y < 16; y++)
            for (int x = 0; x < 16; x++) logo.SetPixel(x, y, OfficeColor.FromRgb(20, 70, 120));
        var report = model.Reports.Add("Listing", new AccessDesign("Items", Pt(250), Pt(50))
            .TextBox("Item", model.Tables["Items"].Columns["Title"], At(0, 0, 200, 20))
            .EmbeddedImage("Logo", logo, Pt(210), Pt(0), AccessSection.Detail));
        var rows = new[] { new AccessRowValues { ["Title"] = "Example" } };
        var pages = report.PrepareReport().Paginate(rows, new AccessReportPageSettings(new OfficePageSize(Pt(300), Pt(90)), Pt(20)));
        var html = Pages(AccessFileFormat.Mdb).Concat(pages).ToHtml();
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
        var options = new AccessImageExportOptions {
            FontFamily = "Test", Scale = scale, PageSelector = OfficePageSelector.Parse("2,1,2")
        };
        options.Fonts.Add("Test", ManagedTextShapingTestAssets.CreateFont(Enumerable.Range(32, 95).ToArray()));
        var images = pages.ToImages(options);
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
        var options = new AccessImageExportOptions {
            PageSelector = OfficePageSelector.Parse("2,1,2"), MaxDegreeOfParallelism = 2,
            Format = OfficeImageExportFormat.Svg, FontFamily = "Arial"
        };
        options.Fonts.Add("Arial", ManagedTextShapingTestAssets.CreateFont(Enumerable.Range(32, 95).ToArray()));
        var folder = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
        try {
            var report = await pages.SaveAsImagesAsync(folder, options);
            Assert.Equal(3, report.ItemsWritten);
            var contents = Directory.GetFiles(folder, "*.svg").Select(File.ReadAllText).ToArray();
            Assert.Equal(3, contents.Length);
            Assert.Equal(2, contents.Count(svg => svg.Contains("Second")));
            Assert.Single(contents, svg => svg.Contains("First"));
            var converted = await pages.ToImagesAsync(options);
            Assert.Equal(3, converted.Report.ItemsWritten);
            Assert.Equal(new[] { "Page 2", "Page 1", "Page 2" }, converted.Value.Select(image => image.Name));
        } finally {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public void ImageProgressTracksOnlyAcceptedPagesAndCanCancel() {
        var pages = Pages(AccessFileFormat.Mdb).ToArray();
        var options = new AccessImageExportOptions { MaxTotalRasterPixels = 400 * 120, FontFamily = "Report Face" };
        Assert.Throws<InvalidOperationException>(() => pages.ToImages(options));
        options.Fonts.Add("Report Face", ManagedTextShapingTestAssets.CreateFont(Enumerable.Range(32, 95).ToArray()));
        var accepted = new List<string?>();
        options.Progress = new ImageProgress(accepted.Add);
        var error = Assert.Throws<OfficeLimitExceededException>(() => pages.ToImages(options));
        Assert.Equal(nameof(options.MaxTotalRasterPixels), error.LimitName);
        Assert.Equal("Page 1", Assert.Single(accepted));
        accepted.Clear();
        using var cancellation = new CancellationTokenSource();
        options.Progress = new ImageProgress(name => {
            accepted.Add(name);
            cancellation.Cancel();
        });
        Assert.ThrowsAny<OperationCanceledException>(() => pages.ToImages(options, cancellation.Token));
        Assert.Single(accepted);
    }

    private sealed class ImageProgress(Action<string?> completed) : IProgress<OfficeProgress> {
        public void Report(OfficeProgress value) {
            if (value.Stage == OfficeProgressStage.Completed) completed(value.Name);
        }
    }

    [Fact]
    public void PageLimitAndCancellationStopCompositionWithoutReturningAPartialDocument() {
        var html = new AccessHtmlExportOptions { MaxPages = 1 };
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => Pages(AccessFileFormat.Mdb).ToHtml(html));
        Assert.Throws<ArgumentException>(() => Array.Empty<AccessReportPage>().ToHtml());
        Assert.Throws<OperationCanceledException>(() => Pages(AccessFileFormat.Mdb).ToHtml(cancellationToken: new CancellationToken(true)));
        var pdf = new AccessPdfExportOptions { Font = Font(), MaxPages = 1 };
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => Pages(AccessFileFormat.Mdb).ToPdf(pdf));
        pdf.MaxPages = null;
        Assert.Throws<ArgumentException>(() => Array.Empty<AccessReportPage>().ToPdf(pdf));
        using var cancellation = new CancellationTokenSource();
        IEnumerable<AccessReportPage> CancelAfterFirst() {
            yield return Pages(AccessFileFormat.Accdb).First();
            cancellation.Cancel();
        }
        Assert.Throws<OperationCanceledException>(() => CancelAfterFirst().ToPdf(pdf, cancellation.Token));
    }

    [Fact]
    public void FileExportsApplyTheSharedConflictPolicy() {
        var folder = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"))).FullName;
        try {
            string path = Path.Combine(folder, "items.html");
            File.WriteAllText(path, "existing");
            var pages = Pages(AccessFileFormat.Accdb).ToArray();
            var renamed = pages.SaveAsHtml(path, new AccessHtmlExportOptions { FileConflict = OfficeFileConflictPolicy.Rename });
            Assert.NotEqual(path, renamed.OutputPath);
            Assert.True(File.Exists(renamed.OutputPath));
            Assert.Equal("existing", File.ReadAllText(path));
            pages.SaveAsHtml(path);
            Assert.Contains("First", File.ReadAllText(path));
        } finally {
            Directory.Delete(folder, recursive: true);
        }
    }
}
