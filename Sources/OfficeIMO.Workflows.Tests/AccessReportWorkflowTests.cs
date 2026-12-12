using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Access;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;

namespace OfficeIMO.Workflows.Tests;

public sealed class AccessReportWorkflowTests {
    private static PdfEmbeddedFontFamily Font() =>
        new("Report Test", ManagedTextShapingTestAssets.CreateFont(Enumerable.Range(32, 95).ToArray()));

    private static IEnumerable<AccessReportPage> Pages(AccessFileFormat format, string first = "First") {
        using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
        model.Tables.Add("Items").Columns.Add("Title", AccessDataType.ShortText, 32);
        using var database = model.BuildApplication();
        var report = database.Reports.Add("Listing", new AccessDesign("Items", 5000, 1000)
            .TextBox("Item", database.Tables["Items"].Columns["Title"], 0, 0, 4500, 400));
        var rows = new[] { new AccessRowValues { ["Title"] = first }, new AccessRowValues { ["Title"] = "Second" } };
        var settings = new AccessReportPageSettings(6000, 1800, 400, 400, 400, 400);
        foreach (var page in report.PrepareReport().Paginate("Items", rows, CultureInfo.InvariantCulture,
            new DateTime(2026, 1, 1), settings)) yield return page;
    }

    [Theory]
    [InlineData(AccessFileFormat.Mdb)]
    [InlineData(AccessFileFormat.Accdb)]
    public void PdfPreservesAccessPaginationAndSearchableText(AccessFileFormat format) {
        using var document = AccessReportWorkflow.CreatePdf(Pages(format), Font(), maxPages: 2);
        using var saved = PdfDocument.Load(document.ToBytes());
        Assert.Equal(2, saved.Inspect().PageCount);
        var text = saved.Read().Text;
        Assert.Contains("First", text);
        Assert.Contains("Second", text);
        Assert.True(text.IndexOf("First", StringComparison.Ordinal) < text.IndexOf("Second", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(AccessFileFormat.Mdb)]
    [InlineData(AccessFileFormat.Accdb)]
    public void FixedHtmlKeepsEachPagesTextAndClipsLocal(AccessFileFormat format) {
        const string title = "A&B</text><script>1</script>";
        var html = AccessReportWorkflow.ToFixedHtml(Pages(format, title), maxPages: 2);
        Assert.DoesNotContain("<script", html);
        var body = XElement.Parse(html.Substring(html.IndexOf("<body>", StringComparison.Ordinal))
            .Replace("</html>", ""));
        var sections = body.Elements("section").ToArray();
        Assert.Equal(new[] { title, "Second" }, sections.Select(section => section.Value));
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
