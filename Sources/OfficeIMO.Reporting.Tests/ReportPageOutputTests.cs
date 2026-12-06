using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed class ReportPageOutputTests {
    [Fact]
    public void OnePreparedRunWritesPdfAndFixedHtmlAndSeparatePngPages() {
        var first = new Literal("One < Two");
        var second = new Literal("Three & Four");
        var result = Prepare(ReportOutputs.Pdf | ReportOutputs.FixedHtml | ReportOutputs.Png,
            Section(120, 72, first, 24), Section(144, 96, second, 42));
        Assert.Equal(2, result.PageCount);

        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        pdf.Position = 0;
        using (var document = PdfDocument.Load(pdf)) {
            Assert.Equal(new[] { "One < Two", "Three & Four" },
                document.ExtractText().Split(new[] { '\r', '\n', '\f' }, StringSplitOptions.RemoveEmptyEntries));
        }

        using var html = new MemoryStream();
        result.SaveAsFixedHtml(html);
        Assert.True(html.CanWrite);
        string markup = Encoding.UTF8.GetString(html.ToArray());
        Assert.Contains("size:120pt 72pt", markup);
        Assert.Contains("size:144pt 96pt", markup);
        var pages = Regex.Matches(markup, "data:image/png;base64,([A-Za-z0-9+/=]+)").Cast<Match>()
            .Select(match => Convert.FromBase64String(match.Groups[1].Value)).ToArray();
        Assert.Collection(pages,
            page => AssertPageImage(page, 240, 144, 60, 96),
            page => AssertPageImage(page, 288, 192, 96, 60));

        var images = result.ToPagePngs(dpi: 72d);
        Assert.Collection(images,
            image => AssertPageImage(image.Bytes, 120, 72, 30, 48),
            image => AssertPageImage(image.Bytes, 144, 96, 48, 30));

        using var selected = new MemoryStream();
        result.SavePageAsPng(2, selected, dpi: 72d);
        Assert.True(selected.CanWrite);
        AssertPageImage(selected.ToArray(), 144, 96, 48, 30);
        Assert.Equal(1, first.Evaluations);
        Assert.Equal(1, second.Evaluations);
    }

    [Fact]
    public void ReplayedPageHeaderTooltipsCountTowardsTheReportWorkLimit() {
        const int expectedPages = 6;
        var control = PrepareWithHeaderToolTip(null);
        Assert.Equal(expectedPages, control.Run().PageCount);

        var repeat = PrepareWithHeaderToolTip(new string('t', 1_000));
        Assert.Equal("REPORT_WORK_LIMIT", Assert.Throws<ReportException>(() => repeat.Run()).Code);

        static PreparedReport PrepareWithHeaderToolTip(string? toolTip) {
            var header = new ReportTextItem(new ReportRectangle(0, 0, 90, 12), [new Literal("Header")], 9) { ToolTip = toolTip };
            var body = Enumerable.Range(0, expectedPages).Select(index => new ReportPositionedBandItem(
                new ReportRectangle(0, index * 30, 90, 30),
                [new ReportTextItem(new ReportRectangle(0, 0, 90, 12), [new Literal("Body")], 9)])).ToArray();
            var section = new ReportSection(120, 72, 6, 6, 6, 6, expectedPages * 30, body,
                new ReportPageBands([header], [header], []));
            return new ReportDefinition("PageOutputs", [], [section], CultureInfo.InvariantCulture)
                .Compile(ReportOutputs.FixedHtml).Prepare(new ReportRunOptions { MaxWork = 3_500 });
        }
    }

    [Fact]
    public void FailureOnTheSecondPagePreservesTheExistingHtml() {
        ReportSection first = Section(120, 72, new Literal("Existing report"), 24);
        var second = new ReportSection(120, 72, 6, 6, 6, 6, 1, new[] {
            new ReportTextItem(new ReportRectangle(0, 0, 90, 1), new[] { new Literal("No room") }, 10)
        });
        var result = Prepare(ReportOutputs.FixedHtml, first, second);
        string directory = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string path = Path.Combine(directory, "report.html");
            Prepare(ReportOutputs.FixedHtml, first).SaveAsFixedHtml(path);
            byte[] existing = File.ReadAllBytes(path);
            var failure = Assert.Throws<ReportException>(() => result.SaveAsFixedHtml(path));
            Assert.Equal("REPORT_PDF_LAYOUT", failure.Code);
            Assert.Equal(existing, File.ReadAllBytes(path));
            Assert.Equal(path, Assert.Single(Directory.GetFiles(directory)));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    private static ReportResult Prepare(ReportOutputs outputs, params ReportSection[] sections) =>
        new ReportDefinition("PageOutputs", Array.Empty<ReportDataset>(), sections, CultureInfo.InvariantCulture)
            .Compile(outputs).Prepare(new ReportRunOptions()).Run();

    private static ReportSection Section(double width, double height, Literal value, double ruleTop) =>
        new(width, height, 6, 6, 6, 6, 60, new[] {
            new ReportPositionedBandItem(new ReportRectangle(0, 0, width - 12, 60), new ReportItem[] {
                new ReportTextItem(new ReportRectangle(0, 0, 90, 16), new[] { value }, 10),
                new ReportHorizontalRule(new ReportRectangle(10, ruleTop, 60, 0), 2)
            })
        });

    private static void AssertPageImage(byte[] bytes, int width, int height, int ruleRow, int whiteRow) {
        Assert.True(OfficeRasterImageDecoder.TryDecode(bytes, out var raster));
        Assert.NotNull(raster);
        Assert.Equal(width, raster.Width);
        Assert.Equal(height, raster.Height);
        Assert.InRange((int)raster.GetPixel(width / 3, ruleRow).R, 0, 32);
        Assert.Equal(255, raster.GetPixel(width / 3, whiteRow).R);
    }

    private sealed class Literal(string value) : ReportExpression(value) {
        internal int Evaluations { get; private set; }

        internal override object Evaluate(ReportScope scope, CancellationToken cancellationToken) {
            Evaluations++;
            return Source;
        }
    }
}
