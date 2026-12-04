using System.Globalization;
using System.Text.RegularExpressions;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed class PageTotalTests {
    [Fact]
    public void FixedFootersUseTheFinalCountAcrossSections() {
        var firstSection = CreateSection("First section", "Continued first section");
        var secondSection = CreateSection("Second section");
        var report = new ReportDefinition("FixedFooter", Array.Empty<ReportDataset>(),
            new[] { firstSection, secondSection }, CultureInfo.InvariantCulture);

        var result = report.Compile(ReportOutputs.Pdf).Prepare(new ReportRunOptions()).Run();
        using var output = new MemoryStream();
        result.SaveAsPdf(output);
        output.Position = 0;
        using var document = PdfDocument.Load(output);

        Assert.Equal(3, result.PageCount);
        Assert.Equal("First section Page 1 of 3 Continued first section Page 2 of 3 Second section Page 3 of 3",
            Regex.Replace(document.ExtractText(), @"\s+", " ").Trim());
    }

    private static ReportSection CreateSection(params string[] labels) {
        var bands = labels.Select((label, index) => CreateBand(new Literal(label), 48, index * 48d)).ToArray();
        var footer = CreateBand(new PageTotal(), 16, 0);
        var pagination = new ReportPageBands(Array.Empty<ReportItem>(), Array.Empty<ReportItem>(), new[] { footer },
            FooterRequiresPageCount: true);
        return new ReportSection(200, 80, 5, 5, 5, 5, 48 * labels.Length, bands, pagination);
    }

    private static ReportPositionedBandItem CreateBand(ReportExpression expression, double height, double top) {
        var text = new ReportTextItem(new ReportRectangle(0, 0, 160, 12), new[] { expression }, 10);
        return new ReportPositionedBandItem(new ReportRectangle(0, top, 160, height), new[] { text });
    }

    private sealed class Literal(string value) : ReportExpression(value) {
        internal override object Evaluate(ReportScope scope, CancellationToken cancellationToken) => Source;
    }

    private sealed class PageTotal() : ReportExpression("Page N of M") {
        internal override object Evaluate(ReportScope scope, CancellationToken cancellationToken) =>
            $"Page {scope.PageNumber} of {scope.PageCount}";
    }
}
