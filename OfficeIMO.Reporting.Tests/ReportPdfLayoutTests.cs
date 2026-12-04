using System.Globalization;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed class ReportPdfLayoutTests {
    [Theory]
    [InlineData("jewel green", 66)]
    [InlineData("deep burgundy", 66)]
    [InlineData("Copenhagen Sports and Cycle", 127.7)]
    public void SubstituteFontMetricsPreserveTheTextInAFixedBox(string expected, double width) {
        var text = new ReportTextItem(new ReportRectangle(0, 0, width, 11.05),
            new[] { new Literal(expected) }, 10, clipOverflow: true);
        var section = new ReportSection(200, 80, 5, 5, 5, 5, 11.05, new[] { text }, UseStandardFontMetrics: true);
        var report = new ReportDefinition("FixedFontSubstitution", Array.Empty<ReportDataset>(),
            new[] { section }, CultureInfo.InvariantCulture);

        var result = report.Compile(ReportOutputs.Pdf).Prepare(new ReportRunOptions()).Run();
        using var output = new MemoryStream();
        result.SaveAsPdf(output);
        output.Position = 0;
        using var document = PdfDocument.Load(output);

        Assert.Equal(expected, document.ExtractText().Trim());
    }

    private sealed class Literal(string value) : ReportExpression(value) {
        internal override object Evaluate(ReportScope scope, CancellationToken cancellationToken) => Source;
    }
}
