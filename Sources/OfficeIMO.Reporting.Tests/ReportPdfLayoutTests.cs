using System.Globalization;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed class ReportPdfLayoutTests {
    [Theory]
    [InlineData("375.00", 63.3)]
    [InlineData("f1", 6.7)]
    [InlineData("OrderBook", 45, true)]
    public void RightAlignedReportTextKeepsItsInkInsideWithoutChangingTheLine(string text, double width, bool heading = false) {
        var amount = new ReportTextItem(new ReportRectangle(0, 0, width, 10.5), [new Literal(text)], heading ? 10 : 8,
            ReportTextAlignment.Right, isFieldHeading: heading, appearance: new ReportTextAppearance(Italic: !heading, TextRgb: 0,
                BackgroundRgb: null, Frame: false, Shadow: false));
        var section = new ReportSection(200, 80, 5, 5, 5, 5, 10.5, [amount], UseStandardFontMetrics: true);
        var report = new ReportDefinition("RightAlignedAmount", Array.Empty<ReportDataset>(), [section], CultureInfo.InvariantCulture);
        var result = report.Compile(ReportOutputs.Pdf).Prepare(new ReportRunOptions()).Run();
        using var output = new MemoryStream();

        result.SaveAsPdf(output);

        using var document = PdfDocument.Load(output.ToArray());
        Assert.Equal(text, document.ExtractText().Trim());
    }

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
