using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PowerPointChartCanvasTests {
    [Fact]
    public void PdfExportHonorsTheChartCanvasSetting() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        presentation.AddSlide().AddChart(OfficeChartType.Line,
            new OfficeChartData(new[] { "A", "B", "C" }, new[] { new OfficeSeries("Trend", new[] { 1d, 3d, 2d }) }),
            new OfficeChartOptions { Width = OfficeLength.Points(120), Height = OfficeLength.Points(80) });

        string expanded = ContentText(presentation.ToPdf(new PowerPointPdfExportOptions { ChartRendering = { ExpandToMinimumCanvas = true } }).ToBytes());
        string source = ContentText(presentation.ToPdf(new PowerPointPdfExportOptions { ChartRendering = { ExpandToMinimumCanvas = false } }).ToBytes());
        string standard = ContentText(presentation.ToPdf(new PowerPointPdfExportOptions()).ToBytes());

        Assert.NotEqual(expanded, source);
        Assert.Equal(source, standard);
    }

    // Page and form content only, so document IDs and timestamps do not decide the comparison.
    private static string ContentText(byte[] pdf) {
        var (objects, _) = PdfSyntax.ParseObjects(pdf);
        var text = new System.Text.StringBuilder();
        foreach (var entry in objects.OrderBy(entry => entry.Key)) {
            if (entry.Value.Value is not PdfStream stream ||
                stream.Dictionary.Items.ContainsKey("Type") || stream.Dictionary.Items.ContainsKey("Length1")) continue;
            text.Append(PdfOperatorSearchText.Decode(stream, objects));
        }
        return text.ToString();
    }
}
