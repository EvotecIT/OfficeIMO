using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Reads the plot details of the charts described in the PROVENANCE.md files of Documents/Charts/PlotDetails and CategoryAxes.</summary>
public sealed class WordChartPlotDetailsTests {
    private static string FixtureFolder => Path.Combine(AppContext.BaseDirectory, "Documents", "Charts");

    [Theory]
    [InlineData(1)]
    [InlineData(9, "#FFC000")]
    [InlineData(16, "#4EA72E", "#E97132")]
    [InlineData(17, "#F9F9F9", "#3F3F3F")]
    [InlineData(18)]
    [InlineData(19)]
    [InlineData(20)]
    [InlineData(21)]
    [InlineData(22, "stroke=\"#E97132\"")]
    [InlineData(24, "<linearGradient")]
    [InlineData(27, "fill=\"#FFFFFF\" stroke=\"#000000\"")]
    [InlineData(28, "#C00000")]
    [InlineData(29)]
    [InlineData(30, "#898989")]
    public void StoredPlotDetailsAreDrawnInStrictMode(int number, params string[] expected) {
        string svg = Render(number, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        Assert.All(expected, text => Assert.Contains(text, svg, StringComparison.OrdinalIgnoreCase));
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation && !diagnostic.Message.Contains("stock"));
    }

    // Dates between two points, outer category names, table borders and the bar colours of a chart style only appear when they are drawn.
    [Theory]
    [InlineData(2, "3/13/2024")]
    [InlineData(18, ">2023<")]
    [InlineData(19, ">Asia<")]
    [InlineData(31, "#898989")]
    [InlineData(36, "3/13/2024", "#898989")]
    [InlineData(39, "#FAE6E2", "#7D3916")]
    public void CategoryAxesAndTablesAreDrawnInStrictMode(int number, params string[] expected) {
        string svg = Render(number, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics, "CategoryAxes", "category-axes");

        Assert.All(expected, text => Assert.Contains(text, svg, StringComparison.OrdinalIgnoreCase));
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
    }

    // Bars on both axes, and the unit in bold beside or below its axis, as in the Word export of these charts.
    [Theory]
    [InlineData(1, "Thousands", true)]
    [InlineData(6, "Hundreds", true)]
    [InlineData(14, "Thousands", false)]
    [InlineData(19, "Hundreds", false)]
    [InlineData(25, "Thousands", false)]
    public void UnitsOfValueAxesAreDrawnLikeInOffice(int number, string unit, bool turned) {
        string svg = Render(number, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics, "SecondaryAxes", "secondary-scales");

        string text = System.Text.RegularExpressions.Regex.Match(svg, "<text[^>]*>" + unit + "</text>").Value;
        Assert.Contains("font-weight=\"700\"", text);
        Assert.Equal(turned, text.Contains("rotate(-90"));
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
    }

    [Theory]
    [InlineData(17)] // logarithmic
    [InlineData(18)] // reversed
    [InlineData(23)] // the secondary axis is deleted
    public void BarsOnBothAxesAreDrawnInImagesAndPdf(int number) {
        string svg = Render(number, OfficeChartFidelity.Strict, out _, "SecondaryAxes", "secondary-scales");
        Assert.Contains("#156082", svg);
        Assert.Contains("#E97132", svg);

        using WordDocument document = WordDocument.Load(Path.Combine(FixtureFolder, "SecondaryAxes", "secondary-scales.docx"));
        Assert.True(WordPdfConverterExtensions.TryCreateNativeWordChartSnapshot(document.Charts[number - 1], out OfficeChartSnapshot? snapshot, out string? warning), warning);
        Assert.Equal(new[] { OfficeChartAxisGroup.Primary, OfficeChartAxisGroup.Secondary }, snapshot!.Data.Series.Select(series => series.AxisGroup));
    }

    [Theory]
    [InlineData(1, true, false)]
    [InlineData(16, false, true)]
    public void PdfReaderKeepsPlotDetails(int number, bool smooth, bool upDownBars) {
        using WordDocument document = WordDocument.Load(Path.Combine(FixtureFolder, "PlotDetails", "plot-details.docx"));

        Assert.True(WordPdfConverterExtensions.TryCreateNativeWordChartSnapshot(document.Charts[number - 1], out OfficeChartSnapshot? snapshot, out string? warning), warning);

        Assert.Equal(smooth, snapshot!.Data.Series[0].LineDetails?.Smooth == true);
        Assert.Equal(upDownBars, snapshot.Layout.PlotDetails?.UpDownBars != null);
    }

    private static string Render(int number, OfficeChartFidelity fidelity, out IReadOnlyList<OfficeDiagnostic> diagnostics,
        string folder = "PlotDetails", string file = "plot-details") {
        using WordDocument document = WordDocument.Load(Path.Combine(FixtureFolder, folder, file + ".docx"));
        WordChart chart = document.Charts[number - 1];
        OfficeImageExportResult image = chart.ToImage(new OfficeChartImageExportOptions {
            Format = OfficeImageExportFormat.Svg,
            ChartRendering = new OfficeChartRenderOptions { Fidelity = fidelity }
        });
        diagnostics = image.Diagnostics;
        return Encoding.UTF8.GetString(image.Bytes);
    }
}
