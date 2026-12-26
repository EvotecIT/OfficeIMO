using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Reads the plot details of the charts described in Documents/Charts/PlotDetails/PROVENANCE.md.</summary>
public sealed class WordChartPlotDetailsTests {
    private static string FixtureFolder => Path.Combine(AppContext.BaseDirectory, "Documents", "Charts", "PlotDetails");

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
    public void StoredPlotDetailsAreDrawnInStrictMode(int number, params string[] expected) {
        string svg = Render(number, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        Assert.All(expected, text => Assert.Contains(text, svg, StringComparison.OrdinalIgnoreCase));
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation && !diagnostic.Message.Contains("stock"));
    }

    [Fact]
    public void LeftOutDataTableIsReported() {
        Render(30, OfficeChartFidelity.BestEffort, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        Assert.Single(diagnostics, diagnostic => diagnostic.Message.Contains("data table"));
    }

    [Theory]
    [InlineData(1, true, false)]
    [InlineData(16, false, true)]
    public void PdfReaderKeepsPlotDetails(int number, bool smooth, bool upDownBars) {
        using WordDocument document = WordDocument.Load(Path.Combine(FixtureFolder, "plot-details.docx"));

        Assert.True(WordPdfConverterExtensions.TryCreateNativeWordChartSnapshot(document.Charts[number - 1], out OfficeChartSnapshot? snapshot, out string? warning), warning);

        Assert.Equal(smooth, snapshot!.Data.Series[0].LineDetails?.Smooth == true);
        Assert.Equal(upDownBars, snapshot.Layout.PlotDetails?.UpDownBars != null);
    }

    private static string Render(int number, OfficeChartFidelity fidelity, out IReadOnlyList<OfficeDiagnostic> diagnostics) {
        using WordDocument document = WordDocument.Load(Path.Combine(FixtureFolder, "plot-details.docx"));
        WordChart chart = document.Charts[number - 1];
        OfficeImageExportResult image = chart.ToImage(new OfficeChartImageExportOptions {
            Format = OfficeImageExportFormat.Svg,
            ChartRendering = new OfficeChartRenderOptions { Fidelity = fidelity }
        });
        diagnostics = image.Diagnostics;
        return Encoding.UTF8.GetString(image.Bytes);
    }
}
