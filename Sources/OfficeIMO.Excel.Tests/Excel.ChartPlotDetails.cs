using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.TestSupport;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Reads the plot details of the charts described in the PROVENANCE.md files of Documents/Charts/PlotDetails and CategoryAxes.</summary>
public sealed class ExcelChartPlotDetailsTests {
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

    [Fact]
    public void NestedCategoriesWithHiddenCellsAreRefused() {
        using ExcelDocument document = ExcelDocument.Load(Path.Combine(FixtureFolder, "CategoryAxes", "category-axes.xlsx"));
        ExcelSheet sheet = document.Sheets[17];
        ExcelChart chart = sheet.Charts.Single();
        Assert.True(chart.TryGetSnapshot(out _));

        // The names of the outer level are hidden, while all values stay visible.
        sheet.ColumnHidden(1, true);

        Assert.False(chart.TryGetSnapshot(out _));
    }

    // The same chart as 3-D bars keeps both levels of its names.
    [Fact]
    public void NestedCategoriesOfA3DChartAreRead() {
        byte[] bytes = PackageEntries.RewriteXml(File.ReadAllBytes(Path.Combine(FixtureFolder, "CategoryAxes", "category-axes.xlsx")), "xl/charts/chart18.xml",
            root => {
                var bars = root.Descendants().Single(element => element.Name.LocalName == "barChart");
                bars.Name = bars.Name.Namespace + "bar3DChart";
            });
        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(bytes));

        Assert.True(document.Sheets[17].Charts.Single().TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        string[] texts = OfficeChartDrawingRenderer.Render(snapshot).Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToArray();
        Assert.Contains("2023", texts);
    }

    private static string Render(int number, OfficeChartFidelity fidelity, out IReadOnlyList<OfficeDiagnostic> diagnostics,
        string folder = "PlotDetails", string file = "plot-details") {
        using ExcelDocument document = ExcelDocument.Load(Path.Combine(FixtureFolder, folder, file + ".xlsx"));
        ExcelChart chart = document.Sheets[number - 1].Charts.Single();
        OfficeImageExportResult image = chart.ToImage(new OfficeChartImageExportOptions {
            Format = OfficeImageExportFormat.Svg,
            ChartRendering = new OfficeChartRenderOptions { Fidelity = fidelity }
        });
        diagnostics = image.Diagnostics;
        return Encoding.UTF8.GetString(image.Bytes);
    }
}
