using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingPublicContractSnapshotTests {
    [Fact]
    public void ImageExportResultSnapshotsCallerOwnedBuffersAndDiagnostics() {
        byte[] source = OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.CornflowerBlue));
        var diagnostics = new List<OfficeDiagnostic> {
            new("Sample", OfficeDiagnosticSeverity.Warning, "Sample diagnostic")
        };
        var result = new OfficeImageExportResult(
            OfficeImageExportFormat.Png,
            width: 1,
            height: 1,
            bytes: source,
            diagnostics: diagnostics);

        byte[] expected = (byte[])source.Clone();
        source[0] = 9;
        diagnostics.Clear();
        byte[] returned = result.Bytes;
        returned[1] = 9;

        Assert.Equal(expected, result.Bytes);
        Assert.Single(result.Diagnostics);
        Assert.Equal("image/png", result.ContentType);
        Assert.Equal(".png", result.FileExtension);
    }

    [Fact]
    public void ChartLayoutCopiesLabelSelections() {
        int[] seriesIndexes = { 1 };
        int[] pointIndexes = { 2 };
        var pointsBySeries = new Dictionary<int, IReadOnlyCollection<int>> {
            [1] = pointIndexes
        };
        var layout = new OfficeChartLayout() {
            DataLabelSeriesIndexes = seriesIndexes,
            DataLabelPointIndexes = pointsBySeries
        };

        seriesIndexes[0] = 9;
        pointIndexes[0] = 9;
        pointsBySeries.Clear();

        Assert.Equal(new[] { 1 }, layout.DataLabelSeriesIndexes);
        Assert.Equal(new[] { 2 }, layout.DataLabelPointIndexes![1]);
    }

    [Fact]
    public void ChartStyleShowsBorderByDefault() {
        Assert.True(OfficeChartStyle.Default.ShowBorder);
        Assert.False(new OfficeChartStyle() { ShowBorder = false }.ShowBorder);
    }

    [Fact]
    public void ChartStylePaletteCopyPreservesOtherAppearanceAndDoesNotMutateSource() {
        var original = new OfficeChartStyle() { FontFamily = "Arial", ShowBorder = false };
        var colors = new[] { OfficeColor.Red, OfficeColor.Blue };
        OfficeChartStyle copy = original with { SeriesPalette = colors };
        colors[0] = OfficeColor.Black;
        Assert.Equal(OfficeColor.Red, copy.SeriesPalette[0]);
        Assert.Equal(OfficeChartStyle.Default.SeriesPalette, original.SeriesPalette);
        Assert.Equal("Arial", copy.FontFamily);
        Assert.False(copy.ShowBorder);
    }


}
