using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

public sealed class ExcelChartPointStylesTests {
    [Fact]
    public void MarkerOwnedPointHatchRemainsExportable() {
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Line", new[] { 1d, 2d })
        });
        using ExcelDocument created = ExcelDocument.Create();
        created.AddSheet("Markers").AddChart(OfficeChartType.Line, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4 });
        using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package => {
            ChartPart part = Assert.Single(package.WorkbookPart!.WorksheetParts.Single(candidate => candidate.DrawingsPart != null).DrawingsPart!.ChartParts);
            C.LineChartSeries nativeSeries = Assert.Single(part.ChartSpace!.Descendants<C.LineChartSeries>());
            nativeSeries.InsertBefore(new C.DataPoint(new C.Index { Val = 0U },
                new C.Marker(new C.ChartShapeProperties())), nativeSeries.GetFirstChild<C.CategoryAxisData>());
        });
        ExcelSheet sheet = document.Sheets.Single(candidate => candidate.Name == "Markers");
        ExcelChart chart = Assert.Single(sheet.Charts);
        var hatch = new OfficeChartPointStyle(OfficeColor.White,
            hatch: OfficeChartHatchPattern.Cross, hatchColor: OfficeColor.Parse("#7300A3"));
        chart.SetDataPointStyle(0, 0, hatch);

        ChartPart savedPart = Assert.Single(sheet.SdkWorksheetPart().DrawingsPart!.ChartParts);
        C.LineChartSeries savedSeries = Assert.Single(savedPart.ChartSpace!.Descendants<C.LineChartSeries>());
        Assert.NotNull(Assert.Single(savedSeries.Elements<C.DataPoint>())
            .GetFirstChild<C.Marker>()!.ChartShapeProperties!.GetFirstChild<A.PatternFill>());
        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
        Assert.Equal(hatch.Hatch, snapshot.Data.Series[0].PointStyles![0]!.Hatch);
        Assert.Contains("#7300A3", System.Text.Encoding.UTF8.GetString(
            chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes), System.StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void SharedComboPointStylesFollowNativeChartIndexesAcrossLayers() {
        var data = new OfficeChartData(new[] { "Q1", "Q2" }, new[] {
            new OfficeSeries("Columns A", new[] { 12D, 18D }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.ColumnClustered
            },
            new OfficeSeries("Trend", new[] { 14D, 20D }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                PointStyles = new OfficeChartPointStyle?[] {
                    new(fillColor: OfficeColor.Parse("#AABBCC")), null
                }
            },
            new OfficeSeries("Columns B", new[] { 10D, 16D }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.ColumnClustered
            }
        });
        using ExcelDocument document = ExcelDocument.Create();
        document.AddSheet("Shared").AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4 });

        using SpreadsheetDocument package = SpreadsheetDocument.Open(new MemoryStream(document.ToBytes()), false);
        ChartPart part = Assert.Single(package.WorkbookPart!.WorksheetParts
            .SelectMany(sheet => sheet.DrawingsPart?.ChartParts ?? Enumerable.Empty<ChartPart>()));
        C.LineChartSeries line = Assert.Single(part.ChartSpace!.Descendants<C.LineChartSeries>());
        Assert.Equal(1U, line.Index!.Val!.Value);
        A.RgbColorModelHex color = Assert.Single(line.Elements<C.DataPoint>())
            .GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.SolidFill>()!
            .GetFirstChild<A.RgbColorModelHex>()!;
        Assert.Equal("AABBCC", color.Val!.Value);
        C.BarChartSeries[] columns = part.ChartSpace.Descendants<C.BarChartSeries>().ToArray();
        Assert.Equal(2, columns.Length);
        Assert.Empty(columns[1].Elements<C.DataPoint>());
    }

    [Theory]
    [InlineData(OfficeChartType.Pie)]
    [InlineData(OfficeChartType.Doughnut)]
    [InlineData(OfficeChartType.ColumnClustered)]
    public void PointStyles_PreserveNativeStylesAndRenderHatchesAfterReopen(OfficeChartType kind) {
        var hatch = new OfficeChartPointStyle(OfficeColor.White, hatch: OfficeChartHatchPattern.WideForwardDiagonal,
            hatchColor: OfficeColor.Parse("#7300A3"), outlineColor: OfficeColor.Black, outlineWidth: global::OfficeIMO.OfficeLength.Pixels(8D / 3D));
        var series = new OfficeSeries("Status", new[] { 3d, 2d, 1d }) {
            PointStyles = new OfficeChartPointStyle?[] { new(showOutline: true, outlineWidth: global::OfficeIMO.OfficeLength.Emus(12701)), new(noFill: true, outlineColor: OfficeColor.Black), hatch }
        };
        using ExcelDocument authored = ExcelDocument.Create();
        authored.AddSheet("Results").AddChart(kind, new OfficeChartData(new[] { "Pass", "Unknown", "Fail" }, new[] { series }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        using var bytes = new MemoryStream(authored.ToBytes());
        using ExcelDocument reopened = ExcelDocument.Load(bytes);
        Assert.Empty(reopened.ValidateDocument());
        ExcelChart chart = Assert.Single(reopened.Sheets.Single(sheet => sheet.Name == "Results").Charts);
        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
        Assert.True(snapshot.Data.Series[0].PointStyles![0]!.ShowOutline);
        Assert.True(snapshot.Data.Series[0].PointStyles![1]!.NoFill);
        Assert.Equal(hatch.Hatch, snapshot.Data.Series[0].PointStyles![2]!.Hatch);
        Assert.Equal(12701L, snapshot.Data.Series[0].PointStyles![0]!.OutlineWidth!.Value.ToEmus());
        Assert.Equal(25400L, snapshot.Data.Series[0].PointStyles![2]!.OutlineWidth!.Value.ToEmus());
        ChartPart savedPart = Assert.Single(reopened.Sheets.Single(sheet => sheet.Name == "Results")
            .SdkWorksheetPart().DrawingsPart!.ChartParts);
        C.DataPoint savedPoint = savedPart.ChartSpace!.Descendants<C.DataPoint>()
            .Single(point => point.Index?.Val?.Value == 0U);
        Assert.Equal(12701, savedPoint.ChartShapeProperties!.GetFirstChild<A.Outline>()!.Width!.Value);

        string svg = System.Text.Encoding.UTF8.GetString(chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
        Assert.Contains("#7300A3", svg, System.StringComparison.OrdinalIgnoreCase);
        Assert.Contains("clipPath", svg, System.StringComparison.Ordinal);
        byte[] pdf = reopened.ToPdf(new ExcelPdfExportOptions { IncludeSheetHeadings = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        var pages = OfficeIMO.Pdf.PdfDocument.Load(new System.IO.MemoryStream(pdf)).Render.Pages(options:
            new OfficeIMO.Pdf.PdfImageExportOptions { Scale = 72 / 96D, MaxOutputs = 8 });
        int pixels = 0;
        foreach (var page in pages) {
            Assert.True(OfficePngReader.TryDecode(page.Bytes!, out OfficeRasterImage? raster));
            for (int y = 0; y < raster!.Height; y++)
                for (int x = 0; x < raster.Width; x++)
                    if (IsPurpleStroke(raster.GetPixel(x, y))) pixels++;
        }
        Assert.True(pixels > 25, "Expected hatch strokes in the workbook PDF; actual pixels " + pixels);
        chart.SetDataPointStyle(0, 0, null).SetDataPointStyle(0, 1, null).SetDataPointStyle(0, 2, null);
        Assert.True(chart.TryGetSnapshot(out snapshot));
        Assert.Null(snapshot.Data.Series[0].PointStyles);
    }

    [Fact]
    public void PointStylesAndLegacyPointColorsShareOneNativeRecordPerPoint() {
        var series = new OfficeSeries("Status", new[] { 1d, 2d, 3d, 4d }) {
            PointColors = new OfficeColor?[] { OfficeColor.Parse("#AA2200"),
                    OfficeColor.Parse("#22AA00"), null, null },
            PointStyles = new OfficeChartPointStyle?[] {
                null, new(noFill: true, outlineColor: OfficeColor.Black), null,
                new(fillColor: OfficeColor.Parse("#2244AA"))
            }
        };
        using ExcelDocument document = ExcelDocument.Create();
        document.AddSheet("Results").AddChart(OfficeChartType.Pie, new OfficeChartData(new[] { "A", "B", "C", "D" }, new[] { series }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        Assert.Empty(document.ValidateDocument());

        using var package = SpreadsheetDocument.Open(new MemoryStream(document.ToBytes()), false);
        ChartPart chart = Assert.Single(package.WorkbookPart!.WorksheetParts
            .SelectMany(sheet => sheet.DrawingsPart?.ChartParts ?? Enumerable.Empty<ChartPart>()));
        C.DataPoint[] points = chart.ChartSpace!.Descendants<C.DataPoint>().ToArray();
        Assert.Equal(new uint[] { 0, 1, 3 }, points.Select(point => point.Index!.Val!.Value));
        Assert.NotNull(points[0].GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.SolidFill>());
        Assert.NotNull(points[1].GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.NoFill>());
        Assert.NotNull(points[2].GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.SolidFill>());
    }
    // Thin hatch strokes blend with their background during antialiasing.
    private static bool IsPurpleStroke(OfficeColor pixel) =>
        pixel.R < 200 && pixel.G < 150 && pixel.B > pixel.G + 40 && pixel.R > pixel.G + 20;
}
