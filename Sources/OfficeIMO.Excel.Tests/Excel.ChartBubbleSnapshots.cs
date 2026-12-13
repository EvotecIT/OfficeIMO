using System.Globalization;
using DocumentFormat.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

public sealed partial class ExcelChartBubbleSnapshotTests {
    [Fact]
    public void BubbleSnapshot_ReopenedWorksheetRangesPreserveEachSeriesCoordinates() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Bubble data");
        sheet.SetValues(new[] {
            (2, 1, (object)2d), (2, 2, 11d), (2, 3, 4d),
            (3, 1, 8d), (3, 2, 17d), (3, 3, 16d),
            (2, 5, -3d), (2, 6, 23d), (2, 7, 9d)
        }, null);
        sheet.AddChart(OfficeChartType.Bubble, ExcelChartDataRange.From(new[] {
            new ExcelChartSeriesRange("First", "A2:A3", "B2:B3", "C2:C3"),
            new ExcelChartSeriesRange("Second", "E2:E2", "F2:F2", "G2:G2")
        }),
            new ExcelChartOptions { Row = 8, Column = 4, Title = "Bubble snapshot", Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320) });
        using var stream = new MemoryStream(document.ToBytes());
        using ExcelDocument reopened = ExcelDocument.Load(stream);
        ExcelChart chart = reopened.Sheets.Single().Charts.Single();

        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
        Assert.Equal(OfficeChartType.Bubble, snapshot.ChartType);
        Assert.Equal("Bubble snapshot", snapshot.Title);
        Assert.Equal(2, snapshot.Data.Series.Count);
        Assert.Equal(new[] { 2d, 8d }, snapshot.Data.Series[0].XValues);
        Assert.Equal(new[] { 11d, 17d }, snapshot.Data.Series[0].Values);
        Assert.Equal(new[] { 4d, 16d }, snapshot.Data.Series[0].BubbleSizes);
        Assert.Equal(new[] { -3d }, snapshot.Data.Series[1].XValues);
        Assert.Equal(new[] { 23d }, snapshot.Data.Series[1].Values);
        Assert.Equal(new[] { 9d }, snapshot.Data.Series[1].BubbleSizes);
        Assert.False(snapshot.Data.Series[0].ConnectLine);
        Assert.True(snapshot.Data.Series[0].ShowMarkers);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void BubbleSnapshot_LiteralAndCacheSourcesPreservePointIndices(bool cached) {
        using ExcelDocument document = CreateLiteralChart(cached);
        using var stream = new MemoryStream(document.ToBytes());
        using ExcelDocument reopened = ExcelDocument.Load(stream);
        ExcelChart chart = reopened.Sheets.Single().Charts.Single();
        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
        OfficeSeries series = Assert.Single(snapshot.Data.Series);
        Assert.Equal("Cached bubbles", series.Name);
        Assert.Equal(new[] { 2d, 8d }, series.XValues);
        Assert.Equal(new[] { 11d, 17d }, series.Values);
        Assert.Equal(new[] { 4d, 16d }, series.BubbleSizes);
        Assert.False(series.ConnectLine);
        Assert.True(series.ShowMarkers);

        OfficeImageExportResult image = chart.ToImage(new OfficeIMO.Drawing.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg });
        Assert.True(image.EncodedLength > 0);
        Assert.DoesNotContain(image.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartKindApproximated);
    }

    [Fact]
    public void BubbleData_KeepsTheSecondaryAxisOfTheSeries() {
        using ExcelDocument document = CreateLiteralChart(false, native => {
            uint[] ids = native.Elements<C.AxisId>().Select(axis => axis.Val!.Value).ToArray();
            foreach (C.ValueAxis axis in native.Parent!.Elements<C.ValueAxis>().Where(axis => ids.Contains(axis.AxisId!.Val!.Value)))
                axis.AxisPosition!.Val = axis.AxisPosition.Val! == C.AxisPositionValues.Left ? C.AxisPositionValues.Right : C.AxisPositionValues.Top;
        });
        ExcelChart chart = document.Sheets.Single().Charts.Single();

        Assert.True(chart.TryGetData(out OfficeChartData data));
        Assert.Equal(OfficeChartAxisGroup.Secondary, Assert.Single(data.Series).AxisGroup);
        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
        Assert.Equal(OfficeChartAxisGroup.Secondary, Assert.Single(snapshot.Data.Series).AxisGroup);
    }

    [Fact]
    public void BubbleSnapshot_SeriesOrderKeepsCoordinatesSizesAndStylesTogether() {
        using ExcelDocument document = CreateLiteralChart(false, native => {
            C.BubbleChartSeries first = native.Elements<C.BubbleChartSeries>().Single();
            first.GetFirstChild<C.Order>()!.Val = 1U;
            first.InsertAfter(new C.ChartShapeProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "FF0000" })),
                first.GetFirstChild<C.SeriesText>()!);
            var second = (C.BubbleChartSeries)first.CloneNode(true);
            second.GetFirstChild<C.Index>()!.Val = 1U;
            second.GetFirstChild<C.Order>()!.Val = 0U;
            second.GetFirstChild<C.SeriesText>()!.GetFirstChild<C.NumericValue>()!.Text = "Draw first";
            second.GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.SolidFill>()!.GetFirstChild<A.RgbColorModelHex>()!.Val = "0000FF";
            second.GetFirstChild<C.XValues>()!.Descendants<C.NumericPoint>().Single(p => p.Index!.Value == 0).NumericValue!.Text = "-7";
            second.GetFirstChild<C.BubbleSize>()!.Descendants<C.NumericPoint>().Single(p => p.Index!.Value == 0).NumericValue!.Text = "25";
            native.InsertBefore(second, first);
        });
        ExcelChart chart = LiteralChart(document);

        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
        Assert.Equal("Draw first", snapshot.Data.Series[0].Name);
        Assert.Equal(new[] { -7d, 8d }, snapshot.Data.Series[0].XValues);
        Assert.Equal(new[] { 25d, 16d }, snapshot.Data.Series[0].BubbleSizes);
        Assert.Equal("0000FF", snapshot.Data.Series[0].Color?.ToRgbHex());
        Assert.Equal("FF0000", snapshot.Data.Series[1].Color?.ToRgbHex());
    }

    [Theory]
    [InlineData("missing-size")]
    [InlineData("mismatched-size")]
    [InlineData("duplicate-index")]
    [InlineData("sparse-index")]
    [InlineData("nonfinite-x")]
    [InlineData("excessive-count")]
    [InlineData("mixed-chart")]
    public void BubbleSnapshot_InvalidTriplesFailWithoutPartialSnapshot(string defect) {
        using ExcelDocument document = CreateLiteralChart(false, native => {
            C.BubbleChartSeries series = native.Elements<C.BubbleChartSeries>().Single();
            C.NumberLiteral sizes = series.GetFirstChild<C.BubbleSize>()!.GetFirstChild<C.NumberLiteral>()!;
            switch (defect) {
                case "missing-size": series.RemoveAllChildren<C.BubbleSize>(); break;
                case "mismatched-size":
                    sizes.Elements<C.NumericPoint>().First().Remove();
                    sizes.GetFirstChild<C.PointCount>()!.Val = 1U;
                    sizes.Elements<C.NumericPoint>().Single().Index = 0U;
                    break;
                case "duplicate-index": sizes.Elements<C.NumericPoint>().First().Index = 0U; break;
                case "sparse-index": sizes.GetFirstChild<C.PointCount>()!.Val = 3U; break;
                case "nonfinite-x": series.GetFirstChild<C.XValues>()!.Descendants<C.NumericValue>().First().Text = "NaN"; break;
                case "excessive-count": sizes.GetFirstChild<C.PointCount>()!.Val = 1_000_001U; break;
                case "mixed-chart": native.Parent!.AppendChild(new C.LineChart()); break;
            }
        });
        ExcelChart chart = LiteralChart(document);
        Assert.False(chart.TryGetSnapshot(out _));
    }

    private static ExcelChart LiteralChart(ExcelDocument document) => document["Bubble data"].Charts.Single();

    private static ExcelDocument CreateLiteralChart(bool cached, Action<C.BubbleChart>? edit = null) {
        using ExcelDocument source = ExcelDocument.Create();
        source.AddSheet("Bubble data").AddChart(OfficeChartType.Bubble, ExcelChartDataRange.From(new[] {
            new ExcelChartSeriesRange("Unused", "A2:A3", "B2:B3", "C2:C3")
        }),
            new ExcelChartOptions { Row = 8, Column = 4, Title = "Bubble snapshot", Width = OfficeLength.Pixels(480), Height = OfficeLength.Pixels(320) });
        return SdkPackageSnapshot.EditAndLoad(source, package => {
            C.BubbleChart native = package.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.ChartParts.Single()
                .ChartSpace.Descendants<C.BubbleChart>().Single();
            SetLiteralSeries(native, cached);
            edit?.Invoke(native);
        });
    }

    private static void SetLiteralSeries(C.BubbleChart native, bool cached) {
        C.BubbleChartSeries series = native.Elements<C.BubbleChartSeries>().Single();
        series.RemoveAllChildren<C.SeriesText>();
        series.InsertAfter(cached
            ? new C.SeriesText(new C.StringReference(new C.Formula("'Missing sheet'!$A$1"),
                new C.StringCache(new C.PointCount { Val = 1U },
                    new C.StringPoint(new C.NumericValue("Cached bubbles")) { Index = 0U })))
            : new C.SeriesText(new C.NumericValue("Cached bubbles")), series.GetFirstChild<C.Order>()!);
        series.RemoveAllChildren<C.XValues>();
        series.RemoveAllChildren<C.YValues>();
        series.RemoveAllChildren<C.BubbleSize>();
        series.Append(new C.XValues(Numbers(cached, 2, 8)),
            new C.YValues(Numbers(cached, 11, 17)),
            new C.BubbleSize(Numbers(cached, 4, 16)));
    }

    private static OpenXmlCompositeElement Numbers(bool cached, params double[] values) {
        OpenXmlCompositeElement points = cached ? new C.NumberingCache() : new C.NumberLiteral();
        points.Append(new C.FormatCode("General"), new C.PointCount { Val = (uint)values.Length });
        for (int index = values.Length - 1; index >= 0; index--)
            points.Append(new C.NumericPoint(new C.NumericValue(values[index].ToString(CultureInfo.InvariantCulture))) { Index = (uint)index });
        return cached ? new C.NumberReference(new C.Formula("'Missing sheet'!$A$2:$A$3"), points) : points;
    }
}
