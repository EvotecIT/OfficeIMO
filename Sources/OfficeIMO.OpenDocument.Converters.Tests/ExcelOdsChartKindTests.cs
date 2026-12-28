using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.OpenDocument;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class ExcelOdsChartKindTests {
    private static readonly XNamespace Chart = "urn:oasis:names:tc:opendocument:xmlns:chart:1.0";
    private static readonly XNamespace Table = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";

    [Theory]
    [InlineData(OfficeChartType.Line, OfficeChartBlankDisplay.Gap, null)]
    [InlineData(OfficeChartType.Line, OfficeChartBlankDisplay.Span, "ignore")]
    [InlineData(OfficeChartType.ColumnClustered, OfficeChartBlankDisplay.Zero, "use-zero")]
    [InlineData(OfficeChartType.Scatter, OfficeChartBlankDisplay.Gap, "leave-gap")]
    [InlineData(OfficeChartType.Scatter, OfficeChartBlankDisplay.Span, null)]
    public void EmptyValueCellsStayEmptyInBothDirections(OfficeChartType type, OfficeChartBlankDisplay display, string? token) {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        Fill(sheet, new object?[,] { { "Day", "Sales", "Cost" }, { 1d, 10d, 4d }, { 2d, null, 5d }, { 3d, 30d, null }, { null, null, null } });
        sheet.AddChart(type, "A1:C5").BlankDisplay = display;

        OdsDocument ods = ConvertToOds(source);
        Assert.Equal(token, (string?)Plot(ods).Style.Attribute(Chart + "treat-empty-cells"));
        using ExcelDocument back = ods.ToExcel();
        ExcelChart converted = Assert.Single(back["Data"].Charts);
        Assert.Equal(type, converted.ChartType);
        Assert.Equal(display, converted.BlankDisplay);
        Assert.True(converted.TryGetChartData(out OfficeChartData data));
        Assert.Equal(new[] { 10d, double.NaN, 30d, double.NaN }, data.Series[0].Values);
        Assert.Equal(new[] { 4d, 5d, double.NaN, double.NaN }, data.Series[1].Values);
    }

    [Theory]
    [InlineData(true, true)]
    [InlineData(true, false)]
    [InlineData(false, false)]
    public void StockChartsKeepTheMeaningOfTheirSeries(bool hasOpening, bool bars) {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        Fill(sheet, new object?[,] { { "Day", "Open", "High", "Low", "Close" }, { "Mon", 5d, 9d, 1d, 7d }, { "Tue", 7d, 8d, 3d, 4d } });
        if (!hasOpening) {
            Fill(sheet, new object?[,] { { "Day", "High", "Low", "Close" }, { "Mon", 9d, 1d, 7d }, { "Tue", 8d, 3d, 4d } });
            sheet.ClearRange("E1:E3", ExcelClearOptions.All);
        }
        sheet.AddChart(OfficeChartType.Stock, hasOpening ? "A1:E3" : "A1:D3");

        OdsDocument ods = ConvertToOds(source);
        (XElement plot, XElement style) = Plot(ods);
        // ODF orders the values opening, lowest, highest, closing.
        Assert.Equal(hasOpening ? new[] { "B1", "D1", "C1", "E1" } : new[] { "C1", "B1", "D1" }, plot.Elements(Chart + "series")
            .Select(item => ((string)item.Attribute(Chart + "label-cell-address")!).Split('.').Last().Replace("$", string.Empty)));
        Assert.Equal(hasOpening ? "true" : "false", (string?)style.Attribute(Chart + "japanese-candle-stick"));
        style.SetAttributeValue(Chart + "japanese-candle-stick", bars ? "true" : "false");
        ods.Package.MarkXmlDirty("Object 1/content.xml");

        OdfConversionResult<ExcelDocument> back = OdsDocument.Load(new MemoryStream(ods.ToBytes())).ConvertToExcelWithEvidence();
        using ExcelDocument target = back.Value;
        ExcelChart converted = Assert.Single(target["Data"].Charts);
        Assert.Equal(OfficeChartType.Stock, converted.ChartType);
        Assert.Equal(hasOpening, converted.HasUpDownBars);
        Assert.True(converted.TryGetChartData(out OfficeChartData data));
        Assert.Equal(hasOpening ? new[] { "Open", "High", "Low", "Close" } : new[] { "High", "Low", "Close" }, data.Series.Select(static item => item.Name));
        Assert.Equal(new[] { 9d, 8d }, data.Series[hasOpening ? 1 : 0].Values);
        Assert.Equal(hasOpening && !bars ? 1 : 0, back.Report.ForFeature("chart-stock-marks").Sum(static item => item.Count));
    }

    [Fact]
    public void BubbleChartsKeepPlacesSizesAndNamesInBothDirections() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        Fill(sheet, new object?[,] {
            { "Price", "Quality", "Share", "Rivals", "Weight" }, { 1d, 10d, 3d, 11d, 2d }, { 2d, 20d, 4d, 21d, 1d }, { 4d, null, 5d, 31d, null }
        });
        sheet.AddChart(OfficeChartType.Bubble, ExcelChartDataRange.From(new[] {
            new ExcelChartSeriesRange("Quality", "A2:A4", "B2:B4", "C2:C4") { NameCellA1 = "B1" },
            new ExcelChartSeriesRange("Rivals", "A2:A4", "D2:D4", "E2:E4") { NameCellA1 = "D1" }
        }));

        OdsDocument ods = ConvertToOds(source);
        XElement[] series = Plot(ods).Plot.Elements(Chart + "series").ToArray();
        // The bubbles have their sizes as values, then the Y and the X values.
        Assert.Equal(new[] { "Data.C2:Data.C4", "Data.B2:Data.B4", "Data.A2:Data.A4" },
            new[] { series[0].Attribute(Chart + "values-cell-range-address") }
                .Concat(series[0].Elements(Chart + "domain").Select(static item => item.Attribute(Table + "cell-range-address")))
                .Select(static item => ((string)item!).Replace("$", string.Empty).Replace("'", string.Empty)));
        // Later series may leave out what an earlier one already says.
        series[1].Elements(Chart + "domain").Last().Remove();
        ods.Package.MarkXmlDirty("Object 1/content.xml");

        using ExcelDocument back = OdsDocument.Load(new MemoryStream(ods.ToBytes())).ToExcel();
        ExcelChart converted = Assert.Single(back["Data"].Charts);
        Assert.Equal(OfficeChartType.Bubble, converted.ChartType);
        Assert.True(converted.TryGetSnapshot(out ExcelChartInfo snapshot));
        Assert.Equal(new[] { "Quality", "Rivals" }, snapshot.SourceData.Series.Select(static item => item.Name));
        Assert.Equal(new[] { 10d, 20d, double.NaN }, snapshot.SourceData.Series[0].Values);
        Assert.Equal(new[] { 1d, 2d, 4d }, snapshot.SourceData.Series[1].XValues!);
        Assert.Equal(new[] { 2d, 1d, 0d }, snapshot.SourceData.Series[1].BubbleSizes!);
        // The converted chart has everything that ODF needs, so it can go back again.
        Assert.Single(ConvertToOds(back).GetSheet("Data")!.Charts);
    }

    private static OdsDocument ConvertToOds(ExcelDocument source) {
        OdfConversionResult<OdsDocument> result = source.ConvertToOdsWithEvidence();
        Assert.Equal(new[] { OdfConversionMappingStatus.Approximated }, result.Report.ForFeature("charts").Select(static item => item.Status));
        return OdsDocument.Load(new MemoryStream(result.Value.ToBytes()));
    }

    private static (XElement Plot, XElement Style) Plot(OdsDocument document) {
        XDocument content = document.Package.GetXml("Object 1/content.xml");
        XElement plot = content.Descendants(Chart + "plot-area").Single();
        XNamespace style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
        return (plot, content.Descendants(style + "style").Single(item => (string?)item.Attribute(style + "name") == (string?)plot.Attribute(Chart + "style-name"))
            .Element(style + "chart-properties")!);
    }

    private static void Fill(ExcelSheet sheet, object?[,] cells) {
        for (int row = 0; row < cells.GetLength(0); row++)
            for (int column = 0; column < cells.GetLength(1); column++)
                if (cells[row, column] is object value) sheet.CellValue(row + 1, column + 1, value);
    }
}
