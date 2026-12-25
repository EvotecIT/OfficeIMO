using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelLegacyXlsNativeWriteChartTests {
    private static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.ColumnStacked)]
    [InlineData(OfficeChartType.ColumnStacked100)]
    [InlineData(OfficeChartType.BarClustered)]
    [InlineData(OfficeChartType.BarStacked)]
    [InlineData(OfficeChartType.BarStacked100)]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.LineStacked)]
    [InlineData(OfficeChartType.LineStacked100)]
    [InlineData(OfficeChartType.Area)]
    [InlineData(OfficeChartType.AreaStacked)]
    [InlineData(OfficeChartType.AreaStacked100)]
    [InlineData(OfficeChartType.Pie)]
    [InlineData(OfficeChartType.Scatter)]
    public void ChartKeepsItsTypeSeriesTitlesAndScale(OfficeChartType type) {
        using ExcelDocument document = CreateWorkbook(type, out ExcelChart chart);
        if (type != OfficeChartType.Pie) {
            chart.SetCategoryAxisTitle("Quarter", OfficeChartAxisGroup.Primary);
            chart.SetValueAxisTitle("Revenue", OfficeChartAxisGroup.Primary);
            if (type == OfficeChartType.Scatter) chart.SetScatterYAxisScale(0, 40, 10);
            else chart.SetValueAxisScale(0, 40, 10);
        }

        XElement expected = Assert.Single(ReadCharts(document));
        XElement actual = Assert.Single(ReadCharts(document, strict: true, out _));

        Assert.Equal(Describe(expected), Describe(actual));
        Assert.Equal(Titles(expected), Titles(actual));
        foreach (string name in new[] { "min", "max", "majorUnit", "gapWidth", "overlap" }) Assert.Equal(Values(expected, name), Values(actual, name));
    }

    [Fact]
    public void WorkbookMadeByExcelKeepsItsCharts() {
        string source = Path.Combine(AppContext.BaseDirectory, "Documents", "DesktopEmbeddedCharts", "WorkshopCharts.xlsx");
        using ExcelDocument document = ExcelDocument.Load(source);

        IReadOnlyList<XElement> expected = ReadCharts(document), actual = ReadCharts(document, strict: true, out _);

        Assert.Equal(7, expected.Count);
        Assert.Equal(expected.Select(Describe), actual.Select(Describe));
        Assert.Equal(expected.Select(Titles), actual.Select(Titles));
        foreach (string name in new[] { "min", "max", "majorUnit", "gapWidth", "legendPos", "dispBlanksAs" }) {
            Assert.Equal(expected.Select(chart => Values(chart, name)), actual.Select(chart => Values(chart, name)));
        }
    }

    [Fact]
    public void SeriesSliceAndLineFormattingIsKept() {
        using ExcelDocument pies = CreateWorkbook(OfficeChartType.Pie, out ExcelChart pie);
        pie.SetDataPointStyle(0, 1, new OfficeChartPointStyle(fillColor: OfficeColor.FromRgb(0x12, 0x34, 0x56)));
        XElement slices = Assert.Single(ReadCharts(pies, strict: true, out _));
        string?[] colors = slices.Descendants(C + "dPt").Select(Color).ToArray();
        Assert.Equal(4, colors.Distinct().Count());
        Assert.Equal("123456", colors[1]);

        using ExcelDocument lines = CreateWorkbook(OfficeChartType.Line, out ExcelChart line);
        line.SetSeriesLineColor(0, OfficeColor.FromRgb(0xAB, 0xCD, 0x12));
        line.SetSeriesMarker(0, OfficeChartMarkerShape.Triangle);
        line.SetSeriesSmooth(1);
        XElement[] series = Assert.Single(ReadCharts(lines, strict: true, out _)).Descendants(C + "ser").ToArray();
        Assert.Equal("ABCD12", Color(series[0]));
        Assert.Equal("triangle", Values(series[0], "symbol").First());
        Assert.Equal(new[] { "0", "1" }, series.Select(item => Values(item, "smooth").Single()));
    }

    [Fact]
    public void BarsThatOverlapAreStoredAsNegativeSpace() {
        using ExcelDocument document = CreateWorkbook(OfficeChartType.ColumnStacked, out _);
        using var import = ExcelDocument.LoadLegacyXlsWithReport(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));

        Assert.Equal(-100, Assert.Single(import.Workbook.ChartRecords.Where(record => record.BarOptions != null)).BarOptions!.OverlapPercentage);
    }

    [Fact]
    public void ChartTypeWithoutSupportIsRefusedOrLeftOutWhileOthersAreKept() {
        using ExcelDocument document = CreateWorkbook(OfficeChartType.Doughnut, out _);
        document.Sheets[0].AddChart(OfficeChartType.ColumnClustered, Ranges(2), new ExcelChartOptions { Title = "Kept", Row = 30, Column = 5 });

        Assert.Throws<OfficeConversionException>(() => ReadCharts(document, strict: true, out _));
        XElement kept = Assert.Single(ReadCharts(document, strict: false, out OfficeConversionReport report));

        Assert.Equal(new[] { "Kept" }, Titles(kept));
        OfficeDiagnostic lost = Assert.Single(report.Diagnostics.Where(item => item.Code == "xls-write-chart"));
        Assert.Equal(OfficeConversionLossKind.Omission, lost.LossKind);
        Assert.Contains("doughnut", lost.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ChartDetailsWithoutSupportAreReported() {
        using ExcelDocument document = CreateWorkbook(OfficeChartType.ColumnClustered, out ExcelChart chart);
        chart.SetSeriesTrendline(0, new OfficeChartTrendline(OfficeChartTrendlineType.Linear));

        Assert.Throws<OfficeConversionException>(() => ReadCharts(document, strict: true, out _));
        Assert.Single(ReadCharts(document, strict: false, out OfficeConversionReport report));

        OfficeDiagnostic lost = Assert.Single(report.Diagnostics.Where(item => item.Code == "xls-write-chart"));
        Assert.Equal(OfficeConversionLossKind.Approximation, lost.LossKind);
        Assert.Contains("trendlines", lost.Message, StringComparison.Ordinal);
    }

    private static ExcelChartDataRange Ranges(int count) => ExcelChartDataRange.From(new[] {
        new ExcelChartSeriesRange("North", "A2:A5", "B2:B5"), new ExcelChartSeriesRange("South", "A2:A5", "C2:C5")
    }.Take(count).ToArray());

    private static ExcelDocument CreateWorkbook(OfficeChartType type, out ExcelChart chart) {
        ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Sales");
        for (int row = 2; row <= 5; row++) {
            if (type == OfficeChartType.Scatter) sheet.Cell(row, 1).Value(row * 1.5d);
            else sheet.Cell(row, 1).Value("Q" + (row - 1));
            sheet.Cell(row, 2).Value(row * 3d);
            sheet.Cell(row, 3).Value(20d - row);
        }
        chart = sheet.AddChart(type, Ranges(type is OfficeChartType.Pie or OfficeChartType.Doughnut ? 1 : 2), new ExcelChartOptions { Title = "Sales", Row = 2, Column = 5 });
        return document;
    }

    private static IReadOnlyList<XElement> ReadCharts(ExcelDocument document, bool strict, out OfficeConversionReport report) {
        OfficeConversionReport? result = null;
        byte[] workbook = document.ToBytes(new ExcelSaveOptions {
            Format = ExcelFileFormat.Xls,
            LossPolicy = strict ? OfficeLossPolicy.Fail : OfficeLossPolicy.Report,
            OnReport = value => result = value
        });
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(workbook));
        report = result!;
        return ReadCharts(reopened);
    }

    private static IReadOnlyList<XElement> ReadCharts(ExcelDocument document) {
        using var package = new ZipArchive(new MemoryStream(document.ToBytes()));
        return package.Entries.Where(entry => entry.FullName.Contains("charts/chart")).Where(entry => !entry.FullName.Contains("_rels"))
            .OrderBy(entry => entry.FullName.Length).ThenBy(entry => entry.FullName, StringComparer.Ordinal).Select(entry => {
                using Stream stream = entry.Open();
                return XElement.Load(stream).Element(C + "chart")!;
            }).ToArray();
    }

    private static string[] Describe(XElement chart) => chart.Element(C + "plotArea")!.Elements()
        .Where(layer => layer.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal))
        .SelectMany(layer => new[] { $"{layer.Name.LocalName}/{string.Concat(layer.Elements(C + "barDir").Concat(layer.Elements(C + "grouping")).Select(item => (string?)item.Attribute("val") + "/"))}" }
            .Concat(layer.Elements(C + "ser").Select(series => string.Join("|", series.Descendants(C + "f").Select(formula => formula.Value.Replace("'", "")))))).ToArray();

    private static string[] Titles(XElement chart) => chart.Descendants(C + "title").Select(title => string.Concat(title.Descendants(A + "t").Select(text => text.Value))).ToArray();

    private static string?[] Values(XElement element, string name) => element.Descendants(C + name).Select(item => (string?)item.Attribute("val")).ToArray();

    private static string? Color(XElement element) => (string?)element.Element(C + "spPr")?.Descendants(A + "srgbClr").FirstOrDefault()?.Attribute("val");
}
