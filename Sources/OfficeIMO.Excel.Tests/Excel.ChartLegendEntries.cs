using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Which entries a hidden legend entry names. The expected names are what Word shows for the same charts.</summary>
public sealed class ExcelChartLegendEntryTests {
    private static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered, "r", "", 0, "South")]
    // Bars are listed from the last series to the first, and so are stacks beside the plot.
    [InlineData(OfficeChartType.BarClustered, "b", "", 0, "North")]
    [InlineData(OfficeChartType.BarClustered, "r", "maxMin", 0, "South")]
    [InlineData(OfficeChartType.BarStacked, "r", "", 0, "South")]
    [InlineData(OfficeChartType.ColumnStacked, "r", "", 0, "North")]
    [InlineData(OfficeChartType.ColumnStacked, "b", "", 0, "South")]
    // Trendlines come after all series, each with its own entry.
    [InlineData(OfficeChartType.Line, "b", "trend", 1, "North,Trend")]
    [InlineData(OfficeChartType.Line, "b", "trend", 2, "North,South")]
    // The legend follows the file, not c:order.
    [InlineData(OfficeChartType.ColumnClustered, "b", "order", 0, "South")]
    public void HiddenEntryIsLeftOutOfPictures(OfficeChartType type, string position, string change, int hidden, string expected) {
        using ExcelDocument created = CreateWorkbook(type, 2);
        using ExcelDocument document = EditChart(created, chart => {
            Hide(chart, position, hidden);
            List<XElement> series = chart.Descendants(C + "ser").ToList();
            if (change == "maxMin") chart.Descendants(C + "catAx").Single().Descendants(C + "orientation").Single().SetAttributeValue("val", "maxMin");
            if (change == "trend") AddTrendline(series[0]);
            if (change == "order") {
                series[0].Element(C + "order")!.SetAttributeValue("val", 1);
                series[1].Element(C + "order")!.SetAttributeValue("val", 0);
            }
        });
        Assert.Equal(expected.Split(','), ReadLegend(document));

        // An .xls file keeps the choice by series.
        if (change != "order") Assert.Equal(expected.Split(','), ReadLegend(SaveAsXls(document)));
    }

    [Theory]
    [InlineData(OfficeChartType.Pie, "", 1, "Q1,Q3")]
    [InlineData(OfficeChartType.ColumnClustered, "vary", 1, "Q1,Q3")]
    // With a trendline the series is listed instead of its points.
    [InlineData(OfficeChartType.ColumnClustered, "vary,trend", 0, "Trend")]
    [InlineData(OfficeChartType.ColumnClustered, "vary,trend", 1, "North")]
    public void HiddenEntryCanBeAPoint(OfficeChartType type, string change, int hidden, string expected) {
        using ExcelDocument created = CreateWorkbook(type, 1);
        using ExcelDocument document = EditChart(created, chart => {
            Hide(chart, "r", hidden);
            if (change.Contains("vary")) chart.Descendants(C + "varyColors").Single().SetAttributeValue("val", 1);
            if (change.Contains("trend")) AddTrendline(chart.Descendants(C + "ser").Single());
        });
        Assert.Equal(expected.Split(','), ReadLegend(document, fromLegendOnly: true));
        Assert.Equal(expected.Split(','), ReadLegend(SaveAsXls(document), fromLegendOnly: true));
    }

    [Fact]
    public void SeriesStaysHiddenWhenTheLegendMoves() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelChart chart = document.AddSheet("Sales").AddChart(OfficeChartType.ColumnStacked, new OfficeChartData(new[] { "Q1", "Q2" }, new[] {
            new OfficeSeries("Baseline", new[] { 4D, 6D }) { ShowInLegend = false },
            new OfficeSeries("Low", new[] { 1D, 2D }),
            new OfficeSeries("High", new[] { 3D, 2D })
        }), new ExcelChartOptions { Row = 1, Column = 5 });

        foreach ((OfficeChartLegendPosition position, string index) in new[] {
            (OfficeChartLegendPosition.Bottom, "0"), (OfficeChartLegendPosition.Right, "2"), (OfficeChartLegendPosition.Top, "0") }) {
            chart.SetLegend(position);
            Assert.Equal(new[] { index }, ReadChart(document).Descendants(C + "legendEntry").Select(entry => (string?)entry.Element(C + "idx")!.Attribute("val")));
            Assert.Equal(new[] { "High", "Low" }, ReadLegend(document));
        }
    }

    [Fact]
    public void SeriesStaysHiddenWhenBarsAreListedFromTheTop() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelChart chart = document.AddSheet("Sales").AddChart(OfficeChartType.BarClustered, new OfficeChartData(new[] { "Q1", "Q2" }, new[] {
            new OfficeSeries("Baseline", new[] { 4D, 6D }) { ShowInLegend = false },
            new OfficeSeries("High", new[] { 3D, 2D })
        }), new ExcelChartOptions { Row = 1, Column = 5 });
        chart.SetSeriesTrendline("High", new OfficeChartTrendline(OfficeChartTrendlineType.Linear));
        Assert.Equal(new[] { "High", "Linear (High)" }, ReadLegend(document));
        chart.SetCategoryAxisReverseOrder();
        Assert.Equal(new[] { "High", "Linear (High)" }, ReadLegend(document));
        Assert.Equal("0", (string?)Assert.Single(ReadChart(document).Descendants(C + "legendEntry")).Element(C + "idx")!.Attribute("val"));
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.Scatter)]
    public void SeriesWithoutAnyPointInTheLegendStaysHiddenBesideItsTrendline(OfficeChartType type) {
        using ExcelDocument created = CreateWorkbook(type, 1);
        using ExcelDocument document = EditChart(created, chart => {
            for (int point = 2; point >= 0; point--) Hide(chart, "r", point);
            // Excel stores the values with every chart.
            foreach (XElement source in chart.Descendants(C + "yVal").Elements(C + "numRef").Where(source => source.Element(C + "numCache") == null))
                source.Add(new XElement(C + "numCache", new XElement(C + "formatCode", "General"), Value("ptCount", 3)));
            chart.Descendants(C + "varyColors").Single().SetAttributeValue("val", 1);
        });
        ExcelChart loaded = document.Sheets[0].Charts.Single();

        loaded.SetSeriesTrendline(0, new OfficeChartTrendline(OfficeChartTrendlineType.Linear));
        Assert.Equal(new[] { "0" }, HiddenPlaces(document));
        Assert.DoesNotContain("North", ReadLegend(document));

        loaded.SetSeriesTrendline(0, null);
        Assert.Equal(new[] { "0", "1", "2" }, HiddenPlaces(document));
    }

    [Fact]
    public void OnlyTheHiddenOneOfTwoTrendlinesIsHiddenInXls() {
        using ExcelDocument created = CreateWorkbook(OfficeChartType.Line, 2);
        using ExcelDocument document = EditChart(created, chart => {
            Hide(chart, "b", 3);
            AddTrendline(chart.Descendants(C + "ser").First());
            AddTrendline(chart.Descendants(C + "ser").First());
        });
        using ExcelDocument xls = SaveAsXls(document);

        Assert.Equal(2, ReadChart(xls).Descendants(C + "trendline").Count());
        Assert.Equal(new[] { "3" }, HiddenPlaces(xls));
    }

    // The legend lists the series, although the only trendline is left out of the picture.
    [Fact]
    public void PointsAreNotListedForATrendlineThatIsNotDrawn() {
        using ExcelDocument created = CreateWorkbook(OfficeChartType.ColumnClustered, 1);
        using ExcelDocument document = EditChart(created, chart => {
            Hide(chart, "r", 0);
            chart.Descendants(C + "varyColors").Single().SetAttributeValue("val", 1);
            AddTrendline(chart.Descendants(C + "ser").Single());
            XElement type = chart.Descendants(C + "trendlineType").Single();
            type.SetAttributeValue("val", "movingAvg");
            type.AddAfterSelf(Value("period", 256));
        });
        string svg = Encoding.UTF8.GetString(document.Sheets[0].Charts.Single().ToImage(new OfficeChartImageExportOptions {
            Format = OfficeImageExportFormat.Svg, ChartRendering = new OfficeChartRenderOptions { Fidelity = OfficeChartFidelity.BestEffort }
        }).Bytes);

        Assert.Single(Regex.Matches(svg, ">Q1<"));
    }

    private static string?[] HiddenPlaces(ExcelDocument document) =>
        ReadChart(document).Descendants(C + "legendEntry").Select(entry => (string?)entry.Element(C + "idx")!.Attribute("val")).ToArray();

    private static ExcelDocument CreateWorkbook(OfficeChartType type, int count) {
        ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Sales");
        sheet.Cell(1, 2).Value("North");
        sheet.Cell(1, 3).Value("South");
        for (int row = 2; row <= 4; row++) {
            sheet.Cell(row, 1).Value("Q" + (row - 1));
            sheet.Cell(row, 2).Value(row * 3d);
            sheet.Cell(row, 3).Value(20d - row);
        }
        sheet.AddChart(type, ExcelChartDataRange.From(new[] {
            new ExcelChartSeriesRange("North", "A2:A4", "B2:B4"), new ExcelChartSeriesRange("South", "A2:A4", "C2:C4")
        }.Take(count).ToArray()), new ExcelChartOptions { Row = 2, Column = 5 });
        return document;
    }

    private static void Hide(XElement chart, string position, int index) {
        XElement place = chart.Descendants(C + "legendPos").Single();
        place.SetAttributeValue("val", position);
        place.AddAfterSelf(new XElement(C + "legendEntry", Value("idx", index), Value("delete", 1)));
    }

    private static void AddTrendline(XElement series) => (series.Element(C + "cat") ?? series.Element(C + "val"))!.AddBeforeSelf(
        new XElement(C + "trendline", new XElement(C + "name", "Trend"), Value("trendlineType", "linear"), Value("dispRSqr", 0), Value("dispEq", 0)));

    private static XElement Value(string name, object value) => new(C + name, new XAttribute("val", value));

    private static ExcelDocument SaveAsXls(ExcelDocument document) =>
        ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls, LossPolicy = OfficeLossPolicy.Fail })));

    // Names in the picture. Categories also stand on the axis, so a legend of points is found by its place beside the plot.
    private static string[] ReadLegend(ExcelDocument document, bool fromLegendOnly = false) {
        string svg = Encoding.UTF8.GetString(document.Sheets[0].Charts.Single().ToImage(new OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
        var texts = Regex.Matches(svg, "<text[^>]*? x=\"([0-9.]+)\"[^>]*>(?:<tspan[^>]*>)?([^<]+)<").Cast<Match>()
            .Select(match => (X: double.Parse(match.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture), Text: match.Groups[2].Value))
            .Where(item => item.Text is "North" or "South" or "Trend" or "Low" or "High" or "Baseline" or "Linear (High)" || item.Text.Length == 2 && item.Text[0] == 'Q').ToArray();
        double beside = fromLegendOnly && texts.Length > 0 ? texts.Max(item => item.X) - 12D : 0D;
        return texts.Where(item => fromLegendOnly ? item.X >= beside : item.Text[0] != 'Q').Select(item => item.Text).OrderBy(text => text, StringComparer.Ordinal).ToArray();
    }

    private static XElement ReadChart(ExcelDocument document) {
        using var package = new ZipArchive(new MemoryStream(document.ToBytes()));
        using Stream part = package.Entries.Single(entry => entry.FullName.Contains("charts/chart") && !entry.FullName.Contains("_rels")).Open();
        return XElement.Load(part);
    }

    private static ExcelDocument EditChart(ExcelDocument document, Action<XElement> change) {
        var file = new MemoryStream();
        byte[] bytes = document.ToBytes();
        file.Write(bytes, 0, bytes.Length);
        using (var package = new ZipArchive(file, ZipArchiveMode.Update, leaveOpen: true)) {
            using Stream part = package.Entries.Single(entry => entry.FullName.Contains("charts/chart") && !entry.FullName.Contains("_rels")).Open();
            XElement content = XElement.Load(part);
            change(content);
            part.SetLength(0);
            content.Save(part);
        }
        file.Position = 0;
        return ExcelDocument.Load(file);
    }
}
