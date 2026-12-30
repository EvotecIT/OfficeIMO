using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Biff;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>A chart in an .xls file stays when it has more than its series: the details are read too, or left out by name.</summary>
public sealed class ExcelLegacyXlsChartDetailTests {
    private static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";

    [Theory]
    [InlineData("trendline", "trendline", "trendlineType=poly order=3 forward=2 dispRSqr=0 dispEq=1")]
    [InlineData("error bars", "errBars", "errBarType=both errValType=percentage noEndCap=0 val=5")]
    [InlineData("data table", "dTable", "showHorzBorder=1 showVertBorder=0 showOutline=1 showKeys=1")]
    [InlineData("point label", "dLbl", "idx=2 showLegendKey=0 showVal=1 showCatName=0 showSerName=0 showPercent=0 showBubbleSize=0")]
    [InlineData("depth", "view3D", "rotX=15 rotY=20 depthPercent=100 rAngAx=1 perspective=30")]
    public void DetailIsRead(string detail, string element, string expected) {
        XElement chart = Load(Column(), records => AddDetail(records, detail), out string[] warnings);

        Assert.Empty(warnings);
        XElement read = Assert.Single(chart.Descendants(C + element));
        Assert.Equal(expected, string.Join(" ", read.DescendantsAndSelf().Where(item => item.Name.Namespace == C && item.Attribute("val") != null)
            .Select(item => $"{item.Name.LocalName}={item.Attribute("val")!.Value}")));
        Assert.Equal(2, chart.Descendants(C + "ser").Count());
    }

    [Fact]
    public void SeriesKeepsAllItsTrendlines() {
        XElement chart = Load(Column(), records => {
            AddDetail(records, "trendline");
            AddDetail(records, "trendline");
            records[records.FindIndex(record => record.Type == 0x104b)].Payload[1] = 2;
        }, out string[] warnings);

        Assert.Empty(warnings);
        Assert.Equal(new[] { "2", "3" }, chart.Descendants(C + "trendline").Select(line => line.Element(C + "order")!.Attribute("val")!.Value));
    }

    [Fact]
    public void PointKeepsItsOwnWordsWhenNothingElseIsLabeled() {
        XElement chart = Load(Column(), records => AddDetail(records, "own words"), out string[] warnings);

        Assert.Empty(warnings);
        XElement label = Assert.Single(chart.Descendants(C + "dLbl"));
        Assert.Equal("2", label.Element(C + "idx")!.Attribute("val")!.Value);
        Assert.Equal("Peak", label.Element(C + "tx")!.Value);
    }

    [Theory]
    [InlineData(ExcelDateSystem.NineteenHundred, "0")]
    [InlineData(ExcelDateSystem.NineteenFour, "1")]
    public void DateAxisKeepsItsUnitsAndNumbers(ExcelDateSystem system, string from1904) {
        using ExcelDocument source = Column();
        source.DateSystem = system;
        for (int row = 2; row <= 5; row++) source.Sheets[0].Cell(row, 1).Value(45000d + row);
        XElement chart = Load(source, records => AddDetail(records, "dates"), out string[] warnings);

        Assert.Empty(warnings);
        XElement axis = Assert.Single(chart.Descendants(C + "dateAx"));
        Assert.Equal(new[] { "45001", "45010", "days", "2", "months" }, new[] { "min", "max", "baseTimeUnit", "majorUnit", "majorTimeUnit" }
            .Select(name => axis.Descendants(C + name).Single().Attribute("val")!.Value));
        Assert.Equal(from1904, chart.Element(C + "date1904")!.Attribute("val")!.Value);
        Assert.Equal("45002", chart.Descendants(C + "cat").First().Descendants(C + "v").First().Value);
    }

    [Fact]
    public void SeriesWithCategoriesOfTheirOwnKeepThem() {
        XElement chart = Load(Column(), records => {
            // The second series takes its categories from the rows 3 to 5 only, and the third values are no longer cells of the workbook.
            BiffRecord[] categories = records.Where(record => record.Type == 0x1051 && record.Payload[0] == 2).ToArray();
            categories[1].Payload[8 + 3] = 2;
            int values = records.FindLastIndex(record => record.Type == 0x1051 && record.Payload[0] == 1);
            records[values] = new BiffRecord(0x1051, 0, new byte[] { 1, 1, 0, 0, 0, 0, 0, 0 });
            // Its last value is #N/A.
            int last = records.FindLastIndex(record => record.Type == 0x0203 && record.Payload[2] == 1);
            records[last] = new BiffRecord(0x0205, 0, Bytes(records[last].Payload.Take(6).ToArray(), new byte[] { 0x2a, 1 }));
        }, out string[] warnings);

        Assert.Empty(warnings);
        XElement[] series = chart.Descendants(C + "ser").ToArray();
        Assert.Equal(new[] { 4, 3 }, series.Select(item => item.Element(C + "cat")!.Descendants(C + "pt").Count()));
        // What the chart showed last stands in for the cells.
        XElement shown = series[1].Element(C + "val")!.Element(C + "numLit")!;
        Assert.Equal(new[] { "18", "17", "16" }, shown.Descendants(C + "v").Select(value => value.Value));
        Assert.Equal("4", shown.Element(C + "ptCount")!.Attribute("val")!.Value);
    }

    [Fact]
    public void OnlyTheDetailAChartCannotHoldIsLeftOutWithItsName() {
        XElement chart = Load(ExcelLegacyXlsNativeWriteChartTests.CreateWorkbook(OfficeChartType.Doughnut, out _), records => AddDetail(records, "data table"), out string[] warnings);

        Assert.Contains("data table", Assert.Single(warnings), StringComparison.Ordinal);
        Assert.Single(chart.Descendants(C + "doughnutChart"));
    }

    [Fact]
    public void ErrorBarsThatEndDifferentlyAreNamed() {
        XElement chart = Load(Column(), records => {
            AddDetail(records, "error bars");
            records[records.FindIndex(record => record.Type == 0x105b)].Payload[2] = 0;
        }, out string[] warnings);

        Assert.Contains("ends of the lower error bars", Assert.Single(warnings), StringComparison.Ordinal);
        Assert.Equal("both", Assert.Single(chart.Descendants(C + "errBarType")).Attribute("val")!.Value);
    }

    [Fact]
    public void SeriesKeepTheirOwnBarShapes() {
        XElement chart = Load(Column(), records => {
            AddDetail(records, "shape");
            records.Insert(records.FindLastIndex(record => record.Type == 0x1006) + 2, new BiffRecord(0x105f, 0, new byte[] { 0, 1 }));
        }, out string[] warnings);

        Assert.Empty(warnings);
        Assert.Equal(new[] { "ser pyramid", "bar3DChart cylinder" }, chart.Descendants(C + "shape").Select(shape => $"{shape.Parent!.Name.LocalName} {shape.Attribute("val")!.Value}"));
    }

    [Fact]
    public void DashedLineStaysDashedBesideItsTrendline() {
        XElement chart = Load(ExcelLegacyXlsNativeWriteChartTests.CreateWorkbook(OfficeChartType.Line, out _), records => {
            AddDetail(records, "trendline");
            // Color, dashes, a thin line and nothing automatic.
            records[records.FindIndex(records.FindIndex(record => record.Type == 0x1006), record => record.Type == 0x1007)] = new BiffRecord(0x1007, 0, Shorts(0x3412, 0x0056, 1, 0, 0, 8));
        }, out string[] warnings);

        Assert.Empty(warnings);
        Assert.Equal("dash", chart.Descendants(C + "ser").First().Element(C + "spPr")!.Descendants().Single(item => item.Name.LocalName == "prstDash").Attribute("val")!.Value);
    }

    [Fact]
    public void AutomaticMarkersOfAStockSeriesAreShown() {
        XElement chart = Load(ExcelLegacyXlsNativeWriteChartTests.CreateWorkbook(OfficeChartType.Stock, out _), records =>
            records[records.FindIndex(records.FindIndex(record => record.Type == 0x1006), record => record.Type == 0x1009)] = new BiffRecord(0x1009, 0, Shorts(0, 0, 0, 0, 2, 1, 8, 9, 100, 0)), out string[] warnings);

        Assert.Empty(warnings);
        Assert.Equal("diamond", chart.Descendants(C + "ser").First().Element(C + "marker")!.Element(C + "symbol")!.Attribute("val")!.Value);
    }

    [Fact]
    public void ChartSheetShowsItsChart() {
        string source = Path.Combine(AppContext.BaseDirectory, "Documents", "LegacyXlsCorpus", "excel-com-generated", "analytics.xls");
        using ExcelDocument document = ExcelDocument.Load(source);

        Assert.True(Assert.Single(document.ChartSheets).Chart!.TryGetOfficeSnapshot(out OfficeChartSnapshot chart));
        Assert.NotEmpty(Assert.Single(chart.Data.Series).Values);
    }

    private static ExcelDocument Column() => ExcelLegacyXlsNativeWriteChartTests.CreateWorkbook(OfficeChartType.ColumnClustered, out _);

    private static void AddDetail(List<BiffRecord> records, string detail) {
        int afterSeries = records.FindIndex(record => record.Type == 0x1044), afterGroupKind = records.FindIndex(record => record.Type == 0x1022) + 1;
        switch (detail) {
            case "trendline":
                records.InsertRange(afterSeries, Belonging(1, new BiffRecord(0x104b, 0, Bytes(new byte[] { 0, 3 }, BitConverter.GetBytes(double.NaN),
                    new byte[] { 1, 0 }, BitConverter.GetBytes(2d), BitConverter.GetBytes(0d)))));
                break;
            case "error bars":
                foreach (byte direction in new byte[] { 3, 4 })
                    records.InsertRange(afterSeries, Belonging(1, new BiffRecord(0x105b, 0, Bytes(new byte[] { direction, 1, 1, 1 }, BitConverter.GetBytes(5d), new byte[] { 1, 0 }))));
                break;
            case "data table":
                records.InsertRange(records.FindLastIndex(record => record.Type == 0x1025), new[] { new BiffRecord(0x1063, 0, Shorts(0x0d)), Begin, End });
                break;
            case "point label":
                records.InsertRange(records.FindIndex(record => record.Type == 0x1006) + 0, new[] { new BiffRecord(0x1006, 0, Shorts(2, 0, 0, 0)), Begin, new BiffRecord(0x100c, 0, Shorts(1)), End });
                break;
            case "own words":
                records.InsertRange(records.FindLastIndex(record => record.Type == 0x1025), new[] { new BiffRecord(0x1025, 0, new byte[32]), Begin,
                    new BiffRecord(0x100d, 0, Bytes(new byte[] { 0, 0, 4, 0 }, System.Text.Encoding.ASCII.GetBytes("Peak"))), new BiffRecord(0x1027, 0, Shorts(4, 0, 2)), End });
                break;
            case "depth":
                records.Insert(afterGroupKind, new BiffRecord(0x103a, 0, Shorts(20, 15, 30, 100, 100, 150, 0x16)));
                break;
            case "shape":
                AddDetail(records, "depth");
                records.Insert(records.FindIndex(record => record.Type == 0x1006) + 2, new BiffRecord(0x105f, 0, new byte[] { 1, 0 }));
                break;
            case "dates":
                // From 45001 to 45010, a mark every two months, counted in days.
                records[records.FindIndex(record => record.Type == 0x1062)] = new BiffRecord(0x1062, 0, Shorts(45001, 45010, 2, 1, 1, 0, 0, 0, 0x0058));
                break;
        }
    }

    private static BiffRecord Begin => new(0x1033, 0, Array.Empty<byte>());

    private static BiffRecord End => new(0x1034, 0, Array.Empty<byte>());

    // Trendlines and error bars are stored as series that name the one they belong to.
    private static BiffRecord[] Belonging(int series, BiffRecord record) => new[] { new BiffRecord(0x1003, 0, Shorts(1, 1, 0, 0, 1, 0)), Begin }
        .Concat(Enumerable.Range(0, 4).Select(id => new BiffRecord(0x1051, 0, new byte[] { (byte)id, 1, 0, 0, 0, 0, 0, 0 })))
        .Concat(new[] { new BiffRecord(0x104a, 0, Shorts(series)), record, End }).ToArray();

    private static byte[] Shorts(params int[] values) => values.SelectMany(value => BitConverter.GetBytes((ushort)value)).ToArray();

    private static byte[] Bytes(params byte[][] parts) => parts.SelectMany(part => part).ToArray();

    /// <summary>Saves the workbook as .xls, changes the records of its chart and loads it again.</summary>
    private static XElement Load(ExcelDocument document, Action<List<BiffRecord>> change, out string[] warnings) {
        byte[] saved;
        using (document) saved = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
        Assert.True(OfficeCompoundFileReader.TryRead(saved, out OfficeCompoundFile? file, out string? error), error);
        List<BiffRecord> records = BiffRecordReader.ReadRecords(file!.Streams["Workbook"], new()).ToList();
        int start = records.FindIndex(record => record.Type == 0x0809 && record.Payload[2] == 0x20), count = records.FindIndex(start, record => record.Type == 0x000a) - start;
        List<BiffRecord> chart = records.GetRange(start, count);
        change(chart);
        records.RemoveRange(start, count);
        records.InsertRange(start, chart);
        byte[] stream = records.SelectMany(record => Bytes(BitConverter.GetBytes(record.Type), BitConverter.GetBytes((ushort)record.Payload.Length), record.Payload)).ToArray();

        using LegacyXlsLoadResult import = ExcelDocument.LoadLegacyXlsWithReport(new MemoryStream(OfficeCompoundFileWriter.Rewrite(file, new Dictionary<string, byte[]> { ["Workbook"] = stream })));
        warnings = import.Workbook.Diagnostics.Where(item => item.Code == "xls-chart-detail-unprojected").Select(item => item.Message).ToArray();
        // What a chart was read without isn't left out of a saved workbook unasked.
        if (warnings.Length > 0) Assert.Throws<OfficeConversionException>(() => import.Document.ToBytes(new ExcelSaveOptions { LossPolicy = OfficeLossPolicy.Fail }));
        using var package = new ZipArchive(new MemoryStream(import.Document.ToBytes(new ExcelSaveOptions { LossPolicy = OfficeLossPolicy.Report })));
        using Stream part = package.Entries.Single(entry => entry.FullName.Contains("charts/chart") && !entry.FullName.Contains("_rels")).Open();
        return XElement.Load(part);
    }
}
