using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.LegacyXls.Projection;
using OfficeIMO.Excel.OpenXml;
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
    [InlineData(OfficeChartType.Doughnut)]
    [InlineData(OfficeChartType.Bubble)]
    [InlineData(OfficeChartType.Radar)]
    [InlineData(OfficeChartType.Stock)]
    [InlineData(OfficeChartType.Column3DClustered)]
    [InlineData(OfficeChartType.Column3DStacked)]
    [InlineData(OfficeChartType.Column3DStacked100)]
    [InlineData(OfficeChartType.Bar3DClustered)]
    [InlineData(OfficeChartType.Bar3DStacked)]
    [InlineData(OfficeChartType.Bar3DStacked100)]
    [InlineData(OfficeChartType.Line3D)]
    [InlineData(OfficeChartType.Area3D)]
    [InlineData(OfficeChartType.Area3DStacked)]
    [InlineData(OfficeChartType.Area3DStacked100)]
    [InlineData(OfficeChartType.Pie3D)]
    [InlineData(OfficeChartType.PieOfPie)]
    [InlineData(OfficeChartType.BarOfPie)]
    [InlineData(OfficeChartType.Surface)]
    [InlineData(OfficeChartType.SurfaceWireframe)]
    [InlineData(OfficeChartType.SurfaceContour)]
    [InlineData(OfficeChartType.SurfaceContourWireframe)]
    public void ChartKeepsItsTypeSeriesTitlesAndScale(OfficeChartType type) {
        using ExcelDocument document = CreateWorkbook(type, out ExcelChart chart);
        if (type is not (OfficeChartType.Pie or OfficeChartType.Doughnut or OfficeChartType.Radar or OfficeChartType.Pie3D or OfficeChartType.PieOfPie or OfficeChartType.BarOfPie)) {
            chart.SetCategoryAxisTitle("Quarter", OfficeChartAxisGroup.Primary);
            chart.SetValueAxisTitle("Revenue", OfficeChartAxisGroup.Primary);
            if (type is OfficeChartType.Scatter or OfficeChartType.Bubble) chart.SetScatterYAxisScale(0, 40, 10);
            else chart.SetValueAxisScale(0, 40, 10);
        }

        XElement expected = Assert.Single(ReadCharts(document));
        XElement actual = Assert.Single(ReadCharts(document, strict: true, out _));

        Assert.Equal(Describe(expected), Describe(actual));
        Assert.Equal(Titles(expected), Titles(actual));
        Assert.Equal(expected.Descendants(C + "hiLowLines").Count(), actual.Descendants(C + "hiLowLines").Count());
        Assert.Equal(expected.Descendants(C + "majorGridlines").Count(), actual.Descendants(C + "majorGridlines").Count());
        foreach (string name in new[] { "min", "max", "majorUnit", "gapWidth", "overlap", "delete", "tickLblPos", "crosses",
                     "holeSize", "bubbleScale", "sizeRepresents", "radarStyle", "shape", "wireframe", "ofPieType", "splitType", "splitPos", "secondPieSize" }) Assert.Equal(Values(expected, name), Values(actual, name));
    }

    [Fact]
    public void StockChartHasTheMarkThatExcelRecognizesItBy() {
        using ExcelDocument document = CreateWorkbook(OfficeChartType.Stock, out _);
        using LegacyXlsLoadResult import = ExcelDocument.LoadLegacyXlsWithReport(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));
        Assert.Single(import.Workbook.ChartRecords, record => record.DataFormatOrder == 0xFFFD);
    }

    [Fact]
    public void ChartInAGroupKeepsItsPlaceBesideTheOtherShapes() {
        XNamespace xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
        using ExcelDocument created = CreateWorkbook(OfficeChartType.Line, out _);
        using ExcelDocument document = EditPart(created, "drawings/drawing", drawing => {
            XElement frame = drawing.Descendants(xdr + "graphicFrame").Single();
            XElement Transform(XNamespace ns, int x, int width, params XElement[] inner) => new(ns + "xfrm", new XElement(A + "off", new XAttribute("x", x), new XAttribute("y", 0)),
                new XElement(A + "ext", new XAttribute("cx", width), new XAttribute("cy", 2000000)), inner);
            var group = new XElement(xdr + "grpSp",
                new XElement(xdr + "nvGrpSpPr", new XElement(xdr + "cNvPr", new XAttribute("id", 20), new XAttribute("name", "Board")), new XElement(xdr + "cNvGrpSpPr")),
                new XElement(xdr + "grpSpPr", Transform(A, 0, 4000000, new XElement(A + "chOff", new XAttribute("x", 0), new XAttribute("y", 0)),
                    new XElement(A + "chExt", new XAttribute("cx", 4000000), new XAttribute("cy", 2000000)))),
                new XElement(xdr + "sp", new XElement(xdr + "nvSpPr", new XElement(xdr + "cNvPr", new XAttribute("id", 21), new XAttribute("name", "Note")), new XElement(xdr + "cNvSpPr")),
                    new XElement(xdr + "spPr", Transform(A, 0, 900000), new XElement(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst")))));
            frame.ReplaceWith(group);
            frame.Element(xdr + "xfrm")!.ReplaceWith(Transform(xdr, 1000000, 3000000));
            group.Add(frame);
        });

        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls, LossPolicy = OfficeLossPolicy.Fail })));
        using var archive = new ZipArchive(new MemoryStream(loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsx })));
        using Stream part = archive.Entries.Single(entry => entry.FullName.StartsWith("xl/drawings/drawing", StringComparison.Ordinal)).Open();
        XElement board = Assert.Single(XElement.Load(part).Elements()).Element(xdr + "grpSp")!;
        XElement chart = Assert.Single(board.Elements(xdr + "graphicFrame"));
        Assert.Single(board.Elements(xdr + "sp"));
        Assert.Equal(new[] { "1000000", "3000000" }, new[] { chart.Descendants(A + "off").Single().Attribute("x")!.Value, chart.Descendants(A + "ext").First().Attribute("cx")!.Value });
        Assert.Equal(Describe(Assert.Single(ReadCharts(document))), Describe(Assert.Single(ReadCharts(loaded))));
    }

    [Fact]
    public void LogarithmicAxisKeepsItsLimits() {
        using ExcelDocument document = CreateWorkbook(OfficeChartType.Line, out ExcelChart chart);
        chart.SetValueAxisScale(minimum: 1, maximum: 1000, majorUnit: 10, minorUnit: 1, logScale: true);
        byte[] saved = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls, LossPolicy = OfficeLossPolicy.Fail });

        XElement axis = Assert.Single(ReadCharts(document, strict: true, out _)).Descendants(C + "valAx").Single();
        Assert.Equal(new[] { "1", "1000", "10", "1", "10" }, new[] { "min", "max", "majorUnit", "minorUnit", "logBase" }.Select(name => Values(axis, name).Single()));
        // The format holds the powers of ten.
        using LegacyXlsLoadResult import = ExcelDocument.LoadLegacyXlsWithReport(new MemoryStream(saved));
        Assert.Equal(3d, import.Workbook.ChartRecords.Single(record => record.ValueRange != null).ValueRange!.Maximum, 9);
    }

    [Fact]
    public void LinesAndBarsBetweenSeriesAreKept() {
        using ExcelDocument created = CreateWorkbook(OfficeChartType.Line, out _);
        using ExcelDocument document = EditPart(created, "charts/chart", chart => chart.Descendants(C + "lineChart").Single().Elements(C + "ser").Last().AddAfterSelf(
            new XElement(C + "dropLines", Look("112233", 28575)), new XElement(C + "hiLowLines", Look("445566", 28575)),
            new XElement(C + "upDownBars", new XElement(C + "gapWidth", new XAttribute("val", 80)),
                new XElement(C + "upBars", Fill("00AA00", 28575)), new XElement(C + "downBars", Look("BB0000", 28575)))));

        XElement group = Assert.Single(ReadCharts(document, strict: true, out _)).Descendants(C + "lineChart").Single();
        // Each bar has a block of its own for its exact border.
        Assert.True(OfficeCompoundFileReader.TryRead(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls }), out OfficeCompoundFile? file, out string? error), error);
        Assert.Equal(new[] { 0, 1 }, BiffRecordReader.ReadRecords(file!.Streams["Workbook"], new()).Where(record => record.Type == 0x0852 && record.Payload[4] == 0x0f).Select(record => (int)record.Payload[8]));

        Assert.Equal(new[] { "dropLines", "hiLowLines", "upDownBars" }, group.Elements().Select(item => item.Name.LocalName).Where(name => name.EndsWith("Lines") || name.EndsWith("Bars")));
        Assert.Equal(new[] { "112233", "445566" }, new[] { "dropLines", "hiLowLines" }.Select(name => Color(group.Element(C + name)!)));
        XElement bars = group.Element(C + "upDownBars")!;
        // Bars without a fill of their own get the color that the style of the chart gives them.
        Assert.Equal(new[] { "00AA00", "464951" }, new[] { "upBars", "downBars" }.Select(name => Color(bars.Element(C + name)!)));
        Assert.Equal(new[] { "80" }, Values(bars, "gapWidth"));

        static XElement Look(string color, int width) => new(C + "spPr", new XElement(A + "ln", new XAttribute("w", width), Solid(color)));
        static XElement Fill(string color, int width) => new(C + "spPr", Solid(color), new XElement(A + "ln", new XAttribute("w", width), Solid("000000")));
        static XElement Solid(string color) => new(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", color)));
    }

    [Fact]
    public void WorkbookMadeByExcelKeepsTheFontItsColumnsAreMeasuredWith() {
        string source = Path.Combine(AppContext.BaseDirectory, "Documents", "DesktopEmbeddedCharts", "WorkshopCharts.xlsx");
        using ExcelDocument document = ExcelDocument.Load(source);
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));

        Assert.Equal(DefaultFont(document), DefaultFont(reopened));

        static (string?, string?) DefaultFont(ExcelDocument workbook) {
            using var package = new ZipArchive(new MemoryStream(workbook.ToBytes()));
            using Stream stream = package.GetEntry("xl/styles.xml")!.Open();
            XElement font = XElement.Load(stream).Descendants().First(item => item.Name.LocalName == "font");
            return (Value("name"), Value("sz"));

            string? Value(string name) => (string?)font.Elements().Single(item => item.Name.LocalName == name).Attribute("val");
        }
    }

    [Fact]
    public void TextsKeepTheirFontsSizesAndColors() {
        using ExcelDocument document = CreateWorkbook(OfficeChartType.ColumnClustered, out ExcelChart chart);
        chart.SetCategoryAxisTitle("Quarter", OfficeChartAxisGroup.Primary);
        chart.SetTitleTextStyle(OfficeLength.Points(18), bold: true, italic: false, OfficeColor.FromRgb(0x12, 0x34, 0x56), "Georgia");
        chart.SetLegend(OfficeChartLegendPosition.Right, overlay: false);
        chart.SetLegendTextStyle(OfficeLength.Points(11), bold: false, italic: true, OfficeColor.FromRgb(0x65, 0x43, 0x21), "Verdana");
        chart.SetCategoryAxisLabelTextStyle(OfficeLength.Points(13), bold: false, italic: false, OfficeColor.FromRgb(0x11, 0x22, 0x33), "Arial");
        chart.SetCategoryAxisTitleTextStyle(OfficeLength.Points(14), bold: true, italic: false, OfficeColor.FromRgb(0x33, 0x22, 0x11), "Tahoma");

        XElement actual = Assert.Single(ReadCharts(document, strict: true, out _));

        XElement axis = actual.Descendants(C + "catAx").Single();
        AssertFont(actual.Element(C + "title")!, "Georgia", 1800, "123456");
        AssertFont(actual.Descendants(C + "legend").Single(), "Verdana", 1100, "654321");
        AssertFont(axis.Element(C + "txPr")!, "Arial", 1300, "112233");
        AssertFont(axis.Element(C + "title")!, "Tahoma", 1400, "332211");

        static void AssertFont(XElement text, string family, int size, string color) {
            XElement properties = text.Descendants(A + "rPr").Concat(text.Descendants(A + "defRPr")).First();
            Assert.Equal(family, (string?)properties.Element(A + "latin")!.Attribute("typeface"));
            Assert.Equal(size, (int)properties.Attribute("sz")!);
            Assert.Equal(color, (string?)properties.Descendants(A + "srgbClr").First().Attribute("val"));
        }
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

    // Excel rounds the corners of a chart that doesn't say otherwise.
    [Fact]
    public void NewChartHasSquareCorners() {
        using ExcelDocument document = CreateWorkbook(OfficeChartType.ColumnClustered, out _);
        using ExcelDocument read = EditPart(document, "charts/chart", chart => Assert.Equal("0", (string?)chart.Element(C + "roundedCorners")?.Attribute("val")));
    }

    // The widths Excel gives these lines in its own files.
    [Theory]
    [InlineData(0.75D, 0xffff)]
    [InlineData(1D, 0)]
    [InlineData(1.5D, 0)]
    [InlineData(2D, 1)]
    [InlineData(2.25D, 1)]
    [InlineData(3D, 2)]
    public void LinesHaveTheWidthsExcelSaves(double points, int weight) {
        using ExcelDocument document = CreateWorkbook(OfficeChartType.Line, out ExcelChart chart);
        chart.SetValueAxisGridlines(showMajor: true, showMinor: false, lineColor: OfficeColor.FromRgb(0x12, 0x34, 0x56), lineWidth: OfficeLength.Points(points));
        chart.SetSeriesLineColor(0, OfficeColor.FromRgb(0x65, 0x43, 0x21), OfficeLength.Points(points));
        byte[] workbook = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
        AssertWeights(workbook);

        // Loading and saving again leaves the widths alone.
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(workbook));
        AssertWeights(reopened.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls }));

        void AssertWeights(byte[] bytes) {
            foreach (byte[] color in new[] { new byte[] { 0x12, 0x34, 0x56 }, new byte[] { 0x65, 0x43, 0x21 } }) {
                int line = bytes.AsSpan().IndexOf(new byte[] { 0x07, 0x10, 0x0c, 0x00, color[0], color[1], color[2], 0x00 });
                Assert.True(line >= 0);
                Assert.Equal(weight, bytes[line + 10] | bytes[line + 11] << 8);
            }
        }
    }

    [Fact]
    public void XlsChartsKeepExactLineWidths() {
        using ExcelDocument document = CreateWorkbook(OfficeChartType.Line, out ExcelChart chart);
        chart.SetValueAxisGridlines(showMajor: true, showMinor: false, lineColor: OfficeColor.FromRgb(0x12, 0x34, 0x56), lineWidth: OfficeLength.Points(1.75D));
        chart.SetSeriesLineColor(0, OfficeColor.FromRgb(0x65, 0x43, 0x21), OfficeLength.Points(2.25D));

        XElement read = Assert.Single(ReadCharts(document, strict: true, out _));
        Assert.Equal("28575", read.Descendants(C + "ser").First().Element(C + "spPr")!.Element(A + "ln")!.Attribute("w")!.Value);
        Assert.Equal("22225", read.Descendants(C + "valAx").Single().Element(C + "majorGridlines")!.Descendants(A + "ln").Single().Attribute("w")!.Value);
    }

    [Fact]
    public void XlsAxisKeepsItsWidthBesideThePlotBorder() {
        using ExcelDocument created = CreateWorkbook(OfficeChartType.Line, out _);
        using ExcelDocument document = EditPart(created, "charts/chart", chart => {
            chart.Descendants(C + "valAx").Single().Elements(C + "spPr").Remove();
            chart.Descendants(C + "valAx").Single().Element(C + "crossAx")!.AddBeforeSelf(Border(15875));
            XElement plot = chart.Descendants(C + "plotArea").Single();
            plot.Elements(C + "spPr").Remove();
            plot.Add(Border(22225));
        });

        XElement read = Assert.Single(ReadCharts(document, strict: true, out _));
        Assert.Equal("15875", read.Descendants(C + "valAx").Single().Element(C + "spPr")!.Element(A + "ln")!.Attribute("w")!.Value);

        static XElement Border(int width) => new(C + "spPr", new XElement(A + "ln", new XAttribute("w", width),
            new XElement(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", "123456")))));
    }

    /// <summary>Excel cannot open a workbook whose newer chart records come undeclared or outside the block of their part.</summary>
    [Theory]
    [InlineData(OfficeChartType.ColumnClustered, false)]
    [InlineData(OfficeChartType.ColumnClustered, true)]
    [InlineData(OfficeChartType.Line, false)]
    [InlineData(OfficeChartType.Scatter, false)]
    public void XlsChartsDeclareTheirNewerRecordsAndNameTheirParts(OfficeChartType type, bool hasSecondaryAxis) {
        using ExcelDocument created = CreateWorkbook(type, out ExcelChart chart);
        if (hasSecondaryAxis) {
            created.Sheets.Single().Charts.Single().Remove();
            chart = created.Sheets.Single().AddChart(type, new OfficeChartData(new[] { "Q1", "Q2" }, new[] {
                new OfficeSeries("Count", new[] { 100D, 140D }),
                new OfficeSeries("Ratio", new[] { 0.2D, 0.5D }) { ChartType = OfficeChartType.Line, AxisGroup = OfficeChartAxisGroup.Secondary }
            }), new ExcelChartOptions { Title = "Sales", Row = 2, Column = 5 });
        }
        chart.SetSeriesLineColor(0, OfficeColor.FromRgb(0x65, 0x43, 0x21), OfficeLength.Points(4.5D));
        using ExcelDocument document = EditPart(created, "charts/chart", content => {
            XElement border = new(C + "spPr", new XElement(A + "ln", new XAttribute("w", 22225),
                new XElement(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", "123456")))));
            foreach (XElement axis in content.Descendants().Where(item => item.Name == C + "catAx" || item.Name == C + "valAx").ToArray()) {
                axis.Elements(C + "spPr").Remove();
                (axis.Element(C + "txPr") ?? axis.Element(C + "crossAx"))!.AddBeforeSelf(border);
            }
            XElement legend = content.Descendants(C + "legend").Single();
            legend.Elements(C + "spPr").Remove();
            if (legend.Element(C + "txPr") is { } text) text.AddBeforeSelf(border); else legend.Add(border);
        });
        byte[] workbook = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
        Assert.True(OfficeCompoundFileReader.TryRead(workbook, out OfficeCompoundFile? file, out string? error), error);
        BiffRecord[] records = BiffRecordReader.ReadRecords(file!.Streams["Workbook"], new())
            .SkipWhile(record => record.Type != 0x0809 || record.Payload[2] != 0x20).TakeWhile(record => record.Type != 0x000a).Skip(1).ToArray();

        // As in the files Excel saves: the declaration first, then every newer record in the block of the part it describes.
        BiffRecord[] newer = records.Where(record => record.Type >= 0x0800 && record.Type < 0x0900).ToArray();
        Assert.Equal("500800000E0E040050085A08610861086A086B089D08A608", BitConverter.ToString(newer[0].Payload).Replace("-", string.Empty));
        var open = new Stack<(int Kind, int Depth)>();
        var parts = new List<string>();
        int depth = 0;
        foreach (BiffRecord record in records) {
            int Value(int index) => record.Payload[index] | record.Payload[index + 1] << 8;
            if (record.Type == 0x1033) depth++;
            else if (record.Type == 0x1034) depth--;
            else if (record.Type == 0x0852) {
                open.Push((Value(4), depth));
                parts.Add($"{Value(4)}/{Value(6)}/{Value(8)}/{Value(10)}");
            } else if (record.Type == 0x0853) Assert.Equal(Value(4), open.Pop().Kind);
            else if (record.Type == 0x08a4) Assert.Equal(depth, open.Peek().Depth);
            else if (record.Type == 0x08a7) Assert.Equal((0x0d, 1), (Assert.Single(open).Kind, depth));
        }
        Assert.Empty(open);

        string category = type == OfficeChartType.Scatter ? "4/0/3/0" : "4/0/0/0";
        string[] axes = { category, "4/0/1/0" };
        // The second category axis is hidden, so it has no line.
        string[] secondary = hasSecondaryAxis ? new[] { "0/0/1/0", "4/0/1/0" } : Array.Empty<string>();
        Assert.Equal(new[] { "0/0/0/0" }.Concat(axes).Concat(new[] { "5/0/0/0", "9/1/0/0", "7/0/0/0" }).Concat(secondary),
            parts.Where(part => part[0] is '0' or '4' or '5' or '9' || part == "7/0/0/0"));
    }

    /// <summary>Excel uses the exact line and marker border only with an automatic fill and the checksums it stores itself.</summary>
    [Fact]
    public void XlsLineSeriesStoreTheirWidthsAsExcelDoes() {
        using ExcelDocument document = CreateWorkbook(OfficeChartType.Line, out ExcelChart chart);
        chart.SetSeriesLineColor(0, OfficeColor.FromRgb(0x00, 0x66, 0xcc), OfficeLength.Points(4.5D));
        chart.SetSeriesMarker(0, OfficeChartMarkerShape.Circle);
        Assert.True(OfficeCompoundFileReader.TryRead(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls }), out OfficeCompoundFile? file, out string? error), error);
        BiffRecord[] series = BiffRecordReader.ReadRecords(file!.Streams["Workbook"], new())
            .SkipWhile(record => record.Type != 0x1006).TakeWhile(record => record.Type != 0x0853).ToArray();

        // From a workbook saved by Excel with the same line.
        Assert.Equal("0066CC00000002000000" + "1E00", Hex(series.First(record => record.Type == 0x1007).Payload));
        Assert.Equal("00000000000000000000" + "01004D004D00", Hex(series.First(record => record.Type == 0x100a).Payload));
        BiffRecord[] exact = series.Where(record => record.Type == 0x08a4).ToArray();
        Assert.Equal(new[] { "00000000CA53763B", "0100000000000000" }, exact.Select(record => Hex(record.Payload.Skip(12).Take(8).ToArray())));

        static string Hex(byte[] bytes) => BitConverter.ToString(bytes).Replace("-", string.Empty);
    }

    [Fact]
    public void XlsMarkersKeepTheirBorderWidthWhenLoaded() {
        using ExcelDocument document = CreateWorkbook(OfficeChartType.Line, out ExcelChart chart);
        chart.SetSeriesMarker(0, OfficeChartMarkerShape.Circle, lineWidth: OfficeLength.Points(1.5D));

        XElement marker = Assert.Single(ReadCharts(document, strict: false, out _)).Descendants(C + "ser").First().Element(C + "marker")!;
        Assert.Equal("19050", marker.Element(C + "spPr")!.Element(A + "ln")!.Attribute("w")!.Value);
    }

    [Fact]
    public void AddedMinorGridlinesStandWhereExcelReadsThem() {
        using ExcelDocument document = CreateWorkbook(OfficeChartType.ColumnClustered, out ExcelChart chart);
        chart.SetCategoryAxisGridlines(showMajor: true, showMinor: true);
        chart.SetValueAxisGridlines(showMajor: true, showMinor: true);

        foreach (XElement read in new[] { Assert.Single(ReadCharts(document)), Assert.Single(ReadCharts(document, strict: true, out _)) }) {
            foreach (XElement axis in read.Descendants().Where(item => item.Name == C + "catAx" || item.Name == C + "valAx"))
                Assert.Equal(new[] { "axPos", "majorGridlines", "minorGridlines" },
                    axis.Elements().SkipWhile(item => item.Name != C + "axPos").Take(3).Select(item => item.Name.LocalName));
        }
    }

    // As in Office, which gives scatter series their lines and markers whatever this setting says.
    [Fact]
    public void ScatterStyleLeavesLinesAndMarkersAlone() {
        using ExcelDocument created = CreateWorkbook(OfficeChartType.Scatter, out _);
        using ExcelDocument document = EditPart(created, "charts/chart", chart => {
            chart.Descendants(C + "scatterStyle").Single().SetAttributeValue("val", "marker");
            chart.Descendants(C + "ser").Elements().Where(item => item.Name == C + "marker" || item.Name == C + "spPr" || item.Name == C + "smooth").Remove();
        });

        foreach (XElement series in Assert.Single(ReadCharts(document, strict: true, out _)).Descendants(C + "ser")) {
            Assert.Empty(series.Element(C + "spPr")!.Element(A + "ln")!.Elements(A + "noFill"));
            Assert.NotEqual("none", Values(series, "symbol").First());
        }
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.Scatter)]
    public void PointsWithoutCategoriesAreCounted(OfficeChartType type) {
        using ExcelDocument created = CreateWorkbook(type, out _);
        using ExcelDocument document = EditPart(created, "charts/chart", chart => {
            chart.Descendants(C + "ser").Elements().Where(item => item.Name == C + "cat" || item.Name == C + "xVal").Remove();
            chart.Descendants(C + "majorGridlines").First().ReplaceNodes(XElement.Parse("<c:spPr xmlns:c='" + C.NamespaceName + "' xmlns:a='" + A.NamespaceName +
                "'><a:ln w='9525'><a:solidFill><a:srgbClr val='808080'/></a:solidFill><a:prstDash val='dash'/></a:ln></c:spPr>"));
        });
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls, LossPolicy = OfficeLossPolicy.Fail })));

        Assert.Empty(Assert.Single(ReadCharts(reopened)).Descendants(C + "ser").Elements().Where(item => item.Name == C + "cat" || item.Name == C + "xVal"));
        Assert.Equal("dash", (string?)Assert.Single(ReadCharts(reopened).Single().Descendants(C + "majorGridlines").First().Descendants(A + "prstDash")).Attribute("val"));
        foreach (ExcelDocument workbook in new[] { document, reopened }) {
            Assert.True(workbook.Sheets.Single().Charts.Single().TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
            if (type == OfficeChartType.Scatter) Assert.All(snapshot.Data.Series, series => Assert.Equal(new[] { 1D, 2D, 3D, 4D }, series.XValues));
            else Assert.Equal(new[] { "1", "2", "3", "4" }, snapshot.Data.Categories);
        }
    }

    [Fact]
    public void SettingsOfTheChartGroupAndHiddenFramesAreKept() {
        XNamespace xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
        using ExcelDocument created = CreateWorkbook(OfficeChartType.Line, out _);
        using ExcelDocument visible = EditPart(created, "charts/chart", chart => {
            chart.Descendants(C + "ser").Elements(C + "smooth").Remove();
            XElement group = chart.Descendants(C + "lineChart").Single();
            group.Elements(C + "smooth").Remove();
            group.Elements(C + "axId").First().AddBeforeSelf(new XElement(C + "smooth", new XAttribute("val", 1)));
        });
        using ExcelDocument document = EditPart(visible, "drawings/drawing", drawing => drawing.Descendants(xdr + "cNvPr").Single().SetAttributeValue("hidden", 1));

        Assert.All(Assert.Single(ReadCharts(document, strict: true, out _)).Descendants(C + "ser"), series => Assert.Equal(new[] { "1" }, Values(series, "smooth")));
        // The property for visibility, with its hidden flag set.
        string saved = BitConverter.ToString(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls }));
        Assert.Contains("BF-03-02-00-02-00", saved, StringComparison.Ordinal);

        using ExcelDocument labeled = EditPart(document, "charts/chart", chart => {
            chart.Descendants(C + "ser").Elements(C + "dLbls").Remove();
            XElement group = chart.Descendants(C + "lineChart").Single();
            group.Elements(C + "dLbls").Remove();
            group.Elements(C + "ser").Last().AddAfterSelf(new XElement(C + "dLbls", new XElement(C + "dLbl", new XElement(C + "idx", new XAttribute("val", 0)), new XElement(C + "delete", new XAttribute("val", 1))),
                new XElement(C + "showVal", new XAttribute("val", 1))));
        });
        // Labels of the group belong to each series, without the one that is hidden.
        XElement[] kept = Assert.Single(ReadCharts(labeled, strict: true, out _)).Descendants(C + "ser").ToArray();
        Assert.Equal(2, kept.Length);
        Assert.All(kept, series => {
            Assert.Equal(new[] { "0", "1" }, series.Descendants(C + "dLbl").Single().Elements().Select(item => (string?)item.Attribute("val")));
            Assert.Equal("1", (string?)series.Element(C + "dLbls")!.Element(C + "showVal")!.Attribute("val"));
        });
    }

    [Fact]
    public void AxesKeepTheirRolesInAnyOrderAndGetNoTickMarksOfTheirOwn() {
        using ExcelDocument created = CreateWorkbook(OfficeChartType.ColumnClustered, out ExcelChart source);
        source.SetValueAxisScale(minimum: 5, maximum: 50);
        using ExcelDocument document = EditPart(created, "charts/chart", chart => {
            chart.Descendants(C + "majorTickMark").Remove();
            chart.Descendants(C + "minorTickMark").Remove();
            XElement[] ids = chart.Descendants(C + "barChart").Single().Elements(C + "axId").ToArray();
            ids[0].AddBeforeSelf(new XElement(ids[1]));
            ids[1].Remove();
        });

        XElement saved = Assert.Single(ReadCharts(document, strict: true, out _));
        Assert.Equal(new[] { "50" }, Values(saved.Descendants(C + "valAx").Single(), "max"));

        using var import = ExcelDocument.LoadLegacyXlsWithReport(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));
        Assert.All(import.Workbook.ChartRecords.Where(record => record.Tick != null), record => Assert.Equal((0, 0), (record.Tick!.MajorTickLocation, record.Tick.MinorTickLocation)));
    }

    [Fact]
    public void PointWithOnlyAnOutlineKeepsTheFillOfItsSeries() {
        using ExcelDocument document = CreateWorkbook(OfficeChartType.ColumnClustered, out ExcelChart chart);
        chart.SetSeriesFillColor(0, OfficeColor.FromRgb(0xC0, 0x10, 0x20));
        chart.SetDataPointStyle(0, 1, new OfficeChartPointStyle(outlineColor: OfficeColor.Black));

        XElement point = Assert.Single(Assert.Single(ReadCharts(document, strict: true, out _)).Descendants(C + "dPt"));

        Assert.Equal("C01020", Color(point));
    }

    // Excel stores no size in the chart's own transform, and leaves the rule for empty cells out when it's the usual one.
    [Theory]
    [InlineData("oneCell", 0, 0)]
    [InlineData("absolute", 0, 0)]
    [InlineData("oneCell", 2438400, 1524000)]
    public void ChartThatDoesNotResizeWithCellsKeepsItsSizeAndGaps(string placement, int width, int height) {
        XNamespace xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
        using ExcelDocument created = CreateWorkbook(OfficeChartType.Line, out _);
        using ExcelDocument withoutRule = EditPart(created, "charts/chart", chart => chart.Descendants(C + "dispBlanksAs").Remove());
        using ExcelDocument document = EditPart(withoutRule, "drawings/drawing", drawing => {
            XElement old = drawing.Elements().Single(), frame = old.Element(xdr + "graphicFrame")!;
            XElement extent = frame.Element(xdr + "xfrm")!.Element(A + "ext")!;
            extent.SetAttributeValue("cx", width);
            extent.SetAttributeValue("cy", height);
            XElement Marker(string name, int column, int row) => new(xdr + name, new XElement(xdr + "col", column), new XElement(xdr + "colOff", 0), new XElement(xdr + "row", row), new XElement(xdr + "rowOff", 0));
            old.ReplaceWith(new XElement(xdr + "twoCellAnchor", new XAttribute("editAs", placement), Marker("from", 4, 1), Marker("to", 9, 11), frame, new XElement(xdr + "clientData")));
        });

        byte[] saved = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls, LossPolicy = OfficeLossPolicy.Fail });
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(saved));

        Assert.Equal(new[] { "gap" }, Values(Assert.Single(ReadCharts(reopened)), "dispBlanksAs"));
        using var package = new ZipArchive(new MemoryStream(reopened.ToBytes()));
        using Stream stream = package.Entries.Single(entry => entry.FullName.Contains("drawings/drawing") && !entry.FullName.Contains("_rels")).Open();
        XElement anchor = XElement.Load(stream).Elements().Single();
        Assert.Equal(placement, anchor.Attribute("editAs")!.Value);
        var geometry = ExcelPartRef.Worksheet(reopened.Sheets.Single()).CreateWorksheetGeometry();
        long X(XElement corner) => ExcelDrawingAnchorGeometry.ColumnStartEmu(geometry, (int)corner.Element(xdr + "col")!) + (long)corner.Element(xdr + "colOff")!;
        long Y(XElement corner) => ExcelDrawingAnchorGeometry.RowStartEmu(geometry, (int)corner.Element(xdr + "row")!) + (long)corner.Element(xdr + "rowOff")!;
        XElement from = anchor.Element(xdr + "from")!, to = anchor.Element(xdr + "to")!;
        // About five default columns and ten default rows, unless the chart has a size of its own.
        int tolerance = width == 0 ? 500000 : 20000;
        Assert.InRange(X(to) - X(from) - (width == 0 ? 3048000 : width), -tolerance, tolerance);
        Assert.InRange(Y(to) - Y(from) - (height == 0 ? 1905000 : height), -tolerance, tolerance);
    }

    [Fact]
    public void BarsThatOverlapAreStoredAsNegativeSpace() {
        using ExcelDocument document = CreateWorkbook(OfficeChartType.ColumnStacked, out _);
        using var import = ExcelDocument.LoadLegacyXlsWithReport(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));

        Assert.Equal(-100, Assert.Single(import.Workbook.ChartRecords.Where(record => record.BarOptions != null)).BarOptions!.OverlapPercentage);
    }

    [Fact]
    public void ChartTypeWithoutSupportIsRefusedOrLeftOutWhileOthersAreKept() {
        using ExcelDocument created = CreateWorkbook(OfficeChartType.ColumnClustered, out _);
        using ExcelDocument document = EditPart(created, "charts/chart", chart => chart.Descendants(C + "val").First().Descendants(C + "f").Single().Value = "'Sales'!$B$2:$C$5");
        document.Sheets[0].AddChart(OfficeChartType.ColumnClustered, Ranges(2), new ExcelChartOptions { Title = "Kept", Row = 30, Column = 5 });

        Assert.Throws<OfficeConversionException>(() => ReadCharts(document, strict: true, out _));
        XElement kept = Assert.Single(ReadCharts(document, strict: false, out OfficeConversionReport report));

        Assert.Equal(new[] { "Kept" }, Titles(kept));
        OfficeDiagnostic lost = Assert.Single(report.Diagnostics.Where(item => item.Code == "xls-write-chart"));
        Assert.Equal(OfficeConversionLossKind.Omission, lost.LossKind);
        Assert.Contains("single range", lost.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(OfficeChartType.Column3DClustered, "<view3D><rotX val='-35'/><hPercent val='60'/><rotY val='70'/><depthPercent val='150'/><rAngAx val='0'/><perspective val='40'/></view3D><floor>LOOK</floor><sideWall>LOOK</sideWall><backWall>LOOK</backWall>")]
    [InlineData(OfficeChartType.Bar3DClustered, "<view3D><rotX val='60'/><rotY val='70'/><depthPercent val='100'/><rAngAx val='1'/><perspective val='30'/></view3D>")]
    [InlineData(OfficeChartType.Line3D, "<view3D><rotX val='20'/><rotY val='30'/><depthPercent val='100'/><rAngAx val='1'/><perspective val='30'/></view3D>")]
    [InlineData(OfficeChartType.Pie3D, "<view3D><rotX val='40'/><hPercent val='100'/><rotY val='90'/><depthPercent val='100'/><rAngAx val='0'/><perspective val='30'/></view3D>")]
    [InlineData(OfficeChartType.Surface, "<view3D><rotX val='15'/><rotY val='200'/><depthPercent val='100'/><rAngAx val='0'/><perspective val='30'/></view3D>")]
    public void DepthOfAChartIsKept(OfficeChartType type, string view) {
        const string Look = "<spPr><solidFill><srgbClr val='DDEEFF'/></solidFill><ln w='28575'><solidFill><srgbClr val='C00000'/></solidFill><prstDash val='dash'/></ln></spPr>";
        XElement[] added = XElement.Parse($"<all>{view.Replace("LOOK", Look)}</all>").Elements().ToArray();
        foreach (XElement element in added.SelectMany(item => item.DescendantsAndSelf()))
            element.Name = (element.AncestorsAndSelf().Any(item => item.Name.LocalName is "ln" or "solidFill") ? A : C) + element.Name.LocalName;
        using ExcelDocument created = CreateWorkbook(type, out _);
        using ExcelDocument document = EditPart(created, "charts/chart", chart => {
            chart.Descendants(C + "view3D").Remove();
            chart.Descendants(C + "plotArea").Single().AddBeforeSelf(added);
            if (type is OfficeChartType.Line3D or OfficeChartType.Surface) {
                XElement depth = chart.Descendants(C + "serAx").Single();
                depth.Elements().Last(element => element.Name.LocalName is "crossAx" or "crosses").AddAfterSelf(
                    new XElement(C + "tickLblSkip", new XAttribute("val", 2)), new XElement(C + "tickMarkSkip", new XAttribute("val", 3)));
            }
            foreach (XElement shape in chart.Descendants(C + "shape")) shape.SetAttributeValue("val", "coneToMax");
            if (type is OfficeChartType.Line3D or OfficeChartType.Surface) chart.Descendants(C + "serAx").Single().Element(C + "axPos")!.AddAfterSelf(
                new XElement(C + "title", new XElement(C + "tx", new XElement(C + "rich", new XElement(A + "bodyPr"), new XElement(A + "p", new XElement(A + "r", new XElement(A + "t", "Regions")))))));
        });

        XElement kept = Assert.Single(ReadCharts(document, strict: true, out _));
        foreach (XElement expected in added)
            Assert.Equal(expected.Descendants().Attributes("val").Select(value => value.Value), kept.Element(expected.Name)!.Descendants().Attributes("val").Select(value => value.Value));
        Assert.Equal(view.Contains("<hPercent"), kept.Descendants(C + "hPercent").Any());
        Assert.All(Values(kept, "shape"), shape => Assert.Equal("coneToMax", shape));
        if (type is OfficeChartType.Line3D or OfficeChartType.Surface) {
            Assert.Equal(new[] { "Regions", "Sales" }, Titles(kept).OrderBy(title => title));
            // Without a size of its own the title of an axis has the 18 points of drawings, not the size of the chart's text.
            Assert.Equal(new[] { "2", "3" }, Values(kept, "tickLblSkip").Concat(Values(kept, "tickMarkSkip")));
            Assert.Equal("1800", kept.Descendants(C + "serAx").Descendants(A + "rPr").Single().Attribute("sz")!.Value);
        }
    }

    [Theory]
    [InlineData(OfficeChartType.Line3D, true)]
    [InlineData(OfficeChartType.ColumnClustered, true)]
    [InlineData(OfficeChartType.ColumnClustered, false)]
    public void BorderOfASeriesIsKeptWithAndWithoutAFill(OfficeChartType type, bool isFilled) {
        XElement look = new(C + "spPr", isFilled ? new XElement(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", "DDEEFF"))) : new XElement(A + "noFill"),
            new XElement(A + "ln", new XAttribute("w", 28575), new XElement(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", "C00000"))), new XElement(A + "prstDash", new XAttribute("val", "dash"))));
        using ExcelDocument created = CreateWorkbook(type, out _);
        using ExcelDocument bordered = EditPart(created, "charts/chart", chart => {
            XElement series = chart.Descendants(C + "ser").First();
            series.Elements(C + "spPr").Remove();
            series.Element(C + "tx")!.AddAfterSelf(look);
        });
        XElement kept = Assert.Single(ReadCharts(bordered, strict: true, out _)).Descendants(C + "ser").First().Element(C + "spPr")!;
        Assert.Equal(look.Descendants().Attributes().Select(value => value.Value).OrderBy(value => value), kept.Descendants().Attributes().Where(value => !value.IsNamespaceDeclaration).Select(value => value.Value).OrderBy(value => value));
        Assert.Equal(isFilled ? 0 : 1, kept.Elements(A + "noFill").Count());
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.Pie)]
    public void PointWithOnlyABorderIsKept(OfficeChartType type) {
        XElement look = new(C + "spPr", new XElement(A + "noFill"), new XElement(A + "ln", new XAttribute("w", 28575),
            new XElement(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", "C00000"))), new XElement(A + "prstDash", new XAttribute("val", "dash"))));
        using ExcelDocument created = CreateWorkbook(type, out _);
        using ExcelDocument hollow = EditPart(created, "charts/chart", chart => {
            XElement series = chart.Descendants(C + "ser").First();
            series.Elements(C + "dPt").Remove();
            series.Elements().First(node => node.Name.LocalName is "dLbls" or "cat").AddBeforeSelf(new XElement(C + "dPt", new XElement(C + "idx", new XAttribute("val", 1)), look));
        });
        XElement kept = Assert.Single(ReadCharts(hollow, strict: true, out _)).Descendants(C + "ser").First().Elements(C + "dPt")
            .Single(point => point.Element(C + "idx")!.Attribute("val")!.Value == "1").Element(C + "spPr")!;
        Assert.Single(kept.Elements(A + "noFill"));
        XElement line = kept.Element(A + "ln")!;
        Assert.Equal(new[] { "28575", "C00000", "dash" }, new[] { line.Attribute("w")!.Value, line.Descendants(A + "srgbClr").Single().Attribute("val")!.Value, line.Element(A + "prstDash")!.Attribute("val")!.Value });
    }

    /// <summary>A border can be automatic, and a point without a fill can hold an unused color. Neither is written by the library.</summary>
    [Fact]
    public void HiddenPointsOfAnUnfilledSeriesStayHidden() {
        static LegacyXlsChartLineFormat Line(ushort style, bool automatic) => new("#000000", style, "", 0, "", automatic, false, false, 8);
        var source = new LegacyXlsEditableChart.Series { HasNoFill = true };
        source.Line.Line = Line(0, automatic: true);
        var point = new LegacyXlsEditableChart.Look { Area = new("#FFFFFF", "#FFFFFF", 0, "", false, false, 9, 9), Fill = "#4472C4" };
        point.Border.Line = Line(5, automatic: false);
        source.PointLooks[1] = point;
        using ExcelDocument document = CreateWorkbook(OfficeChartType.ColumnClustered, out ExcelChart chart);

        chart.SetLegacyPoints(0, source);

        XElement look = Assert.Single(ReadCharts(document)).Descendants(C + "dPt").Single().Element(C + "spPr")!;
        Assert.Equal(new[] { "noFill", "ln/noFill" }, look.Elements().Select(node => node.Name.LocalName + string.Concat(node.Elements().Select(child => "/" + child.Name.LocalName))));
    }

    [Fact]
    public void HiddenRibbonOfA3DLineStaysHiddenAndPlotAreaOfA3DPieIsReported() {
        using ExcelDocument lines = CreateWorkbook(OfficeChartType.Line3D, out _);
        using ExcelDocument hidden = EditPart(lines, "charts/chart", chart => {
            XElement series = chart.Descendants(C + "ser").First();
            series.Elements(C + "spPr").Remove();
            series.Element(C + "tx")!.AddAfterSelf(new XElement(C + "spPr", new XElement(A + "noFill"), new XElement(A + "ln", new XElement(A + "noFill"))));
        });
        XElement empty = Assert.Single(ReadCharts(hidden, strict: true, out _)).Descendants(C + "ser").First().Element(C + "spPr")!;
        Assert.Equal(2, empty.Descendants(A + "noFill").Count());

        using ExcelDocument pie = CreateWorkbook(OfficeChartType.Pie3D, out _);
        using ExcelDocument framed = EditPart(pie, "charts/chart", chart => {
            chart.Descendants(C + "plotArea").Elements(C + "spPr").Remove();
            chart.Descendants(C + "plotArea").Single().Add(new XElement(C + "spPr", new XElement(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", "DDEEFF")))));
        });
        ReadCharts(framed, strict: false, out OfficeConversionReport report);
        Assert.Contains(report.Diagnostics, item => item.Message.Contains("behind a 3-D plot area", StringComparison.Ordinal));
    }

    [Fact]
    public void ChosenSlicesOfASplitPieAndHiddenBandsOfASurfaceAreKept() {
        using ExcelDocument pie = CreateWorkbook(OfficeChartType.BarOfPie, out _);
        using ExcelDocument split = EditPart(pie, "charts/chart", chart => {
            chart.Descendants(C + "splitPos").Remove();
            chart.Descendants(C + "splitType").Single().SetAttributeValue("val", "cust");
            chart.Descendants(C + "splitType").Single().AddAfterSelf(new XElement(C + "custSplit",
                new[] { 0, 2 }.Select(point => new XElement(C + "secondPiePt", new XAttribute("val", point)))));
        });
        XElement kept = Assert.Single(ReadCharts(split, strict: true, out _));
        Assert.Equal(new[] { "cust", "0", "2" }, Values(kept, "splitType").Concat(Values(kept, "secondPiePt")));

        // The limits are whole numbers. A share between two of them names the slices where rounding would move one, and a chart without a limit chooses by itself.
        Assert.Equal("pos 2", Limit("pos", "2.7"));
        Assert.Equal("auto", Limit("val", null));
        Assert.Equal("percent 90", Limit("percent", "90.4"));
        Assert.Equal("cust 1 3", Limit("percent", "12.5"));

        string Limit(string kind, string? at) {
            using ExcelDocument source = CreateWorkbook(OfficeChartType.PieOfPie, out _);
            double[] amounts = { 70d, 12.25d, 12.75d, 5d };
            for (int index = 0; index < amounts.Length; index++) source.Sheets[0].Cell(index + 2, 2).Value(amounts[index]);
            using ExcelDocument limited = EditPart(source, "charts/chart", chart => {
                // The stored values are older than the cells.
                foreach (XElement stored in chart.Descendants(C + "ser").Single().Element(C + "val")!.Descendants(C + "v")) stored.Value = "1";
                chart.Descendants(C + "splitPos").Remove();
                chart.Descendants(C + "splitType").Single().SetAttributeValue("val", kind);
                if (at != null) chart.Descendants(C + "splitType").Single().AddAfterSelf(new XElement(C + "splitPos", new XAttribute("val", at)));
            });
            XElement read = Assert.Single(ReadCharts(limited, strict: true, out _));
            return string.Join(" ", Values(read, "splitType").Concat(Values(read, "splitPos")).Concat(Values(read, "secondPiePt")));
        }

        using ExcelDocument created = CreateWorkbook(OfficeChartType.Surface, out _);
        using ExcelDocument surface = EditPart(created, "charts/chart", chart => {
            chart.Descendants(C + "legendPos").Single().AddAfterSelf(
                new XElement(C + "legendEntry", new XElement(C + "idx", new XAttribute("val", 1)), new XElement(C + "delete", new XAttribute("val", 1))));
            chart.Descendants(C + "bandFmts").Remove();
            chart.Descendants(C + "surface3DChart").Single().Elements(C + "axId").First().AddBeforeSelf(new XElement(C + "bandFmts", new XElement(C + "bandFmt",
                new XElement(C + "idx", new XAttribute("val", 1)), new XElement(C + "spPr", new XElement(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", "C00000")))))));
        });
        XElement shown = Assert.Single(ReadCharts(surface, strict: true, out _)), entry = Assert.Single(shown.Descendants(C + "legendEntry"));
        Assert.Equal(new[] { "1", "1" }, entry.Elements().Select(item => item.Attribute("val")!.Value));
        // The other bands state the colors that they have without a look of their own.
        string[] colors = shown.Descendants(C + "bandFmt").Select(band => band.Descendants(A + "srgbClr").Single().Attribute("val")!.Value).ToArray();
        Assert.True(colors.Length > 2);
        Assert.Equal(colors.Length, colors.Distinct().Count());
        Assert.Equal("C00000", colors[1]);

        // The bands of a wireframe are drawn as lines, which take the color of a fill.
        using ExcelDocument net = EditPart(surface, "charts/chart", chart => chart.Descendants(C + "wireframe").Single().SetAttributeValue("val", 1));
        XElement line = Assert.Single(ReadCharts(net, strict: true, out _)).Descendants(C + "bandFmt").ElementAt(1).Descendants(A + "ln").Single();
        Assert.Equal("C00000", line.Descendants(A + "srgbClr").Single().Attribute("val")!.Value);
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered, "ser", "trendline", "<name>Trend</name>LINE<trendlineType val='poly'/><order val='3'/><forward val='2'/><backward val='0.5'/><intercept val='4'/><dispRSqr val='0'/><dispEq val='1'/>")]
    [InlineData(OfficeChartType.Line, "ser", "trendline", "LINE<trendlineType val='movingAvg'/><period val='2'/><dispRSqr val='0'/><dispEq val='0'/>")]
    [InlineData(OfficeChartType.Scatter, "ser", "errBars", "<errDir val='x'/><errBarType val='both'/><errValType val='percentage'/><noEndCap val='1'/><val val='12.5'/>LINE")]
    [InlineData(OfficeChartType.Scatter, "ser", "errBars", "<errDir val='y'/><errBarType val='both'/><errValType val='cust'/><noEndCap val='0'/><plus><numRef><f>'Sales'!$C$2:$C$5</f></numRef></plus>"
        + "<minus><numLit><ptCount val='2'/><pt idx='0'><v>1</v></pt><pt idx='1'><v>2.5</v></pt></numLit></minus>LINE")]
    [InlineData(OfficeChartType.ColumnClustered, "plotArea", "dTable", "<showHorzBorder val='1'/><showVertBorder val='0'/><showOutline val='1'/><showKeys val='0'/>LINE")]
    [InlineData(OfficeChartType.Line, "ser", "dLbls", "<dLbl><idx val='1'/><delete val='1'/></dLbl><dLbl><idx val='2'/><tx><rich><bodyPr/><p><r><t>Best</t></r></p></rich></tx><dLblPos val='t'/>SHOWN</dLbl><dLbl><idx val='3'/><dLblPos val='t'/>SHOWN<separator> | </separator></dLbl><dLblPos val='b'/>SHOWN")]
    [InlineData(OfficeChartType.Line, "ser", "dLbls", "<dLbl><idx val='1'/>KEY</dLbl>SHOWN")]
    [InlineData(OfficeChartType.Line, "ser", "dLbls", "KEY")]
    public void PartsOfAChartAreKept(OfficeChartType type, string owner, string part, string content) {
        const string Shown = "<showLegendKey val='0'/><showVal val='1'/><showCatName val='1'/><showSerName val='0'/><showPercent val='0'/><showBubbleSize val='0'/>";
        const string Key = "<showLegendKey val='1'/><showVal val='0'/><showCatName val='0'/><showSerName val='0'/><showPercent val='0'/><showBubbleSize val='0'/>";
        const string Line = "<spPr><ln w='28575'><solidFill><srgbClr val='C00000'/></solidFill><prstDash val='dash'/></ln></spPr>";
        XElement added = XElement.Parse($"<{part}>{content.Replace("LINE", Line).Replace("SHOWN", Shown).Replace("KEY", Key)}</{part}>");
        foreach (XElement element in added.DescendantsAndSelf())
            element.Name = (element.AncestorsAndSelf().Any(item => item.Name.LocalName is "ln" or "bodyPr" or "p") ? A : C) + element.Name.LocalName;
        string expected = Describe(added);
        using ExcelDocument created = CreateWorkbook(type, out _);
        using ExcelDocument document = EditPart(created, "charts/chart", chart => {
            XElement parent = chart.Descendants(C + owner).First();
            parent.Elements(C + part).Remove();
            // The number of amounts may be left out.
            added.Descendants(C + "numLit").Elements(C + "ptCount").Remove();
            if (owner == "plotArea") parent.Elements(C + "valAx").Last().AddAfterSelf(added);
            else (parent.Element(C + "cat") ?? parent.Element(C + "xVal"))!.AddBeforeSelf(added);
        });

        XElement kept = Assert.Single(Assert.Single(ReadCharts(document, strict: true, out _)).Descendants(C + owner).First().Elements(C + part));
        Assert.Equal(expected, Describe(kept));

        // The values of the elements in order, without the fonts and copies of cell values that loading states.
        static string Describe(XElement element) {
            foreach (XName name in new[] { C + "txPr", C + "numCache", C + "formatCode", A + "rPr", A + "pPr", A + "endParaRPr", A + "lstStyle" }) element.Descendants(name).Remove();
            return string.Join("\n", element.Descendants().Where(item => item.HasAttributes || !item.HasElements)
                .Select(item => string.Join("/", item.AncestorsAndSelf().TakeWhile(owner => owner != element).Reverse().Select(owner => owner.Name.LocalName)) + " " + string.Join(" ", item.Attributes().Where(attribute => !attribute.IsNamespaceDeclaration).Select(attribute => attribute.Value)) + (item.HasElements ? "" : item.Value)));
        }
    }

    [Fact]
    public void EquationOfATrendlineHasTheTextThatExcelShowsItIn() {
        using ExcelDocument created = CreateWorkbook(OfficeChartType.Line, out _);
        using ExcelDocument document = EditPart(created, "charts/chart", chart => chart.Descendants(C + "cat").First().AddBeforeSelf(
            new XElement(C + "trendline", new XElement(C + "trendlineType", new XAttribute("val", "linear")))));
        int series = ReadCharts(document).Single().Descendants(C + "ser").Count();

        using LegacyXlsLoadResult import = ExcelDocument.LoadLegacyXlsWithReport(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));

        var link = Assert.Single(import.Workbook.ChartRecords, record => record.ObjectLink?.LinkedObject == 4).ObjectLink!;
        Assert.Equal((series, 0xFFFF), (link.SeriesIndex, link.DataPointIndex));
    }

    [Fact]
    public void AutomaticUnitsOfADateAxisAreNamedTheWayExcelNamesThem() {
        using ExcelDocument created = CreateWorkbook(OfficeChartType.Line, out _);
        for (int row = 2; row <= 5; row++) created.Sheets[0].Cell(row, 1).Value(new DateTime(2024, row, 1));
        using ExcelDocument document = EditPart(created, "charts/chart", chart => {
            foreach ((XElement point, int index) in chart.Descendants(C + "cat").SelectMany(item => item.Descendants(C + "pt").Select((point, index) => (point, index))))
                point.Element(C + "v")!.Value = new DateTime(2024, index + 2, 1).ToOADate().ToString(System.Globalization.CultureInfo.InvariantCulture);
            XElement axis = chart.Descendants(C + "catAx").Single();
            axis.Name = C + "dateAx";
            axis.Element(C + "scaling")!.Add(new XElement(C + "min", new XAttribute("val", 45292)));
            axis.Elements().Where(item => item.Name.LocalName is "auto" or "lblAlgn" or "lblOffset" or "noMultiLvlLbl").Remove();
            axis.Add(new XElement(C + "majorUnit", new XAttribute("val", 2)), new XElement(C + "majorTimeUnit", new XAttribute("val", "months")));
        });

        using LegacyXlsLoadResult import = ExcelDocument.LoadLegacyXlsWithReport(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));
        var stored = Assert.Single(import.Workbook.ChartRecords, record => record.AxisExtension != null).AxisExtension!;
        // Excel reads the automatic flags of the record as chosen units, and looks for the later record instead.
        Assert.Equal((false, false, false, (ushort)1, (ushort)1488), (stored.AutoBase, stored.AutoMajor, stored.AutoMinor, stored.BaseUnit, stored.MinimumDate));
        Assert.Equal(0x28, Assert.Single(import.Workbook.ChartRecords, record => record.AutomaticDateUnits != null).AutomaticDateUnits!.Units);

        XElement kept = Assert.Single(ReadCharts(document, strict: true, out _)).Descendants(C + "dateAx").Single();
        Assert.Equal(new[] { "45292", "2", "months" }, new[] { "min", "majorUnit", "majorTimeUnit" }.Select(name => Values(kept, name).Single()));
        Assert.Empty(new[] { "baseTimeUnit", "minorUnit", "minorTimeUnit" }.SelectMany(name => Values(kept, name)));
        Assert.Equal("1", kept.Element(C + "numFmt")!.Attribute("sourceLinked")!.Value);
    }

    [Fact]
    public void DateAxisKeepsItsUnitsAndLimits() {
        using ExcelDocument created = CreateWorkbook(OfficeChartType.Line, out _);
        for (int row = 2; row <= 5; row++) created.Sheets[0].Cell(row, 1).Value(new DateTime(2024, row, 1));
        using ExcelDocument document = EditPart(created, "charts/chart", chart => {
            XElement axis = chart.Descendants(C + "catAx").Single();
            axis.Name = C + "dateAx";
            axis.Element(C + "scaling")!.Add(Value("max", 45658), Value("min", 45292));
            axis.Elements().Where(item => item.Name.LocalName is "auto" or "lblAlgn" or "lblOffset" or "noMultiLvlLbl").Remove();
            axis.Add(Value("auto", 0), Value("lblOffset", 100), Value("baseTimeUnit", "days"), Value("majorUnit", 2), Value("majorTimeUnit", "months"), Value("minorUnit", 7), Value("minorTimeUnit", "days"));
        });

        XElement kept = Assert.Single(ReadCharts(document, strict: true, out _)).Descendants(C + "dateAx").Single();
        Assert.Equal(new[] { "45292", "45658", "days", "2", "months", "7", "days" },
            new[] { "min", "max", "baseTimeUnit", "majorUnit", "majorTimeUnit", "minorUnit", "minorTimeUnit" }.Select(name => Values(kept, name).Single()));

        static XElement Value(string name, object value) => new(C + name, new XAttribute("val", value));
    }

    [Fact]
    public void LimitsOfADateAxisWithinOneMonthAreReported() {
        using ExcelDocument created = CreateWorkbook(OfficeChartType.Line, out _);
        using ExcelDocument document = EditPart(created, "charts/chart", chart => {
            XElement axis = chart.Descendants(C + "catAx").Single();
            axis.Name = C + "dateAx";
            axis.Element(C + "scaling")!.Add(new XElement(C + "max", new XAttribute("val", 45310)), new XElement(C + "min", new XAttribute("val", 45292)));
            axis.Elements().Where(item => item.Name.LocalName is "auto" or "lblAlgn" or "lblOffset" or "noMultiLvlLbl").Remove();
            axis.Add(new XElement(C + "baseTimeUnit", new XAttribute("val", "months")));
        });

        XElement kept = Assert.Single(ReadCharts(document, strict: false, out OfficeConversionReport report));
        Assert.Contains(report.Diagnostics, item => item.Message.Contains("within one of its units", StringComparison.Ordinal));
        Assert.Empty(kept.Descendants(C + "dateAx").Single().Elements(C + "scaling").Elements().Where(item => item.Name.LocalName is "min" or "max"));
    }

    [Theory]
    [InlineData(ExcelDateSystem.NineteenHundred, 45292, 1488)]
    [InlineData(ExcelDateSystem.NineteenFour, 45291, 1488)]
    public void MonthLimitsOfADateAxisAreCountedInTheDateSystemOfTheWorkbook(ExcelDateSystem system, int serial, int months) {
        using ExcelDocument created = CreateWorkbook(OfficeChartType.Line, out _);
        created.DateSystem = system;
        using ExcelDocument document = EditPart(created, "charts/chart", chart => {
            XElement axis = chart.Descendants(C + "catAx").Single();
            axis.Name = C + "dateAx";
            axis.Element(C + "scaling")!.Add(new XElement(C + "min", new XAttribute("val", serial)));
            axis.Elements().Where(item => item.Name.LocalName is "auto" or "lblAlgn" or "lblOffset" or "noMultiLvlLbl").Remove();
            axis.Add(new XElement(C + "baseTimeUnit", new XAttribute("val", "months")), new XElement(C + "majorUnit", new XAttribute("val", 2)));
        });

        using LegacyXlsLoadResult import = ExcelDocument.LoadLegacyXlsWithReport(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));
        Assert.Equal(months, Assert.Single(import.Workbook.ChartRecords, record => record.AxisExtension != null).AxisExtension!.MinimumDate);
        // A step without a unit counts in that of the axis.
        XElement kept = Assert.Single(ReadCharts(document, strict: true, out _)).Descendants(C + "dateAx").Single();
        Assert.Equal(new[] { serial.ToString(), "2", "months" }, new[] { "min", "majorUnit", "majorTimeUnit" }.Select(name => Values(kept, name).Single()));
    }

    [Fact]
    public void PointLabelTakesWhatItLeavesOutFromItsSeriesAndKeepsItsWords() {
        XElement Value(string name, object value) => new(C + name, new XAttribute("val", value));
        using ExcelDocument created = CreateWorkbook(OfficeChartType.Line, out _);
        using ExcelDocument document = EditPart(created, "charts/chart", chart => {
            chart.Descendants(C + "dLbls").Remove();
            chart.Descendants(C + "cat").First().AddBeforeSelf(new XElement(C + "dLbls",
                new XElement(C + "dLbl", Value("idx", 1), Value("dLblPos", "t")),
                new XElement(C + "dLbl", Value("idx", 2), new XElement(C + "tx", new XElement(C + "rich", new XElement(A + "bodyPr"), new XElement(A + "p", new XElement(A + "r", new XElement(A + "t", "Best"))))),
                    Value("showLegendKey", 0), Value("showVal", 0), Value("showCatName", 0), Value("showSerName", 0), Value("showPercent", 0), Value("showBubbleSize", 0)),
                Value("showLegendKey", 0), Value("showVal", 1), Value("showCatName", 0), Value("showSerName", 0), Value("showPercent", 0), Value("showBubbleSize", 0)));
        });

        XElement[] labels = Assert.Single(ReadCharts(document, strict: true, out _)).Descendants(C + "dLbl").ToArray();
        Assert.Equal(new[] { "1", "2" }, labels.Select(label => (string?)label.Element(C + "idx")!.Attribute("val")));
        Assert.Equal(("t", "1"), ((string?)labels[0].Element(C + "dLblPos")!.Attribute("val"), (string?)labels[0].Element(C + "showVal")!.Attribute("val")));
        Assert.Equal("Best", labels[1].Element(C + "tx")!.Value);

        // The series takes what it leaves out from its group.
        using ExcelDocument grouped = EditPart(document, "charts/chart", chart => {
            XElement all = chart.Descendants(C + "ser").First().Element(C + "dLbls")!;
            XElement[] flags = all.Elements().Where(item => item.Name != C + "dLbl").ToArray();
            foreach (XElement flag in flags) flag.Remove();
            chart.Descendants(C + "ser").Last().AddAfterSelf(new XElement(C + "dLbls", flags));
        });
        XElement series = Assert.Single(ReadCharts(grouped, strict: true, out _)).Descendants(C + "ser").First();
        Assert.Equal(new[] { "1", "1" }, new[] { series.Descendants(C + "dLbl").First(), series.Element(C + "dLbls")! }.Select(item => (string?)item.Element(C + "showVal")!.Attribute("val")));

        // Nothing stands between the parts of a label that has only its legend key, so an empty separator is no loss.
        using ExcelDocument keyed = EditPart(document, "charts/chart", chart => {
            XElement all = chart.Descendants(C + "ser").First().Element(C + "dLbls")!;
            all.Elements(C + "dLbl").Remove();
            all.Element(C + "showLegendKey")!.SetAttributeValue("val", 1);
            all.Element(C + "showVal")!.SetAttributeValue("val", 0);
            all.Add(new XElement(C + "separator", ""));
        });
        Assert.Equal("1", Values(Assert.Single(ReadCharts(keyed, strict: true, out _)).Descendants(C + "ser").First(), "showLegendKey").First());
    }

    [Fact]
    public void ErrorBarAmountsFromTooManyCellsAreReported() {
        using ExcelDocument created = CreateWorkbook(OfficeChartType.ColumnClustered, out _);
        using ExcelDocument document = EditPart(created, "charts/chart", chart => chart.Descendants(C + "cat").First().AddBeforeSelf(new XElement(C + "errBars",
            new XElement(C + "errBarType", new XAttribute("val", "plus")), new XElement(C + "errValType", new XAttribute("val", "cust")),
            new XElement(C + "plus", new XElement(C + "numRef", new XElement(C + "f", "'Sales'!$C$1:$C$65536"))))));

        Assert.Empty(Assert.Single(ReadCharts(document, strict: false, out OfficeConversionReport report)).Descendants(C + "errBars"));
        Assert.Contains("error bar amounts", Assert.Single(report.Diagnostics.Where(item => item.Code == "xls-write-chart")).Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ChartDetailsWithoutSupportAreReported() {
        using ExcelDocument document = CreateWorkbook(OfficeChartType.ColumnClustered, out ExcelChart chart);
        chart.SetValueAxisScale(logScale: true, logBase: 2);

        Assert.Throws<OfficeConversionException>(() => ReadCharts(document, strict: true, out _));
        Assert.Single(ReadCharts(document, strict: false, out OfficeConversionReport report));

        OfficeDiagnostic lost = Assert.Single(report.Diagnostics.Where(item => item.Code == "xls-write-chart"));
        Assert.Equal(OfficeConversionLossKind.Approximation, lost.LossKind);
        Assert.Contains("base of a logarithmic axis", lost.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void SeriesStayInTheirGroupWhenOneOnSecondaryAxesComesBetween() {
        using ExcelDocument created = CreateWorkbook(OfficeChartType.ColumnClustered, out _);
        using ExcelDocument document = EditPart(created, "charts/chart", chart => {
            XElement columns = chart.Descendants(C + "barChart").Single(), north = columns.Elements(C + "ser").First(), south = columns.Elements(C + "ser").Last();
            XElement[] axes = columns.Parent!.Elements().Where(item => item.Name.LocalName is "catAx" or "valAx").ToArray();
            var third = new XElement(north);
            foreach (string number in new[] { "idx", "order" }) third.Element(C + number)!.SetAttributeValue("val", 2);
            south.Remove();
            foreach (XElement series in new[] { south, third }) series.Element(C + "invertIfNegative")?.Remove();
            XElement Group(string kind, XElement series, string axis) => new(C + kind, new XElement(C + "grouping", new XAttribute("val", "standard")), series,
                columns.Elements(C + "axId").Select(id => new XElement(C + "axId", new XAttribute("val", axis + id.Attribute("val")!.Value))));
            columns.AddAfterSelf(Group("lineChart", south, "9"), Group("areaChart", third, ""));
            foreach (XElement axis in axes) {
                var copy = new XElement(axis);
                foreach (XElement id in copy.Elements().Where(item => item.Name.LocalName is "axId" or "crossAx")) id.SetAttributeValue("val", "9" + id.Attribute("val")!.Value);
                axes.Last().AddAfterSelf(copy);
            }
        });

        XElement kept = Assert.Single(ReadCharts(document, strict: true, out _));
        Assert.Equal(new[] { "$B$2", "$C$2", "$B$2" }, new[] { "barChart", "lineChart", "areaChart" }
            .Select(kind => kept.Descendants(C + kind).Single().Descendants(C + "val").Single().Descendants(C + "f").Single().Value.Split('!')[1].Split(':')[0]));
    }

    [Fact]
    public void FlagsWithoutAValueAndTheThirdDimensionOfBubblesAreKept() {
        using ExcelDocument created = CreateWorkbook(OfficeChartType.Bubble, out _);
        using ExcelDocument document = EditPart(created, "charts/chart", chart => {
            XElement group = chart.Descendants(C + "bubbleChart").Single();
            group.Descendants().Where(item => item.Name.LocalName is "bubble3D" or "showNegBubbles").Remove();
            group.Elements(C + "ser").Last().AddAfterSelf(new XElement(C + "bubble3D"), new XElement(C + "showNegBubbles"));
        });

        using LegacyXlsLoadResult import = ExcelDocument.LoadLegacyXlsWithReport(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));
        XElement kept = Assert.Single(ReadCharts(import.Document)).Descendants(C + "bubbleChart").Single();
        Assert.All(kept.Elements(C + "ser"), series => Assert.Equal("1", Values(series, "bubble3D").First()));
        Assert.Equal("1", Values(kept, "showNegBubbles").Single());
    }

    private static ExcelDocument EditPart(ExcelDocument document, string name, Action<XElement> change) {
        var file = new MemoryStream();
        byte[] bytes = document.ToBytes();
        file.Write(bytes, 0, bytes.Length);
        using (var package = new ZipArchive(file, ZipArchiveMode.Update, leaveOpen: true)) {
            using Stream part = package.Entries.Single(entry => entry.FullName.Contains(name) && !entry.FullName.Contains("_rels")).Open();
            XElement content = XElement.Load(part);
            change(content);
            part.SetLength(0);
            content.Save(part);
        }
        file.Position = 0;
        return ExcelDocument.Load(file);
    }

    private static ExcelChartDataRange Ranges(int count) => ExcelChartDataRange.From(new[] {
        new ExcelChartSeriesRange("North", "A2:A5", "B2:B5"), new ExcelChartSeriesRange("South", "A2:A5", "C2:C5")
    }.Take(count).ToArray());

    internal static ExcelDocument CreateWorkbook(OfficeChartType type, out ExcelChart chart) {
        ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Sales");
        for (int row = 2; row <= 5; row++) {
            if (type is OfficeChartType.Scatter or OfficeChartType.Bubble) sheet.Cell(row, 1).Value(row * 1.5d);
            else sheet.Cell(row, 1).Value("Q" + (row - 1));
            sheet.Cell(row, 2).Value(row * 3d);
            sheet.Cell(row, 3).Value(20d - row);
            if (type == OfficeChartType.Stock) sheet.Cell(row, 4).Value(row + 5d);
        }
        ExcelChartDataRange data = type switch {
            OfficeChartType.Pie or OfficeChartType.Doughnut or OfficeChartType.Pie3D or OfficeChartType.PieOfPie or OfficeChartType.BarOfPie => Ranges(1),
            OfficeChartType.Bubble => ExcelChartDataRange.From(new[] { new ExcelChartSeriesRange("North", "A2:A5", "B2:B5", "C2:C5") }),
            OfficeChartType.Stock => ExcelChartDataRange.From(new[] { "C", "D", "B" }.Select(column => new ExcelChartSeriesRange(column, "A2:A5", $"{column}2:{column}5")).ToArray()),
            _ => Ranges(2)
        };
        chart = sheet.AddChart(type, data, new ExcelChartOptions { Title = "Sales", Row = 2, Column = 5 });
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
