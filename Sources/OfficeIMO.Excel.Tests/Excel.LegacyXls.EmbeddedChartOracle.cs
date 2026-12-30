using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelLegacyEmbeddedChartOracleTests {
    private static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";

    [Fact]
    public void BubbleAndLogarithmicChartsMadeByExcelAreRead() {
        string source = Path.Combine(AppContext.BaseDirectory, "Documents", "DesktopEmbeddedCharts", "WorkshopChartLimits.xls");
        using var import = ExcelDocument.LoadLegacyXlsWithReport(source, new LegacyXlsImportOptions {
            ReportUnsupportedContent = true
        });
        Assert.DoesNotContain(import.Workbook.UnsupportedFeatures, feature => feature.Code == "xls-biff-feature-embedded-chart-unprojected");
        using var package = SpreadsheetDocument.Open(new MemoryStream(import.Document.ToBytes()), false);
        XElement[] charts = ReadCharts(package).Values.ToArray();
        Assert.Equal("'Bubble'!$C$1:$C$5", Assert.Single(charts[0].Descendants(C + "bubbleSize")).Value);
        Assert.Equal("10", (string?)Assert.Single(charts[1].Descendants(C + "logBase")).Attribute("val"));
    }

    [Fact]
    public void ChartDetailsSavedByExcelAreRead() {
        using var import = ExcelDocument.LoadLegacyXlsWithReport(Path.Combine(AppContext.BaseDirectory, "Documents", "DesktopEmbeddedCharts", "WorkshopChartDetails.xls"));
        Assert.DoesNotContain(import.Workbook.Diagnostics, item => item.Code.StartsWith("xls-chart-", StringComparison.Ordinal));
        using var package = SpreadsheetDocument.Open(new MemoryStream(import.Document.ToBytes()), false);
        var charts = ReadCharts(package);
        Assert.Equal(8, charts.Count);
        foreach ((string sheet, string element) in new[] { ("Trendline", "trendline"), ("ErrorBars", "errBars"), ("DataTable", "dTable"), ("PointLabel", "dLbl"),
            ("Dates", "dateAx"), ("Column3D", "bar3DChart"), ("Pie3D", "pie3DChart"), ("PieOfPie", "ofPieChart") })
            Assert.Single(charts[sheet].Descendants(C + element));

        // The older records hold the closest of 56 colors and the newer ones the color itself.
        Assert.Equal("E6EAF0", (string?)Assert.Single(charts["Trendline"].Descendants(C + "majorGridlines").Descendants(A + "srgbClr")).Attribute("val"));
        Assert.Equal(new string?[] { "7", "7" }, charts["ErrorBars"].Descendants(C + "marker").Elements(C + "size").Select(size => (string?)size.Attribute("val")));
    }

    [Fact]
    public void AChartThatStartsBesideTheSheetIsLeftOutAlone() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.CellValue(1, 1, "Name");
        sheet.CellValue(1, 2, "Value");
        sheet.CellValue(2, 1, "One");
        sheet.CellValue(2, 2, 1);
        sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B2", new ExcelChartOptions { Row = 4, Column = 2 });
        using var saved = new MemoryStream();
        source.Save(saved, ExcelFileFormat.Xls);
        byte[] bytes = saved.ToArray();
        // The start column follows the header of the client anchor record and its flags.
        int anchor = bytes.AsSpan().IndexOf(new byte[] { 0x00, 0x00, 0x10, 0xF0, 0x12, 0x00, 0x00, 0x00 });
        Assert.True(anchor > 0);
        bytes[anchor + 10] = bytes[anchor + 11] = 0xFF;

        using var import = ExcelDocument.LoadLegacyXlsWithReport(new MemoryStream(bytes), new LegacyXlsImportOptions { ReportUnsupportedContent = true });
        Assert.Equal("One", import.Document.Sheets[0].Cell(2, 1).GetValue<string>());
        Assert.Empty(import.Document.Sheets[0].Charts);
        Assert.Contains(import.Workbook.UnsupportedFeatures, feature => feature.Code == "xls-biff-feature-embedded-chart-unprojected");
    }

    [Fact]
    public void StrictConversionPreservesTheWorksheetChartMeaningObservedByExcel() {
        string fixtures = Path.Combine(AppContext.BaseDirectory, "Documents", "DesktopEmbeddedCharts");
        using var oracle = SpreadsheetDocument.Open(Path.Combine(fixtures, "WorkshopCharts.xlsx"), false);
        string destination = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            var conversion = ExcelDocument.Convert(Path.Combine(fixtures, "WorkshopCharts.xls"), destination);
            Assert.False(conversion.HasLoss);
            using var converted = SpreadsheetDocument.Open(destination, false);
            var expected = ReadCharts(oracle);
            var actual = ReadCharts(converted);
            Assert.Equal(7, expected.Count);
            Assert.Equal(expected.Keys, actual.Keys);

            foreach (string sheet in expected.Keys) {
                XElement reference = expected[sheet];
                XElement candidate = actual[sheet];
                Assert.Equal(Title(reference), Title(candidate));
                Assert.Equal(Val(reference, "legendPos"), Val(candidate, "legendPos"));
                Assert.Equal(Anchor(oracle, sheet), Anchor(converted, sheet));
                Assert.Equal(Val(reference, "plotVisOnly") ?? "1", Val(candidate, "plotVisOnly") ?? "1");
                Assert.Equal(Val(reference, "dispBlanksAs") ?? "gap", Val(candidate, "dispBlanksAs") ?? "gap");
                Assert.Equal(Series(reference), Series(candidate));
                Assert.Equal(LayerTypes(reference), LayerTypes(candidate));
                Assert.Equal(AxisIdsPerLayer(reference), AxisIdsPerLayer(candidate));
                Assert.Equal(Layers(reference).SelectMany(layer => layer.Elements(C + "axId")).Select(id => (string?)id.Attribute("val")).Distinct().Count(),
                    Layers(candidate).SelectMany(layer => layer.Elements(C + "axId")).Select(id => (string?)id.Attribute("val")).Distinct().Count());
                Assert.Equal(Axes(reference), Axes(candidate));
                if (sheet is "Line" or "Combination")
                    Assert.Equal(LineMarkers(reference), LineMarkers(candidate));
                if (sheet == "Scatter")
                    Assert.Equal(ScatterWithoutLines(reference), ScatterWithoutLines(candidate));

                if (sheet is "Column" or "Bar") {
                    Assert.Equal(Val(reference, "max"), Val(candidate, "max"));
                    Assert.Equal(Val(reference, "min"), Val(candidate, "min"));
                    Assert.Equal(Val(reference, "majorUnit"), Val(candidate, "majorUnit"));
                    Assert.Equal(Val(reference, "gapWidth"), Val(candidate, "gapWidth"));
                    Assert.Equal(SeriesColor(reference), SeriesColor(candidate));
                    Assert.Equal(reference.Descendants(C + "numCache").First().Descendants(C + "v").Select(value => value.Value),
                        candidate.Descendants(C + "numCache").First().Descendants(C + "v").Select(value => value.Value));
                }
            }

            using var projected = ExcelDocument.Load(destination);
            ExcelChart chart = Assert.Single(projected.Sheets.Single(sheet => sheet.Name == "Column").Charts);
            chart.SetTitle("Edited chart");
            Assert.Equal("Edited chart", chart.Title);
        } finally {
            File.Delete(destination);
        }
    }

    private static Dictionary<string, XElement> ReadCharts(SpreadsheetDocument document) {
        WorkbookPart workbook = document.WorkbookPart!;
        return workbook.Workbook.Sheets!.Elements<Sheet>().ToDictionary(sheet => sheet.Name!.Value!, sheet => {
            var part = (WorksheetPart)workbook.GetPartById(sheet.Id!.Value!);
            var drawing = Assert.IsType<DrawingsPart>(part.DrawingsPart);
            using Stream stream = Assert.Single(drawing.ChartParts).GetStream(FileMode.Open, FileAccess.Read);
            return XElement.Load(stream).Element(C + "chart")!;
        });
    }

    private static string Title(XElement chart) =>
        string.Concat(chart.Element(C + "title")?.Descendants(A + "t").Select(text => text.Value) ?? Array.Empty<string>());

    private static string[] Anchor(SpreadsheetDocument document, string name) {
        WorkbookPart workbook = document.WorkbookPart!;
        var sheet = Assert.Single(workbook.Workbook.Sheets!.Elements<Sheet>(), sheet => sheet.Name?.Value == name);
        var part = (WorksheetPart)workbook.GetPartById(sheet.Id!.Value!);
        using Stream stream = part.DrawingsPart!.GetStream(FileMode.Open, FileAccess.Read);
        return Assert.Single(XElement.Load(stream).Descendants(Xdr + "from")).Elements()
            .Select(element => element.Value).ToArray();
    }

    private static string? Val(XElement chart, string name) =>
        (string?)chart.Descendants(C + name).FirstOrDefault()?.Attribute("val");

    private static string? SeriesColor(XElement chart) =>
        (string?)chart.Descendants(C + "ser").First().Element(C + "spPr")?.Descendants(A + "srgbClr").FirstOrDefault()?.Attribute("val");

    private static IEnumerable<XElement> Layers(XElement chart) =>
        chart.Element(C + "plotArea")!.Elements().Where(element => element.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal));

    private static string[] LayerTypes(XElement chart) => Layers(chart)
        .Select(layer => $"{layer.Name.LocalName}/{Val(layer, "barDir")}/{Val(layer, "grouping")}").ToArray();

    private static string[] Series(XElement chart) => Layers(chart).SelectMany(layer => layer.Elements(C + "ser"))
        .OrderBy(series => (int)series.Element(C + "idx")!.Attribute("val")!)
        .Select(series => string.Join("|", series.Descendants(C + "f").Select(formula => formula.Value.Replace("'", "")))).ToArray();

    // Which axes show, with their gridlines, tick marks, labels and crossings.
    private static string[] Axes(XElement chart) => chart.Element(C + "plotArea")!.Elements().Where(element => element.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal))
        .Select(axis => string.Join("|", new[] { axis.Name.LocalName, axis.Element(C + "majorGridlines") != null ? "gridlines" : "plain" }
            .Concat(new[] { "delete", "majorTickMark", "minorTickMark", "tickLblPos", "crosses" }.Select(name => name + "=" + (string?)axis.Element(C + name)?.Attribute("val"))))).ToArray();

    private static int[] AxisIdsPerLayer(XElement chart) => Layers(chart)
        .Select(layer => layer.Elements(C + "axId").Count()).ToArray();

    private static IEnumerable<string?> LineMarkers(XElement chart) =>
        Layers(chart).Where(layer => layer.Name == C + "lineChart").SelectMany(layer => layer.Elements(C + "ser"))
            .Select(series => Val(series, "symbol"));

    private static IEnumerable<bool> ScatterWithoutLines(XElement chart) =>
        Layers(chart).Where(layer => layer.Name == C + "scatterChart").SelectMany(layer => layer.Elements(C + "ser"))
            .Select(series => series.Element(C + "spPr")?.Element(A + "ln")?.Element(A + "noFill") != null);
}
