using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed class ReportExcelLayoutTests {
    private static readonly XNamespace Xlsx = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace Drawing = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    private static readonly XNamespace DrawingMain = "http://schemas.openxmlformats.org/drawingml/2006/main";

    [Fact]
    public void LayoutOnlyExportPlacesTypedCellsAndLiteralTextOnPreparedPages() {
        var result = Prepare(
            Section(
                Text(0, 0, 60, 12, 27.5m, "F2"),
                Text(0, 12, 75, 12, new DateTime(2024, 1, 2), "MM'/'dd'/'yyyy"),
                Text(75, 0, 26, 12, "=1+2")),
            Section(Text(0, 0, 60, 12, -1.25m, "$#,##0.00;($#,##0.00)"), Text(0, 12, 60, 12, 45.0m)));
        Assert.Equal(2, result.PageCount);

        using var output = new MemoryStream();
        result.SaveAsLayoutXlsx(output);
        Assert.True(output.CanWrite);
        output.Position = 0;
        using var workbook = new ZipArchive(output, ZipArchiveMode.Read);
        XElement manifest = Read(workbook, "xl/workbook.xml");
        Assert.Equal(new[] { "Page 1", "Page 2" }, manifest.Descendants(Xlsx + "sheet").Select(sheet => (string?)sheet.Attribute("name")));

        XElement first = Read(workbook, "xl/worksheets/sheet1.xml");
        XElement second = Read(workbook, "xl/worksheets/sheet2.xml");
        Assert.Equal("B3:C3", (string?)Assert.Single(first.Descendants(Xlsx + "mergeCell")).Attribute("ref"));
        Assert.Equal(6d, (double?)first.Descendants(Xlsx + "row").First().Attribute("ht"));
        Assert.Equal(12d, (double?)first.Descendants(Xlsx + "row").Skip(1).First().Attribute("ht"));
        XElement styles = Read(workbook, "xl/styles.xml");
        AssertNumber(Cell(first, "B2"), 27.5m, styles, "0.00");
        AssertNumber(Cell(first, "B3"), 45293m, styles, "mm/dd/yyyy");
        AssertNumber(Cell(second, "B2"), -1.25m, styles, "$#,##0.00;($#,##0.00)");
        AssertNumber(Cell(second, "B3"), 45.0m, styles, "0.0");
        XElement literal = Cell(first, "D2");
        Assert.Null(literal.Element(Xlsx + "f"));
        Assert.Equal("s", (string?)literal.Attribute("t"));
        int index = (int)literal.Element(Xlsx + "v")!;
        Assert.Equal("=1+2", Read(workbook, "xl/sharedStrings.xml").Elements(Xlsx + "si").ElementAt(index).Value);
    }

    [Fact]
    public void OverlappingTextOnALaterPageLeavesTheExistingWorkbookIntact() {
        ReportSection valid = Section(Text(0, 0, 96, 12, "Previously exported"));
        var result = Prepare(valid, Section(Text(0, 0, 60, 12, "left"), Text(20, 6, 60, 12, "overlap")));
        string directory = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string path = Path.Combine(directory, "report.xlsx");
            Prepare(valid).SaveAsLayoutXlsx(path);
            byte[] expected = File.ReadAllBytes(path);
            var failure = Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(path));
            Assert.Equal("REPORT_XLSX_LAYOUT", failure.Code);
            Assert.Equal("Page 2", failure.Location);
            Assert.Contains("Overlapping textboxes", failure.Message);
            Assert.Equal(expected, File.ReadAllBytes(path));
            Assert.Equal(path, Assert.Single(Directory.GetFiles(directory)));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void LayoutExportPreservesNativeRuleAndPictureGeometry() {
        byte[] png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");
        var result = Prepare(Section(
            new ReportHorizontalRule(new ReportRectangle(4, 9, 60, 0), 0.75),
            new ReportImageItem(new ReportRectangle(7, 12, 12, 18), png)));

        using var output = new MemoryStream();
        result.SaveAsLayoutXlsx(output);
        output.Position = 0;
        using var workbook = new ZipArchive(output, ZipArchiveMode.Read);
        var drawing = Read(workbook, "xl/drawings/drawing1.xml");
        var anchors = drawing.Elements(Drawing + "absoluteAnchor").ToArray();
        Assert.Equal(2, anchors.Length);
        AssertAnchor(anchors[0], 10, 15, 60, 0);
        var shapeProperties = anchors[0].Element(Drawing + "sp")!.Element(Drawing + "spPr")!;
        Assert.Equal("line", (string?)shapeProperties.Element(DrawingMain + "prstGeom")!.Attribute("prst"));
        Assert.Equal(9525L, (long?)shapeProperties.Element(DrawingMain + "ln")!.Attribute("w"));
        AssertAnchor(anchors[1], 13, 18, 12, 18);
        Assert.NotNull(anchors[1].Element(Drawing + "pic"));
        using var payload = Assert.Single(workbook.Entries, entry => entry.FullName.StartsWith("xl/media/", StringComparison.Ordinal)).Open();
        using var copy = new MemoryStream();
        payload.CopyTo(copy);
        Assert.Equal(png, copy.ToArray());
    }

    private static void AssertAnchor(XElement anchor, long x, long y, long width, long height) {
        var position = anchor.Element(Drawing + "pos")!;
        var extent = anchor.Element(Drawing + "ext")!;
        Assert.Equal((x * 12700, y * 12700, width * 12700, height * 12700),
            ((long)position.Attribute("x")!, (long)position.Attribute("y")!, (long)extent.Attribute("cx")!, (long)extent.Attribute("cy")!));
    }

    [Fact]
    public void ABackgroundRuleCannotBecomeAForegroundDrawingOverText() {
        var rule = new ReportHorizontalRule(new ReportRectangle(4, 9.75, 60, 0), 0.75);
        var textbox = Text(4, 10, 60, 12, "Foreground");
        using var rejected = new MemoryStream();
        var failure = Assert.Throws<ReportException>(() => Prepare(Section(rule, textbox)).SaveAsLayoutXlsx(rejected));
        Assert.Equal("REPORT_XLSX_LAYOUT", failure.Code);
        Assert.Contains("floating drawing would cover", failure.Message);
        Assert.Equal(0, rejected.Length);

        using var accepted = new MemoryStream();
        Prepare(Section(textbox, rule)).SaveAsLayoutXlsx(accepted);
        Assert.True(accepted.Length > 0);
    }

    [Fact]
    public void TextThatCannotFitTheAuthoredHeightFailsBeforeWriting() {
        using var output = new MemoryStream();
        var error = Assert.Throws<ReportException>(() => Prepare(Section(Text(0, 0, 60, 1, "Heading"))).SaveAsLayoutXlsx(output));
        Assert.Equal("REPORT_XLSX_LAYOUT", error.Code);
        Assert.Contains("too short", error.Message);
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public void BmpWithAValidHeaderAndNoPixelsFailsBeforeWriting() {
        var header = new byte[54];
        header[0] = (byte)'B';
        header[1] = (byte)'M';
        header[2] = 58;
        header[10] = 54;
        header[14] = 40;
        header[18] = header[22] = header[26] = 1;
        header[28] = 24;
        Assert.True(OfficeImageReader.TryIdentifyByContent(header, null, out _));
        using var output = new MemoryStream();
        var image = new ReportImageItem(new ReportRectangle(4, 8, 18, 18), header);
        var error = Assert.Throws<ReportException>(() => Prepare(Section(image)).SaveAsLayoutXlsx(output));
        Assert.Equal("REPORT_XLSX_LAYOUT", error.Code);
        Assert.Equal("Page 1", error.Location);
        Assert.Contains("invalid or unsupported image payload", error.Message);
        Assert.Equal(0, output.Length);
    }

    private static ReportResult Prepare(params ReportSection[] sections) =>
        new ReportDefinition("LayoutXlsx", Array.Empty<ReportDataset>(), sections, CultureInfo.InvariantCulture)
            .Compile(ReportOutputs.LayoutXlsx).Prepare(new ReportRunOptions()).Run();

    private static ReportSection Section(params ReportItem[] items) =>
        new(120, 48, 6, 6, 6, 6, 36, new[] {
            new ReportPositionedBandItem(new ReportRectangle(0, 0, 108, 36), items)
        });

    private static ReportTextItem Text(double left, double top, double width, double height, object value, string? format = null) =>
        new(new ReportRectangle(left, top, width, height), new[] { new Literal(value) }, 9, numberFormat: format);

    private static XElement Read(ZipArchive workbook, string part) {
        using var stream = workbook.GetEntry(part)!.Open();
        return XElement.Load(stream);
    }

    private static XElement Cell(XElement sheet, string address) =>
        Assert.Single(sheet.Descendants(Xlsx + "c"), cell => (string?)cell.Attribute("r") == address);

    private static void AssertNumber(XElement cell, decimal value, XElement styles, string format) {
        Assert.True((string?)cell.Attribute("t") is null or "n");
        Assert.Equal(value, (decimal)cell.Element(Xlsx + "v")!);
        int styleIndex = (int)cell.Attribute("s")!;
        int numberFormatId = (int)styles.Element(Xlsx + "cellXfs")!.Elements(Xlsx + "xf").ElementAt(styleIndex).Attribute("numFmtId")!;
        if (format == "0.00" && numberFormatId == 2) return;
        XElement definition = Assert.Single(styles.Descendants(Xlsx + "numFmt"),
            entry => (int?)entry.Attribute("numFmtId") == numberFormatId);
        Assert.Equal(format, (string?)definition.Attribute("formatCode"));
    }

    private sealed class Literal(object value) : ReportExpression("Literal") {
        internal override object Evaluate(ReportScope scope, CancellationToken cancellationToken) => value;
    }
}
