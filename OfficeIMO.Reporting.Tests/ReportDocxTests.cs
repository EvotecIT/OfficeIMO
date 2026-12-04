using System.Data;
using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;
using OfficeIMO.Reporting.Word;

namespace OfficeIMO.Reporting.Tests;

public sealed class ReportDocxTests {
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly byte[] TestPng = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");

    [Theory]
    [InlineData(ReportOutputs.Docx, 0)]
    [InlineData(ReportOutputs.Docx | ReportOutputs.Pdf, 1)]
    public void DocxPreservesNestedRdlTablesAndScopedTotals(ReportOutputs outputs, int pages) {
        using var source = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Fixtures", "RegionalSales.rdlc"));
        using var records = new DataTable();
        records.Columns.Add("Region", typeof(string));
        records.Columns.Add("Amount", typeof(decimal));
        records.Rows.Add("North", 10m);
        records.Rows.Add("South", 7.5m);
        records.Rows.Add("North", 27.5m);
        var result = RdlReport.Load(source).Compile(outputs).Prepare(new ReportRunOptions {
            Data = { ["Sales"] = records }
        }).Run();

        using var output = new MemoryStream();
        var conversion = result.SaveAsDocx(output);
        Assert.Equal(pages, result.PageCount);
        Assert.Equal(0, output.Position);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "REPORT_DOCX_LAYOUT"
            && diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        using var zip = new ZipArchive(output, ZipArchiveMode.Read, leaveOpen: true);
        var body = ReadPart(zip, "word/document.xml").Root!.Element(W + "body")!;
        var paper = body.Element(W + "sectPr")!.Element(W + "pgSz")!;
        Assert.Equal("12240", (string?)paper.Attribute(W + "w"));
        Assert.Equal("15840", (string?)paper.Attribute(W + "h"));
        var table = Assert.Single(body.Elements(W + "tbl"));
        var rows = table.Elements(W + "tr").Select(row => Assert.Single(row.Elements(W + "tc"))).ToArray();
        Assert.Equal("4320", (string?)table.Element(W + "tblGrid")!.Element(W + "gridCol")!.Attribute(W + "w"));
        Assert.Collection(rows,
            cell => Assert.Equal("North", Text(cell)),
            cell => Assert.Equal("37.5", Text(Assert.Single(cell.Elements(W + "tbl")))),
            cell => Assert.Equal("South", Text(cell)),
            cell => Assert.Equal("7.5", Text(Assert.Single(cell.Elements(W + "tbl")))));
        Assert.Contains(body.Elements(W + "p"), paragraph => Text(paragraph) == "Grand total 45.0");
    }

    [Fact]
    public void DocxKeepsPicturesEditableRunsAndSectionSettingsAfterExplicitlyAllowedPageLoss() {
        var style = new ReportTextAppearance(Italic: true, TextRgb: 0xFF0000, BackgroundRgb: 0xFFFFCC, Frame: true, Shadow: false) {
            FontFamily = "Arial"
        };
        var text = new ReportTextItem(new ReportRectangle(0, 0, 120, 22), new[] { new Literal(" Zażółć\t{42}\r\nLast ") },
            9, bold: true, decoration: new ReportTextDecoration(true, ReportLineStyle.None, ReportLineStyle.None), appearance: style);
        var image = new ReportImageItem(new ReportRectangle(0, 25, 32, 16), TestPng);
        var page = new ReportTextItem(new ReportRectangle(0, 0, 60, 10), new[] { new Literal("Page 1 of 1", dependsOnPage: true) }, 8);
        var pageBands = new ReportPageBands(Array.Empty<ReportItem>(), Array.Empty<ReportItem>(), new[] { page }, RequiresPageScope: true);
        var first = new ReportSection(200, 80, 5, 6, 8, 10, 52, new ReportItem[] { text, image });
        var second = new ReportSection(200, 300, 12, 14, 16, 18, 30, new[] { Paragraph("Second section") }, pageBands);
        var result = Definition(first, second).Compile(ReportOutputs.Docx).Prepare(new ReportRunOptions()).Run();
        string folder = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"))).FullName;
        try {
            string path = Path.Combine(folder, "report.docx");
            File.WriteAllText(path, "Existing document");
            var failure = Assert.Throws<OfficeConversionException>(() => result.SaveAsDocx(path));
            Assert.Contains(failure.Report.Diagnostics, diagnostic => diagnostic.Code == "REPORT_DOCX_PAGE_FIELDS"
                && diagnostic.Location == "Section 2" && diagnostic.LossKind == OfficeConversionLossKind.Omission);
            Assert.Equal("Existing document", File.ReadAllText(path));
            Assert.Equal(path, Assert.Single(Directory.GetFiles(folder)));

            var report = result.SaveAsDocx(path, OfficeConversionLossPolicy.Allow);
            Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "REPORT_DOCX_DECORATION");
            using var zip = ZipFile.OpenRead(path);
            var body = ReadPart(zip, "word/document.xml").Root!.Element(W + "body")!;
            var run = Assert.Single(body.Descendants(W + "r"), item => item.Element(W + "tab") is not null);
            Assert.Equal(new[] { "rPr", "t", "tab", "t", "br", "t" }, run.Elements().Select(item => item.Name.LocalName));
            Assert.Equal(new[] { " Zażółć", "{42}", "Last " }, run.Elements(W + "t").Select(item => item.Value));
            Assert.All(run.Elements(W + "t"), item => Assert.Equal("preserve", (string?)item.Attribute(XNamespace.Xml + "space")));
            var styleElement = run.Element(W + "rPr")!;
            Assert.NotNull(styleElement.Element(W + "b"));
            Assert.NotNull(styleElement.Element(W + "i"));
            Assert.Equal("18", (string?)styleElement.Element(W + "sz")!.Attribute(W + "val"));
            Assert.Equal("FF0000", (string?)styleElement.Element(W + "color")!.Attribute(W + "val"));
            Assert.Equal("FFFFCC", (string?)styleElement.Element(W + "shd")!.Attribute(W + "fill"));
            Assert.Equal("single", (string?)styleElement.Element(W + "u")!.Attribute(W + "val"));

            var sectionBreak = Assert.Single(body.Descendants(W + "pPr"), item => item.Element(W + "sectPr") is not null);
            var landscape = sectionBreak.Element(W + "sectPr")!;
            Assert.Equal("landscape", (string?)landscape.Element(W + "pgSz")!.Attribute(W + "orient"));
            Assert.Equal("120", (string?)landscape.Element(W + "pgMar")!.Attribute(W + "top"));
            Assert.Equal("6000", (string?)body.Element(W + "sectPr")!.Element(W + "pgSz")!.Attribute(W + "h"));
            Assert.Contains("Second section", Text(body));
            Assert.DoesNotContain("Page 1 of 1", Text(body));

            XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            var extent = Assert.Single(body.Descendants(wp + "extent"));
            Assert.Equal("406400", (string?)extent.Attribute("cx"));
            Assert.Equal("203200", (string?)extent.Attribute("cy"));
            var embedded = Assert.Single(body.Descendants(a + "blip")).Attribute(r + "embed")!.Value;
            var relationships = ReadPart(zip, "word/_rels/document.xml.rels").Root!;
            var relation = Assert.Single(relationships.Elements(), item => (string?)item.Attribute("Id") == embedded);
            string target = relation.Attribute("Target")!.Value;
            using var picturePart = zip.GetEntry("word/" + target)!.Open();
            using var pictureBytes = new MemoryStream();
            picturePart.CopyTo(pictureBytes);
            Assert.Equal(TestPng, pictureBytes.ToArray());
        } finally {
            Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public void DocxRetainsPositionedDetailsAndSeparatesNestedTablesAfterOmittingARule() {
        using var records = new DataTable();
        records.Columns.Add("Id", typeof(int));
        records.Columns.Add("Name", typeof(string));
        records.Rows.Add(42, "First");
        records.Rows.Add(73, DBNull.Value);
        var dataset = new ReportDataset("Rows", new Dictionary<string, string> { ["Id"] = "Id", ["Name"] = "Name" });
        var fields = new[] {
            new ReportTextItem(new ReportRectangle(4, 0, 40, 9), new[] { new Field("Id") }, 8, flowLabel: "Id"),
            new ReportTextItem(new ReportRectangle(49, 0.75, 74, 9), new[] { new Field("Name") }, 8, flowLabel: "Name")
        };
        var band = new ReportPositionedBandItem(new ReportRectangle(0, 0, 190, 10), fields, "Rows");
        var rule = new ReportHorizontalRule(new ReportRectangle(0, 11, 40, 0), 1);
        var inner = Table("Inner", 0, Paragraph(""), Paragraph("Leaf"));
        var nested = Table("Outer", 12, Table("Middle", 0, inner));
        var section = new ReportSection(200, 80, 5, 5, 5, 5, 50, new ReportItem[] { band, rule, nested });
        var definition = new ReportDefinition("Rows", new[] { dataset }, new[] { section }, CultureInfo.InvariantCulture);
        var result = definition.Compile(ReportOutputs.Docx).Prepare(new ReportRunOptions { Data = { ["Rows"] = records } }).Run();
        using var output = new MemoryStream();
        result.SaveAsDocx(output, OfficeConversionLossPolicy.Allow);
        using var zip = new ZipArchive(output, ZipArchiveMode.Read);
        var body = ReadPart(zip, "word/document.xml").Root!.Element(W + "body")!;
        Assert.Equal(new[] { "tbl", "p", "tbl", "sectPr" }, body.Elements().Select(node => node.Name.LocalName));
        var tables = body.Elements(W + "tbl").ToArray();
        var detailRows = tables[0].Elements(W + "tr").ToArray();
        Assert.NotNull(detailRows[0].Element(W + "trPr")!.Element(W + "tblHeader"));
        Assert.Equal(new[] { "880", "1580" }, tables[0].Element(W + "tblGrid")!.Elements(W + "gridCol")
            .Select(column => (string?)column.Attribute(W + "w")));
        Assert.Equal(new[] { "Id", "Name", "42", "First", "73", "" }, detailRows.SelectMany(row => row.Elements(W + "tc")).Select(Text));
        var middleCell = Cell(tables[1]);
        var innerCell = Cell(Assert.Single(middleCell.Elements(W + "tbl")));
        var innerTable = Assert.Single(innerCell.Elements(W + "tbl"));
        Assert.Equal(new[] { "", "Leaf" }, innerTable.Element(W + "tr")!.Elements(W + "tc").Select(Text));
        Assert.Equal(W + "p", innerCell.Elements().Last().Name);
    }

    [Fact]
    public void DocxEnforcesTheWordRowLimitBeforeReplacingTheDestination() {
        using var output = new MemoryStream();
        Run(63).SaveAsDocx(output);
        using (var zip = new ZipArchive(output, ZipArchiveMode.Read, leaveOpen: true)) {
            var row = Assert.Single(ReadPart(zip, "word/document.xml").Descendants(W + "tr"));
            var cells = row.Elements(W + "tc").ToArray();
            Assert.Equal(63, cells.Length);
            Assert.Equal("Z", Text(cells[62]));
        }
        byte[] existing = output.ToArray();
        var error = Assert.Throws<ReportException>(() => Run(64).SaveAsDocx(output));
        Assert.Equal("REPORT_DOCX_TABLE_COLUMNS", error.Code);
        Assert.Equal(existing, output.ToArray());

        static ReportResult Run(int columns) {
            var contents = Enumerable.Range(1, columns).Select(index => new ReportTextItem(
                new ReportRectangle(0, 0, 9, 10), new[] { new Literal(index == 63 ? "Z" : "") }, 8)).ToArray();
            var table = new ReportTableItem(new ReportRectangle(0, 0, 640, 10), "Wide", null, contents.Select(_ => 10d).ToArray(),
                new[] { new ReportTableRow(10, contents) }, new[] { new ReportRowGroup(null, null, Array.Empty<ReportRowGroup>()) });
            var section = new ReportSection(700, 800, 5, 5, 5, 5, 50, new[] { table });
            return Definition(section).Compile(ReportOutputs.Docx).Prepare(new ReportRunOptions()).Run();
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void DocxEnforcesTheWordPaperLimitBeforeReplacingTheDestination(bool wide) {
        using var output = new MemoryStream();
        Run(22 * 72).SaveAsDocx(output);
        using (var zip = new ZipArchive(output, ZipArchiveMode.Read, leaveOpen: true)) {
            var size = Assert.Single(ReadPart(zip, "word/document.xml").Descendants(W + "pgSz"));
            Assert.Equal("31680", (string?)size.Attribute(W + (wide ? "w" : "h")));
        }
        byte[] existing = output.ToArray();
        var error = Assert.Throws<ReportException>(() => Run(22 * 72 + 1).SaveAsDocx(output));
        Assert.Equal("REPORT_DOCX_GEOMETRY", error.Code);
        Assert.Equal(existing, output.ToArray());

        ReportResult Run(double size) {
            var section = new ReportSection(wide ? size : 612, wide ? 792 : size, 10, 10, 10, 10, 20,
                new[] { Paragraph("Large paper") });
            return Definition(section).Compile(ReportOutputs.Docx).Prepare(new ReportRunOptions()).Run();
        }
    }

    [Fact]
    public void DocxRejectsUnrepresentableFontAndPictureSizesBeforeReplacingTheDestination() {
        using var output = new MemoryStream();
        RunReports(new ReportTextItem(new ReportRectangle(0, 0, 40, 10), new[] { new Literal("Minimum size") }, 1))
            .SaveAsDocx(output);
        using (var zip = new ZipArchive(output, ZipArchiveMode.Read, leaveOpen: true)) {
            var size = Assert.Single(ReadPart(zip, "word/document.xml").Descendants(W + "sz"));
            Assert.Equal("2", (string?)size.Attribute(W + "val"));
        }
        byte[] existing = output.ToArray();
        var small = new ReportTextItem(new ReportRectangle(0, 0, 40, 10), new[] { new Literal("Unsupported size") }, 0.5);
        var tooTall = new ReportImageItem(new ReportRectangle(0, 0, 10, 170_000), TestPng);
        Assert.Equal("REPORT_DOCX_FONT", Assert.Throws<ReportException>(() => RunReports(small).SaveAsDocx(output)).Code);
        Assert.Equal(existing, output.ToArray());
        Assert.Equal("REPORT_DOCX_GEOMETRY", Assert.Throws<ReportException>(() => RunReports(tooTall).SaveAsDocx(output)).Code);
        Assert.Equal(existing, output.ToArray());

        static ReportResult RunReports(ReportItem item) {
            var section = new ReportSection(200, 300, 10, 10, 10, 10, 20, new[] { item });
            return Definition(section).Compile(ReportOutputs.Docx).Prepare(new ReportRunOptions()).Run();
        }
    }

    [Fact]
    public void DocxRetainsExistingStreamWhenCancelledOrSerializationExceedsTheWorkLimit() {
        var section = new ReportSection(200, 300, 10, 10, 10, 10, 20, new[] { Paragraph("Short text") });
        var plan = Definition(section).Compile(ReportOutputs.Docx);
        var ample = plan.Prepare(new ReportRunOptions()).Run();
        var bounded = plan.Prepare(new ReportRunOptions { MaxWork = 512 }).Run();
        using var output = new MemoryStream();
        ample.SaveAsDocx(output);
        byte[] existing = output.ToArray();
        Assert.Equal("REPORT_WORK_LIMIT", Assert.Throws<ReportException>(() => bounded.SaveAsDocx(output)).Code);
        Assert.Equal(existing, output.ToArray());
        Assert.Throws<OperationCanceledException>(() => ample.SaveAsDocx(output, cancellationToken: new CancellationToken(true)));
        Assert.Equal(existing, output.ToArray());
    }

    private static XDocument ReadPart(ZipArchive zip, string name) {
        using var part = zip.GetEntry(name)!.Open();
        return XDocument.Load(part);
    }

    private static string Text(XElement node) => string.Concat(node.Descendants(W + "t").Select(text => text.Value));

    private static XElement Cell(XElement table) => Assert.Single(Assert.Single(table.Elements(W + "tr")).Elements(W + "tc"));

    private static ReportTextItem Paragraph(string value) =>
        new(new ReportRectangle(0, 0, 40, 10), new[] { new Literal(value) }, 8);

    private static ReportTableItem Table(string name, double top, params ReportItem[] items) =>
        new(new ReportRectangle(0, top, 80, 10), name, null, items.Select(_ => 80d / items.Length).ToArray(),
            new[] { new ReportTableRow(10, items) }, new[] { new ReportRowGroup(null, null, Array.Empty<ReportRowGroup>()) });

    private static ReportDefinition Definition(params ReportSection[] sections) =>
        new("Positioned", Array.Empty<ReportDataset>(), sections, CultureInfo.InvariantCulture);

    private sealed class Literal(string value, bool dependsOnPage = false) : ReportExpression("Literal") {
        internal override bool DependsOnPage => dependsOnPage;
        internal override object Evaluate(ReportScope scope, CancellationToken cancellationToken) => value;
    }

    private sealed class Field(string name) : ReportExpression(name) {
        internal override object? Evaluate(ReportScope scope, CancellationToken cancellationToken) => ReportScope.Field(scope.Rows[0], Source);
    }
}
