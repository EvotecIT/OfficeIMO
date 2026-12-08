using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;
using OfficeIMO.Rtf;

namespace OfficeIMO.Reporting.Tests;

public sealed class ReportRtfTests {
    [Theory]
    [InlineData(ReportOutputs.Rtf, 0)]
    [InlineData(ReportOutputs.Rtf | ReportOutputs.Pdf, 1)]
    public void RtfRetainsEditableNestedTablesAndEnclosingAggregates(ReportOutputs outputs, int pages) {
        using var source = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Fixtures", "RegionalSales.rdlc"));
        using var records = new DataTable();
        records.Columns.Add("Region", typeof(string));
        records.Columns.Add("Amount", typeof(decimal));
        records.Rows.Add("North", 10m);
        records.Rows.Add("South", 7.5m);
        records.Rows.Add("North", 27.5m);
        var result = RdlReport.Load(source).Compile(outputs).Prepare(new ReportRunOptions {
            Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Sales"] = records }
        }).Run();

        using var artifact = new MemoryStream();
        var conversion = result.SaveAsRtf(artifact);
        Assert.True(artifact.CanWrite);
        Assert.Equal(pages, result.PageCount);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "REPORT_RTF_LAYOUT"
            && diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        artifact.Position = 0;
        var document = RtfDocument.Load(artifact).Document;
        Assert.Equal(12240, document.PageSetup.PaperWidthTwips);
        Assert.Equal(15840, document.PageSetup.PaperHeightTwips);
        Assert.Equal("Arial", Assert.Single(document.Fonts, font => font.Id == document.Settings.DefaultFontId).Name);

        var table = Assert.Single(document.Blocks.OfType<RtfTable>());
        var cells = table.Rows.Select(row => Assert.Single(row.Cells)).ToArray();
        Assert.Equal(4, cells.Length);
        Assert.All(cells, cell => Assert.Equal(4320, cell.RightBoundaryTwips));
        Assert.Equal("North", Assert.Single(Assert.Single(cells[0].Blocks.OfType<RtfParagraph>()).Runs).Text);
        Assert.Equal("South", Assert.Single(Assert.Single(cells[2].Blocks.OfType<RtfParagraph>()).Runs).Text);
        var nested = new[] { cells[1], cells[3] }.Select(cell => Assert.Single(cell.Blocks.OfType<RtfTable>()));
        Assert.Equal(new[] { "37.5", "7.5" }, nested.Select(inner =>
            Assert.Single(Assert.Single(Assert.Single(Assert.Single(inner.Rows).Cells).Blocks.OfType<RtfParagraph>()).Runs).Text));
        Assert.Contains(document.Blocks.OfType<RtfParagraph>(), paragraph => string.Concat(paragraph.Runs.Select(run => run.Text)) == "Grand total 45.0");
    }

    [Fact]
    public void RtfKeepsEditableTextColorsAndPicturesAndReportsPageLoss() {
        var style = new ReportTextAppearance(Italic: true, TextRgb: 0xFF0000, BackgroundRgb: 0xFFFFCC, Frame: true, Shadow: false) {
            FontFamily = "Arial"
        };
        var text = new ReportTextItem(new ReportRectangle(0, 0, 130, 12), new[] { new Literal("Zażółć {42}") },
            9, bold: true, decoration: new ReportTextDecoration(true, ReportLineStyle.None, ReportLineStyle.None),
            appearance: style, flowLabel: "Amount");
        var page = new ReportTextItem(new ReportRectangle(0, 0, 60, 10), new[] { new Literal("Page 1 of 1", dependsOnPage: true) }, 8);
        byte[] png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");
        var picture = new ReportImageItem(new ReportRectangle(0, 20, 32, 16), png);
        var bands = new ReportPageBands(Array.Empty<ReportItem>(), Array.Empty<ReportItem>(), new[] { page }, RequiresPageScope: true);
        var section = Section(new ReportItem[] { text, picture }, bands);
        var result = Definition(section).Compile(ReportOutputs.Rtf).Prepare(new ReportRunOptions()).Run();
        using var rejected = new MemoryStream();
        var blocked = Assert.Throws<OfficeConversionException>(() => result.SaveAsRtf(rejected));
        Assert.Equal(0, rejected.Length);
        Assert.Contains(blocked.Report.Diagnostics, diagnostic => diagnostic.Code == "REPORT_RTF_PAGE_FIELDS");
        using var artifact = new MemoryStream();
        var conversion = result.SaveAsRtf(artifact, OfficeConversionLossPolicy.Allow);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "REPORT_RTF_PAGE_FIELDS"
            && diagnostic.Location == "Section 1" && diagnostic.LossKind == OfficeConversionLossKind.Omission);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "REPORT_RTF_DECORATION");
        artifact.Position = 0;
        var document = RtfDocument.Load(artifact).Document;
        var runs = document.Blocks.OfType<RtfParagraph>().SelectMany(paragraph => paragraph.Runs).ToArray();
        Assert.Equal("Amount: Zażółć {42}", string.Concat(runs.Select(run => run.Text)));
        var value = runs.Where(run => run.Italic).ToArray();
        Assert.Equal("Zażółć {42}", string.Concat(value.Select(run => run.Text)));
        Assert.All(value, run => {
            Assert.True(run.Bold && run.Underline);
            Assert.Equal(9, run.FontSize);
            Assert.Equal("Arial", Assert.Single(document.Fonts, font => font.Id == run.FontId).Name);
            Assert.Equal("#FF0000", document.Colors[run.ForegroundColorIndex!.Value - 1].ToString());
            Assert.Equal("#FFFFCC", document.Colors[run.HighlightColorIndex!.Value - 1].ToString());
        });
        var image = Assert.Single(document.Blocks.OfType<RtfImage>());
        Assert.Equal(640, image.DesiredWidthTwips);
        Assert.Equal(320, image.DesiredHeightTwips);
        Assert.Equal(png, image.Data);
    }

    [Fact]
    public void RtfProjectsAlignedDetailFieldsAsOneEditableTableWithBlankCells() {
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
        var definition = new ReportDefinition("Rows", new[] { dataset }, new[] { Section(new[] { band }) }, CultureInfo.InvariantCulture);
        var result = definition.Compile(ReportOutputs.Rtf).Prepare(new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Rows"] = records } }).Run();
        using var artifact = new MemoryStream();
        var conversion = result.SaveAsRtf(artifact);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "REPORT_RTF_DETAIL_TABLE");
        artifact.Position = 0;
        var table = Assert.Single(RtfDocument.Load(artifact).Document.Blocks.OfType<RtfTable>());
        Assert.Equal(3, table.Rows.Count);
        Assert.True(table.Rows[0].RepeatHeader);
        Assert.All(table.Rows, row => Assert.Equal(new int?[] { 880, 2460 }, row.Cells.Select(cell => cell.RightBoundaryTwips)));
        Assert.Equal(new[] { "Id", "Name", "42", "First", "73", "" }, table.Rows.SelectMany(row => row.Cells)
            .Select(cell => string.Concat(cell.Paragraphs.SelectMany(paragraph => paragraph.Runs).Select(run => run.Text))));
    }

    [Fact]
    public void RtfSeparatesAdjacentTablesAndKeepsTableOnlyIntermediateCells() {
        var leaf = new ReportTextItem(new ReportRectangle(0, 0, 40, 10), new[] { new Literal("Leaf") }, 8);
        var empty = new ReportTextItem(new ReportRectangle(0, 0, 40, 10), new[] { new Literal("") }, 8);
        var last = new ReportTextItem(new ReportRectangle(0, 0, 40, 10), new[] { new Literal("Last") }, 8);
        var nested = Table("Outer", 0, Table("Middle", 0, Table("Inner", 0, empty, leaf)));
        var rule = new ReportHorizontalRule(new ReportRectangle(0, 11, 40, 0), 1);
        var result = Definition(Section(new ReportItem[] { nested, rule, Table("Other", 12, last) }))
            .Compile(ReportOutputs.Rtf).Prepare(new ReportRunOptions()).Run();
        using var artifact = new MemoryStream();
        result.SaveAsRtf(artifact, OfficeConversionLossPolicy.Allow);
        artifact.Position = 0;
        var tables = RtfDocument.Load(artifact).Document.Blocks.OfType<RtfTable>().ToArray();
        Assert.Equal(2, tables.Length);
        var middle = Assert.Single(TableCell(tables[0]).Blocks.OfType<RtfTable>());
        var inner = Assert.Single(TableCell(middle).Blocks.OfType<RtfTable>());
        var cells = Assert.Single(inner.Rows).Cells;
        Assert.Equal(new[] { "", "Leaf" }, cells.Select(cell => string.Concat(cell.Paragraphs.Select(paragraph => paragraph.ToPlainText()))));
        Assert.Equal("Last", Assert.Single(TableCell(tables[1]).Paragraphs).ToPlainText());
    }

    [Fact]
    public void RtfRejectsEncodedTextBeyondTheWorkLimitBeforeWriting() {
        var text = new ReportTextItem(new ReportRectangle(0, 0, 90, 10), new[] { new Literal(new string('é', 1000)) }, 8);
        var result = Definition(Section(new ReportItem[] { text })).Compile(ReportOutputs.Rtf)
            .Prepare(new ReportRunOptions { MaxWork = 1100 }).Run();
        using var artifact = new MemoryStream();
        var error = Assert.Throws<ReportException>(() => result.SaveAsRtf(artifact));
        Assert.Equal("REPORT_WORK_LIMIT", error.Code);
        Assert.Equal(0, artifact.Length);
    }

    [Fact]
    public void RtfReportsAStandaloneTooltipAsOmittedAndKeepsHyperlinkScreenTips() {
        var hint = new ReportTextItem(new ReportRectangle(0, 0, 100, 10), new[] { new Literal("Hinted") }, 8) { ToolTip = "Hover text" };
        var link = new ReportTextItem(new ReportRectangle(0, 12, 100, 10), new[] { new Literal("Linked") }, 8) {
            ToolTip = "Screen tip", Hyperlink = "https://example.test/"
        };
        var standalone = Definition(Section(new ReportItem[] { hint })).Compile(ReportOutputs.Rtf).Prepare(new ReportRunOptions()).Run();
        using var rejected = new MemoryStream();
        var blocked = Assert.Throws<OfficeConversionException>(() => standalone.SaveAsRtf(rejected));
        Assert.Contains(blocked.Report.Diagnostics, diagnostic => diagnostic.Code == "REPORT_RTF_TOOLTIPS"
            && diagnostic.LossKind == OfficeConversionLossKind.Omission);
        Assert.Equal(0, rejected.Length);
        Assert.Contains(standalone.SaveAsRtf(rejected, OfficeConversionLossPolicy.Allow).Diagnostics,
            diagnostic => diagnostic.Code == "REPORT_RTF_TOOLTIPS");

        var linked = Definition(Section(new ReportItem[] { link })).Compile(ReportOutputs.Rtf).Prepare(new ReportRunOptions()).Run();
        using var artifact = new MemoryStream();
        Assert.DoesNotContain(linked.SaveAsRtf(artifact).Diagnostics, diagnostic => diagnostic.Code == "REPORT_RTF_TOOLTIPS");
        Assert.Contains("Screen tip", System.Text.Encoding.ASCII.GetString(artifact.ToArray()), StringComparison.Ordinal);
    }

    [Fact]
    public void RtfReplacesTheContentsOfAReusedSeekableStream() {
        var text = new ReportTextItem(new ReportRectangle(0, 0, 100, 10), new[] { new Literal("Short") }, 8);
        var result = Definition(Section(new ReportItem[] { text })).Compile(ReportOutputs.Rtf).Prepare(new ReportRunOptions()).Run();
        using var expected = new MemoryStream();
        result.SaveAsRtf(expected);

        using var reused = new MemoryStream();
        reused.Write(new byte[expected.Length * 2], 0, (int)expected.Length * 2);
        result.SaveAsRtf(reused);

        Assert.Equal(0, reused.Position);
        Assert.Equal(expected.ToArray(), reused.ToArray());
    }

    [Fact]
    public void RtfPreservesAnExistingPathWhenALaterPictureIsInvalid() {
        var first = new ReportTextItem(new ReportRectangle(0, 0, 100, 10), new[] { new Literal("First section") }, 8);
        var invalid = new ReportImageItem(new ReportRectangle(0, 0, 10, 10), new byte[] { 137, 80, 78, 71 });
        var result = Definition(Section(new ReportItem[] { first }), Section(new ReportItem[] { invalid }))
            .Compile(ReportOutputs.Rtf).Prepare(new ReportRunOptions()).Run();
        string directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"))).FullName;
        try {
            string path = Path.Combine(directory, "report.rtf");
            File.WriteAllText(path, "Existing report");
            var error = Assert.Throws<ReportException>(() => result.SaveAsRtf(path));
            Assert.Equal("REPORT_RTF_IMAGE", error.Code);
            Assert.Equal("Section 2", error.Location);
            Assert.Equal("Existing report", File.ReadAllText(path));
            Assert.Equal(path, Assert.Single(Directory.GetFiles(directory)));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    private static ReportSection Section(ReportItem[] items, ReportPageBands? pageBands = null) =>
        new(200, 80, 5, 5, 5, 5, 50, items, pageBands);

    private static ReportTableItem Table(string name, double top, params ReportItem[] contents) =>
        new(new ReportRectangle(0, top, 80, 10), name, null, contents.Select(_ => 80d / contents.Length).ToArray(),
            new[] { new ReportTableRow(10, contents) },
            new[] { new ReportRowGroup(null, null, Array.Empty<ReportRowGroup>()) });

    private static RtfTableCell TableCell(RtfTable table) => Assert.Single(Assert.Single(table.Rows).Cells);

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
