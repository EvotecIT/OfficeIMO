using System.Data;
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
    private const double LetterWidth = 612, LetterHeight = 792;

    [Fact]
    public void CustomPaperIsRejectedByDefaultAndReportedWhenAllowedInAReusedStream() {
        var custom = new ReportDefinition("LayoutXlsx", Array.Empty<ReportDataset>(), [
            new ReportSection(400, 400, 6, 6, 6, 6, 36, new[] {
                new ReportPositionedBandItem(new ReportRectangle(0, 0, 108, 36), new[] { Text(0, 0, 60, 12, "Custom") })
            })
        ], CultureInfo.InvariantCulture).Compile(ReportOutputs.LayoutXlsx).Prepare(new ReportRunOptions()).Run();
        byte[] existing = { 1, 2, 3 };
        using var output = new MemoryStream();
        output.Write(existing, 0, existing.Length);
        var blocked = Assert.Throws<ReportException>(() => custom.SaveAsLayoutXlsx(output));
        Assert.Equal("REPORT_XLSX_PAPER_SIZE", blocked.Code);
        Assert.Equal(existing, output.ToArray());

        output.Write(new byte[1 << 20], 0, 1 << 20);
        var allowed = custom.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow);
        var substitution = Assert.Single(allowed.Diagnostics, diagnostic => diagnostic.Code == "REPORT_XLSX_PAPER_SIZE");
        Assert.Equal(OfficeConversionLossKind.Approximation, substitution.LossKind);
        Assert.Equal(0, output.Position);
        using (var workbook = new ZipArchive(output, ZipArchiveMode.Read, leaveOpen: true)) {
            Assert.Null(Read(workbook, "xl/worksheets/sheet1.xml").Element(Xlsx + "pageSetup")!.Attribute("paperSize"));
        }

        using var letter = new MemoryStream();
        Prepare(Section(Text(0, 0, 60, 12, "Letter"))).SaveAsLayoutXlsx(letter);
        using var letterWorkbook = new ZipArchive(letter, ZipArchiveMode.Read);
        Assert.Equal("1", (string?)Read(letterWorkbook, "xl/worksheets/sheet1.xml").Element(Xlsx + "pageSetup")!.Attribute("paperSize"));
    }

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
        result.SaveAsLayoutXlsx(output, default);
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
        AssertNumber(Cell(first, "B3"), 45293m, styles, "mm\"/\"dd\"/\"yyyy");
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

    [Theory]
    [InlineData(22, 1.5, false, true)]
    [InlineData(22, 1.4, false, true)]
    [InlineData(21, 1.5, false, false)]
    [InlineData(22, 1.5, true, false)]
    [InlineData(22, 23, false, false)]
    public void LayoutRuleAtTheCaptionEdgeRequiresMeasuredClearance(double ruleTop, double thickness, bool framed, bool accepted) {
        var rule = new ReportHorizontalRule(new ReportRectangle(4, ruleTop, 60, 0), thickness);
        var caption = new ReportTextItem(new(4, 10, 52, 12), [new Literal("January")], 11, bold: true,
            appearance: new ReportTextAppearance { FontFamily = "Arial", Frame = framed });
        var result = Prepare(Section(rule, caption) with { UseStandardFontMetrics = true });
        byte[] before = [1, 2, 3];
        using var strict = new MemoryStream();
        strict.Write(before, 0, before.Length);
        Assert.Equal("REPORT_XLSX_LAYOUT", Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(strict)).Code);
        Assert.Equal(before, strict.ToArray());

        using var output = new MemoryStream();
        if (!accepted) {
            output.Write(before, 0, before.Length);
            var failure = Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default));
            Assert.Equal("REPORT_XLSX_LAYOUT", failure.Code);
            Assert.Equal(before, output.ToArray());
            return;
        }

        var conversion = result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default);
        Assert.Contains(conversion.Diagnostics, issue => issue.Code == "REPORT_XLSX_TEXT_SIZE" && issue.LossKind == OfficeConversionLossKind.Approximation);
        Assert.Equal(11, Assert.Single(result.Pages[0].Items.OfType<PlacedReportText>()).FontSize);
        output.Position = 0;
        using var workbook = new ZipArchive(output, ZipArchiveMode.Read);
        var sheet = Read(workbook, "xl/worksheets/sheet1.xml");
        var cell = Cell(sheet, "B2");
        Assert.Equal("s", (string?)cell.Attribute("t"));
        int sharedString = (int)cell.Element(Xlsx + "v")!;
        Assert.Equal("January", Read(workbook, "xl/sharedStrings.xml").Elements(Xlsx + "si").ElementAt(sharedString).Value);
        Assert.Equal(8d, FontSize(cell, Read(workbook, "xl/styles.xml")));
        var anchor = Assert.Single(Read(workbook, "xl/drawings/drawing1.xml").Elements(Drawing + "absoluteAnchor"));
        AssertAnchor(anchor, 10, 28, 60, 0);
        Assert.Equal((long)Math.Round(thickness * 12700), (long?)Assert.Single(anchor.Descendants(DrawingMain + "ln")).Attribute("w"));
    }

    [Fact]
    public void LayoutRuleAtTheLowerEdgePreservesAnEditableLeftAlignedNumber() {
        var rule = new ReportHorizontalRule(new(4, 22, 100, 0), 1.5);
        var caption = Text(4, 10, 52, 12, "Transit days:", family: "Arial");
        var number = new ReportTextItem(new(60, 10, 40, 12), [new Literal(7.5m)], 11,
            alignment: ReportTextAlignment.Left, numberFormat: "F2",
            appearance: new ReportTextAppearance { FontFamily = "Arial" });
        var result = Prepare(Section(rule, caption, number) with { UseStandardFontMetrics = true });
        byte[] before = [1, 2, 3];
        using var output = new MemoryStream();
        output.Write(before, 0, before.Length);
        Assert.Equal("REPORT_XLSX_LAYOUT", Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(output)).Code);
        Assert.Equal(before, output.ToArray());

        output.SetLength(0);
        var conversion = result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default);
        Assert.Contains(conversion.Diagnostics, issue => issue.Code == "REPORT_XLSX_TEXT_SIZE"
            && issue.LossKind == OfficeConversionLossKind.Approximation);
        Assert.DoesNotContain(conversion.Diagnostics, issue => issue.Code == "REPORT_XLSX_RULE_POSITION");
        output.Position = 0;
        using var workbook = new ZipArchive(output, ZipArchiveMode.Read);
        var cell = Cell(Read(workbook, "xl/worksheets/sheet1.xml"), "D2");
        var styles = Read(workbook, "xl/styles.xml");
        AssertNumber(cell, 7.5m, styles, "0.00");
        var style = styles.Element(Xlsx + "cellXfs")!.Elements(Xlsx + "xf").ElementAt((int)cell.Attribute("s")!);
        Assert.Equal("left", (string?)style.Element(Xlsx + "alignment")?.Attribute("horizontal"));
        Assert.InRange(FontSize(cell, styles), 1d, 10.5d);
        var anchor = Assert.Single(Read(workbook, "xl/drawings/drawing1.xml").Elements(Drawing + "absoluteAnchor"));
        AssertAnchor(anchor, 10, 28, 100, 0);
        Assert.Equal(19050L, (long?)Assert.Single(anchor.Descendants(DrawingMain + "ln")).Attribute("w"));
    }

    [Fact]
    public void LayoutRuleClearanceSurvivesTrimmingTheCaptionCell() {
        var underneath = Text(4, 21.5, 52, 12, "Next", family: "Arial");
        var rule = new ReportHorizontalRule(new ReportRectangle(4, 22, 60, 0), 1.5);
        var caption = new ReportTextItem(new(4, 10, 52, 12), [new Literal("January")], 8, bold: true,
            appearance: new ReportTextAppearance { FontFamily = "Arial" });
        var result = Prepare(Section(underneath, rule, caption) with { UseStandardFontMetrics = true });
        using var output = new MemoryStream();
        var conversion = result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default);
        Assert.Contains(conversion.Diagnostics, issue => issue.Code == "REPORT_XLSX_TEXT_REGION");
        Assert.DoesNotContain(conversion.Diagnostics, issue => issue.Code == "REPORT_XLSX_TEXT_SIZE");

        output.Position = 0;
        using var workbook = new ZipArchive(output, ZipArchiveMode.Read);
        var sheet = Read(workbook, "xl/worksheets/sheet1.xml");
        var strings = Read(workbook, "xl/sharedStrings.xml").Elements(Xlsx + "si").ToArray();
        Assert.Equal("January", strings[(int)Cell(sheet, "B2").Element(Xlsx + "v")!].Value);
        Assert.Equal("Next", strings[(int)Cell(sheet, "B3").Element(Xlsx + "v")!].Value);
        Assert.Equal(8d, FontSize(Cell(sheet, "B2"), Read(workbook, "xl/styles.xml")));
        AssertAnchor(Assert.Single(Read(workbook, "xl/drawings/drawing1.xml").Elements(Drawing + "absoluteAnchor")), 10, 28, 60, 0);
    }

    [Theory]
    [InlineData(12, false, false, true)]
    [InlineData(12.2505, false, false, false)]
    [InlineData(14, false, false, false)]
    [InlineData(12, true, false, false)]
    [InlineData(12, false, true, false)]
    public void LayoutRuleCanMoveAboveAnEditableNumericCellWithoutCoveringOtherContent(
        double ruleTop, bool framed, bool earlierCaption, bool accepted) {
        var foreground = new ReportTextItem(new(4, 10, 52, 12.5), [new Literal(9)], 9,
            alignment: ReportTextAlignment.Right, numberFormat: "N0",
            appearance: new ReportTextAppearance { FontFamily = "Arial", Frame = framed });
        var rule = new ReportHorizontalRule(new ReportRectangle(4, ruleTop, 60, 0), 1.5);
        ReportItem[] items = earlierCaption ? [Text(4, 0, 40, 10, "Previous", family: "Arial"), rule, foreground] : [rule, foreground];
        var result = Prepare(Section(items) with { UseStandardFontMetrics = true });
        byte[] before = [1, 2, 3];
        using var strict = new MemoryStream();
        strict.Write(before, 0, before.Length);
        Assert.Equal("REPORT_XLSX_LAYOUT", Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(strict)).Code);
        Assert.Equal(before, strict.ToArray());

        using var output = new MemoryStream();
        if (!accepted) {
            output.Write(before, 0, before.Length);
            var failure = Assert.Throws<ReportException>(() =>
                result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default));
            Assert.Equal("REPORT_XLSX_LAYOUT", failure.Code);
            Assert.Contains(earlierCaption ? "would cross another positioned item" : "floating drawing would cover", failure.Message);
            Assert.Equal(before, output.ToArray());
            return;
        }

        var conversion = result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "REPORT_XLSX_RULE_POSITION"
            && diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        Assert.Equal(ruleTop + 6, Assert.Single(result.Pages[0].Items.OfType<PlacedReportRule>()).Rectangle.Top);
        output.Position = 0;
        using var workbook = new ZipArchive(output, ZipArchiveMode.Read);
        var cell = Cell(Read(workbook, "xl/worksheets/sheet1.xml"), "B2");
        Assert.True((string?)cell.Attribute("t") is null or "n");
        Assert.Equal(9, (int)cell.Element(Xlsx + "v")!);
        Assert.Equal(9, FontSize(cell, Read(workbook, "xl/styles.xml")));
        var anchor = Assert.Single(Read(workbook, "xl/drawings/drawing1.xml").Elements(Drawing + "absoluteAnchor"));
        Assert.Equal(127000L, (long?)anchor.Element(Drawing + "pos")!.Attribute("x"));
        Assert.Equal(193675L, (long?)anchor.Element(Drawing + "pos")!.Attribute("y"));
        Assert.Equal(762000L, (long?)anchor.Element(Drawing + "ext")!.Attribute("cx"));
        Assert.Equal(0L, (long?)anchor.Element(Drawing + "ext")!.Attribute("cy"));
        Assert.Equal(19050L, (long?)Assert.Single(anchor.Descendants(DrawingMain + "ln")).Attribute("w"));
    }

    [Fact]
    public void LayoutRuleMoveRejectsNewContactWithBoxOutlinesAndCellBorders() {
        var foreground = new ReportTextItem(new(4, 20, 52, 12.5), [new Literal(9)], 9,
            alignment: ReportTextAlignment.Right, appearance: new ReportTextAppearance { FontFamily = "Arial" });
        var rule = new ReportHorizontalRule(new(4, 22, 60, 0), 1.5);
        ReportItem[] preceding = [
            new ReportFilledBox(new(0, 0, 68, 18.3), null, 0) { Stroke = new(0x664422, .25) },
            new ReportFilledBox(new(0, 19.25, 68, 16.25), null, 0) { Stroke = new(0x664422, 1) },
            new ReportFilledBox(new(0, 19.25, 68, 16.25), 0xeeeeee, 0) { Stroke = new(0x664422, 1) },
            new ReportTextItem(new(0, 0, 68, 18.5), [new Literal("Caption")], 9,
                appearance: new ReportTextAppearance { FontFamily = "Arial", Frame = true })
        ];
        foreach (var neighbor in preceding) {
            var result = Prepare(Section(neighbor, rule, foreground) with { UseStandardFontMetrics = true });
            byte[] before = [1, 2, 3];
            using var output = new MemoryStream();
            output.Write(before, 0, before.Length);
            var failure = Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default));
            Assert.Equal("REPORT_XLSX_LAYOUT", failure.Code);
            Assert.Contains("would cross another positioned item", failure.Message);
            Assert.Equal(before, output.ToArray());
        }
    }

    [Fact]
    public void LayoutRuleCanClearTheUnborderedEdgeOfADecoratedCaption() {
        var foreground = new ReportTextItem(new(4, 20, 52, 12.5), [new Literal(9)], 9,
            alignment: ReportTextAlignment.Right, appearance: new ReportTextAppearance { FontFamily = "Arial" });
        var rule = new ReportHorizontalRule(new(4, 22, 60, 0), 1.5);
        var caption = new ReportTextItem(new(0, 0, 68, 18.5), [new Literal("Caption")], 9,
            decoration: new(false, ReportLineStyle.Single, ReportLineStyle.None),
            appearance: new ReportTextAppearance { FontFamily = "Arial" });
        var result = Prepare(Section(caption, rule, foreground) with { UseStandardFontMetrics = true });
        using var output = new MemoryStream();
        var conversion = result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default);
        Assert.Contains(conversion.Diagnostics, issue => issue.Code == "REPORT_XLSX_RULE_POSITION");
        output.Position = 0;
        using var workbook = new ZipArchive(output, ZipArchiveMode.Read);
        var anchor = Assert.Single(Read(workbook, "xl/drawings/drawing1.xml").Elements(Drawing + "absoluteAnchor"));
        Assert.Equal(320675L, (long?)anchor.Element(Drawing + "pos")!.Attribute("y"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LayoutValidatesMultipleRuleMovesAgainstTheirFinalPositions(bool reverseRules) {
        var firstRule = new ReportHorizontalRule(new(20, 12, 60, 0), 1.5);
        var secondRule = new ReportHorizontalRule(new(0, 9.25, 30, 0), 1.5);
        var face = new ReportTextAppearance { FontFamily = "Arial" };
        var firstNumber = new ReportTextItem(new(40, 10, 40, 13), [new Literal(9)], 9,
            alignment: ReportTextAlignment.Right, appearance: face);
        var secondNumber = new ReportTextItem(new(0, 7.25, 18, 13), [new Literal(6)], 9,
            alignment: ReportTextAlignment.Right, appearance: face);
        var result = Prepare(Section(reverseRules ? secondRule : firstRule, reverseRules ? firstRule : secondRule,
            firstNumber, secondNumber) with { UseStandardFontMetrics = true });
        using var output = new MemoryStream();
        var conversion = result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default);
        Assert.Equal(2, conversion.Diagnostics.Count(issue => issue.Code == "REPORT_XLSX_RULE_POSITION"));
        output.Position = 0;
        using var workbook = new ZipArchive(output, ZipArchiveMode.Read);
        var anchors = Read(workbook, "xl/drawings/drawing1.xml").Elements(Drawing + "absoluteAnchor")
            .OrderBy(item => (long)item.Element(Drawing + "pos")!.Attribute("x")!).ToArray();
        Assert.Equal(new[] { 158750L, 193675L }, anchors.Select(item => (long)item.Element(Drawing + "pos")!.Attribute("y")!));
    }

    [Fact]
    public void RepeatedRulesChargeTheWorkOfSearchingDisjointCaptionRegions() {
        var rule = new PlacedReportRule(new(4, 460, 60, 0), 1.5);
        var boxes = new List<PlacedReportItem>(Enumerable.Repeat<PlacedReportItem>(rule, 8)) { Caption(448) };
        for (int i = 0; i < 20; i++) {
            boxes.Add(Caption(10 + 16 * i));
            boxes.Add(Caption(480 + 16 * i));
        }
        var page = new ReportPage(120, 840, boxes, UseStandardFontMetrics: true);
        using var accepted = new MemoryStream();
        PrepareWithBudget(10_000).SaveAsLayoutXlsx(accepted, OfficeConversionLossPolicy.Allow, default);
        accepted.Position = 0;
        using var workbook = new ZipArchive(accepted, ZipArchiveMode.Read);
        Assert.Equal(41, Read(workbook, "xl/worksheets/sheet1.xml").Descendants(Xlsx + "c").Count(cell => cell.Element(Xlsx + "v") is not null));

        byte[] before = [1, 2, 3];
        using var denied = new MemoryStream();
        denied.Write(before, 0, before.Length);
        var error = Assert.Throws<ReportException>(() => PrepareWithBudget(180).SaveAsLayoutXlsx(denied, OfficeConversionLossPolicy.Allow, default));
        Assert.Equal("REPORT_WORK_LIMIT", error.Code);
        Assert.Equal(before, denied.ToArray());

        ReportResult PrepareWithBudget(int work) => new(ReportOutputs.LayoutXlsx, [page], new Dictionary<string, DataTable>(),
            new Dictionary<string, ReportEvaluatedRecords>()) { WorkLimit = work };
        static PlacedReportText Caption(double top) => new(new(4, top, 48, 12), "X", 8, ReportTextAlignment.Left) {
            Appearance = new ReportTextAppearance { FontFamily = "Arial" }
        };
    }

    [Fact]
    public void SectionColorFillsEditableCellsAndUnusedSpaceWithoutLeakingIntoTheNextBand() {
        var amount = Text(0, 0, 60, 12, 72.5m, "F2");
        var heading = new ReportTextItem(new ReportRectangle(0, 12, 75, 12), new[] { new Literal("Paid") }, 9,
            appearance: new ReportTextAppearance { BackgroundRgb = 0xffaa11 });
        var coloredBand = new ReportPositionedBandItem(new ReportRectangle(0, 0, 108, 24), new[] { amount, heading }) {
            BackgroundRgb = 0x123456
        };
        var nextBand = new ReportPositionedBandItem(new ReportRectangle(0, 24, 108, 12), new[] { Text(0, 0, 60, 12, "Next") });
        var section = new ReportSection(LetterWidth, LetterHeight, 6, 6, 6, 6, 36, new[] { coloredBand, nextBand });
        using var output = new MemoryStream();

        Prepare(section).SaveAsLayoutXlsx(output);

        output.Position = 0;
        using var workbook = new ZipArchive(output, ZipArchiveMode.Read);
        XElement sheet = Read(workbook, "xl/worksheets/sheet1.xml");
        XElement styles = Read(workbook, "xl/styles.xml");
        AssertNumber(Cell(sheet, "B2"), 72.5m, styles, "0.00");
        Assert.Equal("FF123456", FillColor(Cell(sheet, "B2"), styles));
        Assert.Equal("FF123456", FillColor(Cell(sheet, "D2"), styles));
        Assert.Equal("FFFFAA11", FillColor(Cell(sheet, "B3"), styles));
        Assert.Equal("FFFFAA11", FillColor(Cell(sheet, "C3"), styles));
        Assert.Equal("FF123456", FillColor(Cell(sheet, "D3"), styles));
        Assert.Null(FillColor(Cell(sheet, "B4"), styles));
        Assert.Contains(sheet.Descendants(Xlsx + "mergeCell"), element => (string?)element.Attribute("ref") == "B3:C3");
    }

    private static string? FillColor(XElement cell, XElement styles) {
        int style = (int)cell.Attribute("s")!;
        int fill = (int)styles.Element(Xlsx + "cellXfs")!.Elements(Xlsx + "xf").ElementAt(style).Attribute("fillId")!;
        return (string?)styles.Element(Xlsx + "fills")!.Elements(Xlsx + "fill").ElementAt(fill)
            .Descendants(Xlsx + "fgColor").SingleOrDefault()?.Attribute("rgb");
    }

    [Theory]
    [InlineData(0)]
    [InlineData(3)]
    public void PositionedBoxFillsKeepTypedCellsEditable(int radius) {
        var fill = new ReportFilledBox(new ReportRectangle(0, 0, 96, 24), 0x123456, radius);
        var result = Prepare(Section(fill, Text(6, 3, 54, 12, 72.5m, "F2"), Text(6, 24, 54, 12, "Below")));
        const string cornerLoss = "REPORT_XLSX_BOX_ROUNDING";
        if (radius > 0) {
            string path = Path.GetTempFileName();
            try {
                byte[] existing = [1, 2, 3];
                File.WriteAllBytes(path, existing);
                var failure = Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(path));
                Assert.Contains("rounded corners", failure.Message);
                Assert.Equal(existing, File.ReadAllBytes(path));
            } finally {
                File.Delete(path);
            }
        }

        using var output = new MemoryStream();
        var report = result.SaveAsLayoutXlsx(output, radius == 0 ? OfficeConversionLossPolicy.Block : OfficeConversionLossPolicy.Allow, default);
        if (radius > 0) {
            Assert.Single(report.Diagnostics, item => item.Code == cornerLoss && item.LossKind == OfficeConversionLossKind.Omission);
        } else {
            Assert.DoesNotContain(report.Diagnostics, item => item.Code == cornerLoss);
        }
        Assert.Equal(radius, Assert.IsType<PlacedReportFilledBox>(result.Pages[0].Items[0]).CornerRadius);

        output.Position = 0;
        using var workbook = new ZipArchive(output, ZipArchiveMode.Read);
        XElement sheet = Read(workbook, "xl/worksheets/sheet1.xml");
        XElement styles = Read(workbook, "xl/styles.xml");
        XElement amount = Cell(sheet, "C3");
        AssertNumber(amount, 72.5m, styles, "0.00");
        Assert.Equal("FF123456", FillColor(amount, styles));
        Assert.Equal("FF123456", FillColor(Cell(sheet, "D3"), styles));
        Assert.Null(FillColor(Cell(sheet, "C5"), styles));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PositionedBoxCannotCrossACellOrUncoverEarlierText(bool boxCoversText) {
        var fill = new ReportFilledBox(new ReportRectangle(0, 0, 66, 24), 0x123456, 3);
        var text = Text(boxCoversText ? 6 : 36, 3, 54, 12, "Label");
        var result = Prepare(boxCoversText ? Section(text, fill) : Section(fill, text));
        using var output = new MemoryStream();

        var failure = Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default));

        Assert.Equal("REPORT_XLSX_LAYOUT", failure.Code);
        Assert.Contains("covers previously painted text or crosses an editable cell range", failure.Message);
        Assert.Empty(output.ToArray());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PositionedOutlineAllowsInteriorTextAndOnlyRejectsAnEarlierDrawingAcrossItsEdge(bool crossesStroke) {
        var line = new ReportHorizontalRule(new ReportRectangle(12, 26, crossesStroke ? 90 : 48, 0), 1);
        var outline = new ReportFilledBox(new ReportRectangle(0, 0, 96, 34), null, 3) { Stroke = new ReportBoxStroke(0x004080, 1) };
        var inner = new ReportFilledBox(new ReportRectangle(8, 22, 68, 10), null, 0) { Stroke = new ReportBoxStroke(0x123456, 1) };
        var text = Text(12, 8, 48, 12, 27.5m, "F2");
        var result = Prepare(crossesStroke ? Section(text, line, outline) : Section(text, line, inner, outline));
        using var output = new MemoryStream();
        if (crossesStroke) {
            var error = Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default));
            Assert.Contains("outline would move behind a drawing", error.Message);
            Assert.Equal(0, output.Length);
            return;
        }

        result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default);
        output.Position = 0;
        using var workbook = new ZipArchive(output, ZipArchiveMode.Read);
        var sheet = Read(workbook, "xl/worksheets/sheet1.xml");
        Assert.Equal(27.5m, (decimal)Assert.Single(sheet.Descendants(Xlsx + "v")));
        Assert.Single(sheet.Elements(Xlsx + "drawing"));
    }

    [Fact]
    public void PositionedOutlineKeepsPlainTextInAnAdjoiningSnappedCell() {
        var outline = new ReportFilledBox(new ReportRectangle(0, 0, 59.65, 34), null, 3) { Stroke = new ReportBoxStroke(0x004080, 1) };
        var result = Prepare(Section(outline, Text(60.2, 8, 36, 12, 27.5m, "F2")));
        using var output = new MemoryStream();
        result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default);
        output.Position = 0;
        using var workbook = new ZipArchive(output, ZipArchiveMode.Read);
        Assert.Equal(27.5m, (decimal)Assert.Single(Read(workbook, "xl/worksheets/sheet1.xml").Descendants(Xlsx + "v")));
    }

    [Fact]
    public void SectionColorCannotMoveBehindAnEarlierDrawingItCovers() {
        var line = new PlacedReportRule(new ReportRectangle(4, 6, 60, 0), .75);
        var fill = new PlacedReportFilledBox(new ReportRectangle(0, 6, 108, 12), 0x123456, 0) { IsSectionBackground = true };
        var page = new ReportPage(120, 48, new PlacedReportItem[] { line, fill }, true);
        var result = new ReportResult(ReportOutputs.LayoutXlsx, new[] { page }, new Dictionary<string, DataTable>(),
            new Dictionary<string, ReportEvaluatedRecords>()) { WorkLimit = 100 };
        using var output = new MemoryStream();

        var failure = Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(output));

        Assert.Equal("REPORT_XLSX_LAYOUT", failure.Code);
        Assert.Contains("would move behind a drawing", failure.Message);
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public void SectionColorAndTextCanShareAnAuthoredBandBoundary() {
        var lead = new ReportPositionedBandItem(new ReportRectangle(0, 0, 108, 11.10), Array.Empty<ReportItem>());
        var colored = new ReportPositionedBandItem(new ReportRectangle(0, 11.10, 108, 11.05), Array.Empty<ReportItem>()) {
            BackgroundRgb = 0x123456
        };
        var next = new ReportPositionedBandItem(new ReportRectangle(0, 11.10 + 11.05, 108, 14),
            new[] { Text(0, 0, 60, 14, 3) });
        var section = new ReportSection(LetterWidth, LetterHeight, 18, 18, 18, 18, 48, new[] { lead, colored, next });
        using var output = new MemoryStream();

        Prepare(section).SaveAsLayoutXlsx(output);

        output.Position = 0;
        using var workbook = new ZipArchive(output, ZipArchiveMode.Read);
        XElement sheet = Read(workbook, "xl/worksheets/sheet1.xml");
        XElement styles = Read(workbook, "xl/styles.xml");
        Assert.Equal("FF123456", FillColor(Cell(sheet, "B2"), styles));
        Assert.Equal(3m, (decimal)Cell(sheet, "B3").Element(Xlsx + "v")!);
        Assert.Null(FillColor(Cell(sheet, "B3"), styles));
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

    [Fact]
    public void AllowedLayoutAdjustmentsKeepOverlappingBoxesAsDistinctTypedCells() {
        var result = Prepare(Section(Text(0, 0, 96, 12, "Wednesday Group", family: "Arial"),
            Text(42, 0, 28, 12, 12345.5m, "F2", family: "Arial")));
        using var output = new MemoryStream();
        Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Block, default));
        Assert.Equal(0, output.Length);
        var conversion = result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default);
        Assert.Equal(1, conversion.ItemsWritten);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "REPORT_XLSX_TEXT_REGION"
            && diagnostic.Location == "Page 1, item 1" && diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "REPORT_XLSX_TEXT_SIZE"
            && diagnostic.Location == "Page 1!C2" && diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "REPORT_XLSX_TEXT_SIZE"
            && diagnostic.Location == "Page 1, item 1" && diagnostic.LossKind == OfficeConversionLossKind.Approximation);

        output.Position = 0;
        using (var workbook = new ZipArchive(output, ZipArchiveMode.Read, leaveOpen: true)) {
            XElement page = Read(workbook, "xl/worksheets/sheet1.xml");
            XElement first = Cell(page, "B2"), second = Cell(page, "C2");
            XElement styles = Read(workbook, "xl/styles.xml");
            int shared = (int)first.Element(Xlsx + "v")!;
            Assert.Equal("Wednesday Group", Read(workbook, "xl/sharedStrings.xml").Elements(Xlsx + "si").ElementAt(shared).Value);
            AssertNumber(second, 12345.5m, styles, "0.00");
            Assert.InRange(FontSize(first, styles), 1, 8.5);
            Assert.InRange(FontSize(second, styles), 1, 8.5);
        }

        byte[] existing = output.ToArray();
        var overlap = Prepare(Section(Text(0, 0, 60, 12, "Visible foreground", family: "Arial"),
            Text(5, 0, 60, 12, "Overlap", family: "Arial")));
        var failure = Assert.Throws<ReportException>(() => overlap.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default));
        Assert.Contains("Overlapping textboxes", failure.Message);
        Assert.Equal(existing, output.ToArray());
    }

    [Theory]
    [InlineData(82, 0, false, true)]
    [InlineData(82, 16, false, true)]
    [InlineData(82, 0, true, false)]
    [InlineData(4, 0, false, false)]
    public void AllowedLayoutSeparatesTextAnchoredAtOppositeEndsOfOverlappingBoxes(double width, double amountLeft, bool frame, bool accepted) {
        var amount = new ReportTextItem(new ReportRectangle(amountLeft, 0, width - amountLeft, 15), new[] { new Literal(72.5m) }, 9,
            ReportTextAlignment.Right, numberFormat: "F2", appearance: new ReportTextAppearance { FontFamily = "Arial", Frame = frame });
        var label = Text(0, 0, width, 15, "Freight", family: "Arial");
        var result = Prepare(Section(amount, label));
        using var output = new MemoryStream();
        var strict = Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(output));
        Assert.Contains("Overlapping textboxes", strict.Message);
        Assert.Empty(output.ToArray());
        if (!accepted) {
            var failure = Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default));
            Assert.Contains("Overlapping textboxes", failure.Message);
            Assert.Empty(output.ToArray());
            return;
        }

        var conversion = result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default);
        Assert.Equal(2, conversion.Diagnostics.Count(item => item.Code == "REPORT_XLSX_TEXT_REGION"));
        Assert.DoesNotContain(conversion.Diagnostics, item => item.Code is "REPORT_XLSX_TEXT_SIZE" or "REPORT_XLSX_TEXT_FONT");
        Assert.Equal(width - amountLeft, result.Pages[0].Items[0].Rectangle.Width);
        Assert.Equal(width, result.Pages[0].Items[1].Rectangle.Width);
        output.Position = 0;
        using var workbook = new ZipArchive(output, ZipArchiveMode.Read);
        var page = Read(workbook, "xl/worksheets/sheet1.xml");
        var styles = Read(workbook, "xl/styles.xml");
        var left = Cell(page, "B2");
        var right = Cell(page, "C2");
        int textIndex = (int)left.Element(Xlsx + "v")!;
        Assert.Equal("Freight", Read(workbook, "xl/sharedStrings.xml").Elements(Xlsx + "si").ElementAt(textIndex).Value);
        AssertNumber(right, 72.5m, styles, "0.00");
        int styleIndex = (int)right.Attribute("s")!;
        Assert.Equal("right", (string?)styles.Element(Xlsx + "cellXfs")!.Elements().ElementAt(styleIndex)
            .Element(Xlsx + "alignment")?.Attribute("horizontal"));
    }

    [Fact]
    public void AllowedLayoutDoesNotTreatAnEmptyHyperlinkAsUnpaintedSpace() {
        var link = new ReportTextItem(new ReportRectangle(0, 0, 82, 15), new[] { new Literal(string.Empty) }, 9,
            ReportTextAlignment.Right, appearance: new ReportTextAppearance { FontFamily = "Arial" }) {
            Hyperlink = "https://example.com/shipments"
        };
        var result = Prepare(Section(link, Text(0, 0, 82, 15, "Freight", family: "Arial")));
        using var output = new MemoryStream();
        output.WriteByte(42);
        var failure = Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default));
        Assert.Contains("Overlapping textboxes", failure.Message);
        Assert.Equal(new byte[] { 42 }, output.ToArray());
    }

    [Fact]
    public void AllowedLayoutMeasuresThePreparedWrappingOfRightAnchoredText() {
        var wrapped = new ReportTextItem(new ReportRectangle(0, 0, 82, 12), new[] { new Literal("MMMMMM MMMMMM") }, 9,
            ReportTextAlignment.Right, appearance: new ReportTextAppearance { FontFamily = "Arial" }) { Grows = true };
        var result = Prepare(Section(wrapped, Text(0, 0, 82, 12, "Qty", family: "Arial")));
        var placed = Assert.IsType<PlacedReportText>(result.Pages[0].Items[0]);
        Assert.Equal("MMMMMM\nMMMMMM", placed.WrappedText);

        using var output = new MemoryStream();
        var conversion = result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "REPORT_XLSX_TEXT_WRAP");
        Assert.DoesNotContain(conversion.Diagnostics, item => item.Code == "REPORT_XLSX_TEXT_SIZE");
        output.Position = 0;
        using var workbook = new ZipArchive(output, ZipArchiveMode.Read);
        var page = Read(workbook, "xl/worksheets/sheet1.xml");
        int textIndex = (int)Cell(page, "C2").Element(Xlsx + "v")!;
        Assert.Equal(placed.WrappedText, Read(workbook, "xl/sharedStrings.xml").Elements(Xlsx + "si").ElementAt(textIndex).Value);
    }

    [Theory]
    [InlineData(0, false)]
    [InlineData(8, true)]
    public void LayoutProtectsTheOutlineFromAnEditableTextboxStyle(double left, bool fitsInside) {
        var box = new ReportFilledBox(new ReportRectangle(0, 0, 96, 24), 0xeeeeee, 0) {
            Stroke = new ReportBoxStroke(0x5a79a5, 1)
        };
        var text = new ReportTextItem(new ReportRectangle(left, 4, 56, 16), new[] { new Literal("Order") }, 9,
            appearance: new ReportTextAppearance(Italic: false, TextRgb: null, BackgroundRgb: 0xffffff, Frame: true, Shadow: false));
        var result = Prepare(Section(box, text));
        using var output = new MemoryStream();
        if (fitsInside) {
            var report = result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Block, default);
            Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "REPORT_XLSX_BOX_OUTLINE");
        } else {
            output.WriteByte(42);
            var error = Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default));
            Assert.Contains("replace part of the box outline", error.Message);
            Assert.Equal(new byte[] { 42 }, output.ToArray());
        }
    }

    [Fact]
    public void AllowedLayoutFitsTheEmittedWeightOfEachRichTextRun() {
        const string boldText = "llllllllllllllllllll";
        var text = new ReportTextItem(new ReportRectangle(0, 0, 56, 18),
            new[] { new Literal("I"), new Literal(boldText) }, 10,
            appearance: new ReportTextAppearance { FontFamily = "Arial" },
            runFormats: [default, new ReportTextRunFormat { Bold = true }]);
        var result = Prepare(Section(text));
        using var output = new MemoryStream();
        var conversion = result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default);
        Assert.Single(conversion.Diagnostics, diagnostic => diagnostic.Code == "REPORT_XLSX_TEXT_SIZE");
        output.Position = 0;
        using var workbook = OfficeIMO.Excel.ExcelDocument.Load(output);
        var runs = workbook.Sheets[0].Cell(2, 2).GetRichText();
        Assert.Collection(runs, first => {
            Assert.Equal("I", first.Text);
            Assert.False(first.Bold);
            Assert.Equal(8d, first.FontSize!.Value.ToPoints());
        }, last => {
            Assert.Equal(boldText, last.Text);
            Assert.True(last.Bold);
            Assert.Equal(runs[0].FontSize, last.FontSize);
        });
    }

    [Theory]
    [InlineData(10.9, false, false, true)]
    [InlineData(6, false, false, false)]
    [InlineData(10.9, true, false, false)]
    [InlineData(9.2, false, false, true)]
    [InlineData(9.2, false, true, false)]
    public void AllowedLayoutTrimsOnlyUnusedSpaceBelowStackedText(double secondTop, bool frame, bool underline, bool accepted) {
        var amount = new ReportTextItem(new ReportRectangle(0, 0, 96, 11.05), new[] { new Literal(72.5m) }, 7,
            numberFormat: "F2", decoration: new ReportTextDecoration(underline, ReportLineStyle.None, ReportLineStyle.None),
            appearance: new ReportTextAppearance { FontFamily = "Arial", Frame = frame });
        var address = new ReportTextItem(new ReportRectangle(0, secondTop, 96, 11.05),
            new[] { new Literal("14 Test Plaza") }, 7, appearance: new ReportTextAppearance { FontFamily = "Arial" });
        var result = Prepare(Section(amount, address));
        using var output = new MemoryStream();
        var strict = Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(output));
        Assert.Contains("Overlapping textboxes", strict.Message);
        Assert.Empty(output.ToArray());
        if (!accepted) {
            var failure = Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default));
            Assert.Contains("Overlapping textboxes", failure.Message);
            Assert.Empty(output.ToArray());
            return;
        }

        var converted = result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default);
        Assert.Single(converted.Diagnostics, item => item.Code == "REPORT_XLSX_TEXT_REGION");
        Assert.DoesNotContain(converted.Diagnostics, item => item.Code is "REPORT_XLSX_TEXT_SIZE" or "REPORT_XLSX_TEXT_FONT");
        Assert.Equal(11.05, result.Pages[0].Items[0].Rectangle.Height);

        output.Position = 0;
        using var workbook = new ZipArchive(output, ZipArchiveMode.Read);
        XElement sheet = Read(workbook, "xl/worksheets/sheet1.xml");
        AssertNumber(Cell(sheet, "B2"), 72.5m, Read(workbook, "xl/styles.xml"), "0.00");
        XElement lower = Cell(sheet, "B3");
        int textIndex = (int)lower.Element(Xlsx + "v")!;
        Assert.Equal("14 Test Plaza", Read(workbook, "xl/sharedStrings.xml").Elements(Xlsx + "si").ElementAt(textIndex).Value);
        Assert.Equal(secondTop, (double?)Cell(sheet, "B2").Parent!.Attribute("ht"));
        Assert.Equal(11.05d, (double?)lower.Parent!.Attribute("ht"));
    }

    [Fact]
    public void AdjacentFractionalRowsKeepTheirOriginalTextRegions() {
        var result = Prepare(Section(Text(0, 0, 96, 11.06, "Group A", family: "Arial"),
            Text(42, 11.06, 28, 12, "Side", family: "Arial")));
        using var output = new MemoryStream();
        var conversion = result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default);
        Assert.DoesNotContain(conversion.Diagnostics, diagnostic => diagnostic.Code == "REPORT_XLSX_TEXT_REGION");
        output.Position = 0;
        using var workbook = new ZipArchive(output, ZipArchiveMode.Read);
        XElement page = Read(workbook, "xl/worksheets/sheet1.xml");
        Assert.Equal("B2:D2", (string?)Assert.Single(page.Descendants(Xlsx + "mergeCell")).Attribute("ref"));
    }

    [Fact]
    public void LayoutCannotShrinkTextWithUnqualifiedFontWidths() {
        var result = Prepare(Section(Text(0, 0, 30, 12, new string('i', 10), family: "Courier New")));
        using var output = new MemoryStream();
        var failure = Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default));
        Assert.Contains("too narrow", failure.Message);
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public void DisjointLargeGridUsesTheExistingOverlapSweepWithAnExplicitPolicy() {
        var items = Enumerable.Range(0, 45).SelectMany(row => Enumerable.Range(0, 18)
            .Select(column => Text(column * 10, row * 12, 10, 12, "i"))).ToArray();
        var band = new ReportPositionedBandItem(new ReportRectangle(0, 0, 180, 540), items);
        var section = new ReportSection(LetterWidth, LetterHeight, 5, 5, 5, 5, 540, new[] { band });
        var definition = new ReportDefinition("LayoutXlsx", Array.Empty<ReportDataset>(), new[] { section }, CultureInfo.InvariantCulture);
        var result = definition.Compile(ReportOutputs.LayoutXlsx).Prepare(new ReportRunOptions { MaxWork = 5500 }).Run();
        using var output = new MemoryStream();
        var conversion = result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default);
        Assert.DoesNotContain(conversion.Diagnostics, diagnostic => diagnostic.Code == "REPORT_XLSX_TEXT_REGION");
        output.Position = 0;
        using var workbook = new ZipArchive(output, ZipArchiveMode.Read);
        var sheet = Read(workbook, "xl/worksheets/sheet1.xml");
        Assert.Equal(810, sheet.Descendants(Xlsx + "c").Count(cell => cell.Element(Xlsx + "v") is not null));
    }

    [Fact]
    public void AllowedFramedShadowKeepsEditableTextAndNativeDrawingEdges() {
        var title = new ReportTextItem(new ReportRectangle(0, 0, 80, 14), new[] { new Literal("Title") }, 9,
            appearance: new ReportTextAppearance(Italic: false, TextRgb: null, BackgroundRgb: null, Frame: true, Shadow: true));
        var result = Prepare(Section(title));
        using var output = new MemoryStream();
        Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(output));
        var conversion = result.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "REPORT_XLSX_TEXT_SHADOW"
            && diagnostic.LossKind == OfficeConversionLossKind.Approximation);

        output.Position = 0;
        using var workbook = new ZipArchive(output, ZipArchiveMode.Read);
        var content = Cell(Read(workbook, "xl/worksheets/sheet1.xml"), "B2");
        int index = (int)content.Element(Xlsx + "v")!;
        Assert.Equal("Title", Read(workbook, "xl/sharedStrings.xml").Elements(Xlsx + "si").ElementAt(index).Value);
        var drawing = Read(workbook, "xl/drawings/drawing1.xml");
        var anchors = drawing.Elements(Drawing + "absoluteAnchor").ToArray();
        Assert.Equal(2, anchors.Length);
        Assert.Equal(269875L, (long?)anchors[0].Element(Drawing + "pos")!.Attribute("y"));
        Assert.Equal(987425L, (long?)anchors[0].Element(Drawing + "ext")!.Attribute("cx"));
        Assert.Equal(1111250L, (long?)anchors[1].Element(Drawing + "pos")!.Attribute("x"));
        Assert.Equal(177800L, (long?)anchors[1].Element(Drawing + "ext")!.Attribute("cy"));
        Assert.All(anchors, anchor => Assert.Equal(31750L, (long?)Assert.Single(anchor.Descendants(DrawingMain + "ln")).Attribute("w")));
    }

    [Fact]
    public void TextRegionAdjustmentCannotHideASourceDrawingOrderConflict() {
        var source = Prepare(Section(new ReportHorizontalRule(new ReportRectangle(51, 4, 15, 0), .75),
            Text(0, 0, 96, 24, "A long heading that crosses the rule\nAnother line", family: "Arial"),
            Text(42, 13, 30, 11, "Side", family: "Arial")));
        using var output = new MemoryStream(new byte[] { 1, 2, 3 });
        var failure = Assert.Throws<ReportException>(() => source.SaveAsLayoutXlsx(output, OfficeConversionLossPolicy.Allow, default));
        Assert.Contains("floating drawing would cover", failure.Message);
        Assert.Equal(new byte[] { 1, 2, 3 }, output.ToArray());
    }

    private static ReportResult Prepare(params ReportSection[] sections) =>
        new ReportDefinition("LayoutXlsx", Array.Empty<ReportDataset>(), sections, CultureInfo.InvariantCulture)
            .Compile(ReportOutputs.LayoutXlsx).Prepare(new ReportRunOptions()).Run();

    private static ReportSection Section(params ReportItem[] items) =>
        new(LetterWidth, LetterHeight, 6, 6, 6, 6, 36, new[] {
            new ReportPositionedBandItem(new ReportRectangle(0, 0, 108, 36), items)
        });

    private static ReportTextItem Text(double left, double top, double width, double height, object value, string? format = null,
        string? family = null) =>
        new(new ReportRectangle(left, top, width, height), new[] { new Literal(value) }, 9, numberFormat: format,
            appearance: new ReportTextAppearance { FontFamily = family });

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

    private static double FontSize(XElement cell, XElement styles) {
        int index = (int)cell.Attribute("s")!;
        int font = (int)styles.Element(Xlsx + "cellXfs")!.Elements(Xlsx + "xf").ElementAt(index).Attribute("fontId")!;
        return (double)styles.Element(Xlsx + "fonts")!.Elements(Xlsx + "font").ElementAt(font).Element(Xlsx + "sz")!.Attribute("val")!;
    }

    private sealed class Literal(object value) : ReportExpression("Literal") {
        internal override object Evaluate(ReportScope scope, CancellationToken cancellationToken) => value;
    }
}
