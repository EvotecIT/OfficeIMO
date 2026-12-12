using System.Data;
using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false, 3, 39, 29, 0, 0x123456)]
    [InlineData(true, 2, 29, 19, 0, 0x123456)]
    [InlineData(false, 3, 39, 29, 14, unchecked((int)0xff123456))]
    public void CrystalHorizontalRulesFollowTheirNativeHeaderAndFooterSections(bool suppressFirstHeader, int pageCount,
        double firstTop, double repeatTop, int version, int headerColor) {
        var (definition, fields) = ReadHorizontalRules(suppressFirstHeader, version: version, headerColor: headerColor);
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        for (int i = 0; i < 5; i++) rows.Rows.Add((double)i, "Item");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.LayoutXlsx).Prepare(options).Run();
        Assert.Equal(pageCount, result.PageCount);
        for (int i = 0; i < pageCount; i++) {
            var rules = result.Pages[i].Items.OfType<PlacedReportRule>().ToArray();
            Assert.Equal(i == pageCount - 1 ? 3 : 2, rules.Length);
            Assert.Equal(new ReportRectangle(30, i == 0 ? firstTop : repeatTop, 90, 0), rules[0].Rectangle);
            Assert.Equal(0x563412, rules[0].StrokeRgb);
            Assert.Equal(1d, rules[0].Thickness);
            Assert.Equal(new ReportRectangle(30, 103, 95, 0), rules.Last().Rectangle);
        }
        var reportFooter = result.Pages.Last().Items.OfType<PlacedReportRule>().ElementAt(1);
        Assert.Equal(new ReportRectangle(30, suppressFirstHeader ? 68 : 38, 80, 0), reportFooter.Rectangle);
        Assert.Equal(0, reportFooter.StrokeRgb);

        using var workbook = new MemoryStream();
        result.SaveAsLayoutXlsx(workbook, OfficeConversionLossPolicy.Allow);
        workbook.Position = 0;
        using (var zip = new ZipArchive(workbook, ZipArchiveMode.Read)) {
            XNamespace drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
            using var shapes = zip.GetEntry("xl/drawings/drawing1.xml")!.Open();
            Assert.Equal(new[] { "563412", "000000" },
                XDocument.Load(shapes).Descendants(drawing + "srgbClr").Select(color => color.Attribute("val")!.Value));
        }

        using var rdl = new MemoryStream();
        RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        var doc = XDocument.Load(rdl);
        var ns = doc.Root!.Name.Namespace;
        var color = Assert.Single(doc.Descendants(ns + "Line").SelectMany(line => line.Descendants(ns + "Color")),
            item => item.Value != "Black");
        Assert.Equal("#563412", color.Value);
    }

    [Theory]
    [InlineData(0, unchecked((int)0xff123456))]
    [InlineData(14, unchecked((int)0x80123456))]
    public void CrystalHorizontalRuleRejectsUnqualifiedColorEncoding(int version, int headerColor) {
        var failure = Assert.Throws<ReportException>(() => ReadHorizontalRules(false, version: version, headerColor: headerColor));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains("Drawing line color or fill", failure.Message);
    }

    [Theory]
    [InlineData(1, 180, 1800, "section reference")]
    [InlineData(2, 280, 1800, "section height")]
    [InlineData(2, 180, 3800, "printable width")]
    public void CrystalHorizontalRuleRejectsTheWrongSectionOrOutOfBoundsStroke(int end, int top, int width, string diagnostic) {
        var failure = Assert.Throws<ReportException>(() => ReadHorizontalRules(false, end, top, width));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains(diagnostic, failure.Message);
    }

    [Fact]
    public void CrystalHorizontalRuleCanTouchTheBandBottomExactly() {
        var (definition, fields) = ReadHorizontalRules(false, headerTop: 313, headerHeight: 323);
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        rows.Rows.Add(1d, "Item");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        var rule = Assert.Single(Assert.Single(result.Pages).Items.OfType<PlacedReportRule>(), item => item.StrokeRgb == 0x563412);
        Assert.Equal(45.65, rule.Rectangle.Top, 4);
    }

    [Fact]
    public void CrystalSeparatorOnALaterReportHeaderStartsAtTheAuthoredBandBoundary() {
        byte[] contents = [.. DeclarativeDefinition(), .. RecordScopedPageLayout(
            includePageHeader: false, includeReportFooter: false,
            reportHeaderBands: [(400, [], false), (200, NativeHorizontalRuleRecord(1, 0, 1600, 0xc0c0c0), false)])];
        using var source = BlankSectionReport(contents);
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        for (short i = 1; i <= 3; i++) rows.Rows.Add(i, $"Order {i}");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Equal(2, result.PageCount);
        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        using var rendered = PdfDocument.Load(pdf.ToArray());
        var gray = OfficeColor.FromRgb(192, 192, 192);
        var stroke = Assert.Single(rendered.Render.Drawing(1).Shapes, shape => shape.Shape.StrokeColor == gray);
        Assert.Equal((30d, 30d, 80d, 0d, 1d),
            (stroke.X, stroke.Y, stroke.Shape.Width, stroke.Shape.Height, stroke.Shape.StrokeWidth));
        Assert.DoesNotContain(rendered.Render.Drawing(2).Shapes, shape => shape.Shape.StrokeColor == gray);

        using var rdl = new MemoryStream();
        RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        rdl.Position = 0;
        var report = XElement.Load(rdl);
        XNamespace ns = report.Name.Namespace;
        var separator = Assert.Single(report.Descendants(ns + "Line"));
        Assert.Equal("20pt", (string?)separator.Element(ns + "Top"));
        Assert.Equal("#C0C0C0", (string?)separator.Descendants(ns + "Color").Single());
    }

    [Fact]
    public void CrystalTerminalFooterBoundaryRuleStaysCenteredAtTheAuthoredFooterTop() {
        var (definition, fields) = ReadHorizontalRules(false, footerTop: 0, bottomFooter: true);
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        rows.Rows.Add(1d, "Item");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        var rules = Assert.Single(result.Pages).Items.OfType<PlacedReportRule>().ToArray();
        var boundary = Assert.Single(rules, item => item.Rectangle.Width == 80);
        Assert.Equal(new ReportRectangle(30, 90, 80, 0), boundary.Rectangle);
        Assert.Equal(1d, boundary.Thickness);
        Assert.Equal(new ReportRectangle(30, 103, 95, 0), rules.Last().Rectangle);

        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        using var rendered = PdfDocument.Load(pdf.ToArray());
        var savedRule = Assert.Single(rendered.Render.Drawing(1).Shapes, item => item.Shape.Width == 80);
        Assert.Equal(30d, savedRule.X);
        Assert.Equal(90d, savedRule.Y);
        Assert.Equal(1d, savedRule.Shape.StrokeWidth);

        var failure = Assert.Throws<ReportException>(() => ReadHorizontalRules(false, footerTop: 0));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains("In-band line section height", failure.Message);
    }

    [Fact]
    public void CrystalDottedRuleSurvivesPreparedPagesAndExportFormats() {
        var (definition, fields) = ReadHorizontalRules(false, headerStyle: 4);
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        rows.Rows.Add(1d, "Item");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.LayoutXlsx).Prepare(options).Run();

        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        using var rendered = PdfDocument.Load(pdf.ToArray());
        var page = rendered.Render.Drawing(1);
        var dotted = Assert.Single(page.Shapes, item => item.Shape.StrokeDashArray is { Count: > 0 });
        Assert.Equal(new[] { 1d, 1.5d }, dotted.Shape.StrokeDashArray);
        Assert.Equal(OfficeStrokeLineCap.Butt, dotted.Shape.StrokeLineCap);

        using var workbook = new MemoryStream();
        result.SaveAsLayoutXlsx(workbook, OfficeConversionLossPolicy.Allow);
        workbook.Position = 0;
        using var zip = new ZipArchive(workbook, ZipArchiveMode.Read);
        using var drawing = zip.GetEntry("xl/drawings/drawing1.xml")!.Open();
        XNamespace graphics = "http://schemas.openxmlformats.org/drawingml/2006/main";
        Assert.Equal("dot", (string?)Assert.Single(XDocument.Load(drawing).Descendants(graphics + "prstDash")).Attribute("val"));

        using var rdl = new MemoryStream();
        RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        var document = XDocument.Load(rdl);
        var ns = document.Root!.Name.Namespace;
        Assert.Single(document.Descendants(ns + "Line"), line => line.Element(ns + "Style")?.Element(ns + "Border")
            ?.Element(ns + "Style")?.Value == "Dotted");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CrystalExplicitLetterSetupRequiresAnUnambiguousRectangleAndKeepsTheHeaderRule(bool defaultForm) {
        var (definition, fields) = ReadHorizontalRules(false, version: 14, letterWidth: 12240, headerOption: 1, defaultForm: defaultForm);
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        rows.Rows.Add(1d, "Item");
        var options = new ReportRunOptions();
        options.SetData("Records", rows);
        options.Parameters.Set("LanguageCode", 11d);
        var page = Assert.Single(definition.Compile(ReportOutputs.Pdf).Prepare(options).Run().Pages);
        Assert.Equal((612d, 792d), (page.Width, page.Height));
        Assert.Equal(new ReportRectangle(30, 39, 90, 0), page.Items.OfType<PlacedReportRule>().First().Rectangle);
        Assert.Contains("Letter paper", Assert.Throws<ReportException>(() => ReadHorizontalRules(false,
            version: 14, letterWidth: 11904, headerOption: 1, defaultForm: defaultForm)).Message);
        Assert.Contains("drawing line", Assert.Throws<ReportException>(() => ReadHorizontalRules(false,
            version: 14, letterWidth: 12240, headerOption: 2)).Message);
    }

    [Fact]
    public void VersionElevenSolidDetailRuleStaysCenteredOnEachDetailBoundary() {
        var (definition, fields) = ReadHorizontalRules(false, version: 11, detailRule: true);
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        rows.Rows.Add(1d, "A");
        rows.Rows.Add(2d, "B");
        var options = new ReportRunOptions();
        options.Parameters.Set("LanguageCode", 11d);
        options.SetData("Records", rows);
        var output = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        var rules = output.Pages.SelectMany(page => page.Items).OfType<PlacedReportRule>()
            .Where(item => item.Rectangle.Width == 70d).ToArray();
        Assert.Equal(2, rules.Length);
        Assert.Equal(20d, rules[1].Rectangle.Top - rules[0].Rectangle.Top);
        Assert.All(rules, item => Assert.Equal(1d, item.Thickness));
    }

    private static (ReportDefinition Definition, IReadOnlyList<CrystalDatabaseField> Fields) ReadHorizontalRules(
        bool suppressFirstHeader, int headerEnd = 2, int headerTop = 180, int headerWidth = 1800, int headerHeight = 280,
        byte headerStyle = 1, int footerTop = 80, bool bottomFooter = false, int version = 0, int headerColor = 0x123456,
        int? letterWidth = null, int headerOption = 0, bool detailRule = false, bool defaultForm = false) {
        var unset = Reference(string.Empty, 0, 0xffff);
        byte[] Unset(int count) => Enumerable.Range(0, count).SelectMany(_ => unset).ToArray();
        byte[] Format(byte area, bool visible = true, bool printAtBottom = false) => Record(0x00ff,
            Record(0x00fe, [area], Word(0), Word(printAtBottom ? 1 : 0), Word(visible ? 1 : 0), Word(1),
                new byte[4], Word(printAtBottom ? 1 : 0), new byte[4], Word(printAtBottom ? 1 : 0), Word(0), Dword(-1),
                new byte[8], Name(string.Empty), new byte[7], Dword(0)), Unset(14));
        byte[] Band(ushort tag, byte area, int height, byte[]? line = null, bool visible = true, bool printAtBottom = false) => [
            .. Record(tag, Record(0x008c, Dword(height), Word(0), Word(line is null ? 0 : 1))),
            .. Record(0x009d), .. Format(area, visible, printAtBottom), .. line ?? [], .. Record((ushort)(tag + 1))
        ];
        byte[] Area(byte area, params byte[][] bands) => [
            .. Record(0x008a, Dword(0), Word(bands.Length)), .. Record(0x009c), .. Format(area),
            .. bands.SelectMany(item => item), .. Record(0x008b)
        ];
        var paper = CompactPortraitPageSetup(2);
        if (defaultForm) {
            paper[13] = 0;
            paper[23] = 4;
        }
        byte[] layout = [
            .. letterWidth.HasValue ? Record(0x0066, [0, 4, 9], Dword(int.MinValue), Dword(int.MinValue),
                Dword(int.MinValue), Dword(int.MinValue), paper)
                : Record(0x0066, new byte[3], Dword(200), Dword(200), Dword(200), Dword(200)),
            .. Record(0x018e, Dword(letterWidth ?? 4000), Dword(letterWidth.HasValue ? 15840 : 2400), Unset(4), Word(1)),
            .. Record(0x0084), .. Record(0x009b, [1], Word(0)),
            .. Area(1, Band(0x0091, 1, 200, visible: !suppressFirstHeader),
                Band(0x0091, 1, headerHeight, NativeHorizontalRuleRecord(headerEnd, headerTop, headerWidth, headerColor, headerStyle, option: headerOption))),
            .. Area(1, Band(0x0093, 1, 200, NativeHorizontalRuleRecord(5, 60, 1900))), .. Record(0x0085),
            .. Record(0x0082), .. Record(0x009b, [2], Word(0)),
            .. Area(2, Band(0x008d, 2, 200)), .. Area(2, Band(0x008f, 2, 200, NativeHorizontalRuleRecord(4, footerTop, 1600), printAtBottom: bottomFooter)),
            .. Record(0x0083),
            .. Record(0x0086), .. Record(0x009b, [4], Word(0)),
            .. Area(4, Band(0x0095, 4, 400, detailRule ? NativeHorizontalRuleRecord(3, 0, 1400) : null)), .. Area(4), .. Record(0x0087)
        ];
        byte[] source = [.. (version == 0 ? [] : Record(0x0064, Word(version), new byte[3])),
            .. DeclarativeDefinition(codeType: CrystalSavedFieldType.Number), .. layout];
        var limits = new OfficeLegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        var program = CrystalReportProgram.Read(source, fields, 16, limits, default);
        return (CrystalLayoutReader.Read(layout, fields, program, null!, 200, limits, default), fields);
    }

    private static byte[] NativeHorizontalRuleRecord(int end, int top, int width, int bgr = 0, byte style = 1, bool legacy = false, int option = 0, int left = 400) => [
        .. Record(0x00aa, Record(0x00a9, Record(0x009e, Dword(width), Dword(0), new byte[8], Name("Rule"), Dword(-1),
            Record(0x0151), Record(0x0165), Name(string.Empty), new byte[10], [0, 1, 0],
            legacy ? [] : Enumerable.Repeat(byte.MaxValue, 8).ToArray()),
            Word(end), Word(left + width), Word(top), Word(option)), Word(1)),
        .. Record(0x00be, Word(left), Word(top)),
        .. Record(0x00fd, Record(0x00fc, Word(1), [0, 6], Word(1), new byte[4], Name(string.Empty), Name(string.Empty),
            Word(0), Name(string.Empty), legacy ? [0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0] : []),
            UnsetTextReferences(legacy ? 11 : 14)),
        .. Record(0x00ed, Record(0x00ec, [0, 0, style, 0], new byte[6], Dword(bgr), Dword(-1), Dword(20),
            [1, 0, 0, 2, 0, 0, 0, 0, 0, 0, 0, 0]), UnsetTextReferences(11)),
        .. Record(0x00ab)
    ];
}
