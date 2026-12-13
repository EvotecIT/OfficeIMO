using System.Data;
using System.Xml.Linq;
using OfficeIMO.Core;
using OfficeIMO.Pdf;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false, 2600, 1, 1, 55d)]
    [InlineData(true, 2600, 1, 1, 80d)]
    [InlineData(true, 2600, 2, 1, 80d)]
    [InlineData(true, 2500, 2, 2, 75d)]
    public void NativeBottomReportFooterSitsAbovePageFooterAndMovesIntactToNextPage(bool bottom,
        int pageHeightTwips, int detailCount, int pageCount, double reportFooterTop) {
        var (definition, options) = BottomReportFooter(bottom, pageHeightTwips, detailCount);
        using var rows = options.Data["Records"];
        var plan = definition.Compile(ReportOutputs.Pdf | ReportOutputs.FlowHtml);
        var output = plan.Prepare(options).Run();

        Assert.Equal(pageCount, output.Pages.Count);
        double pageFooterTop = pageHeightTwips / 20d - 30d;
        var texts = output.Pages.Select(page => page.Items.OfType<PlacedReportText>().ToArray()).ToArray();
        foreach (var page in texts) {
            Assert.Equal(("Page caption", 10d), (page[0].Value, page[0].Rectangle.Top));
            var footer = page.Last();
            Assert.Equal(("Page footer", pageFooterTop), (footer.Value, footer.Rectangle.Top));
        }
        var finalPage = texts.Last();
        var reportFooter = finalPage[finalPage.Length - 2];
        Assert.Equal(("Report closing", reportFooterTop), (reportFooter.Value, reportFooter.Rectangle.Top));
        Assert.Equal(Enumerable.Range(1, detailCount).Select(row => $"Row {row}"),
            texts[0].Skip(1).Take(detailCount).Select(item => item.Value));
        Assert.Equal(pageCount == 1 ? detailCount + 3 : 3, finalPage.Length);
        if (pageCount > 1) Assert.Equal(detailCount + 2, texts[0].Length);

        foreach (var result in new[] { output, definition.Compile(ReportOutputs.FlowHtml).Prepare(options).Run() }) {
            var flow = Assert.Single(result.FlowSections);
            Assert.Equal(Enumerable.Range(1, detailCount).Select(row => $"Row {row}").Append("Report closing"),
                flow.Body.SelectMany(band => band.Items.OfType<PlacedReportText>()).Select(item => item.Value));
        }
    }

    [Theory]
    [InlineData(false, false, 25)]
    [InlineData(true, false, 45)]
    [InlineData(false, true, 65)]
    public void NativeBottomReportFooterConvertsAfterTheDataWithExplicitPlacementLoss(bool afterEarlierFooter, bool withTitle, int designTop) {
        var (definition, options) = BottomReportFooter(bottom: true, pageHeight: 2600, detailCount: 1,
            bottomIncludesEarlierFooter: afterEarlierFooter, withTitle: withTitle);
        using var rows = options.Data["Records"];
        string destination = Path.GetTempFileName();
        try {
            File.WriteAllBytes(destination, [42]);
            var failure = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, destination));
            Assert.Contains(failure.Report.Diagnostics, IsPlacementLoss);
            Assert.Equal(42, Assert.Single(File.ReadAllBytes(destination)));

            var conversion = RdlReport.Save(definition, destination, OfficeConversionLossPolicy.Allow);

            Assert.Single(conversion.Diagnostics, IsPlacementLoss);
            Assert.Equal(withTitle, conversion.Diagnostics.Any(item => item.Code == "RDL_EXPORT_CRYSTAL_FOOTER_PAGE_HEADER" &&
                item.LossKind == OfficeConversionLossKind.Omission));
            var report = XDocument.Load(destination);
            var ns = report.Root!.Name.Namespace;
            var body = Assert.Single(report.Descendants(ns + "Body"));
            var bodyItems = body.Element(ns + "ReportItems")!.Elements().ToArray();
            Assert.Equal(withTitle ? new[] { ns + "Textbox", ns + "Tablix", ns + "Rectangle" }
                : new[] { ns + "Tablix", ns + "Rectangle" }, bodyItems.Select(item => item.Name));
            var rectangle = bodyItems.Last();
            Assert.Equal($"{designTop}pt", rectangle.Element(ns + "Top")?.Value);
            Assert.Equal("20pt", rectangle.Element(ns + "Height")?.Value);
            Assert.Equal("true", rectangle.Element(ns + "KeepTogether")?.Value);
            Assert.Equal("Report closing", Assert.Single(rectangle.Descendants(ns + "Value")).Value);
            var tablix = bodyItems[bodyItems.Length - 2];
            Assert.Equal(afterEarlierFooter, tablix.Descendants(ns + "Value").Any(value => value.Value == "Subtotal"));
            if (withTitle) {
                Assert.Empty(report.Descendants(ns + "PageHeader"));
                Assert.Equal("Page caption", Assert.Single(bodyItems[0].Descendants(ns + "Value")).Value);
                Assert.Single(tablix.Descendants(ns + "Value"), value => value.Value == "Page caption");
            } else {
                var pageHeader = Assert.Single(report.Descendants(ns + "PageHeader"));
                Assert.Equal("Page caption", Assert.Single(pageHeader.Descendants(ns + "Value")).Value);
            }
            var pageFooter = Assert.Single(report.Descendants(ns + "PageFooter"));
            Assert.Equal("20pt", pageFooter.Element(ns + "Height")?.Value);
            Assert.Equal("Page footer", Assert.Single(pageFooter.Descendants(ns + "Value")).Value);
        } finally {
            File.Delete(destination);
        }

        static bool IsPlacementLoss(OfficeDiagnostic diagnostic) =>
            diagnostic.Code == "RDL_EXPORT_CRYSTAL_FOOTER_PLACEMENT" && diagnostic.LossKind == OfficeConversionLossKind.Omission;
    }

    [Fact]
    public void NativeSuppressedBottomReportFooterDoesNotForceAPage() {
        var (definition, options) = BottomReportFooter(bottom: true, pageHeight: 2500, detailCount: 2, suppressed: true);
        using var rows = options.Data["Records"];
        var output = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Equal(new[] { "Page caption", "Row 1", "Row 2", "Page footer" },
            Assert.Single(output.Pages).Items.OfType<PlacedReportText>().Select(item => item.Value));
    }

    [Theory]
    [InlineData(true, false, 1, 3)]
    [InlineData(true, false, 0, 3)]
    [InlineData(false, true, 1, 2)]
    [InlineData(false, true, 3, 3)]
    public void NativeReportFooterBreakStartsTheAuthoredFooterOnANewPage(bool areaBreak, bool sectionBreak,
        int detailCount, int pageCount) {
        var (definition, options) = BottomReportFooter(bottom: false, pageHeight: 2600, detailCount: detailCount,
            bottomIncludesEarlierFooter: true, areaBreak: areaBreak, sectionBreak: sectionBreak);
        using var rows = options.Data["Records"];
        var prepared = definition.Compile(ReportOutputs.Pdf | ReportOutputs.FlowHtml | ReportOutputs.TabularXlsx).Prepare(options);
        var result = prepared.Run();
        Assert.Equal(pageCount, result.PageCount);
        Assert.Equal(detailCount, Assert.Single(result.Tables).Rows.Count);
        Assert.Equal(new[] { "Page caption", "Report closing", "Page footer" }, Text(result.Pages.Last()));
        var subtotalPage = Assert.Single(result.Pages, page => Text(page).Contains("Subtotal"));
        Assert.Equal(areaBreak, !Text(subtotalPage).Any(value => value.StartsWith("Row ", StringComparison.Ordinal)));
        Assert.Equal(Enumerable.Range(1, detailCount).Select(row => $"Row {row}").Append("Subtotal").Append("Report closing"),
            Assert.Single(result.FlowSections).Body.SelectMany(band => band.Items.OfType<PlacedReportText>()).Select(item => item.Value));

        using var rdl = new MemoryStream();
        var saved = RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        Assert.Contains(saved.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_FOOTER_PAGE_BREAK"
            && item.LossKind == OfficeConversionLossKind.Approximation);
        var report = XDocument.Load(rdl);
        var ns = report.Root!.Name.Namespace;
        var body = Assert.Single(report.Descendants(ns + "Body"));
        var tablix = Assert.Single(body.Descendants(ns + "Tablix"));
        Assert.Empty(tablix.Descendants(ns + "PageBreak"));
        Assert.Equal(!areaBreak, tablix.Descendants(ns + "Value").Any(value => value.Value == "Subtotal"));
        var breaks = body.Descendants(ns + "PageBreak").ToArray();
        Assert.All(breaks, pageBreak => Assert.Equal("Start", pageBreak.Element(ns + "BreakLocation")?.Value));
        Assert.Equal(areaBreak ? new[] { "Subtotal", "Report closing" } : new[] { "Report closing" },
            breaks.Select(pageBreak => Assert.Single(pageBreak.Parent!.Descendants(ns + "Value")).Value));
        Assert.Equal("Page caption", Assert.Single(report.Descendants(ns + "PageHeader").Descendants(ns + "Value")).Value);

        static IEnumerable<string> Text(ReportPage page) => page.Items.OfType<PlacedReportText>().Select(item => item.Value);
    }

    [Fact]
    public void ReportFooterWithPageBreakMustFitBelowTheRepeatingPageHeader() {
        var (definition, options) = BottomReportFooter(bottom: false, pageHeight: 2600, detailCount: 1,
            withTitle: true, areaBreak: true, reportFooterHeight: 1500);
        using var rows = options.Data["Records"];
        var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf).Prepare(options).Run());
        Assert.Equal("REPORT_BAND_OVERFLOW", failure.Code);
        using var existing = new MemoryStream(new byte[] { 42 });
        var refused = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, existing, OfficeConversionLossPolicy.Allow));
        Assert.Contains(refused.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_FOOTER_PLACEMENT");
        Assert.Equal(new byte[] { 42 }, existing.ToArray());
    }

    [Fact]
    public void SuppressedReportFooterWithAreaBreakLeavesTheExistingPage() {
        var (definition, options) = BottomReportFooter(bottom: false, pageHeight: 2600, detailCount: 1, suppressed: true, areaBreak: true);
        using var rows = options.Data["Records"];
        var output = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Equal(new[] { "Page caption", "Row 1", "Page footer" },
            Assert.Single(output.Pages).Items.OfType<PlacedReportText>().Select(item => item.Value));
    }

    [Fact]
    public void InBandFooterRuleIsCenteredAndDrawnOnlyOnTheFinalPage() {
        var definition = FooterRule(section: 1, x: 400, bottom: 240);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        for (short i = 1; i <= 4; i++) rows.Rows.Add(i, $"Row {i}");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable> { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        using var rendered = PdfDocument.Load(pdf.ToArray());
        var blue = OfficeColor.FromRgb(0, 64, 128);
        Assert.Equal(2, result.PageCount);
        Assert.DoesNotContain(rendered.Render.Drawing(1).Shapes, shape => shape.Shape.FillColor == blue);
        var stroke = Assert.Single(rendered.Render.Drawing(2).Shapes, shape => shape.Shape.FillColor == blue);
        Assert.Equal(29.5, stroke.X, 2);
        Assert.Equal(37d, stroke.Y, 2);
        Assert.Equal(1d, stroke.Shape.Width, 2);
        Assert.Equal(10d, stroke.Shape.Height, 2);
    }

    [Theory]
    [InlineData(0, 400, 240)]
    [InlineData(1, 5, 240)]
    [InlineData(1, 8600, 240)]
    [InlineData(1, 400, 245)]
    public void InvalidInBandFooterRuleRefusesPrint(int section, int x, int bottom) {
        var definition = FooterRule(section, x, bottom);
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf)).Code);
        definition.Compile(ReportOutputs.TabularXlsx);
    }

    private static ReportDefinition FooterRule(int section, int x, int bottom) {
        byte[] line = [
            .. Record(0x00aa, Record(0x00a9, Record(0x009e, Dword(0), Dword(200), new byte[8], Name("Detail edge"),
                Dword(-1), Record(0x0151), Record(0x0165), Name(string.Empty), new byte[10], [0, 1, 0], Enumerable.Repeat(byte.MaxValue, 8).ToArray()),
                Word(section), Word(x), Word(bottom), Word(0)), Word(0)),
            .. Record(0x00be, Word(x), Word(40)),
            .. Record(0x00fd, Record(0x00fc, Word(1), [0, 6], Word(1), Word(0), Word(0), Name(string.Empty), Name(string.Empty),
                Word(0), Name(string.Empty), [0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0]), UnsetTextReferences(14)),
            .. Record(0x00ed, Record(0x00ec, [1, 0, 0, 0], new byte[6], Dword(0x804000), Dword(-1), Dword(20),
                [1, 0, 0, 2], new byte[8]), UnsetTextReferences(11)),
            .. Record(0x00ab)
        ];
        byte[] contents = [.. Record(0x0064, Word(14), new byte[3]), .. DeclarativeDefinition(),
            .. RecordScopedPageLayout(includePageHeader: false, reportFooterObject: line)];
        using var input = BlankSectionReport(contents);
        return CrystalReportImport.LoadReport(input, [], useSavedData: false, 360).Definition;
    }

    [Theory]
    [InlineData(503, true)]
    [InlineData(511, false)]
    public void VersionTwelveVerticalRuleCanStraddleTheLastDetailEdgeWithinHalfAStroke(int end, bool fits) {
        var (definition, options) = BottomReportFooter(false, 3100, 2, withTitle: true,
            pageHeaderDrawing: VerticalDetailEdge(end), includePageFooter: false, versionTwelve: true);
        using var rows = options.Data["Records"];
        if (!fits) {
            var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
            Assert.Contains("Vertical line anchored band bounds", failure.Message);
            return;
        }
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        var page = Assert.Single(result.Pages);
        var line = Assert.Single(page.Items.OfType<PlacedReportRule>());
        var last = Assert.Single(page.Items.OfType<PlacedReportText>(), item => item.Value == "Row 2");
        Assert.Equal(last.Rectangle.Top + end / 20d, line.Rectangle.Top + line.Rectangle.Height, 3);
    }

    private static byte[] VerticalDetailEdge(int end) => [
        .. Record(0x00aa, Record(0x00a9, Record(0x009e, Dword(0), Dword(500), new byte[8], Name("Detail edge"),
            Dword(-1), Record(0x0151), Record(0x0165), Name(string.Empty), new byte[10], [0, 1, 0]),
            Word(2), Word(0), Word(end), Word(0)), Word(0)),
        .. Record(0x00be, Word(0), Word(0)),
        .. Record(0x00fd, Record(0x00fc, Word(1), [0, 6], Word(1), Word(0), Word(0), Name(string.Empty), Name(string.Empty),
            Word(0), Name(string.Empty), [0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0]), UnsetTextReferences(11)),
        .. Record(0x00ed, Record(0x00ec, [1, 0, 0, 0], new byte[6], Dword(0), Dword(-1), Dword(20),
            [1, 0, 0, 2], new byte[8]), UnsetTextReferences(11)),
        .. Record(0x00ab)
    ];

    [Fact]
    public void ReportFooterBreakDoesNotMoveTheOnlyEndAnchorOfAVerticalRule() {
        byte[] line = VerticalDetailEdge(200);
        var (samePage, options) = BottomReportFooter(bottom: false, pageHeight: 2600, detailCount: 0,
            withTitle: true, pageHeaderDrawing: line, includePageFooter: false);
        using var rows = options.Data["Records"];
        var output = samePage.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Single(Assert.Single(output.Pages).Items.OfType<PlacedReportRule>());

        var (breakBefore, breakOptions) = BottomReportFooter(bottom: false, pageHeight: 2600, detailCount: 0,
            withTitle: true, pageHeaderDrawing: line, includePageFooter: false, areaBreak: true);
        using var breakRows = breakOptions.Data["Records"];
        _ = breakBefore.Compile(ReportOutputs.TabularXlsx);
        var refusal = Assert.Throws<ReportException>(() => breakBefore.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", refusal.Code);
        Assert.Contains("Report footer page breaks with spanning drawings", refusal.Message);
    }

    [Fact]
    public void NativeBottomReportFooterMayFollowAnOrdinaryReportFooter() {
        var (definition, options) = BottomReportFooter(bottom: true, pageHeight: 3100, detailCount: 1, bottomIncludesEarlierFooter: true);
        using var rows = options.Data["Records"];
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        var items = Assert.Single(result.Pages).Items.OfType<PlacedReportText>();
        Assert.Equal(new[] { ("Page caption", 10d), ("Row 1", 30d), ("Subtotal", 55d), ("Report closing", 105d), ("Page footer", 125d) },
            items.Select(item => (item.Value, item.Rectangle.Top)));

        var (unsupported, rejectedOptions) = BottomReportFooter(bottom: true, pageHeight: 3100, detailCount: 1,
            bottomIncludesEarlierFooter: true, bottomFirst: true);
        using var rejectedRows = rejectedOptions.Data["Records"];
        var failure = Assert.Throws<ReportException>(() => unsupported.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains("before another report footer", failure.Message);
    }

    [Fact]
    public void NativeReportFooterAreaAppliesBottomPlacementOnlyToOneSectionAndRetainsSuppression() {
        var (definition, options) = BottomReportFooter(false, 2600, 1, bottomArea: true);
        using var rows = options.Data["Records"];
        var page = Assert.Single(definition.Compile(ReportOutputs.Pdf).Prepare(options).Run().Pages);
        Assert.Equal(80d, Assert.Single(page.Items.OfType<PlacedReportText>(), text => text.Value == "Report closing").Rectangle.Top);
        var (hidden, hiddenOptions) = BottomReportFooter(false, 2600, 1, suppressed: true, hiddenArea: true);
        using var hiddenRows = hiddenOptions.Data["Records"];
        var output = hidden.Compile(ReportOutputs.Pdf).Prepare(hiddenOptions).Run();
        Assert.Equal(new[] { "Page caption", "Row 1", "Page footer" },
            Assert.Single(output.Pages).Items.OfType<PlacedReportText>().Select(text => text.Value));
        var (multiple, multipleOptions) = BottomReportFooter(false, 2600, 1, bottomIncludesEarlierFooter: true, bottomArea: true);
        using var multipleRows = multipleOptions.Data["Records"];
        Assert.Contains("multi-section", Assert.Throws<ReportException>(() => multiple.Compile(ReportOutputs.Pdf)).Message);
    }

    private static (ReportDefinition Definition, ReportRunOptions Options) BottomReportFooter(bool bottom, int pageHeight,
        int detailCount, bool suppressed = false, bool bottomIncludesEarlierFooter = false, bool bottomFirst = false,
        bool withTitle = false, bool areaBreak = false, bool sectionBreak = false, int reportFooterHeight = 400,
        byte[]? pageHeaderDrawing = null, bool includePageFooter = true, bool bottomArea = false, bool hiddenArea = false,
        bool versionTwelve = false) {
        byte[] formulas = [
            .. Label("Page caption", "Page caption"),
            .. Label("Page footer", "Page footer"),
            .. Label("Closing", "Report closing"),
            .. Label("Subtotal", "Subtotal")
        ];
        byte[]? hidden = suppressed ? [.. Record(0x00a5), .. Record(0x00a6)] : null;
        byte[] contents = [.. (bottomArea || hiddenArea || versionTwelve ? Record(0x0064, Word(versionTwelve ? 12 : 14), new byte[3]) : []),
            .. DeclarativeDefinition(extraFormulas: formulas),
            .. RecordScopedPageLayout(headerName: "@Page caption", headerIndex: 7, conditionalPageHeader: false,
                pageHeaderBackground: pageHeaderDrawing, pageFooterName: includePageFooter ? "@Page footer" : null,
                pageFooterIndex: 8, footerName: "@Closing", footerIndex: 9,
                pageHeight: pageHeight, suppressedReportFooter: hidden, printReportFooterAtBottom: bottom, includeReportHeader: withTitle,
                additionalReportFooter: bottomIncludesEarlierFooter ? ("@Subtotal", 10, bottomFirst) : null,
                reportFooterAreaBreak: areaBreak, reportFooterSectionBreak: sectionBreak, reportFooterHeight: reportFooterHeight,
                bottomFooterArea: bottomArea, hiddenFooterArea: hiddenArea)];
        using var source = BlankSectionReport(contents);
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        for (short row = 1; row <= detailCount; row++) rows.Rows.Add(row, $"Row {row}");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        return (definition, options);

        static byte[] Label(string name, string text) => Calculated(name, $"'{text}'", CrystalSavedFieldType.String,
            false, false, [], textBytes: (text.Length + 1) * 2);
    }
}
