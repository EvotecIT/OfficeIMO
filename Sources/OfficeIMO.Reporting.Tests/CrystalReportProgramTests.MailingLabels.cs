using System.Data;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;
using OfficeIMO.Reporting.Word;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(true, 550)]
    [InlineData(false, 560)]
    public void NativeMailingLabelsPlaceBlankSlotsAndFitOnlyCompleteRows(bool hasAuthoredPaper, double width) {
        using var native = MailingLabelReport(hasAuthoredPaper);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200, defaultPaperTwips: (11200, 2100));
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add(1, DBNull.Value);
        rows.Rows.Add(2, "B");
        rows.Rows.Add(3, "C");
        rows.Rows.Add(4, "D");
        rows.Rows.Add(5, "E");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);

        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.TabularXlsx).Prepare(options).Run();
        Assert.Collection(result.Pages,
            first => Assert.Equal(new[] { ("B", 280d, 10d), ("C", 10d, 45d), ("D", 280d, 45d) }, TextPositions(first)),
            last => Assert.Equal(new[] { ("E", 10d, 10d) }, TextPositions(last)));
        Assert.All(result.Pages, page => Assert.Equal((width, 105d), (page.Width, page.Height)));
        Assert.Equal(5, Assert.Single(result.Tables).Rows.Count);
        Assert.Equal("REPORT_FLOW_DETAIL_COLUMNS",
            Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.FlowHtml)).Code);
        var flow = definition.Compile(ReportOutputs.Pdf | ReportOutputs.FlowHtml | ReportOutputs.Docx | ReportOutputs.Rtf,
            OfficeConversionLossPolicy.Allow).Prepare(options).Run();
        Assert.Equal(new[] { "B", "C", "D", "E" }, Assert.Single(flow.FlowSections).Body.SelectMany(band => band.Items)
            .OfType<PlacedReportText>().Where(item => item.Value.Length != 0).Select(item => item.Value));
        using var html = new MemoryStream();
        using var word = new MemoryStream();
        using var rtf = new MemoryStream();
        Assert.All(new[] { flow.SaveAsFlowHtml(html), flow.SaveAsDocx(word, OfficeConversionLossPolicy.Allow),
            flow.SaveAsRtf(rtf, OfficeConversionLossPolicy.Allow) }, flowConversion =>
            Assert.Contains(flowConversion.Diagnostics, item => item.Code == "REPORT_FLOW_DETAIL_COLUMNS"
                && item.LossKind == OfficeConversionLossKind.Omission));

        using var output = new MemoryStream();
        var conversion = RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_DETAIL_COLUMNS"
            && item.LossKind == OfficeConversionLossKind.Omission);
        var report = XDocument.Load(output);
        XNamespace ns = report.Root!.Name.Namespace;
        Assert.Contains(report.Descendants(ns + "Value"), value => value.Value == "=Fields!Items_Label.Value");
    }

    [Fact]
    public void NativeMailingLabelRowUsesTheTallestColumnBeforeTheNextRow() {
        using var native = MailingLabelReport(growing: true);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add(1, "Left");
        rows.Rows.Add(2, "Top\nMiddle\nBottom");
        rows.Rows.Add(3, "Next");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);

        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        var text = Assert.Single(result.Pages).Items.OfType<PlacedReportText>().ToArray();
        Assert.Equal(3, text.Length);
        Assert.Equal(text[0].Rectangle.Top, text[1].Rectangle.Top);
        Assert.True(text[1].Rectangle.Height > 25);
        Assert.Equal(text[1].Rectangle.Top + text[1].Rectangle.Height + 10, text[2].Rectangle.Top, precision: 3);
    }

    [Theory]
    [InlineData(true, 1, false, 5200, "direction")]
    [InlineData(true, 0, true, 5200, "Multiple column declarations")]
    [InlineData(false, 0, false, 5200, "paper size")]
    [InlineData(true, 0, false, 4900, "textbox width")]
    public void NativeMailingLabelsWithUnknownSettingsKeepTabularAccess(bool hasPaper, int direction, bool duplicate,
        int columnWidth, string reason) {
        using var native = MailingLabelReport(hasPaper, direction, duplicate, columnWidth: columnWidth);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains(reason, failure.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(ReportOutputs.TabularXlsx, definition.Compile(ReportOutputs.TabularXlsx).Outputs);
    }

    private static IEnumerable<(string Text, double X, double Y)> TextPositions(ReportPage page) =>
        page.Items.OfType<PlacedReportText>().Where(item => item.Value.Length != 0)
            .Select(item => (item.Value, item.Rectangle.Left, item.Rectangle.Top));

    private static MemoryStream MailingLabelReport(bool hasPaper = true, int direction = 0, bool duplicate = false,
        bool growing = false, int columnWidth = 5200) {
        byte[] columns = Record(0x006c, Name(string.Empty), Name(string.Empty), Dword(columnWidth), Dword(0),
            Dword(200), Dword(200), [(byte)direction], Word(0));
        byte[] labelSetup = Record(0x0066, [2, 0, 0], Enumerable.Repeat(Dword(int.MinValue), 4).SelectMany(part => part).ToArray(),
            [0, 0, 0, 1, 0, 1, 0, 1, 0, 0, 0, 0, 0, 1, 0, 0,
                0, 1, 0, 0, 0, 0, 0, 3, 0, 0, 0, 0, 0, 0, 0, 0,
                0, 1, 0, 0, 0, 0, 0, 100, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0],
            [0x39, 0x51, 7, 0], [0, 0, 0, 0, 1, 0, 0, 0, 0, 0],
            [0xf9, 0x65, 7, 0, 0, 0, 0, 0], [0, 0, 0, 0, 0, 1, 0, 0, 0, 100, 0, 0, 0, 1, 0, 0, 0, 0, 0]);
        byte[] paper = hasPaper ? Record(0x018e, Dword(11000), Dword(2100),
            Enumerable.Repeat(Reference(string.Empty, 0, 0xffff), 4).SelectMany(part => part).ToArray(), Word(1)) : [];
        return BlankSectionReport([.. Record(0x0064, Word(11), new byte[5], Name("Mail labels")),
            .. DeclarativeDefinition(includeSavedDataSelection: false),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false, growDetail: growing,
                pageRecords: [.. labelSetup, .. columns, .. (duplicate ? columns : []), .. paper])]);
    }
}
