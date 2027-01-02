using System.Data;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(11, false)]
    [InlineData(14, true)]
    public void GroupBreakUsesTheFirstRecordOfEachSortedGroup(int version, bool basic) {
        const string expression = "Not OnFirstRecord And Not OnLastRecord";
        string source = basic ? "Dim shouldBreak As Boolean\nshouldBreak = " + expression + "\nFormula = shouldBreak" : expression;
        var report = ReadGroupCaption(inHeader: true, printGroupDetails: true, groupAreaBreak: true,
            compactGroupBands: version == 11, producerMajor: version, headerObject: StandaloneGroupName(width: 3600),
            breakCondition: PrintCondition("New_Page_Before", 22, source, [], basic ? [5, 14] : [5]));
        using var rows = report.CreateDataTable("Records");
        foreach (string key in new[] { "C", "A", "B" }) rows.Rows.Add(key);
        var output = report.Compile(ReportOutputs.Pdf, OfficeLossPolicy.Fail)
            .Prepare(new ReportData { Tables = { ["Records"] = rows } }).Run();

        const string detail = "Regional register";
        Assert.Collection(output.Pages,
            page => Assert.Equal(new[] { "A", detail }, page.Items.OfType<PlacedReportText>().Select(text => text.Value)),
            page => Assert.Equal(new[] { "B", detail, "C", detail }, page.Items.OfType<PlacedReportText>().Select(text => text.Value)));
        using var xml = new MemoryStream();
        var error = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(report, xml, OfficeLossPolicy.Report));
        Assert.Contains(error.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_GROUP_BREAK");
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    public void NativeGroupHeaderRepeatsBeforeContinuedDetailsAndStaysOncePerGroupInFlow(int repeat) {
        var report = ReadGroupCaption(inHeader: true, printGroupDetails: true, repeatGroupHeader: repeat);
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        foreach (string key in new[] { "Beta", "Alpha", "Alpha", "Alpha", "Alpha" }) rows.Rows.Add(key);
        var options = new ReportData { Tables = { ["Records"] = rows } };

        var output = report.Compile(ReportOutputs.Pdf | ReportOutputs.HtmlResponsive).Prepare(options).Run();
        const string alpha = "Totals for Alpha:\t";
        const string beta = "Totals for Beta:\t";
        const string detail = "Regional register";
        Assert.Collection(output.Pages,
            page => Assert.Equal(new[] { alpha, detail, detail, detail }, page.Items.OfType<PlacedReportText>().Select(text => text.Value)),
            page => {
                var placed = page.Items.OfType<PlacedReportText>().ToArray();
                Assert.Equal(repeat == 0 ? new[] { detail, beta, detail } : new[] { alpha, detail, beta, detail },
                    placed.Select(text => text.Value));
                Assert.Equal(repeat == 0 ? new[] { 10d, 35d, 55d } : new[] { 10d, 30d, 55d, 75d },
                    placed.Select(text => text.Rectangle.Top));
            });
        foreach (var flow in new[] { output, report.Compile(ReportOutputs.HtmlResponsive).Prepare(options).Run() }) {
            using var html = new MemoryStream();
            var diagnostics = flow.SaveAsFlowHtml(html).Diagnostics;
            Assert.Equal(repeat == 1, diagnostics.Any(item => item.Code == "REPORT_FLOW_REPEATED_GROUP_HEADERS"));
            html.Position = 0;
            var values = XDocument.Load(html).Root!.Element("body")!.Descendants().Where(element => !element.HasElements);
            Assert.Single(values, element => element.Value.Trim() == alpha.Trim());
            Assert.Single(values, element => element.Value.Trim() == beta.Trim());
        }

        using var rdl = new MemoryStream();
        var conversion = ReportResultExports.SaveRdl(report, rdl, OfficeLossPolicy.Report);
        Assert.Equal(repeat == 1, conversion.Diagnostics.Any(item => item.Code == "RDL_EXPORT_CRYSTAL_REPEAT_GROUP_HEADER"));
        var root = XDocument.Load(rdl).Root!;
        var ns = root.Name.Namespace;
        var group = Assert.Single(root.Descendants(ns + "Group"), item => item.Element(ns + "GroupExpressions") is not null).Parent!;
        var header = group.Element(ns + "TablixMembers")!.Elements().First();
        Assert.Equal("After", (string?)header.Element(ns + "KeepWithGroup"));
        Assert.Equal(repeat == 1 ? "true" : null, (string?)header.Element(ns + "RepeatOnNewPage"));
    }

    [Fact]
    public void RepeatedHeaderEvaluatesTheCurrentGroupAndOnlyChangesOnContinuationPages() {
        var report = ReadGroupCaption(inHeader: true, printGroupDetails: true, repeatGroupHeader: 1,
            extraProgram: Calculated("Head", "ToText(GroupNumber,0) + (If InRepeatedGroupHeader Then '*' Else '')",
                CrystalSavedFieldType.String, false, false, [], printPhase: true),
            headerObject: StandaloneGroupName("@Head", 1, 6, width: 3600));
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        foreach (string key in new[] { "Beta", "Alpha", "Alpha", "Alpha", "Alpha" }) rows.Rows.Add(key);
        var output = report.Compile(ReportOutputs.Pdf).Prepare(new ReportData { Tables = { ["Records"] = rows } }).Run();

        const string detail = "Regional register";
        Assert.Collection(output.Pages,
            page => Assert.Equal(new[] { "1", detail, detail, detail }, page.Items.OfType<PlacedReportText>().Select(text => text.Value)),
            page => Assert.Equal(new[] { "1*", detail, "2", detail }, page.Items.OfType<PlacedReportText>().Select(text => text.Value)));
    }

    [Theory]
    [InlineData(11, false)]
    [InlineData(14, true)]
    public void GroupSectionVisibilityUsesThePageBeingPrinted(int version, bool basic) {
        var suppress = basic
            ? PrintCondition("Section_Visibility", 22, "Formula = Not InRepeatedGroupHeader", [], 5, 14)
            : PrintCondition("Section_Visibility", 22, "InRepeatedGroupHeader", [], 5);
        var report = ReadGroupCaption(inHeader: true, printGroupDetails: true, repeatGroupHeader: 1,
            producerMajor: version, headerObject: StandaloneGroupName(), headerVisibility: suppress);
        using var rows = report.CreateDataTable("Records");
        for (int i = 0; i < 7; i++) rows.Rows.Add("Alpha");
        var result = report.Compile(ReportOutputs.Pdf).Prepare(new ReportData(rows)).Run();
        const string detail = "Regional register";
        string[] heading = ["Alpha", detail, detail, detail];
        string[] plain = [detail, detail, detail, detail];
        Assert.Collection(result.Pages,
            page => Assert.Equal(basic ? plain : heading, page.Items.OfType<PlacedReportText>().Select(text => text.Value)),
            page => Assert.Equal(basic ? heading : plain, page.Items.OfType<PlacedReportText>().Select(text => text.Value)));
        using var destination = new MemoryStream();
        var ex = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(report, destination, OfficeLossPolicy.Report));
        Assert.Contains(ex.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_LAYOUT");
    }

    [Fact]
    public void AGroupMovingItsFirstRowToTheNextPageHasNotStartedYet() {
        var report = ReadGroupCaption(inHeader: true, printGroupDetails: true, repeatGroupHeader: 1, producerMajor: 14,
            headerObject: StandaloneGroupName(), headerVisibility: PrintCondition("Section_Visibility", 22,
                "Formula = Not InRepeatedGroupHeader", [], 5, 14));
        using var rows = report.CreateDataTable("Records");
        for (int i = 0; i < 9; i++) rows.Rows.Add(i < 4 ? "Alpha" : "Beta");
        var result = report.Compile(ReportOutputs.Pdf).Prepare(new ReportData(rows)).Run();
        const string detail = "Regional register";
        Assert.Collection(result.Pages,
            page => Assert.Equal(Enumerable.Repeat(detail, 4), page.Items.OfType<PlacedReportText>().Select(text => text.Value)),
            page => Assert.Equal(Enumerable.Repeat(detail, 4), page.Items.OfType<PlacedReportText>().Select(text => text.Value)),
            page => Assert.Equal(new[] { "Beta", detail }, page.Items.OfType<PlacedReportText>().Select(text => text.Value)));
    }

    [Fact]
    public void NativeGroupFooterAloneDoesNotTriggerARepeatedGroupHeader() {
        var report = ReadGroupCaption(inHeader: true, printGroupDetails: true, repeatGroupHeader: 1, includeFooterCaption: true);
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        for (int i = 0; i < 3; i++) rows.Rows.Add("Alpha");
        var output = report.Compile(ReportOutputs.Pdf).Prepare(new ReportData { Tables = { ["Records"] = rows } }).Run();
        Assert.Collection(output.Pages,
            page => Assert.Equal(4, page.Items.OfType<PlacedReportText>().Count()),
            page => Assert.Equal("Totals for Alpha:\t", Assert.Single(page.Items.OfType<PlacedReportText>()).Value));
    }

    [Fact]
    public void NativeGroupHeaderAndDetailMustFitTogetherOnTheContinuationPage() {
        var report = ReadGroupCaption(inHeader: true, printGroupDetails: true, repeatGroupHeader: 1, detailHeight: 1800);
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        rows.Rows.Add("Alpha");
        var prepared = report.Compile(ReportOutputs.Pdf).Prepare(new ReportData { Tables = { ["Records"] = rows } });
        var issue = Assert.Throws<ReportException>(() => prepared.Run());
        Assert.Equal("REPORT_BAND_OVERFLOW", issue.Code);
    }

    [Fact]
    public void NativeGroupHeaderRepeatRejectsAnUnknownFlag() {
        var report = ReadGroupCaption(inHeader: true, printGroupDetails: true, repeatGroupHeader: 2);
        var issue = Assert.Throws<ReportException>(() => report.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", issue.Code);
        Assert.Contains("group areas", issue.Message);
    }
}
