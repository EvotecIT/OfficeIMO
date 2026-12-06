using System.Data;
using System.Xml.Linq;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    public void NativeGroupHeaderRepeatsBeforeContinuedDetailsAndStaysOncePerGroupInFlow(int repeat) {
        var report = ReadGroupCaption(inHeader: true, printGroupDetails: true, repeatGroupHeader: repeat);
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        foreach (string key in new[] { "Beta", "Alpha", "Alpha", "Alpha", "Alpha" }) rows.Rows.Add(key);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };

        var output = report.Compile(ReportOutputs.Pdf | ReportOutputs.FlowHtml).Prepare(options).Run();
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
        foreach (var flow in new[] { output, report.Compile(ReportOutputs.FlowHtml).Prepare(options).Run() }) {
            using var html = new MemoryStream();
            var diagnostics = flow.SaveAsFlowHtml(html).Diagnostics;
            Assert.Equal(repeat == 1, diagnostics.Any(item => item.Code == "REPORT_FLOW_REPEATED_GROUP_HEADERS"));
            html.Position = 0;
            var values = XDocument.Load(html).Root!.Element("body")!.Descendants().Where(element => !element.HasElements);
            Assert.Single(values, element => element.Value.Trim() == alpha.Trim());
            Assert.Single(values, element => element.Value.Trim() == beta.Trim());
        }

        using var rdl = new MemoryStream();
        var conversion = RdlReport.Save(report, rdl, OfficeConversionLossPolicy.Allow);
        Assert.Equal(repeat == 1, conversion.Diagnostics.Any(item => item.Code == "RDL_EXPORT_CRYSTAL_REPEAT_GROUP_HEADER"));
        var root = XDocument.Load(rdl).Root!;
        var ns = root.Name.Namespace;
        var group = Assert.Single(root.Descendants(ns + "Group"), item => item.Element(ns + "GroupExpressions") is not null).Parent!;
        var header = group.Element(ns + "TablixMembers")!.Elements().First();
        Assert.Equal("After", (string?)header.Element(ns + "KeepWithGroup"));
        Assert.Equal(repeat == 1 ? "true" : null, (string?)header.Element(ns + "RepeatOnNewPage"));
    }

    [Fact]
    public void NativeGroupFooterAloneDoesNotTriggerARepeatedGroupHeader() {
        var report = ReadGroupCaption(inHeader: true, printGroupDetails: true, repeatGroupHeader: 1, includeFooterCaption: true);
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        for (int i = 0; i < 3; i++) rows.Rows.Add("Alpha");
        var output = report.Compile(ReportOutputs.Pdf).Prepare(new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } }).Run();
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
        var prepared = report.Compile(ReportOutputs.Pdf).Prepare(new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } });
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
