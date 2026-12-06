using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void NativeIndependentUnderlaidHeaderUsesItsOwnDataAndFitsThePrintableWidth(bool useSavedData) {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: true, out _, positioned: true, underlaidHeaderLeft: 3200);
        var (definition, saved) = CrystalReportImport.LoadReport(source, new byte[16], useSavedData, 240);
        using var parent = saved ?? HeaderChildRows(19, -20);
        using var child = HeaderChildRows(31, 42);
        int requests = 0;
        var options = new ReportRunOptions {
            Culture = CultureInfo.InvariantCulture, Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = parent },
            SubreportResolver = (request, _) => {
                Assert.False(useSavedData);
                Assert.Equal(ReportBandKind.ReportHeader, request.Site.Band);
                Assert.Equal("ChildSection", request.Site.SectionName);
                Assert.Equal("Subdocument 1", request.ChildId);
                Assert.Empty(request.Parameters);
                Assert.Null(request.PageNumber);
                Assert.Null(request.DetailRowIndex);
                Assert.Equal(typeof(short), request.Columns["Items.Code"]);
                requests++;
                return child;
            }
        };
        var dataOnly = definition.Compile(ReportOutputs.DataXml).Prepare(options).Run();
        Assert.Equal(0, requests);
        Assert.Equal(2, dataOnly.Tables.Single().Rows.Count);

        var prepared = definition.Compile(ReportOutputs.Pdf | ReportOutputs.FlowHtml).Prepare(options);
        child.Clear();
        var result = prepared.Run();
        var page = Assert.Single(result.Pages);
        var values = page.Items.OfType<PlacedReportText>().ToArray();
        Assert.Equal(useSavedData ? new[] { "7.00", "-12.00" } : new[] { "42.00", "31.00" }, values.Take(2).Select(item => item.Value));
        Assert.Equal(new[] { 170d, 170d, 10d, 10d }, values.Select(item => item.Rectangle.Left));
        Assert.Equal(new[] { 13d, 38d, 10d, 35d }, values.Select(item => item.Rectangle.Top));
        Assert.Equal(2, Assert.Single(result.FlowSections).Header.Items.Count);
        Assert.Equal(4, Assert.Single(prepared.Run().Pages).Items.Count);
        Assert.Equal(useSavedData ? 0 : 1, requests);

        var package = RdlWriter.BuildPackage(definition, OfficeConversionLossPolicy.Allow, default);
        Assert.Contains(package.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_SECTION_UNDERLAY");
        Assert.Contains(package.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_SUBREPORT_PRINTABLE_WIDTH");
        using var manifest = new MemoryStream(package.Manifest);
        var part = Assert.Single(XDocument.Load(manifest).Root!.Elements("Subreport"));
        Assert.Equal("ReportHeader", (string?)part.Attribute("band"));
        Assert.Null(part.Attribute("detailRowParameter"));
        XDocument main = XDocument.Load(new MemoryStream(package.Reports.Single(report => report.File == "Report.rdl").Bytes));
        XDocument childRdl = XDocument.Load(new MemoryStream(package.Reports.Single(report => report.File == (string?)part.Attribute("file")).Bytes));
        XNamespace ns = main.Root!.Name.Namespace;
        var placement = Assert.Single(main.Descendants(ns + "Subreport"));
        Assert.Equal("270pt", (string?)placement.Element(ns + "Width"));
        Assert.Equal("270pt", (string?)Assert.Single(childRdl.Descendants(ns + "ReportSection")).Element(ns + "Width"));
        Assert.Equal("0pt", (string?)Assert.Single(main.Descendants(ns + "Tablix")).Element(ns + "Top"));
    }

    [Fact]
    public void NativeIndependentUnderlaidHeaderReportsContentBeyondThePrintableWidth() {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: true, out _, positioned: true, underlaidHeaderLeft: 3900);
        var (report, saved) = CrystalReportImport.LoadReport(source, new byte[16], true, 240);
        using var parent = saved!;
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = parent } };
        var failure = Assert.Throws<ReportException>(() => report.Compile(ReportOutputs.Pdf).Prepare(options));
        Assert.Equal("REPORT_SUBREPORT_OVERFLOW", failure.Code);
        Assert.Equal(2, report.Compile(ReportOutputs.DataXml).Prepare(options).Run().Tables.Single().Rows.Count);

        using var rdl = new MemoryStream();
        rdl.WriteByte(42);
        var export = Assert.Throws<OfficeConversionException>(() => RdlReport.SavePackage(report, rdl, OfficeConversionLossPolicy.Allow));
        Assert.Contains(export.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_LAYOUT");
        Assert.Equal(new byte[] { 42 }, rdl.ToArray());
    }

    [Theory]
    [InlineData("PageNumber = 1", true)]
    [InlineData("PageNumber <> 1", false)]
    [InlineData("Not (PageNumber = 1)", false)]
    public void NativeIndependentUnderlaidHeaderEvaluatesItsChildHeadingOnTheFirstPage(string condition, bool suppressTitle) {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: true, out _, positioned: true,
            footerFurniture: true, firstPageChildCondition: condition, underlaidHeaderLeft: 3200);
        var (report, saved) = CrystalReportImport.LoadReport(source, new byte[16], true, 240);
        using var parent = saved!;
        var options = new ReportRunOptions { Culture = CultureInfo.InvariantCulture, Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = parent } };
        var result = report.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        var items = Assert.Single(result.Pages).Items.OfType<PlacedReportText>().Where(item => item.Rectangle.Left == 170).ToArray();
        Assert.Equal(suppressTitle ? new[] { "7.00", "-12.00" } : new[] { "Independent details", "7.00", "-12.00" },
            items.Select(item => item.Value));
        Assert.Equal(suppressTitle ? 13d : 33d, items.First(item => item.Value == "7.00").Rectangle.Top);

        var package = RdlWriter.BuildPackage(report, OfficeConversionLossPolicy.Allow, default);
        var child = XDocument.Load(new MemoryStream(package.Reports.Single(part => part.File != "Report.rdl").Bytes));
        Assert.Equal(!suppressTitle, child.Descendants(child.Root!.Name.Namespace + "Value").Any(item => item.Value == "Independent details"));
    }

    private static DataTable HeaderChildRows(params short[] values) {
        var table = new DataTable();
        table.Columns.Add("Items.Code", typeof(short));
        foreach (short value in values) table.Rows.Add(value);
        return table;
    }
}
