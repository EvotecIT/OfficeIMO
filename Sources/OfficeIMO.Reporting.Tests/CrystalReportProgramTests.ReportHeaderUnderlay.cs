using System.Data;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(true, 4, 30, false)]
    [InlineData(false, 1, 100, false)]
    [InlineData(true, 4, 30, true)]
    public void NativeReportHeaderUnderlayRetainsPaintPositionWithoutReservingTheBand(bool underlay, int firstPageRows, int headingTop,
        bool transparentBackground) {
        var report = ReadReportHeaderUnderlay(underlay, transparentBackground: transparentBackground);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        for (short i = 1; i <= 5; i++) rows.Rows.Add(i, $"Shipment {i}");
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var output = report.Compile(ReportOutputs.Pdf | ReportOutputs.HtmlResponsive | ReportOutputs.ExcelPages).Prepare(options).Run();

        Assert.Equal(2, output.Pages.Count);
        var first = output.Pages[0].Items.ToArray();
        Assert.Equal("Shipping register", Assert.IsType<PlacedReportText>(first[0]).Value);
        Assert.Equal(new ReportRectangle(10, 50, 60, 15), Assert.IsType<PlacedReportImage>(first[1]).Rectangle);
        var heading = Assert.IsType<PlacedReportText>(first[2]);
        Assert.Equal("Details by shipment", heading.Value);
        Assert.Equal(headingTop, heading.Rectangle.Top);
        Assert.Equal(headingTop + 20, first[3].Rectangle.Top);
        Assert.Equal(Enumerable.Range(1, firstPageRows).Select(i => $"Shipment {i}"),
            first.Skip(3).OfType<PlacedReportText>().Select(item => item.Value));
        Assert.Equal(Enumerable.Range(firstPageRows + 1, 5 - firstPageRows).Select(i => $"Shipment {i}"),
            output.Pages[1].Items.Select(item => Assert.IsType<PlacedReportText>(item).Value));

        using var flow = new MemoryStream();
        var reading = output.SaveAsFlowHtml(flow);
        Assert.Equal(underlay, reading.Diagnostics.Any(item => item.Code == "REPORT_FLOW_SECTION_UNDERLAY"));
        flow.Position = 0;
        Assert.Single(XDocument.Load(flow).Root!.Element("body")!.Descendants("img"));

        using var rdl = new MemoryStream();
        if (underlay) {
            rdl.WriteByte(42);
            var failure = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(report, rdl));
            Assert.Contains(failure.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_SECTION_UNDERLAY");
            Assert.Equal(new byte[] { 42 }, rdl.ToArray());
            rdl.SetLength(0);

            using var worksheet = new MemoryStream();
            worksheet.WriteByte(42);
            var layout = Assert.Throws<ReportException>(() => output.SaveAsLayoutXlsx(worksheet, OfficeLossPolicy.Report, default));
            Assert.Contains("floating drawing would cover", layout.Message);
            Assert.Equal(new byte[] { 42 }, worksheet.ToArray());
        }
        ReportResultExports.SaveRdl(report, rdl, OfficeLossPolicy.Report);
        var root = XDocument.Load(rdl).Root!;
        var ns = root.Name.Namespace;
        var image = Assert.Single(root.Descendants(ns + "Image"));
        var tablix = Assert.Single(root.Descendants(ns + "Tablix"));
        Assert.Equal("40pt", (string?)image.Element(ns + "Top"));
        Assert.Equal(underlay ? "40pt" : "110pt", (string?)tablix.Element(ns + "Top"));
        if (underlay) Assert.True((int)image.Element(ns + "ZIndex")! < (int)tablix.Element(ns + "ZIndex")!);
        if (transparentBackground) Assert.Equal("65pt", (string?)Assert.Single(root.Descendants(ns + "Body")).Element(ns + "Height"));
    }

    [Fact]
    public void PageHeaderPicturesRepeatBehindTheDetailsWithoutMovingTheFirstRow() {
        var picture = Picture(1000, 1000, 1200, 300, false, left: 5500, top: 600);
        using var native = BlankSectionReport([.. DeclarativeDefinition(), .. RecordScopedPageLayout(
            includeReportFooter: false, conditionalPageHeader: false, underlayPageHeader: true,
            headerHeight: 900, pageHeight: 1900, pageHeaderObject: picture)],
            new OfficeCompoundStream("Embedding 1/CONTENTS", EmbeddedBitmap()));
        var report = CrystalReport.Load(native);
        using var rows = report.CreateDataTable("Records");
        for (short n = 1; n <= 5; n++) rows.Rows.Add(n, "Row " + n);
        var data = new ReportData { Tables = { ["Records"] = rows } };
        data.Parameters.Set("LanguageCode", 11d);
        var result = report.Compile(ReportOutputs.Pdf).Prepare(data).Run();
        Assert.Equal(new[] { 4, 3 }, result.Pages.Select(page => page.Items.Count));
        Assert.All(result.Pages, page => {
            var image = Assert.IsType<PlacedReportImage>(page.Items[0]);
            Assert.Equal(new ReportRectangle(285, 40, 60, 15), image.Rectangle);
            Assert.Equal(10, Assert.IsType<PlacedReportText>(page.Items[1]).Rectangle.Top);
        });

        using var output = new MemoryStream();
        var blocked = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(report, output, OfficeLossPolicy.Report));
        Assert.Contains(blocked.Report.Diagnostics, issue => issue.Code == "RDL_EXPORT_CRYSTAL_SECTION_UNDERLAY");
        Assert.Empty(output.ToArray());
    }

    [Fact]
    public void NativeReportHeaderUnderlayCannotPaintThroughThePhysicalPageFooter() {
        var report = ReadReportHeaderUnderlay(underlay: true, withPageFooter: true);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)1, "Shipment 1");
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var prepared = report.Compile(ReportOutputs.Pdf).Prepare(options);
        var error = Assert.Throws<ReportException>(() => prepared.Run());
        Assert.Equal("REPORT_UNDERLAY_OVERFLOW", error.Code);
    }

    [Fact]
    public void RdlUnderlayReportsRelocationBelowThePhysicalPageHeader() {
        var report = ReadReportHeaderUnderlay(underlay: true, withPhysicalHeader: true);
        using var rdl = new MemoryStream();
        var conversion = ReportResultExports.SaveRdl(report, rdl, OfficeLossPolicy.Report);
        Assert.Contains(conversion.Diagnostics, issue => issue.Code == "RDL_EXPORT_CRYSTAL_SECTION_UNDERLAY_PAGE_HEADER"
            && issue.LossKind == OfficeConversionLossKind.Omission);
        var root = XDocument.Load(rdl).Root!;
        var ns = root.Name.Namespace;
        var header = Assert.Single(root.Descendants(ns + "PageHeader"));
        Assert.Equal("20pt", (string?)header.Element(ns + "Height"));
        var picture = Assert.Single(root.Descendants(ns + "Body").Descendants(ns + "Image"));
        Assert.Equal("40pt", (string?)picture.Element(ns + "Top"));
    }

    private static ReportDocument ReadReportHeaderUnderlay(bool underlay, bool withPageFooter = false,
        bool transparentBackground = false, bool withPhysicalHeader = false) {
        byte[] underlayPicture = Picture(1000, 1000, 1200, 300, alternateReference: false, left: 0, top: 400);
        byte[] formulas = transparentBackground ? PrintCondition("Section_Back_Color", 2, "crNoColor", []) : [];
        byte[] contents = [.. DeclarativeDefinition(extraFormulas: formulas), .. RecordScopedPageLayout(includePageHeader: withPhysicalHeader,
            includeReportFooter: false, headerName: "Items.Label", headerIndex: 1, headerPool: 0, conditionalPageHeader: false,
            pageHeight: withPageFooter ? 1600 : 3200, pageFooterName: withPageFooter ? "Items.Label" : null, pageFooterPool: 0, pageFooterIndex: 1,
            reportHeaderBands: [(400, InlineCalculatedTextObject(InlineLiteralRun("Shipping register")), false),
                (transparentBackground ? 3200 : 1400, underlayPicture, false),
                (400, InlineCalculatedTextObject(InlineLiteralRun("Details by shipment")), false)],
            underlayReportHeader: underlay ? 1 : null, underlayBackground: transparentBackground ? (7, 0xeeeeee) : null)];
        using var source = BlankSectionReport(contents, new OfficeCompoundStream("Embedding 1/CONTENTS", EmbeddedBitmap()));
        return CrystalReport.LoadReport(source, [], useSavedData: false, 360).Definition;
    }
}
