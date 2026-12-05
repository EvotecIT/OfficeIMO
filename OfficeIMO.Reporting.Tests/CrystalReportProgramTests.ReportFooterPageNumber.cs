using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(1, false, 1)]
    [InlineData(2, false, 2)]
    [InlineData(1, true, 2)]
    public void NativeReportFooterPageNumberUsesThePageWhereItsFixedBandLands(int detailCount, bool breakBefore, int finalPage) {
        var report = ReadReportFooterPageNumber(breakBefore);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        for (short i = 1; i <= detailCount; i++) rows.Rows.Add(i, $"Shipment {i}");
        var options = new ReportRunOptions { Culture = CultureInfo.InvariantCulture, Data = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);

        var result = report.Compile(ReportOutputs.Pdf | ReportOutputs.FlowHtml).Prepare(options).Run();
        Assert.Equal(finalPage, result.Pages.Count);
        Assert.All(result.Pages.Take(finalPage - 1), page => Assert.DoesNotContain(page.Items.OfType<PlacedReportText>(), x => x.DependsOnPage));
        var number = Assert.Single(result.Pages[finalPage - 1].Items.OfType<PlacedReportText>(), item => item.DependsOnPage);
        Assert.Equal(finalPage, Assert.IsType<int>(number.ScalarValue));
        Assert.Equal(finalPage.ToString(CultureInfo.InvariantCulture), number.Value);
        Assert.Equal(finalPage == 1 ? 35d : 10d, number.Rectangle.Top);

        using var output = new MemoryStream();
        result.SaveAsPdf(output);
        using var pdf = PdfDocument.Load(output.ToArray());
        Assert.Contains(number.Value, pdf.Pages[finalPage - 1].ExtractText().Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries));

        foreach (var flowResult in new[] { result, report.Compile(ReportOutputs.FlowHtml).Prepare(options).Run() }) {
            using var html = new MemoryStream();
            flowResult.SaveAsFlowHtml(html);
            html.Position = 0;
            var body = XDocument.Load(html).Root!.Element("body")!;
            Assert.Contains("Shipment 1", body.Value);
            Assert.DoesNotContain(body.Descendants(), element => !element.HasElements && element.Value == number.Value);
        }
    }

    [Fact]
    public void RdlReportFooterRetainsTheTextboxAndReportsItsPhysicalPageNumberLoss() {
        var report = ReadReportFooterPageNumber(breakBefore: true);
        using var target = new MemoryStream();
        target.WriteByte(42);
        var strict = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(report, target));
        Assert.Contains(strict.Report.Diagnostics, issue => issue.Code == "RDL_EXPORT_CRYSTAL_REPORT_FOOTER_PAGE_NUMBER");
        Assert.Equal(new byte[] { 42 }, target.ToArray());
        target.SetLength(0);
        var conversion = RdlReport.Save(report, target, OfficeConversionLossPolicy.Allow);
        Assert.Contains(conversion.Diagnostics, issue => issue.Code == "RDL_EXPORT_CRYSTAL_REPORT_FOOTER_PAGE_NUMBER"
            && issue.LossKind == OfficeConversionLossKind.Omission);
        var xml = XDocument.Load(target);
        XNamespace ns = xml.Root!.Name.Namespace;
        var body = Assert.Single(xml.Descendants(ns + "Body"));
        var closing = Assert.Single(body.Descendants(ns + "Rectangle"), box => box.Element(ns + "PageBreak") is not null);
        var textbox = Assert.Single(closing.Descendants(ns + "Textbox"));
        Assert.Equal("20pt", textbox.Element(ns + "Width")!.Value);
        Assert.Empty(Assert.Single(textbox.Descendants(ns + "Value")).Value);
    }

    private static ReportDefinition ReadReportFooterPageNumber(bool breakBefore) {
        var page = Reference("Page Number", 3, 17);
        var unset = Reference(string.Empty, 0, 0xffff);
        byte[] field = [
            .. Record(0x009f, NativeTextGeometry(400, 221), page, new byte[6], Word(17), [3]),
            .. NativeTextProperties(true, unset, left: 0, top: 0), .. NativeTextFont(),
            .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, Word(0)), unset), .. Record(0x00f9),
            .. Record(0x00f9, Record(0x00f8, Word(0), [1], Word(1), Word(1), Word(0),
                [11, 0], Word(0), [0], Name(","), Name("."), Name(string.Empty),
                new byte[6], Name("<Default Format>"), [0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0]), UnsetTextReferences(14)),
            .. Record(0x00ef), .. Record(0x00f3), .. Record(0x00f7), .. Record(0x00f5), .. Record(0x00fb), .. Record(0x00eb), .. Record(0x00a0)
        ];
        byte[] source = [.. DeclarativeDefinition(), .. RecordScopedPageLayout(includePageHeader: false, pageHeight: 1800,
            reportFooterHeight: 500, reportFooterObject: field, reportFooterAreaBreak: breakBefore)];
        using var native = BlankSectionReport(source);
        return CrystalReportImport.LoadReport(native, [], useSavedData: false, 360).Definition;
    }
}
