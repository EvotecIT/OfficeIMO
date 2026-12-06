using System.Data;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void RdlFitsGrowingPageTextIntoItsPhysicalBandWithReportLevelContent() {
        using var source = PhysicalPageFurnitureReport();
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Caption", typeof(string));
        const string longCaption = "Opening caption\nSecond line\nThird line";
        rows.Rows.Add((short)1, "Record A", longCaption);
        rows.Rows.Add((short)2, "Record B", DBNull.Value);
        rows.Rows.Add((short)3, "Record C", "Third caption");
        rows.Rows.Add((short)4, "Record D", "Fourth caption");
        rows.Rows.Add((short)5, "Record E", "Fifth caption");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Contains(result.Pages[0].Items.OfType<PlacedReportText>(), text => text.Value == longCaption && text.Rectangle.Height > 20);
        Assert.Contains(result.Pages.Last().Items.OfType<PlacedReportText>(), text => text.Value == "End of statement");

        using var output = new MemoryStream();
        var conversion = RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        string[] losses = ["RDL_EXPORT_CRYSTAL_PAGE_TEXT_GROWTH", "RDL_EXPORT_CRYSTAL_PAGE_SECTION_HEIGHT",
            "RDL_EXPORT_CRYSTAL_PAGE_RECORD_REPORT_BANDS", "RDL_EXPORT_CRYSTAL_PAGE_HEADER_ORDER"];
        Assert.All(losses, code => Assert.Contains(conversion.Diagnostics, item => item.Code == code && item.LossKind == OfficeConversionLossKind.Omission));
        var document = XDocument.Load(output);
        XNamespace ns = document.Root!.Name.Namespace;
        var header = Assert.Single(document.Descendants(ns + "PageHeader"));
        Assert.Equal("40pt", header.Element(ns + "Height")!.Value);
        var blank = Assert.Single(header.Descendants(ns + "Hidden"));
        Assert.Single(blank.Value.Split(new[] { "ReportItems!" }, StringSplitOptions.None).Skip(1));
        Assert.Contains("CStr", blank.Value);
        var caption = Assert.Single(header.Descendants(ns + "Textbox"), text => text.Descendants(ns + "Value")
            .Any(value => value.Value.Contains("First(ReportItems!", StringComparison.Ordinal)));
        Assert.Equal("false", caption.Element(ns + "CanGrow")!.Value);
        Assert.Contains(document.Descendants(ns + "PageFooter").Descendants(ns + "Value"), value => value.Value.StartsWith("=Last(ReportItems!", StringComparison.Ordinal));
        Assert.Contains(document.Descendants(ns + "Body").Descendants(ns + "Value"), value => value.Value == "End of statement");

        string destination = Path.GetTempFileName();
        try {
            File.WriteAllText(destination, "existing");
            var failure = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, destination));
            Assert.All(losses, code => Assert.Contains(failure.Report.Diagnostics, item => item.Code == code));
            Assert.Equal("existing", File.ReadAllText(destination));
        } finally {
            File.Delete(destination);
        }
    }

    private static MemoryStream PhysicalPageFurnitureReport() {
        byte[] formulas = [
            .. TextFormula("Title", "'Statement'", "Statement".Length),
            .. TextFormula("Closing", "'End of statement'", "End of statement".Length)
        ];
        byte[] contents = [.. DeclarativeDefinition(extraFormulas: formulas, extraFields: Field("Caption", CrystalSavedFieldType.String)),
            .. RecordScopedPageLayout(headerName: "@Title", headerIndex: 7, includeReportHeader: true,
                conditionalPageHeader: false, growingSecondHeader: ("Items.Caption", 2), pageHeight: 3200,
                footerName: "@Closing", footerIndex: 8, reportFooterHeight: 1450,
                printReportFooterAtBottom: true, pageFooterName: "Items.Label", pageFooterPool: 0, pageFooterIndex: 1)];
        return BlankSectionReport(contents);
    }
}
