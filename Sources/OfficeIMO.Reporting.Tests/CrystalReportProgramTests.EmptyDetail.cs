using System.Data;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void EmptyNativeDetailKeepsRecordBoundFurnitureAndTabularDataWithoutTakingPageSpace() {
        var limits = new OfficeLegacyImportLimits();
        byte[] flags = new byte[19];
        flags[2] = flags[10] = 1;
        byte[] selection = Formula("Record Selection", 1, "{Items.Filter} = \"Use\"",
            dependency: Reference("Items.Filter", 0, 2), flags: flags);
        byte[] source = [
            .. DeclarativeDefinition(codeType: CrystalSavedFieldType.Int32, recordSelection: selection,
                extraFields: Field("Filter", CrystalSavedFieldType.String), extraFormulas: [
                    .. Calculated("Report footer", "'End of report'", CrystalSavedFieldType.String, false, false, [], textBytes: 28)
                ]),
            .. Sort("Items.Code", 0, 1)
        ];
        byte[] layout = Layout();
        var fields = CrystalDatabaseField.ReadPushedFields([.. source, .. layout], limits, default);
        var compiled = CrystalReportProgram.Read(source, fields, 16, limits, default);
        var definition = CrystalLayoutReader.Read(layout, fields, compiled, null!, 200, limits, default);
        using var rows = new DataTable("Records");
        rows.Columns.Add("Items.Code", typeof(int));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Filter", typeof(string));
        rows.Rows.Add(10, "Last selected", "Use");
        rows.Rows.Add(99, "Omitted", "Skip");
        rows.Rows.Add(30, "First selected", "Use");
        rows.Rows.Add(20, "Middle selected", "Use");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows }, MaxPages = 1 };
        options.Parameters.Set("LanguageCode", 11d);
        var plan = definition.Compile(ReportOutputs.TabularXlsx | ReportOutputs.Pdf);
        var prepared = plan.Prepare(options);
        var result = prepared.Run();
        Assert.Equal(new[] { 30, 20, 10 }, Assert.Single(result.Tables).Rows.Cast<DataRow>().Select(row => (int)row[0]));
        var items = Assert.Single(result.Pages).Items.OfType<PlacedReportText>().ToArray();
        Assert.Equal(new[] { "First selected", "End of report", "Last selected" }, items.Select(item => item.Value));
        Assert.Equal(new[] { 10d, 30d, 75d }, items.Select(item => item.Rectangle.Top));

        using var pdfBytes = new MemoryStream();
        result.SaveAsPdf(pdfBytes);
        pdfBytes.Position = 0;
        using var pdf = OfficeIMO.Pdf.PdfDocument.Load(pdfBytes);
        Assert.Equal(new[] { "First selected", "End of report", "Last selected" },
            pdf.ExtractText().Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries));

        rows.Clear();
        var empty = plan.Prepare(options).Run();
        Assert.Empty(Assert.Single(empty.Tables).Rows);
        var staticFooter = Assert.Single(Assert.Single(empty.Pages).Items.OfType<PlacedReportText>(), item => item.Value.Length != 0);
        Assert.Equal("End of report", staticFooter.Value);
        Assert.Equal(30, staticFooter.Rectangle.Top);
        Assert.Equal(3, Assert.Single(prepared.Run().Tables).Rows.Count);

        var elementAtZeroHeight = Assert.Throws<ReportException>(() => CrystalLayoutReader.Read(
            Layout(includeDetailObject: true), fields, compiled, null!, 200, limits, default));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", elementAtZeroHeight.Code);
        Assert.Contains("Invalid band height", elementAtZeroHeight.Message);

        using var rdl = new MemoryStream();
        var conversion = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow));
        Assert.Contains(conversion.Report.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_LAYOUT");
        Assert.Equal(0, rdl.Length);

        static byte[] Layout(bool includeDetailObject = false) => RecordScopedPageLayout(
            headerName: "Items.Label", headerPool: 0, headerIndex: 1, conditionalPageHeader: false,
            footerName: "@Report footer", footerIndex: 7, pageFooterName: "Items.Label", pageFooterPool: 0, pageFooterIndex: 1,
            detailHeight: 0, detailObject: includeDetailObject ? null : []);
    }
}
