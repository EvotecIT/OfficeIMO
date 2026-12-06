using System.Data;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(200)]
    [InlineData(0)]
    public void NativeCrystalTenPrintsLegacyFieldsAndRulesOnlyWithinPhysicalPaper(int marginTwips) {
        using var source = LegacyPrintReport();
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, marginTwips, defaultPaperTwips: (12240, 15840));
        Assert.Equal("CRYSTAL_PRINT_NUMERIC_CLIPPING", Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf)).Code);
        Assert.Empty(definition.Compile(ReportOutputs.TabularXlsx).Diagnostics);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add(1234, "Item");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var prepared = definition.Compile(ReportOutputs.Pdf | ReportOutputs.TabularXlsx, OfficeConversionLossPolicy.Allow).Prepare(options);
        if (marginTwips == 0) {
            var failure = Assert.Throws<ReportException>(() => prepared.Run());
            Assert.Equal("REPORT_BAND_OVERFLOW", failure.Code);
            Assert.Equal("Horizontal rule", failure.Location);
            return;
        }
        var result = prepared.Run();
        var page = Assert.Single(result.Pages);
        Assert.Equal((612d, 792d), (page.Width, page.Height));
        var rule = Assert.IsType<PlacedReportRule>(page.Items[0]);
        Assert.Equal(new ReportRectangle(30, 10, 70, 0), rule.Rectangle);
        var field = Assert.IsType<PlacedReportText>(page.Items[1]);
        Assert.Equal("1234.00", field.Value);
        Assert.True(field.ClipOverflow);
        Assert.Equal((short)1234, Assert.Single(Assert.Single(result.Tables).Rows.Cast<DataRow>())["Items.Code"]);

        using var rdl = new MemoryStream();
        var conversion = RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_FIXED_TEXT");
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, true)]
    public void NativeCrystalTenRequiresExplicitPaperAndAQualifiedDefaultPrinterSetup(bool supplyPaper, bool unknownOptions) {
        using var source = LegacyPrintReport(unknownOptions);
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 200,
            defaultPaperTwips: supplyPaper ? (12240, 15840) : null);
        var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains(unknownOptions ? "page setup options" : "paper size", failure.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(ReportOutputs.TabularXlsx, definition.Compile(ReportOutputs.TabularXlsx).Outputs);
    }

    private static MemoryStream LegacyPrintReport(bool unknownPaperOptions = false) {
        byte[] sectionTail = [0, 1, .. new byte[6], .. Name(string.Empty), .. new byte[6]];
        byte[] setup = Record(0x0066, [0, 4, 0], Enumerable.Repeat(Dword(int.MinValue), 4).SelectMany(part => part).ToArray(),
            [0, 0, 0, 1, 0, 1, 0, 1, 0, 0, 0, 0, 0, 1, 0, 0,
                0, 1, 0, 0, 0, 0, 0, 3, 0, 0, 0, 0, 0, 0, 0, 0,
                0, 1, 0, 0, 0, 0, 0, 100, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0],
            [0x39, 0x51, 7, 0], [0, 0, 0, 0, 1, 0, 0, 0, 0, 0],
            [0xf9, 0x65, 7, 0, 0, 0, 0, 0], [0, 0, 0, 0, 0, unknownPaperOptions ? (byte)1 : (byte)0]);
        return BlankSectionReport([.. Record(0x0064, Word(10), Word(2), new byte[3], Name("Legacy invoice")),
            .. DeclarativeDefinition(), .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false,
                detailExtras: [NativeHorizontalRuleRecord(0, 0, 1400, legacy: true)],
                displayedDetail: ("@Price", 2, true, null), legacySectionData: (sectionTail, null),
                pageRecords: setup, legacyClippedFields: true)]);
    }
}
