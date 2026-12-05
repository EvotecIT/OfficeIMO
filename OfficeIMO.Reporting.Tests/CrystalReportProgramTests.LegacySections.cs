using System.Data;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void NativeVersionElevenShortSectionsPreservePositionedAndEditableOutput() {
        using var native = LegacyShortSectionReport(11);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add(1, "First label");
        rows.Rows.Add(2, "Second label");
        var options = new ReportRunOptions { Data = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.TabularXlsx).Prepare(options).Run();
        Assert.Equal(new[] { ("Labels", 10d), ("First label", 30d), ("Second label", 55d) },
            Assert.Single(result.Pages).Items.OfType<PlacedReportText>().Select(item => (item.Value, item.Rectangle.Top)));
        Assert.Equal(new short[] { 1, 2 }, Assert.Single(result.Tables).Rows.Cast<DataRow>().Select(row => Assert.IsType<short>(row["Items.Code"])));

        using var output = new MemoryStream();
        var conversion = RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        Assert.DoesNotContain(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_FIXED_TEXT");
        var report = XDocument.Load(output);
        XNamespace ns = report.Root!.Name.Namespace;
        Assert.Contains(report.Descendants(ns + "Value"), value => value.Value == "Labels");
        Assert.Contains(report.Descendants(ns + "Value"), value => value.Value == "=Fields!Items_Label.Value");
    }

    [Theory]
    [InlineData(12, false, false, "CRYSTAL_PRINT_INVALID", "payload bounds")]
    [InlineData(11, true, false, "CRYSTAL_PRINT_UNSUPPORTED", "Legacy band properties")]
    [InlineData(11, false, true, "CRYSTAL_PRINT_UNSUPPORTED", "condition")]
    public void NativeUnknownShortSectionSettingsKeepTheTabularProfile(int version, bool unfamiliarTail,
        bool conditionalSection, string diagnostic, string reason) {
        using var native = LegacyShortSectionReport(version, unfamiliarTail, conditionalSection);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal(diagnostic, failure.Code);
        Assert.Contains(reason, failure.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(ReportOutputs.TabularXlsx, definition.Compile(ReportOutputs.TabularXlsx).Outputs);
    }

    private static MemoryStream LegacyShortSectionReport(int version, bool unfamiliarTail = false, bool conditionalSection = false) {
        byte[] heading = Calculated("Labels", "'Labels'", CrystalSavedFieldType.String, false, false, [], textBytes: 14);
        byte[] tail = [0, 1, .. new byte[6], .. Name(string.Empty), .. new byte[5], unfamiliarTail ? (byte)1 : (byte)0];
        byte[]? references = conditionalSection ? [
            .. Reference("@Section_Visibility", 1, 0),
            .. Enumerable.Range(0, 11).SelectMany(_ => Reference(string.Empty, 0, 0xffff))
        ] : null;
        return BlankSectionReport([.. Record(0x0064, Word(version), new byte[5], Name("Legacy labels")),
            .. DeclarativeDefinition(extraFormulas: heading, includeSavedDataSelection: version != 11),
            .. RecordScopedPageLayout(headerName: "@Labels", headerIndex: 7, conditionalPageHeader: false,
                includeReportFooter: false, legacySectionData: (tail, references))]);
    }
}
