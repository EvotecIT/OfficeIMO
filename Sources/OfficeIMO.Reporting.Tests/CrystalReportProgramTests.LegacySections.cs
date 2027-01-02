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
        var (definition, _) = CrystalReport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add(1, "First label");
        rows.Rows.Add(2, "Second label");
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelData).Prepare(options).Run();
        Assert.Equal(new[] { ("Labels", 10d), ("First label", 30d), ("Second label", 55d) },
            Assert.Single(result.Pages).Items.OfType<PlacedReportText>().Select(item => (item.Value, item.Rectangle.Top)));
        Assert.Equal(new short[] { 1, 2 }, Assert.Single(result.Tables).Rows.Cast<DataRow>().Select(row => Assert.IsType<short>(row["Items.Code"])));

        using var output = new MemoryStream();
        var conversion = ReportResultExports.SaveRdl(definition, output, OfficeLossPolicy.Report);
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
    [InlineData(11, false, false, "CRYSTAL_PRINT_UNSUPPORTED", "section flags", 0x4000, 0)]
    [InlineData(11, false, false, "CRYSTAL_PRINT_UNSUPPORTED", "section properties", 0, 2)]
    public void NativeUnknownShortSectionSettingsKeepTheTabularProfile(int version, bool unfamiliarTail,
        bool conditionalSection, string diagnostic, string reason, int detailFlags = 0, int detailKeep = 0) {
        using var native = LegacyShortSectionReport(version, unfamiliarTail, conditionalSection, detailProperties: (detailFlags, detailKeep));
        var (definition, _) = CrystalReport.LoadReport(native, [], useSavedData: false, 200);
        var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal(diagnostic, failure.Code);
        Assert.Contains(reason, failure.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(ReportOutputs.ExcelData, definition.Compile(ReportOutputs.ExcelData).Outputs);
    }

    [Theory]
    [InlineData(false, 595.3, 841.9)]
    [InlineData(true, 550, 750)]
    public void NativeVersionElevenUsesCallerPaperWhenTheDefinitionLeavesSizeImplicit(bool hasPaperRectangle,
        double width, double height) {
        using var native = LegacyShortSectionReport(11, pageRecords: VersionElevenPaperSetup(hasPaperRectangle));
        var (definition, _) = CrystalReport.LoadReport(native, [], useSavedData: false, 200,
            defaultPaperTwips: (11906, 16838));
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)1, "One line");
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var page = Assert.Single(definition.Compile(ReportOutputs.Pdf).Prepare(options).Run().Pages);
        Assert.Equal((width, height), (page.Width, page.Height));
        Assert.Equal(new[] { ("Labels", 10d), ("One line", 30d) },
            page.Items.OfType<PlacedReportText>().Select(item => (item.Value, item.Rectangle.Top)));
    }

    [Theory]
    [InlineData(false, "paper size")]
    [InlineData(true, "page setup options")]
    public void NativeVersionElevenRequiresSuppliedPaperAndQualifiedSetupWhenPaperIsImplicit(bool unfamiliarOption, string reason) {
        using var native = LegacyShortSectionReport(11, pageRecords: VersionElevenPaperSetup(false, unfamiliarOption));
        var (definition, _) = CrystalReport.LoadReport(native, [], useSavedData: false, 200,
            defaultPaperTwips: unfamiliarOption ? (11906, 16838) : null);
        var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains(reason, failure.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(ReportOutputs.ExcelData, definition.Compile(ReportOutputs.ExcelData).Outputs);
    }

    private static byte[] VersionElevenPaperSetup(bool hasPaperRectangle, bool unfamiliarOption = false) => [
        .. Record(0x0066, [0, 4, 0], Enumerable.Repeat(Dword(int.MinValue), 4).SelectMany(part => part).ToArray(),
            [0, 0, 0, 1, 0, 1, 0, 1, 0, 0, 0, 0, 0, 1, 0, 0, 0, 1, 0, 1, 0, 0, 0, 4, 0, 0, 0, 0, 0, 0, 0, 0,
                0, 1, 0, 0, 0, 0, 0, 100, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0],
            Record(0x0151), [0, 0, 0, 0, 1, 0, 0, 0, 0, 0], Record(0x0165),
            [0, 0, 0, 0, 0, 1, 0, 0, 0, 100, 0, 0, 0, 1, 0, 0, 1, 0, unfamiliarOption ? (byte)1 : (byte)0]),
        .. hasPaperRectangle ? Record(0x018e, Dword(11000), Dword(15000), UnsetTextReferences(4), Word(1)) : []
    ];

    private static MemoryStream LegacyShortSectionReport(int version, bool unfamiliarTail = false, bool conditionalSection = false,
        byte[]? pageRecords = null, (int Flags, int Keep) detailProperties = default) {
        byte[] heading = Calculated("Labels", "'Labels'", CrystalSavedFieldType.String, false, false, [], textBytes: 14);
        byte[] tail = [0, 1, .. new byte[6], .. Name(string.Empty), .. new byte[5], unfamiliarTail ? (byte)1 : (byte)0];
        byte[]? references = conditionalSection ? [
            .. Reference("@Section_Visibility", 1, 0),
            .. Enumerable.Range(0, 11).SelectMany(_ => Reference(string.Empty, 0, 0xffff))
        ] : null;
        return BlankSectionReport([.. Record(0x0064, Word(version), new byte[5], Name("Legacy labels")),
            .. DeclarativeDefinition(extraFormulas: heading, includeSavedDataSelection: version != 11),
            .. RecordScopedPageLayout(headerName: "@Labels", headerIndex: 7, conditionalPageHeader: false,
                includeReportFooter: false, legacySectionData: (tail, references), pageRecords: pageRecords,
                detailProperties: detailProperties)]);
    }
}
