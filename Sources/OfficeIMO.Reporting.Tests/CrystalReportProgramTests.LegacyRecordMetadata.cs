using System.Data;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(11)]
    [InlineData(12)]
    [InlineData(14)]
    public void SavedRecordOptionsKeepTypedRowsButNeverAuthorizePrintOrSelection(int major) {
        byte[] settings = major switch {
            11 => [0, 1, 1, 0, 0, 0, 1, 0, 1, 0, 1, 0, 1, 0, 0, 0, 1, .. new byte[7], 1, .. new byte[11], 1, 0, 1],
            12 => [0, 1, 2, 0, 1, 0, 1, 0, 1, 0, 2, 0, 0, 0, 0, 0, 1, .. new byte[7], 1, 0, 1, .. new byte[9], 1, 0, 1, .. new byte[4]],
            _ => [0, 1, 2, 0, 0, 0, 1, 0, 1, 0, 1, 0, 0, 0, 0, 0, 1, .. new byte[7], 1, .. new byte[11], 1, 0, 1, .. new byte[6]]
        };
        byte[] Data(byte[]? selection = null) => [
            .. Record(0x0064, Word(major), new byte[5], Name("Schedule")), .. Record(0x016d, new byte[32]),
            .. Field("Code", CrystalSavedFieldType.Int32), .. Field("Label", CrystalSavedFieldType.String),
            .. selection ?? Formula("Record Selection", 1), .. Formula("Group Selection", 2),
            .. Sort("Items.Code", 0), .. Record(0x0160, settings),
            .. major == 11 ? [] : Formula("Saved Data Selection", 23),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false)
        ];
        using var native = new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(Data()))
        ]));
        var definition = CrystalReportImport.Load(native);
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add(30, "Later");
        rows.Rows.Add(2, "Earlier");
        var options = new ReportRunOptions();
        options.SetData("Records", rows);
        var result = definition.Compile(ReportOutputs.TabularXlsx).Prepare(options).Run();
        Assert.Equal(new[] { 2, 30 }, Assert.Single(result.Tables).Rows.Cast<DataRow>().Select(row => Assert.IsType<int>(row["Items.Code"])));
        var blocked = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", blocked.Code);
        Assert.Contains("unfiltered record output", blocked.Message);
        var filtered = Data(Formula("Record Selection", 1, "{Items.Label} = \"Earlier\"", dependency: Reference("Items.Label", 0, 1),
            flags: [0, 0, 1, .. new byte[7], 1, .. new byte[8]]));
        Assert.Contains("tabular-only options", Assert.Throws<ReportException>(() => Compile(filtered)).Message);
        settings[16] = 2;
        Assert.Contains("Unqualified report options", Assert.Throws<ReportException>(() => Compile(Data())).Message);
    }

    [Fact]
    public void RepeatedLayoutOptionsRequireAnIdenticalRecordAndAnEmptySelection() {
        static byte[] Options(int saved) => Record(0x0160, [0, 1, 2, 0, 0], Word(saved), Word(saved),
            [0, 2, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0]);
        static byte[] Data(int version = 12, int saved = 1, string expression = "", bool third = false) => [
            .. Record(0x0064, Word(version), new byte[3]), .. Record(0x016d, new byte[32]),
            .. Field("Code", CrystalSavedFieldType.Int32), .. Field("Label", CrystalSavedFieldType.String),
            .. Formula("Record Selection", 1), .. Formula("Group Selection", 2), .. Sort("Items.Code", 0),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false),
            .. Options(1), .. Formula("Saved Data Selection", 23),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false),
            .. Options(saved), .. Formula("Saved Data Selection", 23, expression),
            .. third ? Options(1) : [], .. third ? Formula("Saved Data Selection", 23) : []
        ];
        using var native = new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(Data()))
        ]));
        var definition = CrystalReportImport.Load(native);
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add(30, "Later");
        rows.Rows.Add(2, "Earlier");
        var options = new ReportRunOptions();
        options.SetData("Records", rows);
        var result = definition.Compile(ReportOutputs.TabularXlsx).Prepare(options).Run();
        Assert.Equal(new[] { "Earlier", "Later" }, Assert.Single(result.Tables).Rows.Cast<DataRow>().Select(row => row["Items.Label"]));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf)).Code);
        foreach (var malformed in new[] { Data(version: 14), Data(saved: 0), Data(expression: "False"), Data(third: true) }) {
            Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", Assert.Throws<ReportException>(() => Compile(malformed)).Code);
        }
    }

    [Fact]
    public void NativeVersionTenReportRunsTypedApplicationRecordsWithoutLaterPromptMetadata() {
        using var native = LegacyRecordMetadataReport();
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        using var records = new DataTable();
        records.Columns.Add("Items.Code", typeof(int));
        records.Rows.Add(30);
        records.Rows.Add(2);
        var run = definition.Compile(ReportOutputs.TabularXlsx).Prepare(new ReportRunOptions {
            Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = records }
        }).Run();
        Assert.Equal(new[] { 2, 30 }, Assert.Single(run.Tables).Rows.Cast<DataRow>().Select(row => Assert.IsType<int>(row["Items.Code"])));
        Assert.Empty(definition.Parameters);
    }

    [Fact]
    public void NativeVersionElevenRunsTypedApplicationRowsWithAnEmptyCompactPromptDirectory() {
        using var native = CompactPromptDirectoryReport();
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        using var records = new DataTable();
        records.Columns.Add("Items.Code", typeof(int));
        records.Rows.Add(30);
        records.Rows.Add(2);
        var result = definition.Compile(ReportOutputs.DataXml).Prepare(new ReportRunOptions {
            Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = records }
        }).Run();
        Assert.Equal(new[] { 2, 30 }, Assert.Single(result.Tables).Rows.Cast<DataRow>().Select(row => Assert.IsType<int>(row["Items.Code"])));
        Assert.Empty(definition.Parameters);
    }

    [Theory]
    [InlineData(12, 0, false, false)]
    [InlineData(11, 1, false, false)]
    [InlineData(11, 0, true, false)]
    [InlineData(11, 0, false, true)]
    public void NativeCompactEmptyPromptDirectoryRequiresAnExactCrystalElevenProfile(
        int major, int minor, bool nonEmptyDirectory, bool orphanStream) {
        using var native = CompactPromptDirectoryReport(major, minor, nonEmptyDirectory, orphanStream);
        var error = Assert.Throws<ReportException>(() => CrystalReportImport.LoadReport(native, [], useSavedData: false, 200));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("Unexpected prompt metadata", error.Message);
    }

    [Theory]
    [InlineData(0, true)]
    [InlineData(1, true)]
    [InlineData(1, false)]
    public void NativeCompactXiOptionsPreserveSortedTypedRowsAndPositionedDetails(int savedFlags, bool metadataPair) {
        using var native = CompactXiOptionsReport(saveData: savedFlags, saveSummaries: savedFlags,
            metadata: metadataPair ? [.. Record(0x0170, new byte[18]), .. Record(0x0171)] : []);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(int));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add(30, "Later");
        rows.Rows.Add(2, "Earlier");
        var result = definition.Compile(ReportOutputs.TabularXlsx | ReportOutputs.Pdf).Prepare(new ReportRunOptions {
            Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows }
        }).Run();
        Assert.Equal(new[] { 2, 30 }, Assert.Single(result.Tables).Rows.Cast<DataRow>().Select(row => Assert.IsType<int>(row["Items.Code"])));
        Assert.Equal(new[] { "Earlier", "Later" }, Assert.Single(result.Pages).Items.OfType<PlacedReportText>().Select(text => text.Value));
    }

    [Theory]
    [InlineData(1, 1, 1, 0)]
    [InlineData(0, 1, 0, 0)]
    [InlineData(0, 1, 1, 1)]
    public void NativeCompactXiOptionsRejectUnqualifiedProducerFlagsAndTail(int minor, int saveData, int saveSummaries, byte tail) {
        using var native = CompactXiOptionsReport(minor, saveData, saveSummaries, tail);
        AssertCompactXiFailure(native, "Unqualified report options");
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    public void NativeCompactXiOptionsRequireAnyLegacyMetadataToBeAnAdjacentEmptyPair(int variant) {
        byte[] emptyOpen = Record(0x0170, new byte[18]);
        byte[] metadata = variant switch {
            0 => [.. Record(0x0170, [1, .. new byte[17]]), .. Record(0x0171)],
            1 => emptyOpen,
            2 => [.. Record(0x0178), .. emptyOpen, .. Record(0x0171)],
            _ => [.. emptyOpen, .. Record(0x0171, [1])]
        };
        using var native = CompactXiOptionsReport(metadata: metadata);
        AssertCompactXiFailure(native, "Unqualified legacy report metadata");
    }

    private static void AssertCompactXiFailure(Stream native, string reason) {
        var error = Assert.Throws<ReportException>(() => CrystalReportImport.LoadReport(native, [], useSavedData: false, 200));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains(reason, error.Message, StringComparison.Ordinal);
    }

    private static MemoryStream CompactXiOptionsReport(int minor = 0, int saveData = 1, int saveSummaries = 1, byte tail = 0,
        byte[]? metadata = null) {
        byte[] definition = [
            .. Record(0x0064, Word(11), Word(minor), new byte[3], Name("Shipment register")),
            .. Record(0x016d, new byte[32]),
            .. Field("Code", CrystalSavedFieldType.Int32),
            .. Field("Label", CrystalSavedFieldType.String),
            .. Formula("Record Selection", 1), .. Formula("Group Selection", 2),
            .. Sort("Items.Code", 0),
            .. Record(0x0160, [0, 1, 2, 0, 0], Word(saveData), Word(saveSummaries),
                [0, 2, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0],
                [0, 1, tail, 1]),
            .. metadata ?? [],
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false)
        ];
        return new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(definition))
        ]));
    }

    private static MemoryStream CompactPromptDirectoryReport(int major = 11, int minor = 0, bool nonEmptyDirectory = false,
        bool orphanStream = false) {
        var directory = new byte[24];
        if (nonEmptyDirectory) directory[23] = 1;
        byte[] definition = [
            .. Record(0x0064, Word(major), Word(minor), new byte[3], Name("No parameters")),
            .. Record(0x016d, directory),
            .. Field("Code", CrystalSavedFieldType.Int32),
            .. Formula("Record Selection", 1), .. Formula("Group Selection", 2), .. Formula("Saved Data Selection", 23),
            .. Sort("Items.Code", 0),
            .. Record(0x0160, [0, 1, 2, 0, 0], Word(0), Word(0),
                [0, 2, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0])
        ];
        OfficeCompoundStream[] prompts = orphanStream ? [new OfficeCompoundStream("PromptManager", Array.Empty<byte>())] : [];
        return new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(definition)), .. prompts
        ]));
    }

    [Theory]
    [InlineData(10, 3, 0, "Formula attributes")]
    [InlineData(10, 2, 1, "Formula attributes")]
    [InlineData(10, 2, 2, "Unqualified report options")]
    [InlineData(10, 2, 3, "Missing report options")]
    [InlineData(10, 2, 4, "Missing report options")]
    [InlineData(12, 0, 5, "Unqualified report options")]
    [InlineData(12, 0, 6, "Missing report options")]
    public void NativeShortRecordMetadataRequiresTheKnownEmptyLegacyProfile(int major, int minor, int variant, string reason) {
        using var native = LegacyRecordMetadataReport(major, minor, variant);
        var failure = Assert.Throws<ReportException>(() => CrystalReportImport.LoadReport(native, [], useSavedData: false, 200));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
        Assert.Contains(reason, failure.Message, StringComparison.Ordinal);
    }

    private static MemoryStream LegacyRecordMetadataReport(int major = 10, int minor = 2, int variant = 0) {
        byte[] selectorAttributes = new byte[variant is 5 or 6 ? 19 : 17];
        byte[] reportOptions = Record(0x0160, [0, 1, 2, 0, 0], Word(1), Word(1),
            [0, 2, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, variant == 2 ? (byte)1 : (byte)0],
            variant == 6 ? [0, 1, 0, 1, 0, 0, 0, 0] : []);
        byte[] definition = [.. Record(0x0064, Word(major), Word(minor), new byte[3], Name("Legacy data")),
            .. Record(0x0073, Record(0x0072, Record(0x0071, Name("Code"), [(byte)CrystalSavedFieldType.Int32]))),
            .. Formula("Record Selection", 1, variant == 1 ? "{Items.Code} = 2" : string.Empty, flags: selectorAttributes),
            .. Formula("Group Selection", 2, flags: selectorAttributes),
            .. (variant == 6 ? Formula("Saved Data Selection", 23) : []), .. Sort("Items.Code", 0), .. reportOptions];
        OfficeCompoundStream[] prompts = variant is 3 or 4 ? [new OfficeCompoundStream("PromptManager", variant == 3 ? [1] : [])] : [];
        return new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(definition)), .. prompts
        ]));
    }
}
