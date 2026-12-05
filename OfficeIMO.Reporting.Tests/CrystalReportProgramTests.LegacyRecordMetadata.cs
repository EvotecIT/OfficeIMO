using System.Data;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void NativeVersionTenReportRunsTypedApplicationRecordsWithoutLaterPromptMetadata() {
        using var native = LegacyRecordMetadataReport();
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        using var records = new DataTable();
        records.Columns.Add("Items.Code", typeof(int));
        records.Rows.Add(30);
        records.Rows.Add(2);
        var run = definition.Compile(ReportOutputs.TabularXlsx).Prepare(new ReportRunOptions {
            Data = { ["Records"] = records }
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
            Data = { ["Records"] = records }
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
