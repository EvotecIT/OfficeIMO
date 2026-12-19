using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task PublicLoadReportsInvalidCrystalInput(bool compoundContainer) {
        byte[] bytes = compoundContainer
            ? OfficeCompoundFileWriter.Write([new OfficeCompoundStream("Contents", [1, 2, 3])])
            : "<Report />"u8.ToArray();
        using var source = new MemoryStream(bytes);

        var sync = Assert.Throws<OfficeInvalidFileException>(() => CrystalReport.Load(source));
        Assert.Equal("crystal", sync.Owner);

        source.Position = 0;
        var asyncFailure = await Assert.ThrowsAsync<OfficeInvalidFileException>(() => CrystalReport.LoadAsync(source));
        Assert.Equal(sync.Owner, asyncFailure.Owner);
        Assert.True(source.CanRead);
    }

    [Fact]
    public void PublicLoadReportsAMissingSubreportAsADamagedFile() {
        using var source = CreateLinkedParentReport("LanguageCode", includeChildDefinition: false).Report;

        var failure = Assert.Throws<OfficeInvalidFileException>(() => CrystalReport.Load(source));
        Assert.Equal("CRYSTAL_SUBREPORT_MISSING", failure.Code);
        Assert.Equal("Subdocument 1/Contents", failure.Item);
    }

    [Fact]
    public async Task PublicLoadReportsAStreamThatCannotBeDecoded() {
        static Stream Damaged() => new System.IO.Compression.GZipStream(new MemoryStream([1, 2, 3, 4]), System.IO.Compression.CompressionMode.Decompress);

        using var source = Damaged();
        Assert.Throws<OfficeInvalidFileException>(() => CrystalReport.Load(source));
        using var asyncSource = Damaged();
        await Assert.ThrowsAsync<OfficeInvalidFileException>(() => CrystalReport.LoadAsync(asyncSource));
    }

    [Fact]
    public async Task PublicLoadReportsTheConfiguredCrystalInputLimit() {
        using var source = BlankSectionReport(DeclarativeDefinition());
        var options = new CrystalReportLoadOptions { MaxInputBytes = source.Length - 1 };

        var sync = Assert.Throws<OfficeLimitExceededException>(() => CrystalReport.Load(source, options));
        Assert.Equal("crystal", sync.Owner);
        Assert.Equal(nameof(CrystalReportLoadOptions.MaxInputBytes), sync.LimitName);
        Assert.Equal(options.MaxInputBytes, sync.Limit);

        source.Position = 0;
        var asyncFailure = await Assert.ThrowsAsync<OfficeLimitExceededException>(() => CrystalReport.LoadAsync(source, options));
        Assert.Equal(sync.LimitName, asyncFailure.LimitName);
        Assert.Equal(sync.Limit, asyncFailure.Limit);
    }

    [Fact]
    public void SavedReportWithoutReportInfoCanBeInspectedAndRunWithoutRebinding() {
        using var source = LegacySavedRowsReport().Source;
        var entry = ReportInventory.Inspect(source, CrystalReport.Format);
        Assert.True(source.CanRead);
        Assert.Equal(2, entry.DeclaredSavedRows);
        Assert.Equal(ReportInventoryStatus.Supported, entry.Readiness[ReportOutputs.ExcelData].Status);
        source.Position = 0;
        var definition = CrystalReport.Load(source, new CrystalReportLoadOptions { FormatKey = new byte[16], UseSavedData = true });
        Assert.True(source.CanRead);
        using var schema = definition.CreateDataTable("Records");
        Assert.Empty(schema.Rows);
        Assert.Equal(typeof(decimal), schema.Columns["Orders.Amount"]!.DataType);
        var plan = definition.Compile(ReportOutputs.ExcelData);
        var options = new ReportData { MaxRows = 1 };
        Assert.Equal("REPORT_ROW_LIMIT", Assert.Throws<OfficeLimitExceededException>(() => plan.Prepare(options)).Code);
        options.MaxRows = 2;
        var result = plan.Prepare(options).Run();
        Assert.Equal(40944.4655m, Assert.Single(result.Tables).Rows[0]["Orders.Amount"]);
        options.Tables["Records"] = schema;
        Assert.Equal("REPORT_SAVED_DATA_CONFLICT", Assert.Throws<ReportException>(() => plan.Prepare(options)).Code);
    }

    [Fact]
    public void EmptyPrinterDirectoryKeepsTheDataPlanButRequiresAnExactEndRecord() {
        var start = Record(0x0005, Word(0));
        using var source = BlankSectionReport([.. DeclarativeDefinition(), .. start, .. Record(0x0006)]);
        var definition = CrystalReport.Load(source);
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add((short)42, "Saved");
        var options = new ReportData();
        options.Parameters.Set("LanguageCode", 11);
        options.Tables["Records"] = rows;
        var result = definition.Compile(ReportOutputs.ExcelData).Prepare(options).Run();
        Assert.Equal("Saved", Assert.Single(result.Tables).Rows[0]["Items.Label"]);
        using var invalid = BlankSectionReport([.. DeclarativeDefinition(), .. start, .. Record(0x0006, [1])]);
        Assert.Throws<OfficeInvalidFileException>(() => CrystalReport.Load(invalid));
    }

    [Fact]
    public void CompactXiDirectoryMustAccountForTheEntirePromptStream() {
        byte[] directory = Record(0x016d, Dword(0), Dword(8), Dword(8), Dword(8), new byte[8]);
        byte[] definition = [.. Record(0x0064, Word(11), new byte[3]), .. directory,
            .. DeclarativeDefinition().Skip(directory.Length + 8)];
        var parameter = Assert.Single(Compile(definition, promptLength: 16).Parameters);
        Assert.True(parameter.AcceptsValue(11d));
        Assert.False(parameter.AcceptsValue(5d));
        Assert.Throws<ReportException>(() => Compile(definition, promptLength: 17));
    }

    [Fact]
    public void DefinitionIdentityIncludesSupplementaryInputsAndIgnoresReportInfo() {
        var definition = DefinitionStream(DeclarativeDefinition());
        ReportInventoryEntry Inspect(byte info, byte prompt, byte memo = 0) {
            using var input = new MemoryStream(OfficeCompoundFileWriter.Write([
                new OfficeCompoundStream("Contents", definition),
                new OfficeCompoundStream("ReportInfo", [info]),
                new OfficeCompoundStream("MemoValuesStream 2l", [memo]),
                new OfficeCompoundStream("PromptManager", [prompt, .. new byte[15]])
            ]));
            return ReportInventory.Inspect(input, CrystalReport.Format);
        }
        var original = Inspect(1, 0);
        var copy = Inspect(2, 0);
        var changed = Inspect(1, 1);
        Assert.NotNull(original.DefinitionFingerprint);
        Assert.NotNull(changed.DefinitionFingerprint);
        Assert.NotEqual(original.SourceSha256, copy.SourceSha256);
        Assert.Equal(original.DefinitionFingerprint, copy.DefinitionFingerprint);
        var changedMemo = Inspect(1, 0, 1);
        Assert.NotEqual(original.SourceSha256, changedMemo.SourceSha256);
        Assert.Equal(original.DefinitionFingerprint, changedMemo.DefinitionFingerprint);
        Assert.NotEqual(original.DefinitionFingerprint, changed.DefinitionFingerprint);
    }
}
