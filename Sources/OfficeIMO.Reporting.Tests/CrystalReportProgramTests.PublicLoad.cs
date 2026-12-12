using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void SavedReportWithoutReportInfoCanBeInspectedAndRunWithoutRebinding() {
        using var source = LegacySavedRowsReport().Source;
        var entry = ReportEstate.Inspect(source, CrystalReportImport.EstateFormat);
        Assert.True(source.CanRead);
        Assert.Equal(2, entry.DeclaredSavedRows);
        Assert.Equal(ReportEstateStatus.DefinitionCompiled, entry.Readiness[ReportOutputs.TabularXlsx].Status);
        source.Position = 0;
        var definition = CrystalReportImport.Load(source, new CrystalReportOptions { FormatKey = new byte[16] }, useSavedData: true);
        Assert.True(source.CanRead);
        using var schema = definition.CreateDataTable("Records");
        Assert.Empty(schema.Rows);
        Assert.Equal(typeof(decimal), schema.Columns["Orders.Amount"]!.DataType);
        var plan = definition.Compile(ReportOutputs.TabularXlsx);
        var options = new ReportRunOptions { MaxRows = 1 };
        Assert.Equal("REPORT_ROW_LIMIT", Assert.Throws<ReportException>(() => plan.Prepare(options)).Code);
        options.MaxRows = 2;
        var result = plan.Prepare(options).Run();
        Assert.Equal(40944.4655m, Assert.Single(result.Tables).Rows[0]["Orders.Amount"]);
        options.SetData("Records", schema);
        Assert.Equal("REPORT_SAVED_DATA_CONFLICT", Assert.Throws<ReportException>(() => plan.Prepare(options)).Code);
    }

    [Fact]
    public void EmptyPrinterDirectoryKeepsTheDataPlanButRequiresAnExactEndRecord() {
        var start = Record(0x0005, Word(0));
        using var source = BlankSectionReport([.. DeclarativeDefinition(), .. start, .. Record(0x0006)]);
        var definition = CrystalReportImport.Load(source);
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add((short)42, "Saved");
        var options = new ReportRunOptions();
        options.Parameters.Set("LanguageCode", 11);
        options.SetData("Records", rows);
        var result = definition.Compile(ReportOutputs.TabularXlsx).Prepare(options).Run();
        Assert.Equal("Saved", Assert.Single(result.Tables).Rows[0]["Items.Label"]);
        using var invalid = BlankSectionReport([.. DeclarativeDefinition(), .. start, .. Record(0x0006, [1])]);
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", Assert.Throws<ReportException>(() => CrystalReportImport.Load(invalid)).Code);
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
        ReportEstateEntry Inspect(byte info, byte prompt, byte memo = 0) {
            using var input = new MemoryStream(OfficeCompoundFileWriter.Write([
                new OfficeCompoundStream("Contents", definition),
                new OfficeCompoundStream("ReportInfo", [info]),
                new OfficeCompoundStream("MemoValuesStream 2l", [memo]),
                new OfficeCompoundStream("PromptManager", [prompt, .. new byte[15]])
            ]));
            return ReportEstate.Inspect(input, CrystalReportImport.EstateFormat);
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
