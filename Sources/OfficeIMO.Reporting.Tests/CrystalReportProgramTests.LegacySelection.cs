using System.Data;
using OfficeIMO.Reporting.Crystal;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void NativeVersionElevenSelectionRunsWithoutTheLaterSavedDataSlot() {
        using var native = LegacySelectionReport(11);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add(11, "Keep");
        rows.Rows.Add(12, "Skip");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);

        var result = definition.Compile(ReportOutputs.DataXml).Prepare(options).Run();
        Assert.Equal((short)11, Assert.Single(Assert.Single(result.Tables).Rows.Cast<DataRow>())["Items.Code"]);
    }

    [Theory]
    [InlineData(12, true)]
    [InlineData(11, false)]
    public void NativeMissingSavedDataSelectionRequiresTheOpeningLegacyHeader(int version, bool leadingHeader) {
        using var native = LegacySelectionReport(version, leadingHeader);
        var failure = Assert.Throws<ReportException>(() => CrystalReportImport.LoadReport(native, [], useSavedData: false, 360));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
        Assert.Contains("Missing report options or selection records", failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void VersionElevenClearedSelectionNeedsBothMarkersAndNoDependencies() {
        static MemoryStream Report(bool both, bool hasField) {
            byte[] flags = new byte[19];
            flags[2] = 1;
            if (both) flags[10] = 1;
            var selection = Formula("Record Selection", 1, dependency: hasField ? Reference("Items.Label", 0, 1) : null, flags: flags);
            return BlankSectionReport([.. Record(0x0064, Word(11), new byte[5]),
                .. DeclarativeDefinition(recordSelection: selection, includeSavedDataSelection: false)]);
        }
        using var native = Report(true, false);
        var definition = CrystalReportImport.Load(native);
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add(11, "Keep");
        rows.Rows.Add(12, "Also keep");
        var options = new ReportRunOptions();
        options.SetData("Records", rows);
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.TabularXlsx).Prepare(options).Run();
        Assert.Equal(2, Assert.Single(result.Tables).Rows.Count);

        using var partial = Report(false, false);
        using var dependent = Report(true, true);
        Assert.Throws<ReportException>(() => CrystalReportImport.LoadReport(partial, [], false, 360));
        Assert.Throws<ReportException>(() => CrystalReportImport.LoadReport(dependent, [], false, 360));
    }

    private static MemoryStream LegacySelectionReport(int major, bool leadingHeader = true) {
        byte[] flags = new byte[19];
        flags[2] = flags[10] = 1;
        byte[] selection = Formula("Record Selection", 1, "{Items.Label} = \"Keep\"",
            dependency: Reference("Items.Label", 0, 1), flags: flags);
        byte[] metadata = Record(0x0064, Word(major), new byte[5], Name("Selection"));
        byte[] definition = DeclarativeDefinition(recordSelection: selection, includeSavedDataSelection: false);
        return BlankSectionReport(leadingHeader ? [.. metadata, .. definition] : [.. definition, .. metadata]);
    }
}
