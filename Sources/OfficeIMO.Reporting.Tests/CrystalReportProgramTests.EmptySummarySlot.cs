using System.Data;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    private const string EmptySummarySlotName = "No Summarized Field";

    [Fact]
    public void NativeXiEmptySummarySlotPreservesTheFollowingFormulaOrdinal() {
        using var native = XiSummarySlotReport(Formula(EmptySummarySlotName, 17));
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add("Dispatch");
        var result = definition.Compile(ReportOutputs.TabularXlsx | ReportOutputs.Pdf)
            .Prepare(new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } }).Run();
        Assert.Equal("Dispatch", Assert.Single(result.Tables).Rows[0]["Items.Label"]);
        Assert.Equal("Dispatch", Assert.Single(Assert.Single(result.Pages).Items.OfType<PlacedReportText>()).Value);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    [InlineData(4)]
    [InlineData(5)]
    public void NativeXiEmptySummarySlotRequiresItsExactInertDeclaration(int variant) {
        byte[] placeholder = variant switch {
            0 => Formula(EmptySummarySlotName, 17, " "),
            1 => Formula(EmptySummarySlotName, 17, dependency: Reference("Items.Label", 0, 0)),
            2 => Formula(EmptySummarySlotName, 17, flags: [1, .. new byte[18]]),
            3 => [.. Formula(EmptySummarySlotName, 17), .. Formula(EmptySummarySlotName, 17)],
            4 => Formula("Alternate summary", 17),
            _ => Formula(EmptySummarySlotName, 17)
        };
        using var native = XiSummarySlotReport(placeholder, minor: variant == 5 ? 1 : 0);
        var failure = Assert.Throws<ReportException>(() => CrystalReportImport.LoadReport(native, [], useSavedData: false, 200));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
        Assert.Contains("summary formula slot", failure.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void NativeXiEmptySummarySlotCannotBeUsedAsACalculatedField() {
        using var native = XiSummarySlotReport(Formula(EmptySummarySlotName, 17), showPlaceholder: true);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains("Unqualified calculated field or scope", failure.Message);
        Assert.Equal(ReportOutputs.TabularXlsx, definition.Compile(ReportOutputs.TabularXlsx).Outputs);
    }

    private static MemoryStream XiSummarySlotReport(byte[] placeholder, int minor = 0, bool showPlaceholder = false) {
        byte[] contents = [
            .. Record(0x0064, Word(11), Word(minor), new byte[3], Name("Shipment summary")),
            .. Record(0x016d, new byte[32]), .. Field("Label", CrystalSavedFieldType.String),
            .. placeholder,
            .. Calculated("Print label", "{Items.Label}", CrystalSavedFieldType.String, false, true,
                [Reference("Items.Label", 0, 0)]),
            .. Formula("Record Selection", 1), .. Formula("Group Selection", 2), .. Formula("Saved Data Selection", 23),
            .. Record(0x0160, [0, 1, 2, 0, 0], Word(0), Word(0),
                [0, 2, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0]),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false,
                displayedDetail: showPlaceholder ? ("@" + EmptySummarySlotName, 0, false, null) : ("@Print label", 1, false, null))
        ];
        return new MemoryStream(OfficeCompoundFileWriter.Write([new OfficeCompoundStream("Contents", DefinitionStream(contents))]));
    }
}
