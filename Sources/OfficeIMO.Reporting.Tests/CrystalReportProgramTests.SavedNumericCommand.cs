using System.Data;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void NativeSingleNumericCommandUsesCapturedValueAndRequiresFreshRowsToChangeIt() {
        using var native = SavedNumericCommandReport(6);
        var (definition, data) = CrystalReportImport.LoadReport(native, new byte[16], useSavedData: true, 360);
        using var saved = Assert.IsType<DataTable>(data);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = saved } };
        var plan = definition.Compile(ReportOutputs.Pdf | ReportOutputs.DataJson);
        var prepared = plan.Prepare(options);
        Assert.Equal(2, Assert.Single(prepared.Run().Tables).Rows.Count);
        Assert.Equal(new object?[] { 6d, 6d }, PrintedValues(prepared));

        options.Parameters.Set("Position", 7d);
        var refusal = Assert.Throws<ReportException>(() => plan.Prepare(options));
        Assert.Equal("REPORT_SAVED_PARAMETER_REFRESH_REQUIRED", refusal.Code);
        Assert.Equal("Position", refusal.Location);
        Assert.Equal(new object?[] { 6d, 6d }, PrintedValues(prepared));

        native.Position = 0;
        var (pushed, _) = CrystalReportImport.LoadReport(native, new byte[16], useSavedData: false, 360);
        using var fresh = HeaderChildRows(19);
        options.SetData("Records", fresh);
        Assert.Equal(7d, Assert.Single(PrintedValues(pushed.Compile(ReportOutputs.Pdf).Prepare(options))));
    }

    [Fact]
    public void NativeSingleNumericCommandRejectsCapturedValueOutsideAuthoredBounds() {
        using var native = SavedNumericCommandReport(15);
        var refusal = Assert.Throws<ReportException>(() =>
            CrystalReportImport.LoadReport(native, new byte[16], useSavedData: true, 360));
        Assert.Equal("CRYSTAL_SAVED_PARAMETER_REFRESH_REQUIRED", refusal.Code);
        Assert.Contains("saved parameter value or its scalar markers", refusal.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SavedDisplayCaptureAllowsAbsentValuesAndRejectsAmbiguousStreams(bool duplicate) {
        byte[] contents = [
            .. Record(0x016d, Dword(0), Dword(8), Dword(8), Dword(8), new byte[8], Dword(16), Dword(0)),
            .. Field("Code", CrystalSavedFieldType.Int16), .. Sort("Items.Code", 0, direction: 1),
            .. LanguageParameter("Position", 0, compactScalar: true), .. TextParameter("Label", 1, false, []),
            .. Formula("Record Selection", 1), .. Formula("Group Selection", 2), .. Formula("Saved Data Selection", 23),
            .. Record(0x0160, [0, 1, 2, 0, 0], Word(1), Word(1),
                [0, 2, .. new byte[5], 1, .. new byte[7], 1, 0, 1, .. new byte[9], 1, 0, 1, .. new byte[4]])
        ];
        OfficeCompoundStream[] captures = duplicate
            ? [new("ReportParametersStream 0l", [0]), new("ReportParametersStream 1l", [0])] : [];
        using var native = BlankSectionReport(contents, [.. IndependentCachedRows("", IndependentParentBatch), .. captures]);
        if (duplicate) {
            var refusal = Assert.Throws<ReportException>(() => CrystalReportImport.LoadReport(native, new byte[16], true, 360));
            Assert.Equal("CRYSTAL_SAVED_PARAMETER_REFRESH_REQUIRED", refusal.Code);
            return;
        }
        var (definition, data) = CrystalReportImport.LoadReport(native, new byte[16], true, 360);
        using var saved = Assert.IsType<DataTable>(data);
        Assert.Equal(2, saved.Rows.Count);
        Assert.All(definition.Parameters, prompt => Assert.Null(prompt.SavedValue));
    }

    private static MemoryStream SavedNumericCommandReport(double captured) {
        byte[] contents = [
            .. Record(0x016d, Dword(0), Dword(8), Dword(8), Dword(8), new byte[8], Dword(16), Dword(0)),
            .. Field("Code", CrystalSavedFieldType.Int16), .. Sort("Items.Code", 0, direction: 1),
            .. LanguageParameter("Position", 0, command: true, bounds: (1, 14)),
            .. Calculated("PrintPosition", "If {?Position} >= 0 Then {?Position} Else 0", CrystalSavedFieldType.Number,
                false, false, [Reference("?Position", 5, 0)]),
            .. Formula("Record Selection", 1), .. Formula("Group Selection", 2), .. Formula("Saved Data Selection", 23),
            .. Record(0x0160, [0, 1, 2, 0, 0], Word(1), Word(1),
                [0, 2, .. new byte[5], 1, .. new byte[7], 1, 0, 1, .. new byte[9], 1, 0, 1, .. new byte[4]]),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false,
                displayedDetail: ("@PrintPosition", 0, true, null))
        ];
        return BlankSectionReport(contents,
            [.. IndependentCachedRows(string.Empty, IndependentParentBatch),
                new OfficeCompoundStream("ReportParametersStream 0l",
                    DefinitionStream(SavedParameters(SavedNumber(0, captured, hasLabelMarker: false))))]);
    }
}
