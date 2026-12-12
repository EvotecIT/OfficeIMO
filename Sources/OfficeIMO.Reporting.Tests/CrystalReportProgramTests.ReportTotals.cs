using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReportTotalsPropagateThroughCalculatedValuesAndFormattedLabels(bool fieldEvaluation) {
        var program = ReadTotals(fieldEvaluation);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add(10d, "A");
        rows.Rows.Add(20d, "B");
        var scope = ReportScope.Root(new Dictionary<string, DataTable> { ["Records"] = rows },
            CultureInfo.InvariantCulture, 10000);
        Assert.Equal(60d, program.ComputedFields[9].Expression!.Evaluate(scope, default));
        Assert.Equal("60 USD", program.ComputedFields[10].Expression!.Evaluate(scope, default));
    }

    [Theory]
    [InlineData("Sum of @Description", 0, "{@Total}+{@Raw}")]
    [InlineData("Sum of @Price", 1, "{@Total}+{@Raw}")]
    [InlineData("Sum of @Price", 0, "{@Price}+{@Price}")]
    [InlineData("Sum of @Price", 0, "{@Total}+PageNumber")]
    public void ReportTotalRequiresTheDeclaredSummaryAndMatchingScope(string name, int ordinal, string expression) {
        var error = Assert.Throws<ReportException>(() => ReadTotals(false, name, ordinal, expression));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
    }

    [Theory]
    [InlineData("Sum({Items.OldAmount})", "Items.OldAmount", true)]
    [InlineData("{Items.OldLabel}", "Items.OldLabel", false)]
    [InlineData("ToText({Items.OldCode}, '#')", "Items.OldCode", false)]
    [InlineData("Switch({?OldMode} = 23, 'X', True, 'Y')", "?OldMode", false)]
    public void DetachedTotalAndLabelSlotsCannotProducePrintValues(string expression, string missing, bool numeric) {
        byte[] type = numeric ? [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8] : [11, 0, 255, 0, 0, 0, 1, 0, 0, 1, 255, 254];
        byte[] flags = numeric ? [0, 0, 1, 0, 1, .. new byte[14]] : new byte[19];
        byte[] data = [.. Record(0x0064, Word(14), new byte[3]),
            .. DeclarativeDefinition(extraFormulas: Formula("Old", 0, expression, type, flags: flags))];
        var limits = new OfficeLegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(data, limits, default);
        var program = CrystalReportProgram.Read(data, fields, 16, limits, default);
        var layout = RecordScopedPageLayout(includeReportFooter: false, includePageHeader: false,
            displayedDetail: ("@Old", 7, numeric, null));
        var error = Assert.Throws<ReportException>(() => CrystalLayoutReader.Read(layout, fields, program, null!, 200, limits, default));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        Assert.Contains(missing, error.Message);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DirectoryFreeTotalPreservesOrdinaryScopeWhenTheSourceIsMissing(bool summaryConsumer) {
        byte[] number = [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8];
        byte[] total = [0, 0, 1, 0, 1, .. new byte[14]];
        var program = ReadTotalSlots([
            .. Formula("Legacy", 0, "Sum({@Detached})", number, flags: total),
            .. Formula("Dependent", 0, "{@Legacy}+1", number, Reference("@Legacy", 1, 7),
                summaryConsumer ? total : [0, 0, 1, .. new byte[16]])
        ]);
        var dependent = program.ComputedFields[8];
        Assert.Null(dependent.Expression);
        Assert.Contains("Items.Legacy", dependent.UnavailableReason);
    }

    [Theory]
    [InlineData(254)]
    [InlineData(255)]
    [InlineData(511)]
    public void UnlistedNumberColumnResolvesForEveryTextCapacity(int capacity) {
        byte[] text = [11, .. Word(capacity), .. Dword(1), 0, .. Dword(2 * capacity)];
        var program = ReadTotalSlots(Formula("Label", 0, "ToText({Items.Code}, '#')", text));
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        var row = rows.Rows.Add(42d);
        var scope = ReportScope.Root(new Dictionary<string, DataTable> { ["Records"] = rows },
            CultureInfo.InvariantCulture, 10000);
        Assert.Equal("42", program.ComputedFields[7].Expression!.Evaluate(scope.WithRecord(row), default));
    }

    private static CrystalCompiledDefinition ReadTotalSlots(byte[] formulas) {
        byte[] data = [.. Record(0x0064, Word(14), new byte[3]),
            .. DeclarativeDefinition(codeType: CrystalSavedFieldType.Number, extraFormulas: formulas)];
        var limits = new OfficeLegacyImportLimits();
        return CrystalReportProgram.Read(data, CrystalDatabaseField.ReadPushedFields(data, limits, default), 16, limits, default);
    }

    private static CrystalCompiledDefinition ReadTotals(bool fieldEvaluation, string name = "Sum of @Price", int ordinal = 0,
        string expression = "{@Total}+{@Raw}") {
        byte[] number = [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8];
        byte[] text = [11, 0, 80, 0, 0, 0, 1, 0, 0, 0, 0, 160];
        byte[] total = [0, 0, 1, 0, 1, .. new byte[14]];
        var dependent = total.ToArray();
        if (fieldEvaluation) dependent[16] = 1;
        byte[] data = [.. Record(0x0064, Word(14), new byte[3]),
            .. DeclarativeDefinition(codeType: CrystalSavedFieldType.Number, extraFormulas: [
                .. Formula("Total", 0, "Sum({@Price})", number, Reference(name, 2, ordinal), total),
                .. Formula("Raw", 0, "Sum({Items.Code})", number, flags: total),
                .. Formula("Both", 0, expression, number, flags: dependent),
                .. Formula("CaptionTotal", 0, "ToText({@Both}, '#') + ' USD'", text, Reference("@Both", 1, 9), dependent),
                .. NativeRecordSummary(0, "@Price", 2, 6, 8, 0, pool: 1)
            ])];
        var limits = new OfficeLegacyImportLimits();
        return CrystalReportProgram.Read(data, CrystalDatabaseField.ReadPushedFields(data, limits, default), 16, limits, default);
    }
}
