using System.Data;
using System.Globalization;
using OfficeIMO.Legacy;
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
        var limits = new LegacyImportLimits();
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

    [Theory]
    [InlineData(-5, false)]
    [InlineData(0, true)]
    public void FooterVisibilityUsesTheCalculatedTotalOverAllRecords(int last, bool visible) {
        byte[] number = [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8];
        byte[] source = [.. Record(0x0064, Word(14), new byte[3]),
            .. DeclarativeDefinition(codeType: CrystalSavedFieldType.Number, extraFormulas: [
                .. Formula("Raw", 0, "Sum({Items.Code})", number, flags: [0, 0, 1, 0, 1, .. new byte[14]]),
                .. PrintCondition("Object_Visibility", 22, "{@Raw} = 0", [Reference("@Raw", 1, 7)], 1, 3)
            ])];
        var limits = new LegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        var compiled = CrystalReportProgram.Read(source, fields, 16, limits, default);
        var layout = RecordScopedPageLayout(includePageHeader: false, pageHeight: 4200,
            footerName: "@Raw", footerIndex: 7, numericFurniture: true,
            footerConditions: [.. Reference("@Object_Visibility", 1, 8), .. UnsetTextReferences(13)]);
        var definition = CrystalLayoutReader.Read(layout, fields, compiled, null!, 200, limits, default);
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        rows.Rows.Add(5d, "A");
        rows.Rows.Add((double)last, "B");
        var options = new ReportData { Culture = CultureInfo.InvariantCulture };
        options.Tables["Records"] = rows;
        options.Parameters.Set("LanguageCode", 11d);
        var output = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        var items = Assert.Single(output.Pages).Items.OfType<PlacedReportText>();
        Assert.Equal(visible ? new[] { "A", "B", "5.00" } : new[] { "A", "B" }, items.Select(item => item.Value));
    }

    [Fact]
    public void ReportStatisticsRankDuplicatesAndSkipOnlyIncompletePairs() {
        byte[] FieldTotal(string name, string expression) =>
            Formula(name, 0, expression, [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8], flags: [0, 0, 1, 0, 1, .. new byte[14]]);
        byte[] data = [.. Record(0x0064, Word(14), new byte[3]),
            .. DeclarativeDefinition(codeType: CrystalSavedFieldType.Number, extraFields: Field("Weight", CrystalSavedFieldType.Number),
                extraFormulas: [
                    .. FieldTotal("Middle", "Median({Items.Code})"),
                    .. FieldTotal("Frequent", "NthMostFrequent(2,{Items.Code})"),
                    .. FieldTotal("Weighted", "WeightedAverage({Items.Code},{Items.Weight})"),
                    .. FieldTotal("Deviation", "StdDev({Items.Code})"),
                    .. Calculated("Weights", "{Items.Weight}", CrystalSavedFieldType.Number, false, true, [Reference("Items.Weight", 0, 2)])
                ])];
        var program = Compile(data, promptLength: 16);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Weight", typeof(double));
        rows.Rows.Add(8d, 3d);
        rows.Rows.Add(2d, 1d);
        rows.Rows.Add(4d, DBNull.Value);
        rows.Rows.Add(2d, 1d);
        rows.Rows.Add(DBNull.Value, 99d);
        var datasets = new Dictionary<string, DataTable> { ["Records"] = rows };
        var scope = ReportScope.Root(datasets, CultureInfo.InvariantCulture, 1000);
        Assert.Equal(3d, program.ComputedFields[7].Expression!.Evaluate(scope, default));
        Assert.Equal(4d, program.ComputedFields[8].Expression!.Evaluate(scope, default));
        Assert.Equal(5.6d, program.ComputedFields[9].Expression!.Evaluate(scope, default));
        Assert.Equal(Math.Sqrt(8), Assert.IsType<double>(program.ComputedFields[10].Expression!.Evaluate(scope, default)), 12);
        Assert.Throws<OfficeLimitExceededException>(() => program.ComputedFields[7].Expression!.Evaluate(
            ReportScope.Root(datasets, CultureInfo.InvariantCulture, 5), default));
        using var unique = rows.Clone();
        unique.Rows.Add(8d, 3d);
        unique.Rows.Add(2d, 1d);
        var distinct = ReportScope.Root(new Dictionary<string, DataTable> { ["Records"] = unique }, CultureInfo.InvariantCulture, 1000);
        Assert.Equal(2d, program.ComputedFields[8].Expression!.Evaluate(distinct, default));
    }

    private static CrystalCompiledDefinition ReadTotalSlots(byte[] formulas) {
        byte[] data = [.. Record(0x0064, Word(14), new byte[3]),
            .. DeclarativeDefinition(codeType: CrystalSavedFieldType.Number, extraFormulas: formulas)];
        var limits = new LegacyImportLimits();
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
        var limits = new LegacyImportLimits();
        return CrystalReportProgram.Read(data, CrystalDatabaseField.ReadPushedFields(data, limits, default), 16, limits, default);
    }
}
