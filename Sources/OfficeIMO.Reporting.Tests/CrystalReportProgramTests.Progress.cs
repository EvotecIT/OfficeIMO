using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void LocalNumbersInACharacterLoopStillCountFromTheEndOfEachLabel() {
        const string expression = """
            Local NumberVar position;
            Local NumberVar matches;
            For position := Length({Items.Label}) To 1 Step -1 Do (
                If ({Items.Label}[position] = "a") Then (matches := matches + 1;)
            );
            matches
            """;
        var program = ReadTotalSlots(Calculated("Count", expression, CrystalSavedFieldType.Number,
            true, true, [Reference("Items.Label", 0, 1)]));
        var counter = program.ComputedFields[7].Expression!;
        using var rows = new DataTable();
        rows.Columns.Add("Items.Label", typeof(string));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000);

        Assert.Equal(3d, counter.Evaluate(scope.WithRecord(rows.Rows.Add("anagram")), default));
        Assert.Equal(0d, counter.Evaluate(scope.WithRecord(rows.Rows.Add("")), default));
    }

    [Fact]
    public void LocalNumbersEvaluateDateIntervalsAndGuardDivisionForEachRecord() {
        const string expression = """
            Local NumberVar duration := DateDiff("d", {Items.Start}, {Items.End});
            Local NumberVar elapsed := DateDiff("d", {Items.Start}, {Items.Today});
            Local NumberVar portion;
            If duration <= 0 Then portion := 0 Else portion := elapsed / duration;
            If portion > 1 Then 1 Else If portion < 0 Then 0 Else portion
            """;
        byte[] dateFields = new[] {"Start", "End", "Today" }.SelectMany(name => Field(name, CrystalSavedFieldType.Date)).ToArray();
        byte[] data = [.. Record(0x0064, Word(14), new byte[3]),
            .. DeclarativeDefinition(extraFields: dateFields, extraFormulas: [
                .. Calculated("Ratio", expression, CrystalSavedFieldType.Number, false, true,
                    [Reference("Items.Start", 0, 2), Reference("Items.End", 0, 3), Reference("Items.Today", 0, 4)]),
                .. Calculated("End date", "If IsNull({Items.End}) Then '-' Else ToText({Items.End}, 'yyyy-MM-dd')",
                    CrystalSavedFieldType.String, false, true, [Reference("Items.End", 0, 3)])
            ])];
        var program = Compile(data, promptLength: 16);
        using var rows = new DataTable();
        foreach (string field in new[] { "Items.Start", "Items.End", "Items.Today" }) rows.Columns.Add(field, typeof(DateTime));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.GetCultureInfo("th-TH"), 100000);
        var start = new DateTime(2026, 1, 1);
        ReportScope Row(int? duration, int? elapsed) =>
            scope.WithRecord(rows.Rows.Add(start, duration is int d ? start.AddDays(d) : DBNull.Value,
                elapsed is int e ? start.AddDays(e) : DBNull.Value));
        var ratio = program.ComputedFields[7].Expression!;
        var label = program.ComputedFields[8].Expression!;
        Assert.Equal(0.5d, ratio.Evaluate(Row(10, 5), default));
        Assert.Equal(1d, ratio.Evaluate(Row(10, 12), default));
        Assert.Equal(0d, ratio.Evaluate(Row(10, -1), default));
        Assert.Equal(0d, ratio.Evaluate(Row(0, 1), default));
        Assert.Null(ratio.Evaluate(Row(0, null), default));
        Assert.Null(ratio.Evaluate(Row(null, 4), default));
        Assert.Equal("2026-01-11", label.Evaluate(Row(10, 1), default));
        Assert.Equal("-", label.Evaluate(Row(null, 1), default));
    }

    [Theory]
    [InlineData("Local NumberVar x; If {Items.Code} > 1 Then x := 1; x", 0d)]
    [InlineData("Local NumberVar x := {Items.Code}; x := 1; x", 1d)]
    public void LocalNumbersResetUnassignedValuesAndKeepTheLastAssignment(string source, double whenZero) {
        var program = ReadTotalSlots(Calculated("Ratio", source, CrystalSavedFieldType.Number,
            false, true, [Reference("Items.Code", 0, 0)]));
        var expression = program.ComputedFields[7].Expression!;
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000);
        Assert.Equal(1d, expression.Evaluate(scope.WithRecord(rows.Rows.Add((short)2)), default));
        Assert.Equal(whenZero, expression.Evaluate(scope.WithRecord(rows.Rows.Add((short)0)), default));
        Assert.Null(expression.Evaluate(scope.WithRecord(rows.Rows.Add(DBNull.Value)), default));
    }

    [Theory]
    [InlineData("Local NumberVar x := x; x")]
    [InlineData("Local NumberVar x := {Items.Code}; Local NumberVar X := 1; x")]
    [InlineData("Local NumberVar x; If {Items.Code} > 1 Then x := 1 Else y := 2; x")]
    [InlineData("Local NumberVar x := 'bad'; x")]
    public void LocalNumbersRejectUndeclaredDuplicateOrMistypedAssignments(string source) {
        var failure = Assert.Throws<ReportException>(() => ReadTotalSlots(Calculated("Ratio", source, CrystalSavedFieldType.Number,
            false, true, [Reference("Items.Code", 0, 0)])));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
    }

    [Theory]
    [InlineData(false, "en-US", ".5", "1234.5")]
    [InlineData(true, "en-US", ".50", "1,234.50")]
    [InlineData(true, "de-DE", ",50", "1.234,50")]
    public void IntegerGroupHeaderReadsTheFirstRowAndUsesLocalSeparators(bool grouping, string culture, string small, string large) {
        byte[] format = Record(0x00f8, Word(0), [1], Word(grouping ? 1 : 0), Word(0), Word(grouping ? 2 : 1),
            [grouping ? (byte)9 : (byte)10], new byte[4], Name(""), Name(""), Name(""), new byte[6], Name(""),
            [0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0]);
        var definition = ReadGroupCaption(inHeader: true, printGroupDetails: true, producerMajor: 14, integerGroup: true,
            headerObject: StandaloneGroupName("Accounts.Amount", 0, 1, format), extraProgram: Field("Amount", CrystalSavedFieldType.Number));
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(int));
        rows.Columns.Add("Accounts.Amount", typeof(double));
        rows.Rows.Add(10, 1234.5d);
        rows.Rows.Add(-2, .5d);
        rows.Rows.Add(-2, 40d);
        var options = new ReportData { Culture = new CultureInfo(culture, useUserOverride: false) };
        options.Tables["Records"] = rows;
        var output = definition.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelData).Prepare(options).Run();
        var values = output.Pages.SelectMany(page => page.Items.OfType<PlacedReportText>()).Where(text => text.ScalarValue is double).ToArray();
        Assert.Equal(new[] { small, large }, values.Select(text => text.Value));
        Assert.Equal(new[] { .5d, 1234.5d }, values.Select(text => (double)text.ScalarValue!));
        using var rendered = new MemoryStream();
        output.SaveAsPdf(rendered);
        using var pdf = OfficeIMO.Pdf.PdfDocument.Load(rendered.ToArray());
        Assert.Contains(large, pdf.ExtractText());
    }
}
