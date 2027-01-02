using System.Data;
using System.Globalization;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData("Local StringVar Array parts; parts := Split({Items.Label}, '|'); parts[2]", "b")]
    [InlineData("Local StringVar Array parts; parts := Split({Items.Label}, '|'); Join(parts, ' + ')", "Ab + b + CD")]
    [InlineData("Join([Left({Items.Label}, 2), Right({Items.Label}, 2)], ' / ')", "Ab / CD")]
    [InlineData("ExtractString({Items.Label}, 'Ab|', '|')", "b")]
    [InlineData("Picture(Left({Items.Label}, 2), '[xx]')", "[Ab]")]
    [InlineData("Join(['', {Items.Label}, ''], ':')", ":Ab|b|CD:")]
    [InlineData("If Length({Items.Label}) In 6 _To 7 Then 'ok' Else 'other'", "ok")]
    [InlineData("If Length({Items.Label}) In 6 To_ 7 Then 'wrong' Else 'excluded'", "excluded")]
    [InlineData("If Length({Items.Label}) In [2, 7] Then ToText(Sum([2, 3]), 0) Else 'bad'", "5")]
    [InlineData("Local NumberVar a; a := InStr({Items.Label},'b'); a := 1; ToText(a, 0)", "1")]
    [InlineData("UpperCase(Mid({Items.Label}, 2, 3))", "B|B")]
    [InlineData("Trim(Space(3) & LowerCase({Items.Label}) & Space(1))", "ab|b|cd")]
    [InlineData("Replace({Items.Label}, 'b', 'X')", "AX|X|CD")]
    [InlineData("Local NumberVar a; Local NumberVar b; a := InStr({Items.Label}, 'b'); b := InStr(3, {Items.Label}, 'b'); ToText(a, 0) & '/' & ToText(b, 0)", "2/4")]
    [InlineData("Local NumberVar n; n := InStr({Items.Label}, 'B'); ToText(n, 0)", "0")]
    public void TextFunctionsUseOneBasedPositionsAndReturnNullForMissingRows(string source, string expected) {
        var expression = ReadLabelFunction(source);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Label", typeof(string));
        var row = rows.Rows.Add("Ab|b|CD");
        var missing = rows.Rows.Add(DBNull.Value);
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 10000);
        Assert.Equal(expected, expression.Evaluate(scope.WithRecord(row), default));
        Assert.Null(expression.Evaluate(scope.WithRecord(missing), default));
        Assert.Equal(expected, expression.Evaluate(scope.WithRecord(row), default));
    }

    [Fact]
    public void NestedLoopsShareOneConditionLimitAndCannotCarryLocalArraysAcrossRows() {
        const string expression = """
            Option Loop 4;
            Local NumberVar i;
            Local NumberVar j;
            Local StringVar Array result := ["first"];
            Redim Preserve result[2];
            For i := 1 To Length({Items.Label}) Do (
                For j := 1 To 1 Do (result[2] := result[2] & {Items.Label}[i])
            );
            Join(result, "/")
            """;
        var formula = ReadLabelFunction(expression);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Label", typeof(string));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 3000);
        Assert.Equal("first/A", formula.Evaluate(scope.WithRecord(rows.Rows.Add("A")), default));
        Assert.Equal("CRYSTAL_FORMULA_LOOP_LIMIT", Assert.Throws<ReportException>(() =>
            formula.Evaluate(scope.WithRecord(rows.Rows.Add("XY")), default)).Code);
        Assert.Equal("first/B", formula.Evaluate(scope.WithRecord(rows.Rows.Add("B")), default));
        Assert.Null(formula.Evaluate(scope.WithRecord(rows.Rows.Add(DBNull.Value)), default));
        Assert.ThrowsAny<OperationCanceledException>(() => formula.Evaluate(scope, new CancellationToken(canceled: true)));
    }

    [Fact]
    public void DynamicFunctionArgumentsPreserveCalendarBoundariesAndEagerChoiceEvaluation() {
        using var rows = new DataTable();
        rows.Columns.Add("Items.Label", typeof(string));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000)
            .WithRecord(rows.Rows.Add("A"));
        var label = ReadLabelFunction("ToText(Day(DateAdd('d', Length({Items.Label}), Date(2024, 2, 28))), 0)"
            + " & '/' & Mid('abcd', Sqr(Length({Items.Label})), 2)");
        Assert.Equal("29/ab", label.Evaluate(scope, default));
        Assert.Equal("", ReadLabelFunction("Choose(2, {Items.Label})").Evaluate(scope, default));
        var eager = ReadLabelFunction("Choose(Length({Items.Label}), 'first', ToText(1 / 0, 0))");
        Assert.Equal("CRYSTAL_FORMULA_DIVIDE_BY_ZERO", Assert.Throws<ReportException>(() => eager.Evaluate(scope, default)).Code);
        var invalid = ReadLabelFunction("Mid('abc', Length({Items.Label}) - 1, 2)");
        Assert.Equal("CRYSTAL_FORMULA_RANGE", Assert.Throws<ReportException>(() => invalid.Evaluate(scope, default)).Code);
    }

    [Theory]
    [InlineData("Truncate(CDbl({Items.Label}), 2)", "19.99", "19.99")]
    [InlineData("Truncate(CDbl({Items.Label}), 2)", "-19.99", "-19.99")]
    [InlineData("RoundUp(CDbl({Items.Label}), 2)", "1.1", "1.10")]
    [InlineData("RoundUp(CDbl({Items.Label}), 2)", "-1.101", "-1.11")]
    [InlineData("Round(CDbl({Items.Label}), 2)", "1.005", "1.01")]
    [InlineData("Round(CDbl({Items.Label}), -2)", "150", "200.00")]
    [InlineData("Floor(CDbl({Items.Label}), 0.05)", "4.35", "4.35")]
    [InlineData("Ceiling(CDbl({Items.Label}), 0.1)", "0.61", "0.70")]
    [InlineData("MRound(CDbl({Items.Label}), 0.05)", "1.025", "1.05")]
    public void RoundingCountsDecimalUnits(string function, string input, string expected) {
        using var rows = new DataTable();
        rows.Columns.Add("Items.Label", typeof(string));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000);
        Assert.Equal(expected, ReadLabelFunction($"ToText({function}, 2)").Evaluate(scope.WithRecord(rows.Rows.Add(input)), default));
    }

    [Fact]
    public void XmlFormulaFragmentsKeepNestedTextAndUseFixedInvariantNumbers() {
        var formula = ReadLabelFunction("ToXMLData(ToXMLRow(ToXMLColumn({Items.Label})"
            + " + ToXMLColumn(DateTime(2007,1,1,12,0,0)) + ToXMLColumn({Items.Label} = 'A&B')))");
        using var rows = new DataTable();
        rows.Columns.Add("Items.Label", typeof(string));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), new CultureInfo("de-DE", false), 300000);
        Assert.Equal("<data><row><column>A&B</column><column>39083.5000000000</column><column>True</column></row></data>",
            formula.Evaluate(scope.WithRecord(rows.Rows.Add("A&B")), default));
        Assert.Null(formula.Evaluate(scope.WithRecord(rows.Rows.Add(DBNull.Value)), default));
        var tooLong = scope.WithRecord(rows.Rows.Add(new string('x', 65530)));
        Assert.Equal("CRYSTAL_FORMULA_RANGE", Assert.Throws<ReportException>(() => formula.Evaluate(tooLong, default)).Code);
    }

    [Fact]
    public void CurrencyTextAndClockChangesUseTheSuppliedValuesAndRejectUnresolvedLocalTimes() {
        using var rows = new DataTable();
        rows.Columns.Add("Items.Label", typeof(string));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 3000);
        var amount = ReadLabelFunction("ToWords(CCur({Items.Label}))");
        Assert.Equal("negative one thousand two and 13/100", amount.Evaluate(scope.WithRecord(rows.Rows.Add("-1002.125")), default));
        Assert.Null(amount.Evaluate(scope.WithRecord(rows.Rows.Add(DBNull.Value)), default));
        var converted = ReadLabelFunction("ToText(ShiftDateTime(CDateTime({Items.Label}), 'EST,300,EDT', 'UTC,0'), 'yyyy-MM-dd HH:mm')");
        Assert.Equal("2024-03-10 07:15", converted.Evaluate(scope.WithRecord(rows.Rows.Add("2024-03-10 03:15")), default));
        var newYear = ReadLabelFunction("ToText(ShiftDateTime(CDateTime({Items.Label}), 'UTC,0', 'STD,0,DST,-60;10.1.0/2:00,1.1.0/0:30'), 'yyyy-MM-dd HH:mm')");
        Assert.Equal("2022-12-31 23:45", newYear.Evaluate(scope.WithRecord(rows.Rows.Add("2022-12-31 23:45")), default));
        Assert.Equal("2024-07-08 15:04", ReadLabelFunction(
            "ToText(DTSToDateTime(DTSTo2000('24/07/08 15:04:05', 50)), 'yyyy-MM-dd HH:mm')").Evaluate(scope, default));
        Assert.Equal("True", ReadLabelFunction("ToText((1 = 1))").Evaluate(scope, default));
        foreach (string local in new[] { "2024-03-10 02:15", "2024-11-03 01:15" }) {
            Assert.Equal("CRYSTAL_FORMULA_RANGE", Assert.Throws<ReportException>(() =>
                converted.Evaluate(scope.WithRecord(rows.Rows.Add(local)), default)).Code);
        }
    }

    [Fact]
    public void DayNumberNameAndRepeatUseTheSameDateAndRunCulture() {
        byte[] Day(string name, string formula, CrystalSavedFieldType type = CrystalSavedFieldType.String) =>
            Calculated(name, formula, type, false, true, [Reference("Items.Date", 0, 2)]);
        byte[] data = [.. Record(0x0064, Word(14), new byte[3]),
            .. DeclarativeDefinition(extraFields: Field("Date", CrystalSavedFieldType.Date), extraFormulas: [
                .. Day("Day index", "DayOfWeek({Items.Date})", CrystalSavedFieldType.Number),
                .. Day("Day name", "WeekdayName(DayOfWeek({Items.Date}))"),
                .. Day("Scale", "ReplicateString('*', DayOfWeek({Items.Date}))")
            ])];
        var limits = new LegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(data, limits, default);
        var program = CrystalReportProgram.Read(data, fields, 16, limits, default);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Date", typeof(DateTime));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.GetCultureInfo("de-DE"), 10000);
        var saturday = scope.WithRecord(rows.Rows.Add(new DateTime(2026, 1, 3)));
        var sunday = scope.WithRecord(rows.Rows.Add(new DateTime(2026, 1, 4)));
        Assert.Equal(7d, program.ComputedFields[7].Expression!.Evaluate(saturday, default));
        Assert.Equal("*******", program.ComputedFields[9].Expression!.Evaluate(saturday, default));
        Assert.Equal(1d, program.ComputedFields[7].Expression!.Evaluate(sunday, default));
        Assert.Equal("Sonntag", program.ComputedFields[8].Expression!.Evaluate(sunday, default));
        Assert.Equal("*", program.ComputedFields[9].Expression!.Evaluate(sunday, default));
    }

    [Theory]
    [InlineData("Mid({Items.Label}, 0, 1)")]
    [InlineData("Replace({Items.Label}, '', 'x')")]
    [InlineData("Local StringVar Array x; x := Split({Items.Label}, '|'); x[0]")]
    [InlineData("Local StringVar Array x; x := Split({Items.Label}, '|'); y[1]")]
    [InlineData("Local NumberVar a; a := InStr({Items.Label},'b'); ToText(b, 0)")]
    [InlineData("Left({Items.Other}, 1)")]
    [InlineData("Join([{Items.Label}, 7], '-')")]
    public void TextFunctionsRejectInvalidTypesIndexesAndBindings(string source) {
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", Assert.Throws<ReportException>(() => ReadLabelFunction(source)).Code);
    }

    [Theory]
    [InlineData("Picture({Items.Label}, 'xx')", 3, 'a', 1000000, "CRYSTAL_FORMULA_RANGE")]
    [InlineData("Replace({Items.Label}, 'a', 'aaaa')", 20000, 'a', 1000000, "CRYSTAL_FORMULA_RANGE")]
    [InlineData("Local StringVar Array x; x := Split({Items.Label}, '|'); x[2]", 1, 'a', 1000000, "CRYSTAL_FORMULA_RANGE")]
    [InlineData("Local StringVar Array x; x := Split({Items.Label}, '|'); Join(x, '')", 1000, '|', 1000000, "CRYSTAL_FORMULA_RANGE")]
    [InlineData("URLDecode({Items.Label} & '%FF')", 1, 'a', 1000000, "CRYSTAL_FORMULA_RANGE")]
    [InlineData("URLEncode({Items.Label})", 22000, ' ', 1000000, "CRYSTAL_FORMULA_RANGE")]
    [InlineData("CStr(CCur({Items.Label}))", 18, '9', 1000000, "CRYSTAL_FORMULA_RANGE")]
    [InlineData("UpperCase({Items.Label})", 100, 'a', 20, "REPORT_WORK_LIMIT")]
    [InlineData("Space(65534) & {Items.Label}", 2, 'x', 100, "REPORT_WORK_LIMIT")]
    public void TextExpansionEnforcesWorkLengthAndArrayBounds(string source, int length, char value, int work, string code) {
        var expression = ReadLabelFunction(source);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Label", typeof(string));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, work)
            .WithRecord(rows.Rows.Add(new string(value, length)));
        Assert.Equal(code, FailureCode(Xunit.Record.Exception(() => expression.Evaluate(scope, default))));
    }

    [Theory]
    [InlineData("ToText(-Length({Items.Label}) ^ 2,0)", "-9")]
    [InlineData("ToText(20 \\ Length({Items.Label}) * 2 Mod 2,0)", "1")]
    [InlineData("CStr(Length({Items.Label}) = 3 Xor False)", "True")]
    [InlineData("CStr({Items.Label} Like 'ab*d')", "False")]
    [InlineData("CStr({Items.Label} Like 'A?C')", "True")]
    [InlineData("CStr('bc' In {Items.Label})", "True")]
    [InlineData("ToText(Month(#3/4/2024#) + Length({Items.Label}),0)", "6")]
    public void OperatorsPreservePrecedenceAndUseAnExplicitLiteralCulture(string source, string expected) {
        var formula = ReadLabelFunction(source);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Label", typeof(string));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.GetCultureInfo("en-GB"), 10000);
        Assert.Equal(expected, formula.Evaluate(scope.WithRecord(rows.Rows.Add("abc")), default));
        Assert.Null(formula.Evaluate(scope.WithRecord(rows.Rows.Add(DBNull.Value)), default));
    }

    [Fact]
    public void NumericTextChecksTheSameLocalizedConversionAndPropagatesNull() {
        var formula = ReadLabelFunction("If NumericText({Items.Label}) Then CStr(CDbl(CCur({Items.Label})), 4) Else 'invalid'");
        using var rows = new DataTable();
        rows.Columns.Add("Items.Label", typeof(string));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.GetCultureInfo("de-DE"), 10000);
        Assert.Equal("1.234,5678", formula.Evaluate(scope.WithRecord(rows.Rows.Add("1.234,5678")), default));
        Assert.Equal("invalid", formula.Evaluate(scope.WithRecord(rows.Rows.Add("12x")), default));
        Assert.Null(formula.Evaluate(scope.WithRecord(rows.Rows.Add(DBNull.Value)), default));
    }

    [Theory]
    [InlineData(11)]
    [InlineData(12)]
    public void ScalarFunctionsUseTheBoundFieldAcrossNativeVersions(int version) {
        byte[] Data(string formula) => [.. Record(0x0064, Word(version), new byte[3]),
            .. DeclarativeDefinition(extraFormulas: Calculated("Legacy", formula, CrystalSavedFieldType.String, false,
                true, [Reference("Items.Label", 0, 1)]))];
        var limits = new LegacyImportLimits();
        CrystalCompiledDefinition Load(string formula) {
            var data = Data(formula);
            return CrystalReportProgram.Read(data, CrystalDatabaseField.ReadPushedFields(data, limits, default), 16, limits, default);
        }
        var expression = Load("'' & UpperCase({Items.Label})").ComputedFields[7].Expression;
        Assert.NotNull(expression);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Label", typeof(string));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 500);
        Assert.Equal("VALUE", expression.Evaluate(scope.WithRecord(rows.Rows.Add("value")), default));
        Assert.Throws<ReportException>(() => Load("'' & UpperCase({Items.Other})"));
    }

    [Fact]
    public void LocalPositionsEvaluateInAssignmentOrderEvenWhenDisplayedInReverse() {
        var formula = ReadLabelFunction("Local NumberVar a; Local NumberVar b; a := InStr({Items.Label}, 'x'); "
            + "b := InStr(Space(65534) & 'x', 'x'); ToText(b, 0) & '/' & ToText(a, 0)");
        using var rows = new DataTable();
        rows.Columns.Add("Items.Label", typeof(string));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 500000);
        Assert.Null(formula.Evaluate(scope.WithRecord(rows.Rows.Add(DBNull.Value)), default));
        Assert.Equal("CRYSTAL_FORMULA_RANGE", Assert.Throws<ReportException>(() =>
            formula.Evaluate(scope.WithRecord(rows.Rows.Add("x")), default)).Code);
    }

    [Theory]
    [InlineData("Left({Items.Label}, 1)")]
    [InlineData("Right({Items.Label}, 1)")]
    [InlineData("Mid({Items.Label}, 2, 1)")]
    public void TextFunctionsCannotSplitSurrogatePairs(string source) {
        using var rows = new DataTable();
        rows.Columns.Add("Items.Label", typeof(string));
        const string face = "\U0001F600";
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 5000)
            .WithRecord(rows.Rows.Add(face));
        Assert.Equal(face, ReadLabelFunction("Mid({Items.Label}, 1, 2)").Evaluate(scope, default));
        var failure = Assert.Throws<ReportException>(() => ReadLabelFunction(source).Evaluate(scope, default));
        Assert.Equal("CRYSTAL_FORMULA_RANGE", failure.Code);
    }

    [Theory]
    [InlineData(65535, 100000, "CRYSTAL_FORMULA_RANGE")]
    [InlineData(500, 300, "REPORT_WORK_LIMIT")]
    public void WeekdayLabelsRespectStringAndWorkLimits(int length, int budget, string code) {
        var culture = new CultureInfo("en-US", false);
        var names = culture.DateTimeFormat.DayNames;
        names[0] = new string('x', length);
        culture.DateTimeFormat.DayNames = names;
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), culture, budget);
        var formula = ReadLabelFunction("WeekdayName(DayOfWeek(Date(2026, 1, 4)))");
        Assert.Equal(code, FailureCode(Xunit.Record.Exception(() => formula.Evaluate(scope, default))));
    }

    private static string? FailureCode(Exception? failure) =>
        failure is OfficeLimitExceededException limit ? limit.Code : Assert.IsType<ReportException>(failure).Code;

    private static ReportExpression ReadLabelFunction(string source) {
        var program = ReadTotalSlots(Calculated("Formatted label", source, CrystalSavedFieldType.String,
            false, true, [Reference("Items.Label", 0, 1)], longText: true));
        return program.ComputedFields[7].Expression!;
    }
}
