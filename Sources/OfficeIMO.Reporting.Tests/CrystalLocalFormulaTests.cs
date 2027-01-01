using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed class CrystalLocalFormulaTests {
    internal static CrystalDeclarativeFormula Compile(string name, string source, string field) =>
        CrystalDeclarativeFormula.Compile(name, source, CrystalSavedFieldType.Number, (symbol, kind) =>
            symbol == field && kind == CrystalDeclarativeFormula.ReferenceKind.Field
                ? new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.String, true,
                    (scope, _) => scope.CurrentRecordField(field), Definition: new ReportExpressionDefinition.FormulaField(field),
                    IsDatabaseField: true)
                : throw new InvalidOperationException());


    [Fact]
    public void LocalAddressFieldsAndRandomSequencesUseOnlyDataFromTheRun() {
        static CrystalDeclarativeFormula Parse(string source, CrystalSavedFieldType type) =>
            CrystalDeclarativeFormula.Compile("Expression", source, type, (_, _) => throw new InvalidOperationException());
        static ReportScope Scope(DateTime? instant = null) =>
            ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000, printDate: instant);
        var instant = new DateTime(2026, 5, 1, 12, 0, 0, DateTimeKind.Utc);
        var path = Parse("ExchGetPath('/o=Org/cn=One')", CrystalSavedFieldType.String);
        Assert.Null(path.Evaluate(Scope(), default));
        Assert.Equal("cn=Top/cn=Team", Parse("ExchGetPath('/o=Org/cn=Top/cn=Team/cn=Box')",
            CrystalSavedFieldType.String).Evaluate(Scope(), default));
        Assert.Equal("box/team", Parse("ExchGetId('p=Org; o=Site; dda:ms=box/team')",
            CrystalSavedFieldType.String).Evaluate(Scope(), default));
        var random = Parse("Rnd()", CrystalSavedFieldType.Number);
        var repeat = Parse("Rnd(0)", CrystalSavedFieldType.Number);
        var run = Scope(instant);
        var first = random.Evaluate(run, default);
        Assert.Equal(first, repeat.Evaluate(run, default));
        Assert.Equal(first, random.Evaluate(Scope(instant), default));
        Assert.Equal("REPORT_PRINT_DATE_MISSING", Assert.Throws<ReportException>(() => random.Evaluate(Scope(), default)).Code);
    }

    [Fact]
    public void ALoopCannotModifyTheLocalsThatDefineItsBounds() {
        const string formula = """
            Local NumberVar index;
            Local NumberVar upper := Length({Items.Label});
            For index := 1 To upper Do (upper := upper + 1;);
            index
            """;

        var failure = Assert.Throws<ReportException>(() => Compile("Mutable bound", formula, "Items.Label"));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
        Assert.Contains("bound variable cannot be reassigned", failure.Message);
    }

    [Fact]
    public void LocalLoopEvaluatesEachRowIndependentlyAndSharesTheReportWorkLimit() {
        const string field = "Items.Label";
        const string formula = """
            Local NumberVar position;
            Local NumberVar matches;
            // Count the matching characters from the end of the label.
            For position := Length({Items.Label}) To 1 Step -1 Do (
                If ({Items.Label}[position] = "a") Then (matches := matches + 1;)
            );
            matches
            """;
        var expression = Compile("Matched characters", formula, field);
        using var rows = new DataTable();
        rows.Columns.Add(field, typeof(string));
        rows.Rows.Add("anagram");
        rows.Rows.Add(string.Empty);
        rows.Rows.Add(DBNull.Value);
        var datasets = new Dictionary<string, DataTable>();
        var scope = ReportScope.Root(datasets, CultureInfo.InvariantCulture, 1000);

        Assert.Equal(3d, expression.Evaluate(scope.Child(null, new[] { rows.Rows[0] }), default));
        Assert.Equal(0d, expression.Evaluate(scope.Child(null, new[] { rows.Rows[1] }), default));
        Assert.Null(expression.Evaluate(scope.Child(null, new[] { rows.Rows[2] }), default));

        var limited = ReportScope.Root(datasets, CultureInfo.InvariantCulture, 5).Child(null, new[] { rows.Rows[0] });
        var failure = Assert.Throws<OfficeLimitExceededException>(() => expression.Evaluate(limited, default));
        Assert.Equal("REPORT_WORK_LIMIT", failure.Code);
    }
}
