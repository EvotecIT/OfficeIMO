using System.Data;
using System.Globalization;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void DeclarativeFormulasPreserveForwardBindingsFirstMatchAndTypedValues(bool includeDependencies) {
        var compiled = Compile(DeclarativeDefinition(includeDependencies: includeDependencies), promptLength: 16);
        var parameter = Assert.Single(compiled.Parameters);
        Assert.Equal("LanguageCode", parameter.Name);
        Assert.Equal(new[] { 11d, 9d, 3d }, parameter.Choices.Select(choice => Assert.IsType<double>(choice.Value)));
        Assert.False(parameter.AcceptsValue(5d));
        Assert.True(parameter.AcceptsValue(11d));

        var danish = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000,
            parameters: new Dictionary<string, object> { [parameter.Name] = 11d });
        var german = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000,
            parameters: new Dictionary<string, object> { [parameter.Name] = 9d });
        var defaultLanguage = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000,
            parameters: new Dictionary<string, object> { [parameter.Name] = 3d });
        var caption = Assert.IsType<CrystalDeclarativeFormula>(compiled.ComputedFields[0].Expression);
        Assert.False(caption.RequiresDetailRows);
        Assert.Equal("Mængde", caption.Evaluate(danish, default));
        Assert.Equal("Fallback", caption.Evaluate(german, default));
        Assert.Equal("Fallback", caption.Evaluate(defaultLanguage, default));
        Assert.Equal("EN", compiled.ComputedFields[1].Expression!.Evaluate(defaultLanguage, default));

        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        var special = rows.Rows.Add((short)-1, "Ignored");
        var ordinary = rows.Rows.Add((short)4, "Stock description");
        var unknown = rows.Rows.Add(DBNull.Value, "Missing key");
        var result = Assert.IsType<CrystalDeclarativeFormula>(compiled.ComputedFields[4].Expression);
        Assert.True(result.RequiresDetailRows);
        Assert.Equal("Special", result.Evaluate(danish.Child(null, new[] { special }), default));
        Assert.Equal("Default", result.Evaluate(german.Child(null, new[] { special }), default));
        Assert.Equal("Stock description", result.Evaluate(danish.Child(null, new[] { ordinary }), default));
        Assert.Null(result.Evaluate(danish.Child(null, new[] { unknown }), default));
        Assert.Null(compiled.ComputedFields[5].Expression);
        Assert.Contains("counter", compiled.ComputedFields[5].UnavailableReason);
        Assert.Null(compiled.ComputedFields[6].Expression);
        Assert.Contains("absent", compiled.ComputedFields[6].UnavailableReason);
    }

    [Theory]
    [InlineData(true, "Cyclic")]
    [InlineData(false, "Unresolved declarative calculated field")]
    public void DeclarativeFormulasRejectCyclesAndStaleSerializedOrdinals(bool cycle, string message) {
        var error = Assert.Throws<ReportException>(() => Compile(
            DeclarativeDefinition(languageOrdinal: cycle ? 0 : 3, cycle: cycle), promptLength: 16));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains(message, error.Message);
        Assert.Equal("Caption", error.Location);
    }

    [Fact]
    public void DeferredPrintCounterStillRequiresItsOwnNativeVariableDeclaration() {
        var error = Assert.Throws<ReportException>(() =>
            Compile(DeclarativeDefinition(counterName: "DifferentSequence"), promptLength: 16));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("Print-time counter binding", error.Message);
    }

    [Fact]
    public void BackwardAliasChainsCannotBypassTheEvaluationDepthLimit() {
        var error = Assert.Throws<ReportException>(() => Compile(
            DeclarativeDefinition(aliasDepth: 65), promptLength: 16));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("evaluation depth limit", error.Message);
    }

    [Fact]
    public void RootParameterChoicesShareOneReportItemBudget() {
        var limits = new LegacyImportLimits { MaxItems = 5 };
        var error = Assert.Throws<OfficeLimitExceededException>(() => Compile(
            DeclarativeDefinition(additionalParameter: LanguageParameter("SecondLanguage", 1)), limits, promptLength: 16));
        Assert.Equal(nameof(LegacyImportLimits.MaxItems), error.LimitName);
    }

    [Fact]
    public void QualifiedChoiceUsesItsCanonicalNameAndPermitsOnlyTheMatchingColumnToken() {
        const string canonical = "$[Items_Language]";
        byte[] Program(string stored) => DeclarativeDefinition(
            additionalParameter: LanguageParameter(canonical, 1, storedName: stored),
            extraFormulas: Calculated("Description text", "ToText({?$[Items_Language]}, '#');",
                CrystalSavedFieldType.String, false, false, [Reference("?" + canonical, 5, 1)]));
        var program = Compile(Program("LANGUAGE"), promptLength: 16);
        Assert.Equal(canonical, program.Parameters[1].Name);
        Assert.Equal(3, program.Parameters[1].Choices.Count);
        Assert.Contains("Parameter identity", Assert.Throws<ReportException>(() =>
            Compile(Program("Items"), promptLength: 16)).Message);
    }

    [Fact]
    public void RootCommandParameterRequiresFreshRowsIndependentlyOfRecordSelection() {
        var compiled = Compile(DeclarativeDefinition(additionalParameter: LanguageParameter("Document@", 1, command: true)),
            promptLength: 16);
        Assert.False(compiled.RecordSelectionUsesParameters);
        Assert.True(compiled.CommandUsesParameters);
        var document = Assert.Single(compiled.Parameters, parameter => parameter.Name == "Document@");
        Assert.Equal(typeof(double), document.ValueType);
        Assert.Empty(document.Choices);
    }

    [Fact]
    public void FieldDrivenTextFormulasPreserveLongTextAndCrystalBranchEvaluation() {
        string value = new string('Æ', 300) + " ";
        byte[] formulas = [
            .. Calculated("Long description", "{Items.Label}", CrystalSavedFieldType.String, false, true,
                [Reference("Items.Label", 0, 1)], longText: true),
            .. Calculated("Choice", "Switch({Items.Code} = 4, 'OK' + Chr(13), True, Switch({Items.Code} = 3, '03', True, {@Long description}))",
                CrystalSavedFieldType.String, false, true, [Reference("Items.Code", 0, 0), Reference("@Long description", 1, 7)],
                longText: true, fieldEvaluation: true),
            .. Calculated("Caption with label", "If ({Items.Code} = 4) Then 'ID ' + {@Choice} Else ' ' + {@Long description}",
                CrystalSavedFieldType.String, false, true, [Reference("Items.Code", 0, 0), Reference("@Choice", 1, 8), Reference("@Long description", 1, 7)],
                longText: true, fieldEvaluation: true, textBytes: 712),
            .. Calculated("Optional label", "If ({Items.Code} = 4) Then 'Independent' Else ' ' + {@Long description}",
                CrystalSavedFieldType.String, false, true, [Reference("Items.Code", 0, 0), Reference("@Long description", 1, 7)],
                longText: true, fieldEvaluation: true),
            .. Calculated("Grouped label", "( ' ' + {@Long description} )", CrystalSavedFieldType.String, false, true,
                [Reference("@Long description", 1, 7)], longText: true),
            .. Calculated("Label with comment", "// opening }\r\n{@Long description} // retained }\r\n + 'end'",
                CrystalSavedFieldType.String, false, true, [Reference("@Long description", 1, 7)], longText: true),
            .. Calculated("Compare values", "If {Items.Code} = {@Price} Then 'Same' Else 'Different'", CrystalSavedFieldType.String,
                true, true, [Reference("Items.Code", 0, 0), Reference("@Price", 1, 2)])
        ];
        var compiled = Compile(DeclarativeDefinition(extraFormulas: formulas, memoLabel: true, codeType: CrystalSavedFieldType.Number), promptLength: 16);
        Assert.Equal(typeof(string), compiled.Dataset.FieldTypes!["Items.Label"]);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        var root = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 5000);
        var first = root.Child(null, new[] { rows.Rows.Add((short)4, value) });
        var second = root.Child(null, new[] { rows.Rows.Add((short)3, value) });
        var missing = root.Child(null, new[] { rows.Rows.Add((short)4, DBNull.Value) });
        var excessive = root.Child(null, new[] { rows.Rows.Add((short)3, new string('x', 65_534)) });
        var invalidField = root.Child(null, new[] { rows.Rows.Add((short)4, new string('x', 65_535)) });
        var invalidNumber = root.Child(null, new[] { rows.Rows.Add(double.NaN, value) });

        Assert.Equal(value, compiled.ComputedFields[7].Expression!.Evaluate(first, default));
        Assert.Equal("OK\r", compiled.ComputedFields[8].Expression!.Evaluate(first, default));
        Assert.Equal("03", compiled.ComputedFields[8].Expression!.Evaluate(second, default));
        Assert.Equal(" " + value, compiled.ComputedFields[9].Expression!.Evaluate(second, default));
        Assert.Null(compiled.ComputedFields[8].Expression!.Evaluate(missing, default));
        Assert.Equal("Independent", compiled.ComputedFields[10].Expression!.Evaluate(missing, default));
        Assert.Equal(" " + value, compiled.ComputedFields[11].Expression!.Evaluate(first, default));
        Assert.Equal(value + "end", compiled.ComputedFields[12].Expression!.Evaluate(first, default));
        Assert.Equal("Same", compiled.ComputedFields[13].Expression!.Evaluate(first, default));
        var numberError = Assert.Throws<ReportException>(() => compiled.ComputedFields[13].Expression!.Evaluate(invalidNumber, default));
        Assert.Equal("CRYSTAL_FORMULA_RANGE", numberError.Code);
        var error = Assert.Throws<ReportException>(() => compiled.ComputedFields[10].Expression!.Evaluate(excessive, default));
        Assert.Equal("CRYSTAL_FORMULA_RANGE", error.Code);
        foreach (int ordinal in new[] { 7, 8 }) {
            var fieldError = Assert.Throws<ReportException>(() => compiled.ComputedFields[ordinal].Expression!.Evaluate(invalidField, default));
            Assert.Equal("CRYSTAL_FORMULA_RANGE", fieldError.Code);
        }
    }

    [Fact]
    public void TextFormulaStillRejectsPrintEvaluationFlags() {
        var formula = Calculated("Print scope", "{Items.Label} + ' suffix'", CrystalSavedFieldType.String,
            false, true, [Reference("Items.Label", 0, 1)], printCounter: true, longText: true, fieldEvaluation: true);
        var error = Assert.Throws<ReportException>(() => Compile(DeclarativeDefinition(extraFormulas: formula), promptLength: 16));

        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("Declarative formula attributes", error.Message);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(508)]
    [InlineData(711)]
    [InlineData(131072)]
    public void CappedTextWidthsRequireConsistentUtf16Capacity(int bytes) {
        var formula = Calculated("Invalid address", "{Items.Label} + Chr(13)", CrystalSavedFieldType.String, false, true,
            [Reference("Items.Label", 0, 1)], longText: true, textBytes: bytes);
        var error = Assert.Throws<ReportException>(() => Compile(DeclarativeDefinition(extraFormulas: formula), promptLength: 16));

        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Equal("Invalid address", error.Location);
        Assert.Contains("value width", error.Message);
    }

    [Fact]
    public void ALongLiteralMatchesItsStoredCapacityEvenWhenTheShortWidthIsCapped() {
        string value = new string('Æ', 300);
        string source = "'" + value + "'";
        var literal = Calculated("Literal", source, CrystalSavedFieldType.String, false, false, [], longText: true, textBytes: 602);
        var compiled = Compile(DeclarativeDefinition(extraFormulas: literal), promptLength: 16);
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000);

        Assert.Equal(value, compiled.ComputedFields[7].Expression!.Evaluate(scope, default));
        var invalid = Calculated("Literal", source, CrystalSavedFieldType.String, false, false, [], longText: true, textBytes: 600);
        var error = Assert.Throws<ReportException>(() => Compile(DeclarativeDefinition(extraFormulas: invalid), promptLength: 16));
        Assert.Equal("Literal", error.Location);
        Assert.Contains("value width", error.Message);
    }

    [Fact]
    public void IntegerToTextKeepsSignedDigitsZeroAndMissingValues() {
        string nested = new string('(', 15) + "ToText(-1234,'#')" + new string(')', 15);
        byte[] formulas = [
            .. Calculated("Document number", "ToText({Items.Code},'#')", CrystalSavedFieldType.String, false, true,
                [Reference("Items.Code", 0, 0)]),
            .. Calculated("From alias", "ToText({@Price},'#')", CrystalSavedFieldType.String, true, true, [Reference("@Price", 1, 2)]),
            .. Calculated("From literal", nested + " + '/' + ToText(0,'#')", CrystalSavedFieldType.String, false, false, [])
        ];
        var compiled = Compile(DeclarativeDefinition(extraFormulas: formulas, codeType: CrystalSavedFieldType.Int32), promptLength: 16);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(int));
        rows.Columns.Add("Items.Label", typeof(string));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.GetCultureInfo("de-DE"), 1000);
        foreach (var (value, expected) in new (object Value, string? Text)[] { (1234, "1234"), (0, "0"), (-1234, "-1234"), (DBNull.Value, null) }) {
            var detail = scope.Child(null, [rows.Rows.Add(value, "Other field")]);
            Assert.Equal(expected, compiled.ComputedFields[7].Expression!.Evaluate(detail, default));
            Assert.Equal(expected, compiled.ComputedFields[8].Expression!.Evaluate(detail, default));
        }
        Assert.Equal("-1234/0", compiled.ComputedFields[9].Expression!.Evaluate(scope, default));
    }

    [Fact]
    public void IntegerToTextRoundsFractionalNumbersWithoutLosingTheirSign() {
        var formula = Calculated("Document number", "ToText({Items.Code},'#')", CrystalSavedFieldType.String, false, true,
            [Reference("Items.Code", 0, 0)]);
        var program = Compile(DeclarativeDefinition(extraFormulas: formula, codeType: CrystalSavedFieldType.Number), promptLength: 16);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000);
        object? Evaluate(object value) => program.ComputedFields[7].Expression!.Evaluate(scope.WithRecord(rows.Rows.Add(value)), default);
        Assert.Equal("-1024", Evaluate(-1024d));
        Assert.Null(Evaluate(DBNull.Value));
        Assert.Equal("13", Evaluate(12.75d));
        Assert.Equal("-13", Evaluate(-12.5d));
    }

    [Fact]
    public void IntegerToTextRejectsUnknownMasks() {
        var formula = Calculated("Document number", "ToText({Items.Code},'0.00')", CrystalSavedFieldType.String, false, true,
            [Reference("Items.Code", 0, 0)]);
        var compiled = Compile(DeclarativeDefinition(extraFormulas: formula, codeType: CrystalSavedFieldType.Int32), promptLength: 16);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(int));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000);
        Assert.Equal("15.00", compiled.ComputedFields[7].Expression!.Evaluate(scope.WithRecord(rows.Rows.Add(15)), default));

        var invalid = Calculated("Document number", "ToText({Items.Code},'0.0.0')", CrystalSavedFieldType.String, false, true,
            [Reference("Items.Code", 0, 0)]);
        var error = Assert.Throws<ReportException>(() => Compile(
            DeclarativeDefinition(extraFormulas: invalid, codeType: CrystalSavedFieldType.Int32), promptLength: 16));

        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("'#'", error.Message);
    }

    [Theory]
    [InlineData("en-US", "1,234.13 USD", "-1,234.63 USD", "-0.00 USD", "0.00 USD")]
    [InlineData("de-DE", "1.234,13 USD", "-1.234,63 USD", "-0,00 USD", "0,00 USD")]
    public void DefaultNumberToTextKeepsLocaleRoundingAndMissingValues(string culture, string positive, string negative,
        string smallNegative, string zero) {
        var formula = Calculated("Amount text", "ToText({Items.Code}) + ' ' + {Items.Label}", CrystalSavedFieldType.String,
            false, true, [Reference("Items.Code", 0, 0), Reference("Items.Label", 0, 1)]);
        var compiled = Compile(DeclarativeDefinition(extraFormulas: formula, codeType: CrystalSavedFieldType.Number), promptLength: 16);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.GetCultureInfo(culture), 1000);

        foreach (var (value, expected) in new (object Value, string? Text)[] {
            (1234.125d, positive), (-1234.625d, negative), (-0.001d, smallNegative), (0d, zero), (DBNull.Value, null)
        }) {
            var detail = scope.WithRecord(rows.Rows.Add(value, "USD"));
            Assert.Equal(expected, compiled.ComputedFields[7].Expression!.Evaluate(detail, default));
        }
    }

    [Fact]
    public void DefaultNumberToTextFormatsTheArithmeticResult() {
        var formula = Calculated("Payment total", "ToText({Items.Code} + 600.25 + 0.125 - 0.25) + ' ' + {Items.Label}",
            CrystalSavedFieldType.String, false, true, [Reference("Items.Code", 0, 0), Reference("Items.Label", 0, 1)]);
        var compiled = Compile(DeclarativeDefinition(extraFormulas: formula, codeType: CrystalSavedFieldType.Number), promptLength: 16);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.GetCultureInfo("en-US"), 1000);
        var expression = compiled.ComputedFields[7].Expression!;

        Assert.Equal("1,200.13 USD", expression.Evaluate(scope.WithRecord(rows.Rows.Add(600d, "USD")), default));
        Assert.Null(expression.Evaluate(scope.WithRecord(rows.Rows.Add(DBNull.Value, "USD")), default));
    }

    [Theory]
    [InlineData("(", "ToText(1 + 2)", 15)]
    [InlineData("ToText(", "1", 17)]
    public void DefaultNumberToTextChecksTheNestingOfArguments(string open, string inner, int count) {
        string source = string.Concat(Enumerable.Repeat(open, count)) + inner + new string(')', count);
        var formula = Calculated("Too deep", source, CrystalSavedFieldType.String, false, false, []);
        var error = Assert.Throws<ReportException>(() => Compile(DeclarativeDefinition(extraFormulas: formula), promptLength: 16));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains("nesting limit", error.Message);
    }

    [Fact]
    public void NumericConditionalsKeepFractionalValuesAndCrystalNullSemantics() {
        byte[] formulas = [
            .. Calculated("Line amount", "If ({Items.Label} = 'A') Then 0.0 Else (If {Items.Code} <> 0 Then ({Items.Code}) Else (-1.25))",
                CrystalSavedFieldType.Number, false, true, [Reference("Items.Label", 0, 1), Reference("Items.Code", 0, 0)]),
            .. Calculated("Eligible amount", "If {Items.Code} >= .25 Then {Items.Code}", CrystalSavedFieldType.Number, false, true,
                [Reference("Items.Code", 0, 0)]),
            .. Calculated("First numeric choice", "Switch({Items.Label} = 'A', 1.5, True, {@Price})", CrystalSavedFieldType.Number,
                true, true, [Reference("Items.Label", 0, 1), Reference("@Price", 1, 2)]),
            .. Calculated("Optional text", "If {Items.Label} = 'A' Then 'Optional'", CrystalSavedFieldType.String,
                false, true, [Reference("Items.Label", 0, 1)]),
            .. Calculated("Optional switch text", "Switch({Items.Label} = 'A', 'Selected', {Items.Label} = 'B', 'Second')",
                CrystalSavedFieldType.String, false, true, [Reference("Items.Label", 0, 1)]),
            .. Calculated("Optional switch number", "Switch({Items.Code} >= .25, {Items.Code})", CrystalSavedFieldType.Number,
                false, true, [Reference("Items.Code", 0, 0)])
        ];
        var compiled = Compile(DeclarativeDefinition(extraFormulas: formulas, codeType: CrystalSavedFieldType.Number), promptLength: 16);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.GetCultureInfo("de-DE"), 1000);

        Assert.Equal(0d, Evaluate(7, double.NaN, "A"));
        Assert.Equal(-1.25d, Evaluate(7, 0d, "Other"));
        Assert.Equal(-12.125d, Evaluate(7, -12.125d, "Other"));
        Assert.Null(Evaluate(7, DBNull.Value, "Other"));
        Assert.Equal(0.25d, Evaluate(8, 0.25d, "Other"));
        Assert.Equal(0d, Evaluate(8, 0.249d, "Other"));
        Assert.Null(Evaluate(8, DBNull.Value, "Other"));
        Assert.Equal(1.5d, Evaluate(9, -9d, "A"));
        Assert.Equal(-9d, Evaluate(9, -9d, "Other"));
        Assert.Null(Evaluate(9, DBNull.Value, "A"));
        Assert.Equal(string.Empty, Evaluate(10, 0d, "Other"));
        Assert.Null(Evaluate(10, 0d, DBNull.Value));
        Assert.Equal("Selected", Evaluate(11, 0d, "A"));
        Assert.Equal("Second", Evaluate(11, 0d, "B"));
        Assert.Equal(string.Empty, Evaluate(11, 0d, "Other"));
        Assert.Null(Evaluate(11, 0d, DBNull.Value));
        Assert.Equal(.25d, Evaluate(12, .25d, "Other"));
        Assert.Equal(0d, Evaluate(12, .249d, "Other"));
        Assert.Null(Evaluate(12, DBNull.Value, "Other"));

        object? Evaluate(int slot, object code, object label) => compiled.ComputedFields[slot].Expression!
            .Evaluate(scope.Child(null, [rows.Rows.Add(code, label)]), default);
    }

    [Theory]
    [InlineData("<", 0.125, 0.25, 1)]
    [InlineData("<", 0.25, 0.25, 0)]
    [InlineData("<=", 0.25, 0.25, 1)]
    [InlineData(">", -0.5, -0.75, 1)]
    [InlineData(">", -0.5, -0.5, 0)]
    [InlineData(">=", -0.5, -0.5, 1)]
    public void NumericComparisonsUseTheDeclaredOperator(string comparison, double value, double boundary, int expected) {
        string literal = boundary.ToString(CultureInfo.InvariantCulture);
        var formula = Calculated("Numeric boundary", $"If {{Items.Code}} {comparison} {literal} Then 1", CrystalSavedFieldType.Number,
            false, true, [Reference("Items.Code", 0, 0)]);
        var compiled = Compile(DeclarativeDefinition(extraFormulas: formula, codeType: CrystalSavedFieldType.Number), promptLength: 16);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000);

        Assert.Equal((double)expected, compiled.ComputedFields[7].Expression!.Evaluate(scope.Child(null, [rows.Rows.Add(value)]), default));
    }

    [Fact]
    public void NumericConditionalsRequireCompatibleBranchesAndRepresentableLiterals() {
        byte[][] references = [Reference("Items.Label", 0, 1)];
        var mixed = Calculated("Mixed result", "If {Items.Label} = 'A' Then 0.0 Else 'Other'", CrystalSavedFieldType.Number,
            false, true, references);
        var overflow = Calculated("Overflow", new string('9', 400), CrystalSavedFieldType.Number, false, false, []);
        var badBranches = Assert.Throws<ReportException>(() => Compile(DeclarativeDefinition(extraFormulas: mixed), promptLength: 16));
        var badLiteral = Assert.Throws<ReportException>(() => Compile(DeclarativeDefinition(extraFormulas: overflow), promptLength: 16));

        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", badBranches.Code);
        Assert.Contains("different types", badBranches.Message);
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", badLiteral.Code);
        Assert.Contains("finite Number range", badLiteral.Message);
    }

    [Fact]
    public void NativeDateTimeAliasAndConditionalPreserveTheSelectedTime() {
        byte[] dates = [.. Field("Start", CrystalSavedFieldType.DateTime), .. Field("End", CrystalSavedFieldType.DateTime)];
        byte[] formulas = [
            .. Calculated("As of", "{Items.Start}", CrystalSavedFieldType.DateTime, false, true,
                [Reference("Items.Start", 0, 2)]),
            .. Calculated("Pick date", "If {Items.Label} = 'A' Then {@As of} Else {Items.End}", CrystalSavedFieldType.DateTime, true, true,
                [Reference("Items.Label", 0, 1), Reference("@As of", 1, 7), Reference("Items.End", 0, 3)])
        ];
        var supported = Compile(DeclarativeDefinition(extraFormulas: formulas, extraFields: dates), promptLength: 16);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Start", typeof(DateTime));
        rows.Columns.Add("Items.End", typeof(DateTime));
        var start = new DateTime(2026, 12, 4, 9, 15, 0);
        var end = new DateTime(2026, 12, 8, 17, 30, 0);
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000);

        var first = scope.Child(null, [rows.Rows.Add("A", start, DBNull.Value)]);
        var second = scope.Child(null, [rows.Rows.Add("B", DBNull.Value, end)]);
        Assert.Equal(start, supported.ComputedFields[7].Expression!.Evaluate(first, default));
        Assert.Equal(start, supported.ComputedFields[8].Expression!.Evaluate(first, default));
        Assert.Equal(end, supported.ComputedFields[8].Expression!.Evaluate(second, default));
    }

    [Fact]
    public void CrystalPageTextResolvesNativePageCountersAndKeepsTheLocalizedLabel() {
        var compiled = Compile(DeclarativeDefinition(extraFormulas: PageText()), promptLength: 16);
        var formula = Assert.IsType<CrystalDeclarativeFormula>(compiled.ComputedFields[7].Expression);
        var alias = Assert.IsType<CrystalDeclarativeFormula>(compiled.ComputedFields[8].Expression);
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000,
            parameters: new Dictionary<string, object> { ["LanguageCode"] = 11d });

        Assert.True(alias.DependsOnPage);
        Assert.True(alias.RequiresPageCount);
        Assert.Equal("2 DK 9", formula.Evaluate(scope.ForPage(2, 9), default));
        Assert.Equal("3 DK 12", alias.Evaluate(scope.ForPage(3, 12), default));
        var missingTotal = Assert.Throws<ReportException>(() => formula.Evaluate(scope.ForPage(2), default));
        Assert.Equal("REPORT_PAGE_TOTAL_MISSING", missingTotal.Code);
    }

    [Theory]
    [InlineData(true, 16, "reference pool")]
    [InlineData(false, 15, "print scope")]
    public void CrystalPageTextRequiresTheDeclaredSlotsAndPrintPhase(bool usesPrintPhase, int totalSlot, string diagnostic) {
        var error = Assert.Throws<ReportException>(() => Compile(
            DeclarativeDefinition(extraFormulas: PageText(usesPrintPhase, totalSlot)), promptLength: 16));

        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Equal("Page label", error.Location);
        Assert.Contains(diagnostic, error.Message);
    }

    [Fact]
    public void CrystalSpecialPageCountersCannotBindAsOrdinaryBracedFields() {
        var formula = Calculated("Ambiguous count", "{Total Page Count}", CrystalSavedFieldType.Number, false, true,
            [Reference("Total Page Count", 3, 15)], printPhase: true);
        var error = Assert.Throws<ReportException>(() => Compile(DeclarativeDefinition(extraFormulas: formula), promptLength: 16));

        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Equal("Ambiguous count", error.Location);
        Assert.Contains("page counter reference syntax", error.Message);
    }

    private static byte[] PageText(bool usesPrintPhase = true, int totalSlot = 15) => [
        .. Calculated("Page label", "ToText(PageNumber,'#') + ' ' + {@Language} + ' ' + ToText(TotalPageCount,'#')",
            CrystalSavedFieldType.String, false, true,
            [Reference("Page Number", 3, 17), Reference("@Language", 1, 1), Reference("Total Page Count", 3, totalSlot)],
            printPhase: usesPrintPhase),
        .. Calculated("Page label alias", "{@Page label}", CrystalSavedFieldType.String, false, true,
            [Reference("@Page label", 1, 7)], printPhase: true)
    ];

    [Fact]
    public void ConditionalPaddedTimesCanReuseAnInitializedStringWithoutLeakingThePreviousValue() {
        const string expression = "If ({Items.Label} = 'Y') Then (StringVar digits := ToText({Items.Code}, '#'); " +
            "While (Length(digits) < 4) Do digits := '0' + digits; digits[1]+digits[2]+':'+digits[3]+digits[4];) Else '--:--'";
        static byte[] Clock(string name) => Calculated(name, expression, CrystalSavedFieldType.String, true, true,
            [Reference("Items.Label", 0, 1), Reference("Items.Code", 0, 0)], textBytes: 20, recurringGlobal: true);
        var program = Compile(DeclarativeDefinition(extraFormulas: [.. Clock("Start"), .. Clock("End")],
            textVariable: "Digits"), promptLength: 16);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Code", typeof(short));
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000);
        object? Evaluate(int slot, object label, object code) =>
            program.ComputedFields[slot].Expression!.Evaluate(scope.WithRecord(rows.Rows.Add(label, code)), default);

        Assert.Equal("00:05", Evaluate(7, "Y", 5));
        Assert.Equal("--:--", Evaluate(8, "N", DBNull.Value));
        Assert.Null(Evaluate(7, DBNull.Value, 10));
        Assert.Null(Evaluate(8, "Y", DBNull.Value));
        Assert.Equal("12:09", Evaluate(8, "Y", 1209));
    }

    [Fact]
    public void IndexedPaddedTextReadsEachRowAndRejectsUnboundOrNonTerminatingAssignments() {
        const string expression = "StringVar digits := ToText({Items.Code}, '#'); " +
            "While (Length(digits) < 4) Do digits := '0' + digits; " +
            "digits[1]+digits[2]+':'+digits[3]+digits[4];";
        static byte[] Input(string formula, string variable) =>
            DeclarativeDefinition(textVariable: variable, extraFormulas: Record(0x0077, Record(0x0076,
                Record(0x0071, Name("Clock"), [11], Word(10), Dword(1), [0], Dword(20)),
                Word(1), Reference("Items.Code", 0, 0), FormulaSource(formula), [0],
                [0, 0, 1, .. new byte[9], 1, .. new byte[6]]), new byte[4]));

        var program = Compile(Input(expression, "Digits"), promptLength: 16);
        var clock = program.ComputedFields[7].Expression!;
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        var parent = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000);
        object? Evaluate(object code) => clock.Evaluate(parent.Child(null, [rows.Rows.Add(code)]), default);
        Assert.Equal("09:05", Evaluate((short)905));
        Assert.Equal("00:00", Evaluate((short)0));
        Assert.Equal("12:34", Evaluate((short)12345));
        Assert.Null(Evaluate(DBNull.Value));
        const string alternate = "StringVar valueText := ToText({Items.Code},0); " +
            "While Length(valueText) < 4 Do (valueText := 'x' + valueText; valueText := valueText + 'y'); StrReverse(valueText)";
        var text = Compile(Input(alternate, "ValueText"), promptLength: 16).ComputedFields[7].Expression!;
        Assert.Equal("yy1xx", text.Evaluate(parent.Child(null, [rows.Rows.Add((short)1)]), default));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", Assert.Throws<ReportException>(() =>
            Compile(Input(expression, "Other"), promptLength: 16)).Code);
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", Assert.Throws<ReportException>(() =>
            Compile(Input(expression.Replace("digits", "DateTime"), "DateTime"), promptLength: 16)).Code);
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", Assert.Throws<ReportException>(() =>
            Compile(Input(expression.Replace("'0' + digits", "digits"), "Digits"), promptLength: 16)).Code);
    }

    [Fact]
    public void ParameterLabelsAreGuardedAndExplicitDependenciesCannotBeSkipped() {
        var label = Calculated("Choice", "If HasValue({?LanguageCode}) Then GetValueDescriptions({?LanguageCode}) Else 'unset'",
            CrystalSavedFieldType.String, false, false, [Reference("?LanguageCode", 5, 0)]);
        var prior = Calculated("Earlier", "1 / {Items.Code}", CrystalSavedFieldType.Number, false, true, [Reference("Items.Code", 0, 0)]);
        var later = Calculated("Later", "EvaluateAfter({@Earlier}); {@Choice}", CrystalSavedFieldType.String, true, false,
            [Reference("@Earlier", 1, 8), Reference("@Choice", 1, 7)]);
        var program = Compile(DeclarativeDefinition(extraFormulas: [.. label, .. prior, .. later]), promptLength: 16);
        var absent = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000);
        Assert.Equal("unset", program.ComputedFields[7].Expression!.Evaluate(absent, default));
        var filled = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000,
            parameters: new Dictionary<string, object> { ["LanguageCode"] = 9d });
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        var after = program.ComputedFields[9].Expression!;
        Assert.Equal("German", after.Evaluate(filled.WithRecord(rows.Rows.Add((short)2)), default));
        Assert.Equal("CRYSTAL_FORMULA_DIVIDE_BY_ZERO", Assert.Throws<ReportException>(() =>
            after.Evaluate(filled.WithRecord(rows.Rows.Add((short)0)), default)).Code);
    }

    private static byte[] DeclarativeDefinition(bool includeDependencies = true, int languageOrdinal = 1,
        bool cycle = false, string counterName = "Sequence", int aliasDepth = 0, byte[]? additionalParameter = null,
        byte[]? extraFormulas = null, bool memoLabel = false, CrystalSavedFieldType codeType = CrystalSavedFieldType.Int16,
        byte[]? extraFields = null, byte[]? recordSelection = null, string? languageAlias = null, string[]? additionalVariables = null,
        bool includeSavedDataSelection = true, string? textVariable = null) {
        string languageReference = cycle ? "@Caption" : "@Language";
        string language = "{" + languageReference + "}";
        string caption = $"Switch({language} = 'dk', 'Lower case', {language} = 'DK', 'Mængde', {language} = 'DK', 'Duplicate', True, 'Fallback')";
        return [
            .. Record(0x016d, Dword(0), Dword(8), Dword(8), Dword(8), new byte[8], Dword(16), Dword(0)),
            .. Record(0x0073, Record(0x0072, Record(0x0071, Name("Code"), [(byte)codeType]))),
            .. Record(0x0073, Record(0x0072, Record(0x0071, Name("Label"), [(byte)(memoLabel ? CrystalSavedFieldType.Memo : CrystalSavedFieldType.String)]))),
            .. extraFields ?? [],
            .. Calculated("Caption", caption, CrystalSavedFieldType.String, hasFormula: true, hasField: false,
                includeDependencies ? [Reference(languageReference, 1, languageOrdinal)] : []),
            .. Calculated("Language", "Switch({?LanguageCode} = 11, 'DK', {?LanguageCode} = 9, 'DE', True, 'EN')",
                CrystalSavedFieldType.String, hasFormula: false, hasField: false, [Reference("?LanguageCode", 5, 0)]),
            .. Calculated("Price", "{Items.Code}", CrystalSavedFieldType.Number, hasFormula: false, hasField: true, [Reference("Items.Code", 0, 0)]),
            .. Calculated("Description", "{Items.Label}", CrystalSavedFieldType.String, hasFormula: false, hasField: true, [Reference("Items.Label", 0, 1)]),
            .. Calculated("PriceLabel", "If {@Price} <> -1 Then {@Description} Else Switch({@Language} = 'DK', 'Special', True, 'Default')",
                CrystalSavedFieldType.String, hasFormula: true, hasField: true,
                [Reference("@Price", 1, 2), Reference("@Description", 1, 3), Reference("@Language", 1, 1)]),
            .. Calculated("Counter", "WhilePrintingRecords; Global NumberVar Sequence; Sequence := Sequence + 1",
                CrystalSavedFieldType.Number, hasFormula: false, hasField: false, [], printCounter: true),
            .. Calculated("Detached", "{Items.Legacy}", CrystalSavedFieldType.Number, hasFormula: false, hasField: true, []),
            .. extraFormulas ?? [],
            .. LanguageParameter("LanguageCode", 0, storedName: languageAlias), .. additionalParameter ?? [],
            .. recordSelection ?? Formula("Record Selection", 1), .. Formula("Group Selection", 2),
            .. Record(0x0116, Word(1 + (additionalVariables?.Length ?? 0) + (textVariable is null ? 0 : 1))),
            .. Record(0x0118, Name(counterName), [1, 1]),
            .. textVariable is null ? [] : Record(0x0118, Name(textVariable), [7, 1]),
            .. additionalVariables?.SelectMany(variable => Record(0x0118, Name(variable), [1, 1])) ?? [], .. Record(0x0117),
            .. Record(0x0160, [0, 1, 2, 0, 0], Word(0), Word(0),
                [0, 2, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0]),
            .. Enumerable.Range(0, aliasDepth).SelectMany(index => {
                string dependency = index == 0 ? "@Description" : "@Alias" + (index - 1).ToString(CultureInfo.InvariantCulture);
                return Calculated("Alias" + index.ToString(CultureInfo.InvariantCulture), "{" + dependency + "}",
                    CrystalSavedFieldType.String, hasFormula: false, hasField: true, [Reference(dependency, 1, index == 0 ? 3 : 8 + index)]);
            }),
            .. (includeSavedDataSelection ? Formula("Saved Data Selection", 23) : [])
        ];
    }

    private static byte[] Calculated(string name, string expression, CrystalSavedFieldType type, bool hasFormula, bool hasField,
        byte[][] references, bool printCounter = false, bool longText = false, bool fieldEvaluation = false, bool printPhase = false,
        int? textBytes = null, bool currentDate = false, bool runningSum = false, bool recurringGlobal = false,
        bool basicSyntax = false) {
        int width = type switch {
            CrystalSavedFieldType.String => longText ? 255 : (textBytes ?? 40) / 2,
            CrystalSavedFieldType.Date => 4,
            CrystalSavedFieldType.Boolean => 2,
            _ => 8
        };
        int size = textBytes ?? (longText ? 0x1fffe : type == CrystalSavedFieldType.String ? 2 * width : width);
        var flags = new byte[19];
        if (hasField) flags[2] = 1;
        if (hasFormula) flags[10] = 1;
        if (printCounter) flags[6] = flags[12] = 1;
        if (recurringGlobal) flags[12] = 1;
        if (printPhase) flags[6] = 1;
        if (currentDate) flags[8] = 1;
        if (runningSum) flags[14] = 1;
        if (basicSyntax) flags[15] = 1;
        if (fieldEvaluation) flags[16] = 1;
        return Record(0x0077, Record(0x0076,
            Record(0x0071, Name(name), [(byte)type], Word(width), Dword(1), [0], Dword(size)),
            Word(references.Length), references.SelectMany(reference => reference).ToArray(), FormulaSource(expression), [0], flags),
            new byte[4]);
    }

    [Theory]
    [InlineData("OrderId@", "OrderID@", true)]
    [InlineData("$[Items_Code_Region_Key]", "$[Items_Code]", false)]
    public void NumericPromptsRetainCanonicalBindingsWhenLabelsHaveAliases(string canonical, string alias, bool command) {
        byte[] Parameter(string stored) => LanguageParameter(canonical, 1, command, stored, promptLabel: alias);
        var native = Compile(DeclarativeDefinition(additionalParameter: Parameter(alias)), promptLength: 16);
        Assert.Equal(canonical, native.Parameters[1].Name);
        Assert.Equal(command ? 0 : 3, native.Parameters[1].Choices.Count);
        var error = Assert.Throws<ReportException>(() => Compile(
            DeclarativeDefinition(additionalParameter: Parameter("$[Other_Code]")), promptLength: 16));
        Assert.Contains("Parameter identity", error.Message);
    }

    private static byte[] LanguageParameter(string name, int ordinal, bool command = false, string? storedName = null,
        (double Minimum, double Maximum)? bounds = null, (string Field, int Ordinal)? lookup = null, string? promptLabel = null,
        bool compactScalar = false) {
        bool discrete = command || compactScalar;
        byte[] choices = discrete ? [] : [.. NumberChoice(11), .. NumberChoice(9), .. NumberChoice(3)];
        byte[] labels = discrete ? [] : [.. Name("Danish"), .. Name("German"), .. Name("English")];
        byte[] parameter = Record(0x007a, Record(0x0071, Name(name), [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]),
            Word(ordinal), FormulaSource(promptLabel ?? name), Word(0), Reference(lookup?.Field ?? string.Empty, 0, lookup?.Ordinal ?? 0xffff),
            [6], Word(discrete ? 0 : 3),
            choices, Word(bounds.HasValue ? 1 : 0),
            bounds is { } range ? [.. ParameterDouble(range.Maximum), .. ParameterDouble(range.Minimum)]
                : [71, 239, 255, 255, 224, 0, 0, 0, 199, 239, 255, 255, 224, 0, 0, 0],
            [0, 0, 0, 1, 0], Enumerable.Repeat(byte.MaxValue, 32).ToArray(),
            [command ? (byte)2 : (byte)0, 0, 0, 0, discrete ? (byte)0 : (byte)1, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0],
            Name(storedName ?? name), new byte[8], labels,
            [0], Name(lookup?.Field ?? string.Empty), Name("crobj://{11111111-2222-3333-4444-555555555555}"),
            new byte[bounds.HasValue || compactScalar ? 2 : 4]);
        parameter[3] = 1;
        return parameter;
    }

    private static byte[] NumberChoice(double value) => [.. Dword(8), .. ParameterDouble(value * 100)];

    private static byte[] ParameterDouble(double value) {
        long bits = BitConverter.DoubleToInt64Bits(value);
        return [.. Dword((int)(bits >> 32)), .. Dword((int)bits)];
    }
}
