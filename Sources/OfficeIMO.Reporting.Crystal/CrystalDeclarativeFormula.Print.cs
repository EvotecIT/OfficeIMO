using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    internal static CrystalDeclarativeFormula CompilePrint(CrystalPrintCondition condition, Func<string, ReferenceKind, Operand> resolve,
        string? groupField = null, Func<ReportSummaryOperation, string, string?, Operand>? resolveSummary = null,
        CrystalCrossTabBinding? grid = null) {
        CrystalSavedFieldType? currentField = condition.Property switch {
            CrystalPrintProperty.ObjectVisibility => CrystalSavedFieldType.Number,
            CrystalPrintProperty.DisplayString when condition.DisplaysCurrentNumber => CrystalSavedFieldType.Number,
            CrystalPrintProperty.DisplayString when condition.DisplayFieldType == CrystalSavedFieldType.String => CrystalSavedFieldType.String,
            _ => null
        };
        var parser = new Parser(condition.Name, condition.Source, resolve, condition.Property, currentField,
            basicSyntax: condition.BasicSyntax, resolveSummary: resolveSummary) { Grid = grid };
        var result = parser.ReadPrintResult(condition, groupField);
        return new CrystalDeclarativeFormula(condition.Source, result, parser.UsesCurrentField) {
            RequiresGridAlias = parser.UsesGridAlias
        };
    }

    private sealed partial class Parser {
        internal bool UsesCurrentField { get; private set; }

        private Operand ReadPrintSummary() {
            Expect(TokenKind.Symbol, "(");
            string input = Read(TokenKind.Field);
            Require(input.StartsWith("@", StringComparison.Ordinal), "The print summary requires a calculated input.");
            Expect(TokenKind.Symbol, ")");
            return _resolve("Sum of " + input, ReferenceKind.ReportSummary);
        }

        internal Operand ReadPrintResult(CrystalPrintCondition condition, string? groupField) {
            var property = condition.Property;
            Operand result = property switch {
                CrystalPrintProperty.NewPageBefore or CrystalPrintProperty.ObjectVisibility or CrystalPrintProperty.SectionVisibility =>
                    Compile(CrystalSavedFieldType.Boolean, declaresCurrentDate: false),
                CrystalPrintProperty.FontColor => ReadTextColor(groupField),
                CrystalPrintProperty.SectionBackgroundColor when condition.UsesCalculatedBackgroundPredicate => ReadCalculatedSectionBackground(),
                CrystalPrintProperty.SectionBackgroundColor => ReadSectionBackground(condition.UsesPrintCounter),
                CrystalPrintProperty.DisplayString => Compile(CrystalSavedFieldType.String, declaresCurrentDate: false),
                _ => throw _tokens.Unsupported(_current.Offset, "The condition requires an unsupported print property.")
            };
            // This wire profile allows a bound calculated dependency on CurrentDate, not direct use by the print formula.
            if (property == CrystalPrintProperty.SectionBackgroundColor) Take(TokenKind.Symbol, ";");
            Require(!_usesRandom, "The print condition must be stable across layout passes.");
            if (property == CrystalPrintProperty.DisplayString) {
                Require(!condition.DisplaysCurrentNumber || UsesCurrentField, "The display formula must read the current number.");
            }
            // A group break is evaluated at the first row of the group. The producer
            // declares print state but no database, counter or summary dependencies.
            bool groupBreak = property == CrystalPrintProperty.NewPageBefore;
            bool boundary = groupBreak && result.RequiresDetailRows &&
                (result.PrintUsage & ~PrintFields.ExplicitPrint) == PrintFields.AdjacentRecord;
            bool usesPageNumber = condition.AllowsPageNumber && result.PrintUsage == PrintFields.PageNumber;
            bool usesTotal = condition.AllowsReportTotal && result.PrintUsage == PrintFields.ReportSummary && !result.RequiresDetailRows;
            bool usesRepeatedHeader = result.PrintUsage == PrintFields.RepeatedHeader;
            bool usesRecordNumber = condition.UsesRecordNumber && result.PrintUsage == PrintFields.AdjacentRecord && result.RequiresDetailRows;
            Require(_current.Kind == TokenKind.End && !_usesCurrentDate && condition.UsesRepeatedHeader == usesRepeatedHeader
                && (groupBreak ? boundary : result.PrintUsage == PrintFields.None || usesPageNumber || usesTotal || usesRepeatedHeader || usesRecordNumber),
                "The condition contains unsupported syntax or print dependencies.");
            Require(result.Depth <= MaximumEvaluationDepth, "The condition exceeds the evaluation depth limit.");
            return result;
        }

        private Operand ReadCalculatedSectionBackground() {
            Expect(TokenKind.Word, "If");
            var test = ReadCondition(1);
            Require(test.RequiresDetailRows, "The section color requires a row-dependent condition.");
            Expect(TokenKind.Word, "Then");
            int? positive = ReadSectionColor();
            Expect(TokenKind.Word, "Else");
            int? negative = ReadSectionColor();
            return new Operand(CrystalSavedFieldType.Number, true, (scope, token) => test.Evaluate(scope, token) switch {
                true => positive,
                false => negative,
                null => null
            }, 1 + test.Depth, test.PrintUsage, Definition: test.Definition is { } predicate
                ? new ReportExpressionDefinition.ConditionalColor(predicate, positive, negative) : null);
        }

        private Operand ReadSectionBackground(bool usePrintCounter) {
            if (usePrintCounter) {
                Expect(TokenKind.Word, "WhilePrintingRecords");
                Expect(TokenKind.Symbol, ";");
            }
            if (!usePrintCounter && !Take(TokenKind.Word, "If")) {
                int? rgb = ReadSectionColor();
                return new Operand(CrystalSavedFieldType.Number, false, (_, _) => rgb,
                    Definition: new ReportExpressionDefinition.ColorLiteral(rgb));
            }

            if (usePrintCounter) Expect(TokenKind.Word, "If");
            bool parenthesized = Take(TokenKind.Symbol, "(");
            if (!usePrintCounter) Expect(TokenKind.Word, "RecordNumber");
            var recordNumber = _resolve(usePrintCounter ? Read(TokenKind.Field) : "Record Number", ReferenceKind.Counter);
            Expect(TokenKind.Word, "Mod");
            int divisor = ReadInteger();
            Require(divisor > 0, "The section background divisor must be positive.");
            bool negate = Take(TokenKind.Symbol, "<>");
            if (!negate) Expect(TokenKind.Symbol, "=");
            int remainder = ReadInteger();
            if (parenthesized) Expect(TokenKind.Symbol, ")");
            Expect(TokenKind.Word, "Then");
            int? positive = ReadSectionColor();
            Expect(TokenKind.Word, "Else");
            int? negative = ReadSectionColor();
            return new Operand(CrystalSavedFieldType.Number, true, Evaluate, 2,
                Definition: new ReportExpressionDefinition.RecordNumberColor(divisor, remainder, negate, positive, negative));

            object? Evaluate(ReportScope scope, CancellationToken token) =>
                recordNumber.Value(scope, token) is int number
                    ? ((number % divisor == remainder) != negate ? positive : negative) : null;
        }

        private int? ReadSectionColor() {
            if (Take(TokenKind.Word, "Color") || Take(TokenKind.Word, "RGB")) {
                Expect(TokenKind.Symbol, "(");
                int red = ReadColorComponent();
                Expect(TokenKind.Symbol, ",");
                int green = ReadColorComponent();
                Expect(TokenKind.Symbol, ",");
                int blue = ReadColorComponent();
                Expect(TokenKind.Symbol, ")");
                return (red << 16) | (green << 8) | blue;
            }
            if (Take(TokenKind.Word, "crNoColor")) return -1;
            if (Take(TokenKind.Word, "crWhite")) return 0xffffff;
            if (Take(TokenKind.Word, "crSilver")) return 0xc0c0c0;
            if (Take(TokenKind.Word, "DefaultAttribute")) return null;
            return ReadColor();
        }

        private int ReadColorComponent() {
            int value = ReadInteger();
            Require(value is >= 0 and <= 255, "The Crystal color component must be between 0 and 255.");
            return value;
        }

        private Operand ReadBoolean(int depth = 0) {
            var test = ReadCondition(depth);
            return new Operand(CrystalSavedFieldType.Boolean, test.RequiresDetailRows,
                (scope, token) => test.Evaluate(scope, token), test.Depth, test.PrintUsage, Definition: test.Definition);
        }

        private Operand ReadTextColor(string? groupField) {
            Expect(TokenKind.Word, "If");
            var test = groupField is null ? ReadCondition(1) : ReadGroupCurrencyComparison(groupField);
            Expect(TokenKind.Word, "Then");
            int positive = ReadColor();
            Expect(TokenKind.Word, "Else");
            int negative = ReadColor();
            return new Operand(CrystalSavedFieldType.Number, test.RequiresDetailRows, Evaluate, 1 + test.Depth, test.PrintUsage,
                Definition: test.Definition is { } predicate
                    ? new ReportExpressionDefinition.ConditionalColor(predicate, positive, negative) : null);

            object? Evaluate(ReportScope scope, CancellationToken token) => test.Evaluate(scope, token) switch {
                true => positive,
                false => negative,
                _ => null
            };
        }

        private Condition ReadGroupCurrencyComparison(string groupField) {
            Expect(TokenKind.Word, "Sum");
            Expect(TokenKind.Symbol, "(");
            string input = Read(TokenKind.Field);
            Expect(TokenKind.Symbol, ",");
            Require(string.Equals(Read(TokenKind.Field), groupField, StringComparison.OrdinalIgnoreCase),
                "The sum does not reference its declared group field.");
            Expect(TokenKind.Symbol, ")");
            var sum = _resolve("Sum of " + input, ReferenceKind.ReportSummary);
            Expect(TokenKind.Symbol, "<");
            int threshold = ReadInteger();
            const ReportComparisonOperator operation = ReportComparisonOperator.LessThan;
            var limit = new Operand(CrystalSavedFieldType.Currency, false, (_, _) => (decimal)threshold,
                Definition: new ReportExpressionDefinition.IntegerLiteral(threshold));
            return new Condition(false, (scope, token) => EvaluateComparison(sum, limit, operation, scope, token),
                1, PrintFields.None, new ReportExpressionDefinition.Comparison(sum.Definition!, limit.Definition!,
                    operation, ReportComparisonKind.Decimal));
        }

        private int ReadColor() => Read(TokenKind.Word).ToUpperInvariant() switch {
            "CRBLACK" => 0x000000,
            "CRGREEN" => 0x008000,
            "CRRED" => 0xff0000,
            _ => throw _tokens.Unsupported(_current.Offset, "The Crystal color is outside the qualified palette.")
        };
    }
}
