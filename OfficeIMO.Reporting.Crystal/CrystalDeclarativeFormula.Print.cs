using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    internal static CrystalDeclarativeFormula CompilePrint(CrystalPrintCondition condition, Func<string, bool, Operand> resolve) =>
        new(condition.Source, new Parser(condition.Name, condition.Source, resolve,
            allowDateTimeBeforeDate: condition.Property == CrystalPrintProperty.FontColor).ReadPrintResult(condition.Property));

    private sealed partial class Parser {
        internal Operand ReadPrintResult(CrystalPrintProperty property) {
            Operand result = property switch {
                CrystalPrintProperty.ObjectVisibility or CrystalPrintProperty.SectionVisibility => ReadSuppression(),
                CrystalPrintProperty.FontColor => ReadTextColor(),
                _ => throw _tokens.Unsupported(_current.Offset, "The condition requires an unsupported print property.")
            };
            // This wire profile allows a bound calculated dependency on CurrentDate, not direct use by the print formula.
            Require(_current.Kind == TokenKind.End && !_usesCurrentDate && result.PageUsage == PageFields.None,
                "The condition contains unsupported syntax or print dependencies.");
            Require(result.Depth <= MaximumEvaluationDepth, "The condition exceeds the evaluation depth limit.");
            return result;
        }

        private Operand ReadSuppression() {
            var test = ReadCondition(0);
            return new Operand(CrystalSavedFieldType.Boolean, test.RequiresDetailRows,
                (scope, token) => test.Evaluate(scope, token), test.Depth, test.PageUsage, Definition: test.Definition);
        }

        private Operand ReadTextColor() {
            Expect(TokenKind.Word, "If");
            var test = ReadCondition(1);
            Expect(TokenKind.Word, "Then");
            int positive = ReadColor();
            Expect(TokenKind.Word, "Else");
            int negative = ReadColor();
            return new Operand(CrystalSavedFieldType.Number, test.RequiresDetailRows, Evaluate, 1 + test.Depth, test.PageUsage,
                Definition: test.Definition is { } comparison
                    ? new ReportExpressionDefinition.ConditionalColor(comparison, positive, negative) : null);

            object? Evaluate(ReportScope scope, CancellationToken token) => test.Evaluate(scope, token) switch {
                true => positive,
                false => negative,
                _ => null
            };
        }

        private int ReadColor() => Read(TokenKind.Word).ToUpperInvariant() switch {
            "CRBLACK" => 0x000000,
            "CRGREEN" => 0x008000,
            "CRRED" => 0xff0000,
            _ => throw _tokens.Unsupported(_current.Offset, "The Crystal color is outside the qualified palette.")
        };
    }
}
