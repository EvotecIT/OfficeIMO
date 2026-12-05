using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    internal static CrystalDeclarativeFormula CompilePrint(CrystalPrintCondition condition, Func<string, bool, Operand> resolve) =>
        new(condition.Source, new Parser(condition.Name, condition.Source, resolve,
            allowDateTimeBeforeDate: condition.Property == CrystalPrintProperty.FontColor,
            allowCurrentText: condition.DisplayFieldType == CrystalSavedFieldType.String).ReadPrintResult(condition.Property));

    private sealed partial class Parser {
        internal Operand ReadPrintResult(CrystalPrintProperty property) {
            Operand result = property switch {
                CrystalPrintProperty.ObjectVisibility or CrystalPrintProperty.SectionVisibility => ReadBoolean(),
                CrystalPrintProperty.FontColor => ReadTextColor(),
                CrystalPrintProperty.SectionBackgroundColor => ReadSectionBackground(),
                CrystalPrintProperty.DisplayString => ReadValue(0),
                _ => throw _tokens.Unsupported(_current.Offset, "The condition requires an unsupported print property.")
            };
            // This wire profile allows a bound calculated dependency on CurrentDate, not direct use by the print formula.
            if (property == CrystalPrintProperty.SectionBackgroundColor) Take(TokenKind.Symbol, ";");
            if (property == CrystalPrintProperty.DisplayString) {
                Require(result.Type == CrystalSavedFieldType.String, "The display formula must return text.");
            }
            Require(_current.Kind == TokenKind.End && !_usesCurrentDate && result.PageUsage == PageFields.None,
                "The condition contains unsupported syntax or print dependencies.");
            Require(result.Depth <= MaximumEvaluationDepth, "The condition exceeds the evaluation depth limit.");
            return result;
        }

        private Operand ReadSectionBackground() {
            if (!Take(TokenKind.Word, "If")) {
                int rgb = ReadSectionColor();
                return new Operand(CrystalSavedFieldType.Number, false, (_, _) => rgb,
                    Definition: new ReportExpressionDefinition.ColorLiteral(rgb));
            }

            bool parenthesized = Take(TokenKind.Symbol, "(");
            Expect(TokenKind.Word, "RecordNumber");
            var recordNumber = _resolve("Record Number", true);
            Expect(TokenKind.Word, "Mod");
            int divisor = ReadInteger();
            Require(divisor > 0, "The section background divisor must be positive.");
            bool negate = Take(TokenKind.Symbol, "<>");
            if (!negate) Expect(TokenKind.Symbol, "=");
            int remainder = ReadInteger();
            if (parenthesized) Expect(TokenKind.Symbol, ")");
            Expect(TokenKind.Word, "Then");
            int positive = ReadSectionColor();
            Expect(TokenKind.Word, "Else");
            int negative = ReadSectionColor();
            return new Operand(CrystalSavedFieldType.Number, true, Evaluate, 2,
                Definition: new ReportExpressionDefinition.RecordNumberColor(divisor, remainder, negate, positive, negative));

            object? Evaluate(ReportScope scope, CancellationToken token) =>
                recordNumber.Value(scope, token) is int number
                    ? ((number % divisor == remainder) != negate ? positive : negative) : null;
        }

        private int ReadSectionColor() {
            if (Take(TokenKind.Word, "Color")) {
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
            return ReadColor();
        }

        private int ReadColorComponent() {
            int value = ReadInteger();
            Require(value is >= 0 and <= 255, "The Crystal color component must be between 0 and 255.");
            return value;
        }

        private Operand ReadBoolean() {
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
