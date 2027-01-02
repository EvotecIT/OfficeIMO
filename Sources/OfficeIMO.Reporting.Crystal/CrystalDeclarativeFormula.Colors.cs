using OfficeIMO.Reporting.Model;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        // Keep Crystal's numeric color convention (red in the low byte) through
        // expressions and assignments. Convert only at the print boundary.
        private Operand ReadPrintColor(CrystalPrintCondition condition) {
            if (condition.UsesPrintCounter) {
                Expect(TokenKind.Word, "WhilePrintingRecords");
                EndStatement();
            }
            var value = Compile(FieldType.Number, declaresCurrentDate: false);
            Require(!condition.UsesCalculatedBackgroundPredicate || value.RequiresDetailRows,
                "The section color requires a row-dependent condition.");
            string name = _name;
            int minimum = condition.Property == CrystalPrintProperty.FontColor ? 0 : -1;
            return value with {
                Value = (scope, token) => value.Value(scope, token) is { } number
                    ? ToRgb(Integer(number, minimum, 0xffffff, name)) : null,
                Definition = DescribeColor(value.Definition, minimum)
            };
        }

        private Operand? ReadColorValue(int depth) {
            if (Take(TokenKind.Word, "Color") || Take(TokenKind.Word, "RGB")) {
                Expect(TokenKind.Symbol, "(");
                var components = ReadArguments(depth);
                Expect(TokenKind.Symbol, ")");
                Signature(components, FieldType.Number, FieldType.Number, FieldType.Number);
                int encoded = 0;
                bool constant = true;
                for (int i = 0; i < components.Length; i++) {
                    if (NumericLiteral(components[i].Definition) is not double part) {
                        constant = false;
                        continue;
                    }
                    Require(part is >= 0 and <= 255 && part == Math.Truncate(part),
                        "The Crystal color component must be between 0 and 255.");
                    encoded |= (int)part << (8 * i);
                }
                if (constant) return IntegerConstant(encoded);
                string name = _name;
                return Call(FieldType.Number, components, (values, _, _) =>
                    (double)(Integer(values[0], 0, 255, name) | Integer(values[1], 0, 255, name) << 8 |
                        Integer(values[2], 0, 255, name) << 16), integer: true);
            }
            if (Take(TokenKind.Word, "DefaultAttribute"))
                return new Operand(FieldType.Number, false, (scope, _) => (double)ToRgb(scope.DefaultColorRgb ?? -1),
                    Definition: new ReportExpressionDefinition.ColorLiteral(null));
            if (Take(TokenKind.Word, "crNoColor")) {
                Require(_printProperty == CrystalPrintProperty.SectionBackgroundColor, "Transparent field text");
                return IntegerConstant(-1);
            }
            if (!_current.Text.StartsWith("cr", StringComparison.OrdinalIgnoreCase)) return null;
            OfficeColor? shade = _current.Text.ToUpperInvariant() switch {
                "CRBLACK" => OfficeColor.Black,
                "CRMAROON" => OfficeColor.Maroon,
                "CRGREEN" => OfficeColor.Green,
                "CROLIVE" => OfficeColor.Olive,
                "CRNAVY" => OfficeColor.Navy,
                "CRPURPLE" => OfficeColor.Purple,
                "CRTEAL" => OfficeColor.Teal,
                "CRGRAY" => OfficeColor.Gray,
                "CRSILVER" => OfficeColor.Silver,
                "CRRED" => OfficeColor.Red,
                "CRLIME" => OfficeColor.Lime,
                "CRYELLOW" => OfficeColor.Yellow,
                "CRBLUE" => OfficeColor.Blue,
                "CRFUCHSIA" => OfficeColor.Magenta,
                "CRAQUA" => OfficeColor.Cyan,
                "CRWHITE" => OfficeColor.White,
                _ => null
            };
            if (shade is not { } color) return null;
            Advance();
            return IntegerConstant(color.R | color.G << 8 | color.B << 16);
        }

        private static int ToRgb(int color) => color == -1 ? -1 : CrystalLayoutReader.ToRgb(color);

        // Preserve the semantic form needed for editable export. The ordinary
        // arithmetic and conditional operators perform all runtime evaluation.
        private sealed record RowRemainder(int Divisor) : ReportExpressionDefinition;

        private ReportExpressionDefinition? DescribeColor(ReportExpressionDefinition? expression, int minimum) {
            if (expression is ReportExpressionDefinition.NumberBindings block) {
                return DescribeColor(block.Body, minimum) is ReportExpressionDefinition.ConditionalColor body
                    ? block with { Body = body } : null;
            }
            if (expression is not ReportExpressionDefinition.ConditionalNumber branch) return Color(expression);
            if (Color(branch.WhenTrue) is not { } yes || Color(branch.WhenFalse) is not { } no) return null;
            if (branch.Test is ReportExpressionDefinition.Comparison {
                Kind: ReportComparisonKind.Number,
                Operator: ReportComparisonOperator.Equal or ReportComparisonOperator.NotEqual
            } check) {
                var modulo = check.Left as RowRemainder ?? check.Right as RowRemainder;
                var other = check.Left is RowRemainder ? check.Right : check.Left;
                if (modulo is not null && other is ReportExpressionDefinition.IntegerLiteral remainder) {
                    return new ReportExpressionDefinition.RecordNumberColor(modulo.Divisor, remainder.Value,
                        check.Operator == ReportComparisonOperator.NotEqual, yes.Rgb, no.Rgb);
                }
            }
            return new ReportExpressionDefinition.ConditionalColor(branch.Test, yes.Rgb, no.Rgb);

            ReportExpressionDefinition.ColorLiteral? Color(ReportExpressionDefinition? item) {
                if (NumericLiteral(item) is not double number) return item as ReportExpressionDefinition.ColorLiteral;
                Require(number >= minimum && number <= 0xffffff && number == Math.Truncate(number), "Invalid Crystal color value.");
                return new ReportExpressionDefinition.ColorLiteral(ToRgb((int)number));
            }
        }
    }
}
