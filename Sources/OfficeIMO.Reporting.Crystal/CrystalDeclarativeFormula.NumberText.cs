using System.Globalization;
using System.Numerics;
using OfficeIMO.Reporting.Model;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private sealed record NumberMask(int Width, int LeadingZeros, int Places, int RequiredFraction, bool Group);

        private NumberMask ReadMask() {
            const string diagnostic = "A numeric mask uses '#' or '0' digits, optional thousands grouping and one decimal point.";
            string text = Read(TokenKind.String);
            Require(text.Length is > 0 and <= 128, diagnostic);
            int point = text.IndexOf('.');
            string whole = point < 0 ? text : text.Substring(0, point);
            string fraction = point < 0 ? string.Empty : text.Substring(point + 1);
            Require(whole.Length != 0 && (point < 0 || fraction.Length is > 0 and <= 15), diagnostic);
            bool grouped = whole.IndexOf(',') >= 0;
            int digits = 0, zeros = 0;
            for (int i = whole.Length - 1; i >= 0; --i) {
                if (whole[i] == ',') {
                    Require(i > 0 && whole[i - 1] != ',' && digits > 0 && digits % 3 == 0, diagnostic);
                } else {
                    Require(whole[i] == '#' || whole[i] == '0' && zeros == digits, diagnostic);
                    if (whole[i] == '0') zeros++;
                    digits++;
                }
            }
            int required = 0;
            for (int i = 0; i < fraction.Length; ++i) {
                Require(fraction[i] == '#' || fraction[i] == '0' && i == required, diagnostic);
                if (fraction[i] == '0') required++;
            }
            return new NumberMask(whole.Length, zeros, fraction.Length, required, grouped);
        }

        private Operand ReadNumberText(Operand input, int depth, bool defaults) {
            NumberMask? mask = null;
            int places = 2;
            Operand? precision = null;
            string? group = null, point = null;
            if (!defaults) {
                if (_current.Kind == TokenKind.String) {
                    mask = ReadMask();
                    places = mask.Places;
                }
                if (mask is null || Take(TokenKind.Symbol, ",")) {
                    if (_current.Kind == TokenKind.Integer && TokenAt(_tokenIndex + 1) is { Kind: TokenKind.Symbol, Text: "," or ")" }) {
                        places = ReadInteger();
                        Require(places <= 15, "A number format accepts zero through fifteen decimal places.");
                    } else {
                        precision = ReadArithmetic(depth + 1);
                        IntegerArgument(precision, 0, 15);
                    }
                    if (Take(TokenKind.Symbol, ",")) {
                        group = Separator(allowEmpty: true);
                        if (Take(TokenKind.Symbol, ",")) point = Separator(allowEmpty: false);
                        Require(group != point, "The decimal and grouping separators must differ.");
                    }
                }
                Expect(TokenKind.Symbol, ")");
            }
            bool plainInteger = mask is { Width: 1, LeadingZeros: 0, Places: 0 } && places == 0 && precision is null;
            // The one-argument form can retain an unbound input in a dormant slot.
            // Placement still requires the source column and never substitutes a value.
            Require((input.Type is FieldType.Number or FieldType.Currency || defaults && input.IsUnboundDatabaseField)
                && (plainInteger || (input.PrintUsage & PaginationFields) == 0),
                defaults ? "Single-argument ToText requires a Number or Date operand outside the page counter profile."
                    : "A numeric conversion needs a Number or Currency operand. Page counters require the integer mask.");
            string name = _name;
            ReportExpressionDefinition? definition = null;
            if (input.Type == FieldType.Number && input.Definition is { } operand && precision is null && group is null) {
                if (plainInteger && input.IsInteger) definition = new ReportExpressionDefinition.IntegerNumberText(operand);
                else if (mask is null) definition = new ReportExpressionDefinition.DefaultNumberText(operand, places);
            }
            return new Operand(FieldType.String, input.RequiresDetailRows || precision?.RequiresDetailRows == true, Evaluate,
                1 + Math.Max(input.Depth, precision?.Depth ?? 0), input.PrintUsage | (precision?.PrintUsage ?? PrintFields.None),
                Definition: definition);

            string Separator(bool allowEmpty) {
                string separator = Read(TokenKind.String);
                Require(allowEmpty && separator.Length == 0 || separator.Length == 1
                    && !char.IsControl(separator[0]) && !char.IsSurrogate(separator[0]), "A numeric separator must be a single character.");
                return separator;
            }

            object? Evaluate(ReportScope scope, CancellationToken token) {
                token.ThrowIfCancellationRequested();
                if (input.Value(scope, token) is not { } raw) return null;
                int decimals = places;
                if (precision is not null) {
                    if (precision.Value(scope, token) is not { } count) return null;
                    decimals = Integer(count, 0, 15, name);
                }
                var format = scope.Culture.NumberFormat;
                if (group is not null) {
                    format = (NumberFormatInfo)format.Clone();
                    format.NumberGroupSeparator = group;
                    if (point is not null) format.NumberDecimalSeparator = point;
                }
                string text = FormatNumber(raw, format, name, decimals, mask);
                scope.SpendWork(1L + text.Length);
                return text.Length <= MaxCharacters ? text : throw StringTooLong(name);
            }
        }

        private static string FormatNumber(object value, NumberFormatInfo format, string name, int decimals, NumberMask? mask) {
            // Keep Currency in decimal and preserve whole Number digits outside decimal's range.
            // Fractional Number values use the same portable digits on Framework and .NET.
            decimal amount = 0;
            BigInteger? integer = null;
            if (value is double number) {
                Finite(number, name);
                if (number == Math.Truncate(number)) integer = new BigInteger(number);
                else amount = decimal.Parse(OfficeRoundTripNumberText.Format(number, CultureInfo.InvariantCulture),
                    NumberStyles.Float, CultureInfo.InvariantCulture);
            } else amount = RequireCurrency(value, name);
            decimal rounded = Math.Round(amount, decimals, MidpointRounding.AwayFromZero);
            bool negative = integer is { Sign: < 0 } || amount < 0;
            string precision = decimals.ToString(CultureInfo.InvariantCulture);
            if (mask is null) {
                string numberText = integer is { } whole
                    ? BigInteger.Abs(whole).ToString("N" + precision, format)
                    : Math.Abs(rounded).ToString("N" + precision, format);
                if (!negative) return numberText;
                // Framework drops the sign of a negative value that rounds to zero.
                return format.NumberNegativePattern switch {
                    0 => "(" + numberText + ")",
                    2 => format.NegativeSign + " " + numberText,
                    3 => numberText + format.NegativeSign,
                    4 => numberText + " " + format.NegativeSign,
                    _ => format.NegativeSign + numberText
                };
            }

            string digits = integer is { } exact ? BigInteger.Abs(exact).ToString(CultureInfo.InvariantCulture)
                : decimal.Truncate(Math.Abs(rounded)).ToString("0", CultureInfo.InvariantCulture);
            digits = digits.PadLeft(mask.LeadingZeros, '0');
            if (mask.Group) {
                var parts = new List<string>();
                for (int end = digits.Length; end > 0; end -= 3)
                    parts.Add(digits.Substring(Math.Max(0, end - 3), Math.Min(3, end)));
                parts.Reverse();
                digits = string.Join(format.NumberGroupSeparator, parts);
            }
            string result = (negative ? format.NegativeSign : string.Empty) + digits.PadLeft(mask.Width);
            if (decimals == 0) return result;
            string fraction = (Math.Abs(rounded) % 1m).ToString("F" + precision, CultureInfo.InvariantCulture).Substring(2);
            int minimum = decimals != mask.Places ? decimals : Math.Max(1, mask.RequiredFraction);
            fraction = fraction.TrimEnd('0').PadRight(minimum, '0');
            result += format.NumberDecimalSeparator + fraction;
            return result.PadRight(mask.Width + format.NumberDecimalSeparator.Length + decimals);
        }
    }
}
