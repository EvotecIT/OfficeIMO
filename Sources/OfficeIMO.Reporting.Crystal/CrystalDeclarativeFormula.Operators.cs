using System.Globalization;
using OfficeIMO.Reporting.Model;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private Operand ReadIntegerProduct(int depth, bool modulo) {
            var result = Next();
            string name = _name;
            while (modulo ? Take(TokenKind.Word, "Mod") : Take(TokenKind.Symbol, "\\")) {
                var right = Next();
                Require(result.Type == FieldType.Number && right.Type == FieldType.Number,
                    "Integer division and Mod require numbers.");
                RowRemainder? projection = null;
                if (modulo && _printProperty == CrystalPrintProperty.SectionBackgroundColor &&
                    result.Definition is ReportExpressionDefinition.DetailRecordNumber &&
                    right.Definition is ReportExpressionDefinition.IntegerLiteral constant) {
                    Require(constant.Value > 0, "The section background divisor must be positive.");
                    projection = new RowRemainder(constant.Value);
                }
                result = Call(FieldType.Number, [result, right], (values, _, _) => {
                    double left = Math.Round((double)values[0], MidpointRounding.ToEven);
                    double divisor = Math.Round((double)values[1], MidpointRounding.ToEven);
                    if (divisor == 0) throw new ReportException("CRYSTAL_FORMULA_DIVIDE_BY_ZERO", name, "The divisor rounds to zero.");
                    return (modulo ? left % divisor : Math.Truncate(left / divisor)) + 0d;
                }, integer: true);
                if (projection is not null) result = result with { Definition = projection };
            }
            return result;

            Operand Next() => modulo ? ReadIntegerProduct(depth, modulo: false) : ReadMultiplicative(depth);
        }

        private Operand ReadPower(int depth) {
            bool negative = false;
            if (_current is { Kind: TokenKind.Symbol, Text: "+" or "-" } &&
                (TokenAt(_tokenIndex + 1).Kind is not (TokenKind.Integer or TokenKind.Decimal)
                || TokenAt(_tokenIndex + 2) is { Kind: TokenKind.Symbol, Text: "^" })) {
                negative = _current.Text == "-";
                Advance();
            }
            var value = ReadPrimary(depth);
            while (Take(TokenKind.Symbol, "^")) {
                bool inverse = Take(TokenKind.Symbol, "-");
                var right = ReadPrimary(depth);
                Require(value.Type == FieldType.Number && right.Type == FieldType.Number, "Powers require numeric operands.");
                value = Call(FieldType.Number, [value, right], (args, _, _) =>
                    Math.Pow((double)args[0], (inverse ? -1 : 1) * (double)args[1]));
            }
            if (!negative) return value;
            Require(value.Type is FieldType.Number or FieldType.Currency, "Negation requires a numeric value.");
            if (value.Type == FieldType.Number) return NumberFunction(value, ReportNumberFunction.Negate);
            string name = _name;
            return Call(value.Type, [value], (args, _, _) => RequireCurrency(-(decimal)args[0], name), value.IsInteger);
        }

        private Operand CurrencyLiteral() {
            bool negative = Take(TokenKind.Symbol, "-");
            var token = _current;
            Require(token.Kind is TokenKind.Integer or TokenKind.Decimal, "A Currency literal requires a number.");
            Advance();
            var digits = token.Text;
            int point = digits.IndexOf('.');
            Require(point < 0 || digits.Length - point <= 5, "A Currency literal has at most four fractional digits.");
            Require(decimal.TryParse(digits, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var value)
                && ReportNumericSum.IsCurrency(negative ? -value : value), "Currency literal out of range.");
            decimal amount = negative ? -value : value;
            var literal = Constant(FieldType.Currency, amount);
            return _printProperty == CrystalPrintProperty.ObjectVisibility
                ? literal with { Definition = new ReportExpressionDefinition.CurrencyLiteral(amount) } : literal;
        }

        private Operand DateLiteral() {
            string literal = Read(TokenKind.Calendar);
            string[] formats = ["M/d/yyyy", "yyyy/MM/dd", "yyyy-MM-dd", "MMM d, yyyy", "MMMM d, yyyy", "d MMM yyyy",
                "M/d/yyyy H:mm", "M/d/yyyy h:mm tt", "M/d/yyyy H:mm:ss", "M/d/yyyy h:mm:ss tt",
                "d MMM yyyy H:mm:ss", "d MMM yyyy h:mm:ss tt"];
            Require(DateTime.TryParseExact(literal, formats, CultureInfo.GetCultureInfo("en-US"),
                DateTimeStyles.AllowWhiteSpaces | DateTimeStyles.NoCurrentDateDefault, out var value) && value.Year >= 100,
                "The date-time literal requires a complete U.S. calendar date.");
            return Constant(FieldType.DateTime, value);
        }

        private Operand AsText(Operand input, bool explicitConversion = false) {
            if (input.Type == FieldType.String) return input;
            // Implicit numeric and calendar text depends on the native field's display mask.
            Require(explicitConversion || input.Type == FieldType.Boolean,
                "Concatenation requires matching scalar operands or an explicit text format.");
            if (input.Type == FieldType.Boolean)
                return Call(FieldType.String, [input], (values, _, _) => (bool)values[0] ? "True" : "False");
            Require(IsDateType(input.Type), "Concatenation requires a scalar value.");
            string format = input.Type switch { FieldType.Date => "d", FieldType.Time => "T", _ => "G" };
            return Call(FieldType.String, [input], (values, scope, _) => ((DateTime)values[0]).ToString(format, scope.GregorianCulture));
        }

        // A formatter may receive an entire predicate. Ignore comparisons inside nested
        // function arguments and array subscripts when selecting the outer production.
        private bool BooleanArgument() {
            int start = _tokenIndex, grouped = 0, level = 0;
            // Parentheses around the argument itself do not hide its comparison.
            for (; TokenAt(start) is { Kind: TokenKind.Symbol, Text: "(" }; start++) grouped++;
            if (TokenAt(start) is { Kind: TokenKind.Word } first && first.Text.ToUpperInvariant() is "IF" or "SELECT") return false;
            for (int i = start; ; i++) {
                var token = TokenAt(i);
                if (token.Kind is TokenKind.End or TokenKind.Separator) return false;
                if (token is { Kind: TokenKind.Symbol, Text: "(" or "[" }) level++;
                else if (token is { Kind: TokenKind.Symbol, Text: ")" or "]" }) {
                    if (level > 0) level--;
                    else if (--grouped < 0) return false;
                } else if (level == 0) {
                    if (token is { Kind: TokenKind.Symbol, Text: "," or ";" }
                        || token.Kind == TokenKind.Word && token.Text.ToUpperInvariant() is "ELSE" or "THEN" or "CASE" or "DEFAULT") return false;
                    if (token is { Kind: TokenKind.Symbol, Text: "=" or "<>" or "<" or ">" or "<=" or ">=" }
                        || token.Kind == TokenKind.Word && token.Text.ToUpperInvariant() is "LIKE" or "IN" or "AND" or "OR" or "NOT" or "XOR" or "EQV" or "IMP")
                        return true;
                }
            }
        }

        private Condition ReadLogical(int depth, int precedence) {
            if (precedence == 3) return ReadDisjunction(depth);
            string operation = precedence switch { 0 => "Imp", 1 => "Eqv", _ => "Xor" };
            var first = ReadLogical(depth, precedence + 1);
            if (!Take(TokenKind.Word, operation)) return first;
            var terms = new List<Condition> { first };
            do {
                terms.Add(ReadLogical(depth, precedence + 1));
            } while (Take(TokenKind.Word, operation));
            return new Condition(terms.Any(term => term.RequiresDetailRows), Evaluate, 1 + terms.Max(term => term.Depth),
                terms.Aggregate(PrintFields.None, (usage, term) => usage | term.PrintUsage));

            bool? Evaluate(ReportScope scope, CancellationToken token) {
                if (first.Evaluate(scope, token) is not bool result) return null;
                for (int i = 1; i < terms.Count; ++i) {
                    token.ThrowIfCancellationRequested();
                    scope.SpendWork(1);
                    if (terms[i].Evaluate(scope, token) is not bool next) return null;
                    result = operation switch { "Xor" => result ^ next, "Eqv" => result == next, _ => !result || next };
                }
                return result;
            }
        }

        private Condition StringPattern(Operand left, Operand right, bool like) {
            Require(left.Type == FieldType.String && right.Type == FieldType.String, "A string match requires two strings.");
            return new Condition(left.RequiresDetailRows || right.RequiresDetailRows, Evaluate, 1 + Math.Max(left.Depth, right.Depth),
                left.PrintUsage | right.PrintUsage, like && left.Definition is { } input && right.Definition is { } mask
                    ? new ReportExpressionDefinition.TextPattern(input, mask) : null);

            bool? Evaluate(ReportScope scope, CancellationToken token) {
                if (left.Value(scope, token) is not string value || right.Value(scope, token) is not string pattern) return null;
                if (like) return CrystalLike.Matches(value, pattern, scope, token);
                scope.SpendWork(1L + (long)value.Length * pattern.Length);
                return pattern.IndexOf(value, StringComparison.Ordinal) >= 0;
            }
        }
    }
}
