using OfficeIMO.Reporting.Model;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private enum Shape { Scalar, Array, Range }
        private sealed record Interval(object? Lower, bool IncludeLower, object? Upper, bool IncludeUpper);
        private sealed record CollectionValue(Shape Shape, Operand Expression) {
            internal FieldType Element => Expression.Type;
        }

        private bool AtWord(string value) =>
            _current.Kind == TokenKind.Word && _current.Text.Equals(value, StringComparison.OrdinalIgnoreCase);

        private CollectionValue ReadRange(int depth, bool allowText = false) {
            Require(depth < MaximumSyntaxDepth, "The range exceeds the formula nesting limit.");
            if (IsCollection(Shape.Range)) return ReadCollectionVariable();
            if (_current.Kind == TokenKind.Word && CrystalFormulaTokens.IsDateRange(_current.Text)) {
                string function = Read(TokenKind.Word).ToUpperInvariant();
                string location = _name;
                _usesCurrentDate = true;
                return new CollectionValue(Shape.Range, new Operand(FieldType.Date, false,
                    (scope, _) => DateRange(function, PrintInstant(scope).Date, location)));
            }
            bool lower = true, upper = true, includeLower = true, includeUpper = true;
            Operand first;
            Operand? last = null;
            if (AtWord("UpTo") || AtWord("UpTo_") || AtWord("UpFrom") || AtWord("UpFrom_")) {
                lower = AtWord("UpFrom") || AtWord("UpFrom_");
                upper = !lower;
                includeLower = AtWord("UpFrom");
                includeUpper = AtWord("UpTo");
                Advance();
                first = ReadValue(depth + 1);
            } else if (Take(TokenKind.Word, "Is")) {
                string comparison = Read(TokenKind.Symbol);
                Require(comparison is ">" or ">=" or "<" or "<=", "An open range requires a comparison.");
                lower = comparison is ">" or ">=";
                upper = !lower;
                includeLower = comparison == ">=";
                includeUpper = comparison == "<=";
                first = ReadValue(depth + 1);
            } else {
                first = ReadValue(depth + 1);
                bool range = AtWord("To") || AtWord("_To") || AtWord("To_") || AtWord("_To_");
                if (!range && allowText && first.Type == FieldType.String) return new CollectionValue(Shape.Scalar, first);
                Require(range, "A range operator is required.");
                includeLower = AtWord("To") || AtWord("To_");
                includeUpper = AtWord("To") || AtWord("_To");
                Advance();
                last = ReadValue(depth + 1);
                Require(first.Type == last.Type, "Both ends of a range must have the same type.");
            }
            Require(first.Type is FieldType.Number or FieldType.Currency or FieldType.String || IsDateType(first.Type),
                "A range requires numbers, currency, text or dates.");
            return new CollectionValue(Shape.Range, Call(first.Type, last is null ? [first] : [first, last], (values, _, _) =>
                new Interval(lower ? values[0] : null, includeLower, upper ? values[values.Length - 1] : null, includeUpper)));
        }

        private Condition ReadMembership(Operand value, int depth) {
            var set = StartsArray() ? ReadArray(depth) : ReadRange(depth, allowText: value.Type == FieldType.String);
            if (set.Shape == Shape.Scalar) return StringPattern(value, set.Expression, like: false);
            Require(set.Element == value.Type, "The tested value and its collection have different types.");
            var expression = set.Expression;
            return new Condition(value.RequiresDetailRows || expression.RequiresDetailRows, Contains,
                1 + Math.Max(value.Depth, expression.Depth), value.PrintUsage | expression.PrintUsage);

            bool? Contains(ReportScope scope, CancellationToken token) {
                if (value.Value(scope, token) is not { } target || expression.Value(scope, token) is not { } collection)
                    return null;
                if (collection is Interval range) {
                    if (range.Lower is { } low && CompareBound(target, low) < (range.IncludeLower ? 0 : 1)) return false;
                    return range.Upper is not { } high || CompareBound(target, high) <= (range.IncludeUpper ? 0 : -1);
                }
                foreach (var item in (object[])collection) {
                    token.ThrowIfCancellationRequested();
                    if (CompareBound(target, item) == 0) return true;
                }
                return false;

                int CompareBound(object left, object right) {
                    if (left is string text) {
                        scope.SpendWork(Math.Min(text.Length, ((string)right).Length) + 1L);
                        return string.CompareOrdinal(text, (string)right);
                    }
                    scope.SpendWork(1);
                    return ((IComparable)left).CompareTo(right);
                }
            }
        }

        private Operand ReadRangeFunction(string function, int depth) {
            var range = ReadRange(depth);
            bool isLower = function is "GETLOWERBOUND" or "HASLOWERBOUND" or "INCLUDESLOWERBOUND";
            bool get = function is "GETLOWERBOUND" or "GETUPPERBOUND";
            string name = _name;
            return Call(get ? range.Element : FieldType.Boolean, [range.Expression], (values, _, _) => {
                var value = (Interval)values[0];
                var bound = isLower ? value.Lower : value.Upper;
                if (get) return bound ?? (range.Element == FieldType.String ? string.Empty : throw OutOfRange(name));
                if (function is "HASLOWERBOUND" or "HASUPPERBOUND") return bound is not null;
                return isLower ? value.IncludeLower : value.IncludeUpper;
            });
        }

        private static object DefaultValue(FieldType type, string name) => type switch {
            FieldType.Number => 0d, FieldType.String => string.Empty, FieldType.Boolean => false, FieldType.Currency => 0m,
            _ => throw OutOfRange(name)
        };
    }
}
