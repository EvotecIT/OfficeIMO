using System.Text;
using OfficeIMO.Reporting.Model;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private const int MaximumArrayLength = 1000;

        private bool StartsArray() =>
            _current is { Kind: TokenKind.Symbol, Text: "[" } || AtWord("Array") || AtWord("MakeArray") || AtWord("Split") || AtWord("Filter") || AtWord("GetValueDescriptions") || IsCollection(Shape.Array);

        private CollectionValue ReadArray(int depth) {
            Require(depth < MaximumSyntaxDepth, "The array exceeds the formula nesting limit.");
            if (IsCollection(Shape.Array)) return ReadCollectionVariable();
            if (AtWord("GetValueDescriptions")) return new CollectionValue(Shape.Array, ReadParameterFunction(array: true));
            if (Take(TokenKind.Word, "Split")) return ReadSplit(depth);
            if (Take(TokenKind.Word, "Filter")) return ReadFilter(depth);
            bool bracket = Take(TokenKind.Symbol, "[");
            if (!bracket) {
                Require(Take(TokenKind.Word, "Array") || Take(TokenKind.Word, "MakeArray"), "Expected an array.");
                Expect(TokenKind.Symbol, "(");
            }
            var terms = new List<Operand>();
            do {
                Require(terms.Count < MaximumArrayLength, "The array exceeds the item limit.");
                var term = ReadValue(depth + 1);
                Require(terms.Count == 0 || term.Type == terms[0].Type, "An array must have one element type.");
                terms.Add(term);
            } while (Take(TokenKind.Symbol, ","));
            Expect(TokenKind.Symbol, bracket ? "]" : ")");
            var array = Call(terms[0].Type, terms.ToArray(), (values, scope, _) => {
                foreach (var value in values) if (value is string text) scope.SpendWork(text.Length);
                return values;
            });
            return new CollectionValue(Shape.Array, array);
        }

        private CollectionValue ReadFilter(int depth) {
            Expect(TokenKind.Symbol, "(");
            var input = ReadArray(depth + 1);
            Require(input.Element == FieldType.String, "Filter requires an array of strings.");
            Expect(TokenKind.Symbol, ",");
            var needle = TextInput(depth);
            var include = Take(TokenKind.Symbol, ",") ? ReadBoolean(depth + 1) : Constant(FieldType.Boolean, true);
            var comparison = Take(TokenKind.Symbol, ",") ? ReadValue(depth + 1) : IntegerConstant(0);
            IntegerArgument(comparison, 0, 1);
            Expect(TokenKind.Symbol, ")");
            string name = _name;
            return new CollectionValue(Shape.Array, Call(FieldType.String, [input.Expression, needle, include, comparison],
                (values, scope, token) => {
                    var search = (string)values[1];
                    var mode = Integer(values[3], 0, 1, name) == 0 ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
                    var matches = new List<object>();
                    foreach (string item in (object[])values[0]) {
                        token.ThrowIfCancellationRequested();
                        scope.SpendWork(1L + (long)item.Length * Math.Max(1, search.Length));
                        if ((item.IndexOf(search, mode) >= 0) == (bool)values[2]) matches.Add(item);
                    }
                    return matches.ToArray();
                }));
        }

        private CollectionValue ReadSplit(int depth) {
            Expect(TokenKind.Symbol, "(");
            var arguments = ReadArguments(depth);
            Expect(TokenKind.Symbol, ")");
            Require(arguments.Length is >= 1 and <= 3 && arguments[0].Type == FieldType.String
                && (arguments.Length < 2 || arguments[1].Type == FieldType.String), "Split requires text and an optional delimiter.");
            if (arguments.Length == 3) IntegerArgument(arguments[2], -1, MaximumArrayLength);
            string name = _name;
            return new CollectionValue(Shape.Array, Call(FieldType.String, arguments, (values, scope, token) => {
                string text = (string)values[0];
                string separator = values.Length > 1 ? (string)values[1] : " ";
                int count = values.Length == 3 ? Integer(values[2], -1, MaximumArrayLength, name) : -1;
                if (count < 0) count = MaximumArrayLength + 1;
                if (count == 0) return Array.Empty<object>();
                scope.SpendWork(1L + (long)text.Length * Math.Max(1, separator.Length));
                var parts = new List<object>();
                int start = 0;
                while (separator.Length != 0 && parts.Count + 1 < count) {
                    token.ThrowIfCancellationRequested();
                    int end = text.IndexOf(separator, start, StringComparison.Ordinal);
                    if (end < 0) break;
                    if (parts.Count + 1 == MaximumArrayLength) throw OutOfRange(name);
                    parts.Add(text.Substring(start, end - start));
                    start = end + separator.Length;
                }
                parts.Add(text.Substring(start));
                scope.SpendWork(parts.Count);
                return parts.ToArray();
            }));
        }

        private Operand ReadArrayFunction(string function, int depth) {
            var array = ReadArray(depth);
            string name = _name;
            if (function == "JOIN") {
                Require(array.Element == FieldType.String, "Join requires text elements.");
                var delimiter = Take(TokenKind.Symbol, ",") ? TextInput(depth) : Constant(FieldType.String, " ");
                return Call(FieldType.String, [array.Expression, delimiter], (values, scope, token) => {
                    var items = (object[])values[0];
                    string separator = (string)values[1];
                    var builder = new StringBuilder();
                    for (int i = 0; i < items.Length; ++i) {
                        token.ThrowIfCancellationRequested();
                        string text = (string)items[i];
                        int added = text.Length + (i == 0 ? 0 : separator.Length);
                        if (added > MaxCharacters - builder.Length) throw StringTooLong(name);
                        scope.SpendWork(added + 1L);
                        if (i != 0) builder.Append(separator);
                        builder.Append(text);
                    }
                    return builder.ToString();
                });
            }
            if (function is "UBOUND" or "COUNT" or "DISTINCTCOUNT") {
                return Call(FieldType.Number, [array.Expression], (values, scope, token) => {
                    var items = (object[])values[0];
                    if (function != "DISTINCTCOUNT") return (double)items.Length;
                    var seen = new HashSet<object>();
                    foreach (var item in items) {
                        token.ThrowIfCancellationRequested();
                        scope.SpendWork(item is string text ? text.Length + 1L : 1);
                        seen.Add(item);
                    }
                    return (double)seen.Count;
                }, integer: true);
            }
            Require(array.Element == FieldType.Number, "This array summary requires Number elements.");
            return Call(FieldType.Number, [array.Expression], (values, scope, token) =>
                SummarizeNumbers((object[])values[0], function, scope, token, name));
        }

        private static double SummarizeNumbers(object[] items, string function, ReportScope scope, CancellationToken token, string name) {
            if (items.Length == 0) throw OutOfRange(name);
            double sum = 0, mean = 0, squares = 0, min = double.MaxValue, max = double.MinValue;
            scope.SpendWork(items.Length);
            for (int i = 0; i < items.Length; ++i) {
                token.ThrowIfCancellationRequested();
                double value = (double)items[i];
                min = Math.Min(min, value);
                max = Math.Max(max, value);
                sum += value;
                double change = value - mean;
                mean += change / (i + 1);
                squares += change * (value - mean);
            }
            return function switch {
                "MAXIMUM" => max,
                "MINIMUM" => min,
                "SUM" => sum,
                "AVERAGE" => mean,
                "POPULATIONVARIANCE" => squares / items.Length,
                "POPULATIONSTDDEV" => Math.Sqrt(squares / items.Length),
                "VARIANCE" when items.Length > 1 => squares / (items.Length - 1),
                "STDDEV" when items.Length > 1 => Math.Sqrt(squares / (items.Length - 1)),
                _ => throw OutOfRange(name)
            };
        }
    }
}
