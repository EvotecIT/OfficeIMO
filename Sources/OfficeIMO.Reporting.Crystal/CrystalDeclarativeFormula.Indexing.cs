using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private Operand ReadPrimary(int depth) {
            Operand source;
            if (_current.Kind == TokenKind.Word && _variables.TryGetValue(_current.Text, out var variable)) {
                Advance();
                _readingBounds?.Add(variable.Slot);
                if (variable.Shape == Shape.Array) {
                    Expect(TokenKind.Symbol, _basicSyntax ? "(" : "[");
                    var index = ReadIndex(depth, MaximumArrayLength);
                    string location = _name;
                    return Call(variable.Type, [variable.Load, index], (values, _, _) => {
                        var items = (object[])values[0];
                        return items[Integer(values[1], 1, items.Length, location) - 1];
                    });
                }
                Require(variable.Shape == Shape.Scalar, "A range requires a range operation.");
                source = variable.Load;
            } else {
                source = ReadScalar(depth);
            }
            if (_basicSyntax || !Take(TokenKind.Symbol, "[")) return source;
            Require(source.Type == FieldType.String, "A text subscript requires a string.");
            var start = ReadValue(depth + 1);
            IntegerArgument(start, 1, MaxCharacters);
            var end = Take(TokenKind.Word, "To") ? ReadValue(depth + 1) : null;
            if (end is not null) IntegerArgument(end, 1, MaxCharacters);
            Expect(TokenKind.Symbol, "]");
            string name = _name;
            return Call(FieldType.String, end is null ? [source, start] : [source, start, end], (values, scope, _) => {
                string text = (string)values[0];
                int first = Integer(values[1], 1, text.Length, name);
                int last = values.Length == 2 ? first : Integer(values[2], first, text.Length, name);
                scope.SpendWork(last - first + 1L);
                return Slice(text, first - 1, last - first + 1, name);
            });
        }

        private Operand ReadIndex(int depth, int maximum) {
            var index = ReadValue(depth + 1);
            IntegerArgument(index, 1, maximum);
            Expect(TokenKind.Symbol, _basicSyntax ? ")" : "]");
            return index;
        }

        private bool IsCollection(Shape shape) =>
            _current.Kind == TokenKind.Word && _variables.TryGetValue(_current.Text, out var variable) && variable.Shape == shape;

        private CollectionValue ReadCollectionVariable() {
            var variable = _variables[_current.Text];
            Advance();
            _readingBounds?.Add(variable.Slot);
            return new CollectionValue(variable.Shape, variable.Load);
        }
    }
}
