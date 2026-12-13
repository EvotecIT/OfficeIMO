using System.Text;
using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private Operand ReadTextFunction(int depth) {
            Require(depth < MaximumSyntaxDepth, "The text function exceeds the formula nesting limit.");
            string function = Read(TokenKind.Word).ToUpperInvariant();
            Expect(TokenKind.Symbol, "(");
            var result = function switch {
                "JOIN" => ReadJoinedList(depth),
                "INSTR" => ReadPosition(depth),
                "SPACE" => ReadSpaces(),
                "DAYOFWEEK" => ReadWeekday(depth),
                "WEEKDAYNAME" => ReadWeekdayText(depth, null),
                "REPLICATESTRING" => ReadRepeatedDayText(depth),
                _ => ReadTextTransform(function, depth)
            };
            Expect(TokenKind.Symbol, ")");
            return result;
        }

        private Operand ReadSpaces() {
            int length = ReadTextCount();
            return new Operand(CrystalSavedFieldType.String, false, (scope, _) => {
                scope.SpendWork(length + 1L);
                return new string(' ', length);
            });
        }

        private Operand TextInput(int depth) {
            var input = ReadValue(depth + 1);
            Require(input.Type == CrystalSavedFieldType.String, "A string argument is required.");
            return input;
        }

        private int ReadTextCount(bool positive = false) {
            int value = ReadInteger();
            Require(value >= (positive ? 1 : 0) && value <= CrystalFormulaTokens.MaximumStringCharacters,
                "The character count or position is outside the supported range.");
            return value;
        }

        private Operand ReadTextTransform(string function, int depth) {
            var input = TextInput(depth);
            switch (function) {
                case "TRIM": return MapText(input, (text, _) => text.Trim(' '));
                case "UPPERCASE": return MapText(input, (text, scope) => text.ToUpper(scope.Culture));
                case "LOWERCASE": return MapText(input, (text, scope) => text.ToLower(scope.Culture));
                case "LEFT":
                case "RIGHT":
                case "MID":
                    Expect(TokenKind.Symbol, ",");
                    int start = 0;
                    if (function == "MID") {
                        start = ReadTextCount(positive: true) - 1;
                        Expect(TokenKind.Symbol, ",");
                    }
                    int length = ReadTextCount();
                    string location = _name;
                    return MapText(input, (text, _) => {
                        if (length == 0) return string.Empty;
                        int offset = function == "RIGHT" ? Math.Max(0, text.Length - length) : Math.Min(start, text.Length);
                        int count = Math.Min(length, text.Length - offset);
                        if (SplitsPair(offset) || SplitsPair(offset + count))
                            throw new ReportException("CRYSTAL_FORMULA_RANGE", location, "A text boundary would split a surrogate pair.");
                        return text.Substring(offset, count);

                        bool SplitsPair(int at) => at > 0 && at < text.Length && char.IsSurrogatePair(text, at - 1);
                    });
                case "REPLACE":
                    Expect(TokenKind.Symbol, ",");
                    string search = ReadSearchText();
                    Expect(TokenKind.Symbol, ",");
                    string replacement = Read(TokenKind.String);
                    string name = _name;
                    return MapText(input, (text, scope) => {
                        scope.SpendWork((long)text.Length * search.Length);
                        if (replacement.Length > search.Length) {
                            int size = text.Length;
                            for (int i = 0; (i = text.IndexOf(search, i, StringComparison.Ordinal)) >= 0; i += search.Length) {
                                size += replacement.Length - search.Length;
                                if (size > CrystalFormulaTokens.MaximumStringCharacters) throw StringTooLong(name);
                            }
                            scope.SpendWork(size);
                        }
                        return text.Replace(search, replacement);
                    });
                default: throw _tokens.Unsupported(_current.Offset, "Unsupported string function.");
            }
        }

        private string ReadSearchText() {
            string search = Read(TokenKind.String);
            Require(search.Length is > 0 and <= 64, "The search requires a non-empty literal of up to 64 characters.");
            return search;
        }

        private Operand MapText(Operand input, Func<string, ReportScope, string> transform) {
            string name = _name;
            return new Operand(CrystalSavedFieldType.String, input.RequiresDetailRows, (scope, token) => {
                token.ThrowIfCancellationRequested();
                if (input.Value(scope, token) is not string text) return null;
                scope.SpendWork(text.Length + 1L);
                string output = transform(text, scope);
                if (output.Length > CrystalFormulaTokens.MaximumStringCharacters) throw StringTooLong(name);
                scope.SpendWork(output.Length);
                return output;
            }, input.Depth + 1, input.PrintUsage);
        }

        private Operand ReadPosition(int depth) {
            int start = 0;
            if (_current.Kind == TokenKind.Integer) {
                start = ReadTextCount(positive: true) - 1;
                Expect(TokenKind.Symbol, ",");
            }
            var input = TextInput(depth);
            Expect(TokenKind.Symbol, ",");
            string search = ReadSearchText();
            return new Operand(CrystalSavedFieldType.Number, input.RequiresDetailRows, (scope, token) => {
                token.ThrowIfCancellationRequested();
                if (input.Value(scope, token) is not string text) return null;
                scope.SpendWork(1L + (long)text.Length * search.Length);
                return start >= text.Length ? 0d : 1d + text.IndexOf(search, start, StringComparison.Ordinal);
            }, input.Depth + 1, input.PrintUsage, IsInteger: true);
        }

        private Operand ReadWeekday(int depth) {
            var input = ReadValue(depth + 1);
            Require(IsDateType(input.Type), "DayOfWeek requires a Date or DateTime operand.");
            return new Operand(CrystalSavedFieldType.Number, input.RequiresDetailRows, (scope, token) =>
                input.Value(scope, token) is DateTime value ? (double)value.DayOfWeek + 1 : null,
                input.Depth + 1, input.PrintUsage, IsInteger: true);
        }

        private Operand ReadRepeatedDayText(int depth) {
            string literal = Read(TokenKind.String);
            Expect(TokenKind.Symbol, ",");
            return ReadWeekdayText(depth, literal);
        }

        private Operand ReadWeekdayText(int depth, string? repeated) {
            // Restrict both consumers to a known one-based weekday, so the repeat count is at most seven.
            Expect(TokenKind.Word, "DayOfWeek");
            Expect(TokenKind.Symbol, "(");
            var day = ReadWeekday(depth + 1);
            Expect(TokenKind.Symbol, ")");
            string name = _name;
            return new Operand(CrystalSavedFieldType.String, day.RequiresDetailRows, (scope, token) => {
                if (day.Value(scope, token) is not double number) return null;
                int count = (int)number;
                if (repeated is null) {
                    string label = scope.Culture.DateTimeFormat.GetDayName((DayOfWeek)(count - 1));
                    if (label.Length > CrystalFormulaTokens.MaximumStringCharacters) throw StringTooLong(name);
                    scope.SpendWork(label.Length + 1L);
                    return label;
                }
                int size = repeated.Length * count;
                if (size > CrystalFormulaTokens.MaximumStringCharacters) throw StringTooLong(name);
                scope.SpendWork(size + 1L);
                var result = new StringBuilder(size);
                for (int i = 0; i < count; i++) result.Append(repeated);
                return result.ToString();
            }, day.Depth + 1, day.PrintUsage);
        }
    }
}
