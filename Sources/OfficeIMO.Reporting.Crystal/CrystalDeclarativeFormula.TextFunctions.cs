using System.Globalization;
using System.Text;
using OfficeIMO.Reporting.Model;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private const int MaxCharacters = CrystalFormulaTokens.MaximumStringCharacters;

        // The Xcelsius functions wrap scalar text. Nested calls compose fragments
        // verbatim. The formula evaluator never parses or dispatches their content.
        private static readonly NumberFormatInfo XmlNumbers = NumberFormatInfo.ReadOnly(
            new NumberFormatInfo { NumberGroupSeparator = string.Empty });

        private Operand XmlFragment(string function, Operand[] inputs) {
            Require(inputs.Length == 1 && (inputs[0].Type is FieldType.Number or FieldType.Currency
                or FieldType.String or FieldType.Boolean || IsDateType(inputs[0].Type)), "Expected a scalar XML value.");
            string name = _name;
            string tag = function switch { "TOXMLCOLUMN" => "column", "TOXMLROW" => "row", _ => "data" };
            return Call(FieldType.String, inputs, (args, _, _) => {
                string text = args[0] switch {
                    string value => value,
                    bool flag => flag ? "True" : "False",
                    DateTime date when date.Year >= 100 => FormatNumber(date.ToOADate(), XmlNumbers, name, 10, null),
                    double or decimal => FormatNumber(args[0], XmlNumbers, name, 10, null),
                    _ => throw OutOfRange(name)
                };
                if (text.Length > MaxCharacters - 5 - 2 * tag.Length) throw StringTooLong(name);
                return "<" + tag + ">" + text + "</" + tag + ">";
            });
        }

        private Operand TextFunction(string function, Operand[] inputs) {
            string name = _name;
            switch (function) {
                case "TOXMLCOLUMN":
                case "TOXMLROW":
                case "TOXMLDATA":
                    return XmlFragment(function, inputs);
                case "LOOKSLIKE":
                    Signature(inputs, FieldType.String, FieldType.String);
                    return Call(FieldType.Boolean, inputs, (args, scope, token) =>
                        CrystalLike.Matches((string)args[0], (string)args[1], scope, token));
                case "PICTURE":
                    Signature(inputs, FieldType.String, FieldType.String);
                    return Call(FieldType.String, inputs, (args, scope, token) =>
                        Picture((string)args[0], (string)args[1], name, scope, token));
                case "EXCHGETID":
                case "EXCHGETPATH":
                case "EXCHGETSITE":
                case "EXCHGETORGANIZATION":
                    Signature(inputs, FieldType.String);
                    return Call(FieldType.String, inputs, (args, scope, token) =>
                        AddressPart(function, (string)args[0], name, scope, token));
                case "SOUNDEX":
                    Signature(inputs, FieldType.String);
                    return MapText(inputs[0], (text, _) => Soundex(text, name));
                case "EXTRACTSTRING":
                    Signature(inputs, FieldType.String, FieldType.String, FieldType.String);
                    return Call(FieldType.String, inputs, (args, scope, _) => {
                        string text = (string)args[0], start = (string)args[1], end = (string)args[2];
                        scope.SpendWork((long)text.Length * (1 + start.Length + end.Length));
                        int offset = text.IndexOf(start, StringComparison.Ordinal);
                        if (offset < 0) return string.Empty;
                        offset += start.Length;
                        int limit = end.Length == 0 ? text.Length : text.IndexOf(end, offset, StringComparison.Ordinal);
                        return text.Substring(offset, (limit < 0 ? text.Length : limit) - offset);
                    });
                case "BYTETOTEXT":
                    Signature(inputs, FieldType.Number);
                    return Call(FieldType.String, inputs, (args, scope, _) => {
                        double size = (double)args[0];
                        if (size < 0 || size != Math.Truncate(size)) throw OutOfRange(name);
                        var (unit, suffix) = size < 1024 ? (1, " bytes") : size < 1048576 ? (1024, "KB") : (1048576, "MB");
                        return Math.Truncate(size / unit).ToString("0", scope.Culture) + suffix;
                    });
                case "STRCMP":
                    Require(inputs.Length is 2 or 3 && inputs[0].Type == FieldType.String && inputs[1].Type == FieldType.String,
                        "StrCmp requires two strings and an optional comparison mode.");
                    if (inputs.Length == 3) IntegerArgument(inputs[2], 0, 1);
                    return Call(FieldType.Number, inputs, (args, scope, _) => {
                        var first = (string)args[0];
                        var second = (string)args[1];
                        scope.SpendWork(1L + first.Length + second.Length);
                        bool insensitive = args.Length == 3 && Integer(args[2], 0, 1, name) == 1;
                        return (double)Math.Sign(string.Compare(first, second, insensitive ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal));
                    }, integer: true);
                case "ROMAN":
                    Require(inputs.Length is 1 or 2, "Roman requires a number and optional style.");
                    IntegerArgument(inputs[0], 0, 3999);
                    if (inputs.Length == 2) IntegerArgument(inputs[1], 0, 4);
                    return Call(FieldType.String, inputs, (args, _, _) => Roman(Integer(args[0], 0, 3999, name),
                        args.Length == 2 ? Integer(args[1], 0, 4, name) : 0));
                case "STRREVERSE":
                    Signature(inputs, FieldType.String);
                    return MapText(inputs[0], (text, _) => {
                        char[] values = text.ToCharArray();
                        Array.Reverse(values);
                        for (int i = 0; i + 1 < values.Length; i++) {
                            if (char.IsLowSurrogate(values[i]) && char.IsHighSurrogate(values[i + 1])) {
                                (values[i], values[i + 1]) = (values[i + 1], values[i]);
                                ++i;
                            }
                        }
                        return new string(values);
                    });
                case "SPACE":
                case "REPLICATESTRING":
                    if (function == "SPACE") Signature(inputs, FieldType.Number);
                    else Signature(inputs, FieldType.String, FieldType.Number);
                    IntegerArgument(inputs[inputs.Length - 1], 0, MaxCharacters);
                    return Call(FieldType.String, inputs, (args, scope, token) => {
                        string text = args.Length == 1 ? " " : (string)args[0];
                        int copies = Integer(args[args.Length - 1], 0, MaxCharacters, name);
                        if ((long)text.Length * copies > MaxCharacters) throw StringTooLong(name);
                        if (text.Length == 0) return string.Empty;
                        scope.SpendWork(copies + (long)text.Length * copies);
                        if (text.Length == 1) return new string(text[0], copies);
                        var output = new StringBuilder(text.Length * copies);
                        for (int i = 0; i < copies; ++i) {
                            token.ThrowIfCancellationRequested();
                            output.Append(text);
                        }
                        return output.ToString();
                    });
                case "CHRW":
                    Signature(inputs, FieldType.Number);
                    IntegerArgument(inputs[0], 0, char.MaxValue);
                    return Call(FieldType.String, inputs, (args, _, _) => {
                        char value = (char)Integer(args[0], 0, char.MaxValue, name);
                        if (char.IsSurrogate(value)) throw OutOfRange(name);
                        return value.ToString();
                    });
                case "ASCW":
                case "LENGTH":
                case "LEN":
                    Signature(inputs, FieldType.String);
                    return Call(FieldType.Number, inputs, (args, _, _) => {
                        string value = (string)args[0];
                        if (function != "ASCW") return (double)value.Length;
                        if (value.Length == 0 || char.IsSurrogate(value[0])) throw OutOfRange(name);
                        return (double)value[0];
                    }, integer: true);
                case "LEFT":
                case "RIGHT":
                case "MID":
                    bool mid = function == "MID";
                    Require(inputs.Length == 2 || mid && inputs.Length == 3, "The substring arguments are incomplete.");
                    Require(inputs[0].Type == FieldType.String, "A substring requires a string.");
                    IntegerArgument(inputs[1], mid ? 1 : 0, MaxCharacters);
                    if (inputs.Length == 3) IntegerArgument(inputs[2], 0, MaxCharacters);
                    return Call(FieldType.String, inputs, (args, scope, _) => {
                        string text = (string)args[0];
                        int index = Integer(args[1], mid ? 1 : 0, MaxCharacters, name);
                        int length = !mid ? index : args.Length == 3 ? Integer(args[2], 0, MaxCharacters, name) : text.Length;
                        if (length == 0) return string.Empty;
                        int start = mid ? Math.Min(index - 1, text.Length) : function == "RIGHT" ? Math.Max(0, text.Length - length) : 0;
                        int count = Math.Min(length, text.Length - start);
                        scope.SpendWork(count + 1L);
                        return Slice(text, start, count, name);
                    });
                case "REPLACE":
                    Signature(inputs, FieldType.String, FieldType.String, FieldType.String);
                    CheckSearch(inputs[1]);
                    return Call(FieldType.String, inputs, (args, scope, token) => {
                        string text = (string)args[0], search = (string)args[1], replacement = (string)args[2];
                        if (search.Length == 0) throw OutOfRange(name);
                        scope.SpendWork((long)text.Length * search.Length);
                        int size = text.Length;
                        if (replacement.Length > search.Length) {
                            for (int i = 0; (i = text.IndexOf(search, i, StringComparison.Ordinal)) >= 0; i += search.Length) {
                                token.ThrowIfCancellationRequested();
                                size += replacement.Length - search.Length;
                                if (size > MaxCharacters) throw StringTooLong(name);
                            }
                        }
                        scope.SpendWork(size);
                        return text.Replace(search, replacement);
                    });
                case "INSTR":
                case "INSTRREV":
                    bool reverse = function == "INSTRREV";
                    bool start = inputs.Length == 3;
                    if (!start) Signature(inputs, FieldType.String, FieldType.String);
                    else if (reverse) Signature(inputs, FieldType.String, FieldType.String, FieldType.Number);
                    else Signature(inputs, FieldType.Number, FieldType.String, FieldType.String);
                    if (start) IntegerArgument(inputs[reverse ? 2 : 0], 1, MaxCharacters);
                    int first = start && !reverse ? 1 : 0;
                    CheckSearch(inputs[first + 1]);
                    return Call(FieldType.Number, inputs, (args, scope, _) => {
                        string text = (string)args[first], search = (string)args[first + 1];
                        if (search.Length == 0) throw OutOfRange(name);
                        scope.SpendWork(1L + (long)text.Length * search.Length);
                        int offset = start ? Integer(args[reverse ? 2 : 0], 1, MaxCharacters, name) - 1
                            : reverse ? text.Length - 1 : 0;
                        if (offset >= text.Length || offset < 0) return 0d;
                        return 1d + (reverse ? text.LastIndexOf(search, offset, StringComparison.Ordinal)
                            : text.IndexOf(search, offset, StringComparison.Ordinal));
                    }, integer: true);
                default:
                    Signature(inputs, FieldType.String);
                    return function switch {
                        "TRIM" => MapText(inputs[0], (text, _) => text.Trim(' ')),
                        "LTRIM" or "TRIMLEFT" => MapText(inputs[0], (text, _) => text.TrimStart(' ')),
                        "RTRIM" or "TRIMRIGHT" => MapText(inputs[0], (text, _) => text.TrimEnd(' ')),
                        "UCASE" or "UPPERCASE" => MapText(inputs[0], (text, scope) => text.ToUpper(scope.Culture)),
                        "LCASE" or "LOWERCASE" => MapText(inputs[0], (text, scope) => text.ToLower(scope.Culture)),
                        "PROPERCASE" => MapText(inputs[0], (text, scope) => scope.Culture.TextInfo.ToTitleCase(text.ToLower(scope.Culture))),
                        _ => throw _tokens.Unsupported(_current.Offset, "Unsupported string function.")
                    };
            }

            void CheckSearch(Operand search) =>
                Require(search.Definition is not ReportExpressionDefinition.Literal { Text.Length: 0 },
                    "A nonempty search string is required.");
        }

        private static string Picture(string text, string mask, string name, ReportScope scope, CancellationToken token) {
            scope.SpendWork(1L + mask.Length + text.Length);
            var result = mask.ToCharArray();
            int position = 0;
            for (int i = 0; i < result.Length; ++i) {
                token.ThrowIfCancellationRequested();
                if (result[i] is not ('x' or 'X')) continue;
                if (position == text.Length) result[i] = ' ';
                else {
                    if (char.IsSurrogate(text[position])) throw OutOfRange(name);
                    result[i] = text[position++];
                }
            }
            if (position != text.Length) throw OutOfRange(name);
            return new string(result);
        }

        private static string Soundex(string text, string name) {
            // The six consonant classes are defined for the English alphabet.
            // Avoid silently collapsing other scripts onto unrelated names.
            if (text.Length == 0 || text.Any(value => value is not (>= 'a' and <= 'z' or >= 'A' and <= 'Z')))
                throw OutOfRange(name);
            char[] code = [char.ToUpperInvariant(text[0]), '0', '0', '0'];
            char prior = Class(code[0]);
            for (int i = 1, position = 1; i < text.Length && position < code.Length; ++i) {
                char letter = char.ToUpperInvariant(text[i]);
                if (letter is 'H' or 'W') continue;
                char group = Class(letter);
                if (group != '0' && group != prior) code[position++] = group;
                prior = group;
            }
            return new string(code);

            static char Class(char letter) => letter switch {
                'B' or 'F' or 'P' or 'V' => '1',
                'C' or 'G' or 'J' or 'K' or 'Q' or 'S' or 'X' or 'Z' => '2',
                'D' or 'T' => '3', 'L' => '4', 'M' or 'N' => '5', 'R' => '6',
                _ => '0'
            };
        }

        private static string Roman(int number, int form) {
            const string symbols = "MDCLXVI";
            int[] amounts = [1000, 500, 100, 50, 10, 5, 1];
            var result = new StringBuilder();
            for (int i = 0; i < amounts.Length && number > 0; ++i) {
                while (number >= amounts[i]) {
                    result.Append(symbols[i]);
                    number -= amounts[i];
                }
                int lower = i + (i % 2 == 0 ? 2 : 1);
                if (lower >= amounts.Length || number < amounts[i] - amounts[lower]) continue;
                // More concise styles allow a smaller symbol before this denomination.
                for (int j = 0; j < form && lower + 1 < amounts.Length && number >= amounts[i] - amounts[lower + 1]; j++) lower++;
                result.Append(symbols[lower]).Append(symbols[i]);
                number -= amounts[i] - amounts[lower];
            }
            return result.ToString();
        }

        private static string Slice(string text, int start, int count, string location) {
            if (SplitsPair(start) || SplitsPair(start + count))
                throw new ReportException("CRYSTAL_FORMULA_RANGE", location, "A text boundary would split a surrogate pair.");
            return text.Substring(start, count);

            bool SplitsPair(int at) => at > 0 && at < text.Length && char.IsSurrogatePair(text, at - 1);
        }

        private Operand TextInput(int depth) {
            var input = ReadValue(depth + 1);
            Require(input.Type == CrystalSavedFieldType.String, "A string argument is required.");
            return input;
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
    }
}
