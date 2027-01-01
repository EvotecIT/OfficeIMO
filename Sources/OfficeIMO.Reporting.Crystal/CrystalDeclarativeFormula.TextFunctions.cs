using System.Text;
using OfficeIMO.Reporting.Model;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private const int MaxCharacters = CrystalFormulaTokens.MaximumStringCharacters;

        private Operand TextFunction(string function, Operand[] inputs) {
            string name = _name;
            switch (function) {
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

        private int ReadTextCount(bool positive = false) {
            int value = ReadInteger();
            Require(value >= (positive ? 1 : 0) && value <= CrystalFormulaTokens.MaximumStringCharacters,
                "The character count or position is outside the supported range.");
            return value;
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
