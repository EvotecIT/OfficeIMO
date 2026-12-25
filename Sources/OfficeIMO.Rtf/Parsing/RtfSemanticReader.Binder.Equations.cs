using OfficeIMO.Rtf.Syntax;

namespace OfficeIMO.Rtf;

internal static partial class RtfSemanticReader {
    private sealed partial class Binder {
        private const int MaximumEquationDepth = 64;

        /// <summary>Adds the words of an equation on one line, such as <c>x=(a+b)/c</c>. The model has no equation of its own.</summary>
        private bool TryAppendMath(RtfGroup group, CharacterState state) {
            string text = ReadMath(group, state, 0).Trim();
            if (text.Length == 0) return false;
            AppendText(text, state.Clone());
            RecordUnboundDestination(group);
            return true;
        }

        private string ReadMath(RtfGroup group, CharacterState state, int depth) {
            if (depth > MaximumEquationDepth) return CollectPlainText(group, state.AnsiCodePage, state.UnicodeSkipCount);
            if (group.Children.OfType<RtfControlWord>().FirstOrDefault(static control => control.Name == "uc") is { Parameter: >= 0 } fallback) {
                state = state.Clone();
                state.UnicodeSkipCount = fallback.Parameter.Value;
            }
            string Part(string name) => group.Children.OfType<RtfGroup>().FirstOrDefault(child => child.Destination == name) is { } part
                ? ReadMath(part, state, depth + 1).Trim() : string.Empty;
            string[] Parts(string name) => group.Children.OfType<RtfGroup>().Where(child => child.Destination == name)
                .Select(part => ReadMath(part, state, depth + 1).Trim()).ToArray();
            string? Property(string name) => group.Children.OfType<RtfGroup>().FirstOrDefault(child => child.Destination == group.Destination + "Pr")?
                .Children.OfType<RtfGroup>().FirstOrDefault(child => child.Destination == name) is { } property
                ? CollectPlainText(property, state.AnsiCodePage, state.UnicodeSkipCount).Trim() : null;

            switch (group.Destination) {
                case "mf": return Operand(Part("mnum")) + "/" + Operand(Part("mden"));
                case "msSup": return Operand(Part("me")) + Script("^", Part("msup"));
                case "msSub": return Operand(Part("me")) + Script("_", Part("msub"));
                case "msSubSup": return Operand(Part("me")) + Script("_", Part("msub")) + Script("^", Part("msup"));
                case "msPre": return Script("_", Part("msub")) + Script("^", Part("msup")) + Part("me");
                case "mrad": return Part("mdeg") + "√" + Operand(Part("me"));
                case "mnary": return (Property("mchr") ?? "∫") + Script("_", Part("msub")) + Script("^", Part("msup")) + " " + Part("me");
                case "md": return (Property("mbegChr") ?? "(") + string.Join(Property("msepChr") ?? "|", Parts("me")) + (Property("mendChr") ?? ")");
                case "mfunc": return Part("mfName") + " " + Part("me");
                case "mlimLow": return Part("me") + Script("_", Part("mlim"));
                case "mlimUpp": return Part("me") + Script("^", Part("mlim"));
                case "mm": return string.Join("; ", Parts("mmr"));
                case "mmr": return string.Join(", ", Parts("me"));
                case "meqArr": return string.Join("; ", Parts("me").Select(static row => row.Replace("&", string.Empty)));
            }

            var builder = new StringBuilder();
            var textState = new PlainTextState { AnsiCodePage = state.AnsiCodePage, UnicodeSkipCount = state.UnicodeSkipCount };
            foreach (RtfNode node in group.Children) {
                if (node is not RtfGroup child) {
                    CollectPlainText(node, builder, textState, state.AnsiCodePage);
                    continue;
                }
                textState.SkipCharacters = 0;
                string name = child.Destination ?? string.Empty;
                // Properties and the picture for programs without equations hold no text of the equation.
                if (name.EndsWith("Pr", StringComparison.Ordinal) || name == "mmathPict" || !name.StartsWith("m", StringComparison.Ordinal) && RtfDestinationRegistry.IsIgnorableDestinationGroup(child)) continue;
                string text = ReadMath(child, state, depth + 1);
                if (name == "moMath" && text.Length > 0 && builder.Length > 0) builder.Append(' ');
                builder.Append(text);
            }
            FlushPendingSurrogate(builder, textState);
            return builder.ToString();
        }

        private static string Script(string mark, string text) => text.Length == 0 ? string.Empty : mark + Operand(text);

        /// <summary>Puts brackets around anything longer than one name or number.</summary>
        private static string Operand(string text) =>
            text.All(static character => char.IsLetterOrDigit(character) || character is '.' or ',' || char.IsSurrogate(character)) || IsBracketed(text) ? text : "(" + text + ")";

        private static bool IsBracketed(string text) {
            if (text.Length < 2 || text[0] != '(' || text[text.Length - 1] != ')') return false;
            int open = 0;
            for (int index = 0; index < text.Length - 1; index++) {
                if (text[index] == '(') open++;
                else if (text[index] == ')' && --open == 0) return false;
            }
            return true;
        }

        /// <summary>Reads the words an EQ field draws. Word computes them, so the file often holds no result.</summary>
        private static string ReadEquationField(string instruction) {
            string code = instruction.Trim();
            return ReadEquationCode(code.StartsWith("EQ", StringComparison.OrdinalIgnoreCase) ? code.Substring(2) : code, 0).Trim();
        }

        private static string ReadEquationCode(string code, int depth) {
            if (depth > MaximumEquationDepth) return code;
            var builder = new StringBuilder();
            int position = 0;
            while (position < code.Length) {
                char character = code[position++];
                if (character != '\\' || position == code.Length) {
                    builder.Append(character);
                    continue;
                }
                if (code[position] == '*') {
                    // A formatting switch such as \* hps10 or \* "Font:Arial".
                    position = SkipSpaces(code, position + 1);
                    int end = position < code.Length && code[position] == '"' ? code.IndexOf('"', position + 1) + 1 : code.IndexOf(' ', position);
                    position = end <= 0 ? code.Length : SkipSpaces(code, end);
                    continue;
                }
                if (!IsAsciiLetter(code[position])) {
                    builder.Append(code[position++]);
                    continue;
                }

                string command = ReadName(code, ref position);
                var options = new List<string>();
                string open = "(", close = ")";
                while (true) {
                    while (position < code.Length && (code[position] == ' ' || code[position] == '-' || char.IsDigit(code[position]))) position++;
                    if (position + 1 >= code.Length || code[position] != '\\') break;
                    position++;
                    string option = ReadName(code, ref position);
                    options.Add(option);
                    if (command == "b" && option is "lc" or "rc" or "bc" && position + 1 < code.Length && code[position] == '\\') {
                        string mark = code[position + 1].ToString();
                        position += 2;
                        if (option != "rc") open = mark;
                        if (option == "rc") close = mark;
                        else if (option == "bc") close = mark switch { "{" => "}", "[" => "]", "(" => ")", "<" => ">", _ => mark };
                    } else if (option is "fc" or "vc" && position + 1 < code.Length && code[position] == '\\') {
                        options[options.Count - 1] = "symbol" + code[position + 1];
                        position += 2;
                    }
                }
                if (position >= code.Length || code[position] != '(') continue;
                string[] parts = ReadArguments(code, ref position);
                string[] values = parts.Select(part => ReadEquationCode(part, depth + 1).Trim()).ToArray();
                switch (command) {
                    case "f" when values.Length == 2:
                        builder.Append(Operand(values[0])).Append('/').Append(Operand(values[1]));
                        break;
                    case "r":
                        builder.Append(values.Length > 1 ? values[0] : string.Empty).Append('√').Append(Operand(values[values.Length - 1]));
                        break;
                    case "b":
                        if (options.Count > 0 && !options.Contains("lc") && !options.Contains("bc")) open = string.Empty;
                        if (options.Count > 0 && !options.Contains("rc") && !options.Contains("bc")) close = string.Empty;
                        builder.Append(open).Append(string.Join(", ", values)).Append(close);
                        break;
                    case "i" when values.Length == 3:
                        string? symbol = options.FirstOrDefault(static option => option.StartsWith("symbol", StringComparison.Ordinal))?.Substring(6);
                        builder.Append(symbol ?? (options.Contains("su") ? "∑" : options.Contains("pr") ? "∏" : "∫"))
                            .Append(Script("_", values[0])).Append(Script("^", values[1])).Append(' ').Append(values[2]);
                        break;
                    case "o" when values.Length == 2 && parts[0].TrimStart().StartsWith("\\s\\up", StringComparison.OrdinalIgnoreCase):
                        // Word writes a phonetic guide as small raised text over its base text.
                        builder.Append(values[1]).Append('(').Append(values[0]).Append(')');
                        break;
                    case "o" or "s" or "x":
                        builder.Append(string.Concat(values));
                        break;
                    default:
                        builder.Append(string.Join(", ", values.Where(static value => value.Length > 0)));
                        break;
                }
            }
            return builder.ToString();
        }

        private static string[] ReadArguments(string code, ref int position) {
            int start = ++position, level = 0;
            var commas = new List<int>();
            var semicolons = new List<int>();
            for (; position < code.Length; position++) {
                char character = code[position];
                if (character == '\\') position++;
                else if (character == '(') level++;
                else if (character == ')' && level-- == 0) break;
                else if (level == 0 && character == ',') commas.Add(position);
                else if (level == 0 && character == ';') semicolons.Add(position);
            }
            int end = Math.Min(position++, code.Length);
            position = Math.Min(position, code.Length);
            // The list separator depends on the language: where it is a semicolon, a comma marks decimals.
            var parts = new List<string>();
            foreach (int separator in semicolons.Count > 0 ? semicolons : commas) {
                parts.Add(code.Substring(start, separator - start));
                start = separator + 1;
            }
            parts.Add(code.Substring(start, end - start));
            return parts.ToArray();
        }

        private static string ReadName(string code, ref int position) {
            int start = position;
            while (position < code.Length && IsAsciiLetter(code[position])) position++;
            return code.Substring(start, position - start).ToLowerInvariant();
        }

        private static int SkipSpaces(string code, int position) {
            while (position < code.Length && code[position] == ' ') position++;
            return position;
        }

        private static bool IsAsciiLetter(char value) => value is >= 'a' and <= 'z' or >= 'A' and <= 'Z';
    }
}
