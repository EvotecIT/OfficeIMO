using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeIMO.Word;

/// <summary>
/// Evaluates the comparison Word's <c>IF</c>, <c>NEXTIF</c> and <c>SKIPIF</c> fields share:
/// <c>expression1 operator expression2</c>. Nested fields must already be replaced by their results.
/// </summary>
/// <remarks>
/// Both expressions are compared as numbers when both are numbers, otherwise as case-sensitive text. For <c>=</c> and
/// <c>&lt;&gt;</c>, a <c>*</c> or <c>?</c> in the second expression matches any run of characters or any single
/// character.
/// </remarks>
internal static class WordConditionalField {
    private static readonly Regex KeywordPattern = new(
        @"^\s*(?<keyword>IF|NEXTIF|SKIPIF)(?=\s|$|"")",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant,
        TimeSpan.FromMilliseconds(100));

    private static readonly string[] Operators = { "=", "<>", "<", "<=", ">", ">=" };

    /// <summary>Returns the upper-case keyword when the instruction is an <c>IF</c>, <c>NEXTIF</c> or <c>SKIPIF</c> field.</summary>
    internal static string? GetKeyword(string? instruction) {
        if (string.IsNullOrEmpty(instruction)) return null;
        Match match = KeywordPattern.Match(instruction);
        return match.Success ? match.Groups["keyword"].Value.ToUpperInvariant() : null;
    }

    /// <summary>Evaluates an <c>IF</c> instruction and returns the selected text with the field's format switches applied.</summary>
    internal static bool TryEvaluateIf(string instruction, out string result, out string message) {
        result = string.Empty;
        if (!TryParse(instruction, "IF", out List<string> arguments, out List<Token> switches, out message)) return false;
        if (arguments.Count > 5) {
            message = "IF field has more than a comparison, a true text and a false text.";
            return false;
        }
        if (!TryCompare(arguments, "IF", out bool holds, out message)) return false;

        int selected = holds ? 3 : 4;
        string text = selected < arguments.Count ? arguments[selected] : string.Empty;
        if (!TryApplySwitches(text, switches, out result, out message)) return false;
        message = holds ? "IF comparison held; the true text was selected." : "IF comparison did not hold; the false text was selected.";
        return true;
    }

    private static readonly Regex PlainNumber = new(@"^\s*[+-]?\d+(\.(\d{1,2}|\d{4,}))?\s*$", RegexOptions.CultureInvariant);

    /// <summary>
    /// Whether an <c>IF</c> comparison comes out the same whatever the regional settings are: of plain numbers, or whether two texts
    /// are the same. Separators of thousands, currencies and dates, and the order of texts, depend on the settings.
    /// </summary>
    internal static bool IsSettled(string instruction) {
        if (!TryParse(instruction, "IF", out List<string> arguments, out _, out _) || arguments.Count < 3) return false;
        string left = arguments[0], right = arguments[2];
        // Numbers that are too large to compare are neither numbers nor texts here.
        if (PlainNumber.IsMatch(left) && PlainNumber.IsMatch(right)) return TryParseNumber(left, out _) && TryParseNumber(right, out _);
        return arguments[1] is "=" or "<>" && (left == right || !StartsNumber(left) || !StartsNumber(right));

        static bool StartsNumber(string text) => text.FirstOrDefault(character => !char.IsWhiteSpace(character) && !char.IsSymbol(character) && character is not ('-' or '(' or '.' or ',')) is var first && char.IsDigit(first);
    }

    /// <summary>Evaluates the comparison of a <c>NEXTIF</c> or <c>SKIPIF</c> instruction.</summary>
    internal static bool TryEvaluateCondition(string instruction, string keyword, out bool holds, out string message) {
        holds = false;
        if (!TryParse(instruction, keyword, out List<string> arguments, out _, out message)) return false;
        if (arguments.Count > 3) {
            message = keyword + " field has text after its comparison.";
            return false;
        }
        return TryCompare(arguments, keyword, out holds, out message);
    }

    private static bool TryParse(string instruction, string keyword, out List<string> arguments, out List<Token> switches, out string message) {
        arguments = new List<string>();
        switches = new List<Token>();
        if (!TryTokenize(instruction, out List<Token> tokens, out message)) return false;
        if (tokens.Count == 0 || tokens[0].Quoted || !string.Equals(tokens[0].Text, keyword, StringComparison.OrdinalIgnoreCase)) {
            message = "Field instruction does not start with " + keyword + ".";
            return false;
        }

        for (int index = 1; index < tokens.Count; index++) {
            Token token = tokens[index];
            if (!token.Quoted && token.Text.Length > 1 && token.Text[0] == '\\') {
                switches.Add(token);
                // A switch such as \* Upper or \# "0.00" takes the next token as its argument.
                if (token.Text.Length == 2 && index + 1 < tokens.Count) switches.Add(tokens[++index]);
                continue;
            }
            if (switches.Count > 0) {
                message = keyword + " field has text after its switches.";
                return false;
            }
            arguments.Add(token.Text);
        }
        return true;
    }

    private static bool TryCompare(IReadOnlyList<string> arguments, string keyword, out bool holds, out string message) {
        holds = false;
        if (arguments.Count < 3) {
            message = keyword + " field needs two expressions separated by a comparison operator.";
            return false;
        }
        string comparison = arguments[1];
        if (Array.IndexOf(Operators, comparison) < 0) {
            message = keyword + " field operator '" + comparison + "' is not one of =, <>, <, <=, > or >=.";
            return false;
        }

        holds = Compare(arguments[0], comparison, arguments[2]);
        message = string.Empty;
        return true;
    }

    internal static bool Compare(string left, string comparison, string right) {
        int order;
        if (TryParseNumber(left, out decimal leftNumber) && TryParseNumber(right, out decimal rightNumber)) {
            order = leftNumber.CompareTo(rightNumber);
        } else if (comparison is "=" or "<>" && right.IndexOfAny(new[] { '*', '?' }) >= 0) {
            bool matches = MatchesWildcard(left, right);
            return comparison == "=" ? matches : !matches;
        } else {
            order = string.CompareOrdinal(left, right);
        }

        return comparison switch {
            "=" => order == 0,
            "<>" => order != 0,
            "<" => order < 0,
            "<=" => order <= 0,
            ">" => order > 0,
            _ => order >= 0
        };
    }

    private static bool TryParseNumber(string text, out decimal number) =>
        decimal.TryParse(text.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out number);

    private static bool MatchesWildcard(string text, string pattern) {
        // Matches * and ? with backtracking over the last *, so the cost stays linear in practice and has no regex limits.
        int textIndex = 0, patternIndex = 0, starIndex = -1, resumeIndex = 0;
        while (textIndex < text.Length) {
            if (patternIndex < pattern.Length && pattern[patternIndex] == '*') {
                starIndex = patternIndex++;
                resumeIndex = textIndex;
            } else if (patternIndex < pattern.Length && (pattern[patternIndex] == '?' || pattern[patternIndex] == text[textIndex])) {
                textIndex++;
                patternIndex++;
            } else if (starIndex >= 0) {
                patternIndex = starIndex + 1;
                textIndex = ++resumeIndex;
            } else {
                return false;
            }
        }
        while (patternIndex < pattern.Length && pattern[patternIndex] == '*') patternIndex++;
        return patternIndex == pattern.Length;
    }

    private static bool TryApplySwitches(string text, IReadOnlyList<Token> switches, out string result, out string message) {
        result = text;
        message = string.Empty;
        var formats = new List<WordFieldFormat>();
        string? numericPicture = null;
        for (int index = 0; index < switches.Count; index++) {
            string name = switches[index].Text;
            string argument = name.Length > 2 ? name.Substring(2) : index + 1 < switches.Count ? switches[++index].Text : string.Empty;
            string kind = name.Substring(0, 2);
            if (kind == @"\*") {
                if (!WordFieldFormatCodec.TryParse(argument.Trim(), out WordFieldFormat format)) {
                    message = @"IF field format switch \* " + argument + " is not recognized.";
                    return false;
                }
                formats.Add(format);
            } else if (kind == @"\#") {
                numericPicture = argument;
            } else {
                message = "IF field switch " + name + " is not evaluated by OfficeIMO.";
                return false;
            }
        }

        if (numericPicture != null && TryParseNumber(result, out decimal number)) {
            if (!WordFieldUpdater.TryFormatFormulaValue(number, numericPicture, out result, out string? diagnostic)) {
                message = diagnostic ?? "IF field numeric picture is outside the deterministic formatting profile.";
                return false;
            }
        }
        if (!WordFieldUpdater.TryApplyReferenceTextFormat(formats, result, out result, out string? unsupported)) {
            message = "IF field text format '" + unsupported + "' is outside the deterministic formatting profile.";
            return false;
        }
        return true;
    }

    private static bool TryTokenize(string instruction, out List<Token> tokens, out string message) {
        tokens = new List<Token>();
        message = string.Empty;
        int index = 0;
        while (index < instruction.Length) {
            char current = instruction[index];
            if (char.IsWhiteSpace(current)) {
                index++;
                continue;
            }

            var text = new StringBuilder();
            if (current == '"') {
                index++;
                bool closed = false;
                while (index < instruction.Length) {
                    char character = instruction[index++];
                    if (character == '\\' && index < instruction.Length && instruction[index] is '"' or '\\') {
                        text.Append(instruction[index++]);
                    } else if (character == '"') {
                        closed = true;
                        break;
                    } else {
                        text.Append(character);
                    }
                }
                if (!closed) {
                    message = "Field instruction has an unterminated quoted text.";
                    return false;
                }
                tokens.Add(new Token(text.ToString(), quoted: true));
                continue;
            }

            while (index < instruction.Length && !char.IsWhiteSpace(instruction[index]) && instruction[index] != '"') {
                text.Append(instruction[index++]);
            }
            tokens.Add(new Token(text.ToString(), quoted: false));
        }
        return true;
    }

    /// <summary>
    /// Builds a field instruction from its literal text and the results of the fields nested in it. A result is
    /// literal text: inside quotes its quotes and backslashes are escaped, and a token that starts with a result is quoted
    /// as one operand, together with the results and literal text that complete it, so a result never reads as field syntax. Quote and escape state carry across literal fragments, which
    /// Word may split over several runs.
    /// </summary>
    internal sealed class InstructionBuilder {
        private readonly StringBuilder _text = new();
        private bool _inQuotes;
        private bool _escapePending;
        private StringBuilder? _operand;

        internal void AppendLiteral(string text) {
            if (text.Length == 0) return;
            if (_operand != null) {
                // Literal text joined to the results stays part of their operand until the token ends.
                int end = 0;
                while (end < text.Length && !char.IsWhiteSpace(text[end]) && text[end] != '"') end++;
                _operand.Append(text, 0, end);
                if (end == text.Length) return;
                FlushOperand();
                text = text.Substring(end);
            }
            foreach (char character in text) {
                if (_escapePending) {
                    _escapePending = false;
                    if (character is '"' or '\\') continue;
                }
                if (_inQuotes && character == '\\') {
                    _escapePending = true;
                } else if (character == '"') {
                    _inQuotes = !_inQuotes;
                }
            }
            _text.Append(text);
        }

        /// <summary>Appends a nested field's result.</summary>
        /// <param name="value">The result text.</param>
        /// <param name="endsToken">Whether the instruction ends or continues with white space after the result.</param>
        internal void AppendResult(string value, bool endsToken) {
            if (_inQuotes) {
                // A backslash just before the result escapes nothing, so it stays a literal backslash.
                if (_escapePending) _text.Append('\\');
                _escapePending = false;
                AppendEscaped(value);
            } else if (_operand != null || _text.Length == 0 || char.IsWhiteSpace(_text[_text.Length - 1])) {
                // Results that start a token are collected until the token ends, then quoted as one operand.
                (_operand ??= new StringBuilder()).Append(value);
                if (endsToken) FlushOperand();
            } else {
                _text.Append(value);
            }
        }

        private void FlushOperand() {
            string operand = _operand!.ToString();
            _operand = null;
            _text.Append('"');
            AppendEscaped(operand);
            _text.Append('"');
        }

        /// <summary>Whether a result followed by this literal, or by nothing, ends its token.</summary>
        internal static bool EndsToken(string? nextLiteral) =>
            nextLiteral == null || nextLiteral.Length == 0 || char.IsWhiteSpace(nextLiteral[0]);

        public override string ToString() {
            if (_operand != null) FlushOperand();
            return _text.ToString();
        }

        private void AppendEscaped(string value) {
            foreach (char character in value) {
                if (character is '"' or '\\') _text.Append('\\');
                _text.Append(character);
            }
        }
    }

    private readonly struct Token {
        internal Token(string text, bool quoted) {
            Text = text;
            Quoted = quoted;
        }

        internal string Text { get; }
        internal bool Quoted { get; }
    }
}
