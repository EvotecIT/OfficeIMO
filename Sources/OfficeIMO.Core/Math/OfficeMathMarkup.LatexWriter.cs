using System.Globalization;
using System.Text;

namespace OfficeIMO.Drawing;

public static partial class OfficeMathMarkup {
    // The letters of the mathematical alphabets, with the command and the plain letter that produce them.
    private static readonly Dictionary<string, (string Command, char Letter)> LatexAlphabets = CreateLatexAlphabets();
    private static readonly Dictionary<string, char> SlantedLetters =
        "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz".ToDictionary(letter => OfficeMathTextTransform.MathAuto(letter.ToString()), StringComparer.Ordinal);

    /// <summary>Serializes an expression as portable LaTeX math source.</summary>
    public static string ToLatex(OfficeMathExpression expression) {
        ArgumentNullException.ThrowIfNull(expression);
        var builder = new StringBuilder();
        AppendLatex(builder, expression);
        return builder.ToString();
    }

    /// <summary>The neighbors of one color share it. An operator at the edge stays outside, because it is spaced by what stands beside it, and a fence grows with the whole row.</summary>
    internal static OfficeMathExpression GroupColors(IReadOnlyList<OfficeMathExpression> items) {
        var row = new List<OfficeMathExpression>(items.Count);
        for (int start = 0, end; start < items.Count; start = end) {
            OfficeColor? color = items[start].Color;
            for (end = start + 1; end < items.Count && items[end].Color == color;) end++;
            int first = start, last = end;
            if (start > 0 || end < items.Count) {
                while (first < last && IsEdge(items[first])) first++;
                while (first < last && IsEdge(items[last - 1])) last--;
            }
            if (color == null || last - first < 2 || (start > 0 || end < items.Count) && items.Skip(first).Take(last - first).Any(IsFence)) (first, last) = (end, end);
            for (int index = start; index < first; index++) row.Add(items[index]);
            if (first < last) row.Add(OfficeMath.Row(items.Skip(first).Take(last - first).Select(item => item.WithColor(null)).ToArray()).WithColor(color));
            for (int index = last; index < end; index++) row.Add(items[index]);
        }
        return CollapseRow(row);

        static bool IsFence(OfficeMathExpression item) {
            if (item.Kind is OfficeMathKind.Superscript or OfficeMathKind.Subscript or OfficeMathKind.SubSuperscript) item = item.Children[0];
            return item.Kind == OfficeMathKind.Operator && item.Stretchy != false && LatexParser.IsDelimiter(item.Text!);
        }

        static bool IsEdge(OfficeMathExpression item) {
            while (item.Kind is OfficeMathKind.UpperLimit or OfficeMathKind.LowerLimit) item = item.Children[0];
            // A sign beside nothing but spaces is spaced as the first or last one.
            return item.Kind is OfficeMathKind.Operator or OfficeMathKind.Text or OfficeMathKind.Phantom;
        }
    }

    private static void AppendLatex(StringBuilder builder, OfficeMathExpression expression, bool sign = false) {
        // Braces take the space of a sign away. The bar of an absolute value has none, and neither has the sign of a number.
        if (!sign && expression.Kind == OfficeMathKind.Operator && expression.LayoutHint == OfficeMathLayoutHint.Unspaced &&
            (expression.Text != "|" || expression.Stretchy != false)) {
            builder.Append('{');
            AppendLatex(builder, expression, sign: true);
            builder.Append('}');
            return;
        }
        if (expression.Color is { } color) {
            builder.Append("\\textcolor[HTML]{").Append(color.ToRgbHex()).Append("}{");
            AppendLatexNode(builder, expression);
            builder.Append('}');
        } else {
            AppendLatexNode(builder, expression);
        }
    }

    private static void AppendLatexNode(StringBuilder builder, OfficeMathExpression expression) {
        IReadOnlyList<OfficeMathExpression> children = expression.Children;
        switch (expression.Kind) {
            case OfficeMathKind.Text: AppendLatexText(builder, expression.Text ?? string.Empty); break;
            case OfficeMathKind.Identifier: AppendLatexIdentifier(builder, expression); break;
            case OfficeMathKind.Number:
                string number = expression.Text ?? string.Empty;
                if (IsSafeLatexNumber(number)) builder.Append(number);
                else if (!TryAppendAlphabet(builder, number, digits: true)) AppendStyledLatexToken(builder, "mathrm", number);
                break;
            case OfficeMathKind.Operator: AppendLatexOperator(builder, expression); break;
            case OfficeMathKind.Row:
                bool first = true;
                OfficeMathExpression? before = null;
                foreach (OfficeMathExpression child in FlatRow(children)) {
                    if (!first) builder.Append(' ');
                    // In a group of its own, a function keeps the spacing the row already states.
                    if (child.Kind == OfficeMathKind.Function && !first) AppendLatexGroup(builder, child);
                    else AppendLatex(builder, child, sign: before != null && child.Text is "+" or "-" or "\u2212" or "\u00B1" or "\u2213" && LatexParser.TakesSign(before));
                    first = false;
                    if (child.Kind != OfficeMathKind.Text || LatexSpace(child.Text!) == null) before = child;
                }
                break;
            case OfficeMathKind.Fraction:
                AppendLatexCommand(builder, expression.LayoutHint == OfficeMathLayoutHint.NoBar ? "\\genfrac{}{}{0pt}{}" : "\\frac", children[0], children[1]);
                break;
            case OfficeMathKind.SlashedFraction:
                builder.Append("\\left."); AppendLatex(builder, children[0]); builder.Append("\\middle/"); AppendLatex(builder, children[1]); builder.Append("\\right."); break;
            case OfficeMathKind.Radical:
                builder.Append("\\sqrt");
                if (children.Count == 2) AppendLatexOption(builder, children[1]);
                AppendLatexGroup(builder, children[0]);
                break;
            case OfficeMathKind.Superscript:
                AppendLatexBase(builder, children[0]);
                AppendLatexSuperscript(builder, children[1]);
                break;
            case OfficeMathKind.Subscript:
                AppendLatexBase(builder, children[0]); builder.Append('_'); AppendLatexGroup(builder, children[1]); break;
            case OfficeMathKind.SubSuperscript:
                // Scripts without a base would become the left scripts of what follows them.
                bool bare = children[0].Kind == OfficeMathKind.Text && children[0].Text!.Length == 0;
                if (bare) builder.Append('{');
                AppendLatexBase(builder, children[0]); builder.Append('_'); AppendLatexGroup(builder, children[1]);
                AppendLatexSuperscript(builder, children[2]);
                if (bare) builder.Append('}');
                break;
            case OfficeMathKind.LeftSubSuperscript:
                builder.Append("{}_"); AppendLatexGroup(builder, children[1]); builder.Append('^'); AppendLatexGroup(builder, children[2]); AppendLatexGroup(builder, children[0]); break;
            case OfficeMathKind.LowerLimit:
            case OfficeMathKind.UpperLimit:
                if (!TryAppendLatexArrow(builder, expression)) {
                    AppendLatexCommand(builder, expression.Kind == OfficeMathKind.LowerLimit ? "\\underset" : "\\overset", children[1], children[0]);
                }
                break;
            case OfficeMathKind.Delimited: AppendLatexDelimited(builder, expression); break;
            case OfficeMathKind.DelimiterList:
                builder.Append("\\left").Append(DelimiterToLatex(expression.Character ?? "("));
                for (int index = 0; index < children.Count; index++) {
                    string separator = expression.SeparatorCharacter ?? ",";
                    if (index > 0 && LatexParser.IsDelimiter(separator)) builder.Append("\\middle").Append(DelimiterToLatex(separator));
                    else if (index > 0 && separator.Length > 0) AppendStyledLatexToken(builder, "mathpunct", separator);
                    else if (index > 0) builder.Append("\\mathpunct{}");
                    AppendLatex(builder, children[index]);
                }
                builder.Append("\\right").Append(DelimiterToLatex(expression.SecondaryCharacter ?? ")"));
                break;
            case OfficeMathKind.Function:
                string functionName = expression.Text ?? string.Empty;
                if (LatexParser.IsKnownFunctionName(functionName)) builder.Append('\\').Append(functionName);
                else AppendStyledLatexToken(builder, "operatorname", functionName);
                builder.Append("\\left("); AppendLatex(builder, children[0]); builder.Append("\\right)");
                break;
            case OfficeMathKind.Nary:
                string character = expression.Character ?? "∑";
                bool limits = expression.NaryLowerLimit != null || expression.NaryUpperLimit != null;
                bool side = expression.LayoutHint == OfficeMathLayoutHint.SideLimits;
                bool large = OfficeMathSymbols.IsLargeOperator(character);
                builder.Append(large ? SymbolToLatex(character) : "\\mathop{" + SymbolToLatex(character) + "}");
                // Integrals set their limits beside the sign unless they are told otherwise, other operators below and above it.
                if (limits && side != OfficeMathSymbols.IsIntegral(character)) builder.Append(side ? "\\nolimits" : "\\limits");
                if (expression.NaryLowerLimit != null) { builder.Append('_'); AppendLatexGroup(builder, expression.NaryLowerLimit); }
                if (expression.NaryUpperLimit != null) { builder.Append('^'); AppendLatexGroup(builder, expression.NaryUpperLimit); }
                builder.Append(' ');
                AppendLatexGroup(builder, children[0]);
                break;
            case OfficeMathKind.Matrix when expression.ColumnAlignment == null: AppendLatexGrid(builder, expression, "bmatrix"); break;
            case OfficeMathKind.Matrix when expression.ColumnAlignment!.All(letter => letter == 'c'): AppendLatexGrid(builder, expression, "matrix"); break;
            case OfficeMathKind.Matrix: AppendLatexGrid(builder, expression, "array", "{" + expression.ColumnAlignment + "}"); break;
            case OfficeMathKind.EquationArray: AppendLatexGrid(builder, expression, "aligned"); break;
            case OfficeMathKind.Accent:
                string accent = expression.Character ?? "^";
                string? command = null;
                foreach (KeyValuePair<string, (string Character, bool Wide)> candidate in LatexParser.Accents) {
                    if (candidate.Value.Character != accent) continue;
                    OfficeMathExpression node = LatexParser.AccentNode(children[0], accent, candidate.Value.Wide);
                    if (node.Stretchy == expression.Stretchy && node.LayoutHint == expression.LayoutHint) { command = candidate.Key; break; }
                }
                if (command != null) AppendLatexCommand(builder, "\\" + command, children[0]);
                else {
                    // \mathord tells the accent from text that stands over a base.
                    builder.Append(expression.LayoutHint == OfficeMathLayoutHint.AccentBelow ? "\\underset{" : "\\stackrel{");
                    AppendStyledLatexToken(builder, "mathord", accent);
                    builder.Append('}');
                    AppendLatexGroup(builder, children[0]);
                }
                break;
            case OfficeMathKind.Overbar: AppendLatexCommand(builder, "\\overline", children[0]); break;
            case OfficeMathKind.Underbar: AppendLatexCommand(builder, "\\underline", children[0]); break;
            case OfficeMathKind.Box: AppendLatexCommand(builder, "\\boxed", children[0]); break;
            case OfficeMathKind.Phantom: AppendLatexCommand(builder, "\\phantom", children[0]); break;
            case OfficeMathKind.Stack:
            case OfficeMathKind.StretchStack:
                bool stretch = expression.Kind == OfficeMathKind.StretchStack;
                builder.Append(stretch ? "\\substack{" : "\\begin{gathered}");
                for (int index = 0; index < children.Count; index++) {
                    if (index > 0) builder.Append("\\\\");
                    AppendLatexCell(builder, children[index]);
                }
                builder.Append(stretch ? "}" : "\\end{gathered}");
                break;
        }
    }

    private static IEnumerable<OfficeMathExpression> FlatRow(IEnumerable<OfficeMathExpression> children) =>
        children.SelectMany(child => child.Kind == OfficeMathKind.Row && child.Color == null ? FlatRow(child.Children) : new[] { child });

    private static void AppendLatexGroup(StringBuilder builder, OfficeMathExpression expression) {
        builder.Append('{'); AppendLatex(builder, expression); builder.Append('}');
    }

    private static void AppendLatexCommand(StringBuilder builder, string command, params OfficeMathExpression[] operands) {
        builder.Append(command);
        foreach (OfficeMathExpression operand in operands) AppendLatexGroup(builder, operand);
    }

    private static void AppendLatexOption(StringBuilder builder, OfficeMathExpression expression) {
        string option = ToLatex(expression);
        // Braces keep a bracket inside the option from ending it.
        bool braces = option.IndexOf(']') >= 0;
        builder.Append(braces ? "[{" : "[").Append(option).Append(braces ? "}]" : "]");
    }

    private static void AppendLatexBase(StringBuilder builder, OfficeMathExpression expression) {
        // Without braces a script would join the scripts, limits or content of these bases.
        bool group = expression.Kind is OfficeMathKind.Row or OfficeMathKind.Fraction or OfficeMathKind.Superscript or OfficeMathKind.Subscript
            or OfficeMathKind.SubSuperscript or OfficeMathKind.LeftSubSuperscript or OfficeMathKind.Nary or OfficeMathKind.Accent
            || expression.Kind == OfficeMathKind.Text && expression.Text!.Length == 0;
        if (group && expression.Kind == OfficeMathKind.Text) builder.Append("{}");
        else if (group) AppendLatexGroup(builder, expression);
        else AppendLatex(builder, expression);
    }

    private static void AppendLatexSuperscript(StringBuilder builder, OfficeMathExpression script) {
        int primes = script.Kind == OfficeMathKind.Operator && script.LayoutHint == OfficeMathLayoutHint.None && script.Color == null && script.Text!.Length == 1 ? "′″‴⁗".IndexOf(script.Text[0]) + 1 : 0;
        if (primes > 0) {
            builder.Append('\'', primes);
        } else {
            builder.Append('^');
            AppendLatexGroup(builder, script);
        }
    }

    private static void AppendLatexIdentifier(StringBuilder builder, OfficeMathExpression expression) {
        string text = expression.Text ?? string.Empty;
        bool upright = expression.LayoutHint == OfficeMathLayoutHint.Upright;
        bool latin = text.Length > 0 && text.All(letter => letter is >= 'a' and <= 'z' or >= 'A' and <= 'Z');
        if (OfficeMathSymbols.TryGetValue(text, out string command, out OfficeMathSymbolClass kind) && command.Length > 0 &&
            kind is OfficeMathSymbolClass.Ordinary or OfficeMathSymbolClass.Upright) {
            if (upright == (kind == OfficeMathSymbolClass.Upright)) builder.Append('\\').Append(command);
            else builder.Append(upright ? "\\mathrm{\\" : "\\mathit{\\").Append(command).Append('}');
        } else if (upright && latin) {
            builder.Append("\\mathrm{").Append(text).Append('}');
        } else if (upright) {
            builder.Append('{');
            AppendStyledLatexToken(builder, "operatorname", text);
            builder.Append('}');
        } else if (text.Length == 1 && char.IsLetter(text[0]) && !LatexAlphabets.ContainsKey(text)) {
            builder.Append(text);
        } else if (latin) {
            builder.Append("\\mathit{").Append(text).Append('}');
        } else if (!TryAppendAlphabet(builder, text, digits: false)) {
            AppendStyledLatexToken(builder, "mathit", text);
        }
    }

    private static void AppendLatexOperator(StringBuilder builder, OfficeMathExpression expression) {
        string text = expression.Text ?? string.Empty;
        if (TryAppendLatexArrow(builder, expression)) return;
        string? classCommand = expression.LayoutHint switch {
            OfficeMathLayoutHint.BinaryOperator => "\\mathbin{", OfficeMathLayoutHint.RelationOperator => "\\mathrel{", OfficeMathLayoutHint.SeparatorOperator => "\\mathpunct{", _ => null
        };
        if (classCommand != null) {
            builder.Append(classCommand);
            char letter = SlantedLetters.TryGetValue(text, out char plain) ? plain : '\0';
            if (letter != '\0') builder.Append(letter);
            else if (expression.Stretchy != null && LatexParser.IsDelimiter(text)) AppendLatexOperator(builder, expression.WithLayoutHint(OfficeMathLayoutHint.None));
            // The second braces tell the text from the exact form of an operator without a class.
            else if (expression.Stretchy != null || LatexParser.IsDelimiter(text) || SymbolToLatex(text) == text && !IsSafeLatexOperator(text) || OfficeMathSymbols.IsLargeOperator(text) ||
                text.Length == 1 && char.IsLetter(text[0])) builder.Append("{\\text{").Append(EscapeLatexText(text)).Append("}}");
            else builder.Append(SymbolToLatex(text));
            builder.Append('}');
            return;
        }
        if (expression.Stretchy == true && LatexParser.IsDelimiter(text)) builder.Append("\\big").Append(DelimiterToLatex(text));
        // The command of a letter would read back as an identifier.
        else if (OfficeMathSymbols.IsLargeOperator(text) || text.Length == 1 && char.IsLetter(text[0])) AppendStyledLatexToken(builder, "mathrel", text);
        else {
            // A brace outside \left and \right keeps its size when it is read back.
            string latex = text is "{" or "}" && expression.Stretchy != false ? text : SymbolToLatex(text);
            if (latex != text || IsSafeLatexOperator(text)) builder.Append(latex);
            else AppendStyledLatexToken(builder, "mathrel", text);
        }
    }

    /// <summary>Writes an arrow that stretches to what is written above and below it.</summary>
    private static bool TryAppendLatexArrow(StringBuilder builder, OfficeMathExpression expression) {
        OfficeMathExpression? above = null, below = null;
        OfficeMathExpression arrow = expression;
        if (arrow.Kind == OfficeMathKind.UpperLimit) (above, arrow) = (arrow.Children[1], arrow.Children[0]);
        if (arrow.Kind == OfficeMathKind.LowerLimit && arrow.Color == null) (below, arrow) = (arrow.Children[1], arrow.Children[0]);
        if (arrow.Kind != OfficeMathKind.Operator || arrow.Stretchy != true || arrow != expression && arrow.LayoutHint != OfficeMathLayoutHint.None || arrow != expression && arrow.Color != null ||
            !LatexParser.Arrows.TryGetValue(arrow.Text!, out string? command)) return false;
        builder.Append('\\').Append(command);
        if (below != null) AppendLatexOption(builder, below);
        if (above != null) AppendLatexGroup(builder, above);
        else builder.Append("{}");
        return true;
    }

    private static void AppendLatexDelimited(StringBuilder builder, OfficeMathExpression expression) {
        OfficeMathExpression content = expression.Children[0];
        string left = expression.Character ?? "(", right = expression.SecondaryCharacter ?? ")";
        if (content.Color == null) {
            if (content.Kind == OfficeMathKind.Fraction && content.LayoutHint == OfficeMathLayoutHint.NoBar && left == "(" && right == ")") {
                AppendLatexCommand(builder, "\\binom", content.Children[0], content.Children[1]);
                return;
            }
            string? environment = content.Kind != OfficeMathKind.Matrix || content.ColumnAlignment == null ? null
                : LatexParser.FindMatrixEnvironment(left, right, content.ColumnAlignment);
            if (environment != null) {
                AppendLatexGrid(builder, content, environment);
                return;
            }
        }
        builder.Append("\\left").Append(DelimiterToLatex(left)); AppendLatex(builder, content); builder.Append("\\right").Append(DelimiterToLatex(right));
    }

    private static void AppendLatexGrid(StringBuilder builder, OfficeMathExpression expression, string environment, string layout = "") {
        builder.Append("\\begin{").Append(environment).Append('}').Append(layout);
        for (int row = 0; row < expression.RowCount; row++) {
            if (row > 0) builder.Append("\\\\");
            for (int column = 0; column < expression.ColumnCount; column++) {
                if (column > 0) builder.Append('&');
                AppendLatexCell(builder, expression.Children[row * expression.ColumnCount + column]);
            }
        }
        builder.Append("\\end{").Append(environment).Append('}');
    }

    private static void AppendLatexCell(StringBuilder builder, OfficeMathExpression expression) {
        string cell = ToLatex(expression);
        // A star or a bracket right after a line break would read as an option of the line break.
        if (cell.Length > 0 && cell[0] is '*' or '[') builder.Append("{}");
        builder.Append(cell);
    }

    private static string EscapeLatexText(string text) => text.Replace("\\", "\\backslash ").Replace("{", "\\{").Replace("}", "\\}").Replace("#", "\\#").Replace("%", "\\%").Replace("&", "\\&").Replace("$", "\\$").Replace("_", "\\_").Replace("^", "\\^").Replace("~", "\\textasciitilde ");

    private static void AppendStyledLatexToken(StringBuilder builder, string command, string text) =>
        builder.Append('\\').Append(command).Append('{').Append("\\text{").Append(EscapeLatexText(text)).Append("}}");

    private static void AppendLatexText(StringBuilder builder, string text) {
        string? space = LatexSpace(text);
        if (space != null) builder.Append(space);
        else builder.Append("\\text{").Append(EscapeLatexText(text)).Append('}');
    }

    private static string? LatexSpace(string text) => text switch {
        "\u00A0" => "\\ ", "\u2009" => "\\,", "\u205F" => "\\:", "\u2004" => "\\;", "\u2002" => "\\enspace", "\u2003" => "\\quad", "\u2003\u2003" => "\\qquad", _ => null
    };

    private static bool IsSafeLatexNumber(string text) =>
        text.Length > 0 && text.All(character => character is >= '0' and <= '9' or '.') && text[text.Length - 1] != '.';

    private static bool IsSafeLatexOperator(string text) {
        if (text.Length != 1) return false;
        char value = text[0];
        if (value > 127) return !char.IsLetterOrDigit(value) && !char.IsWhiteSpace(value);
        return IsPlainLatexSign(value);
    }

    private static bool IsPlainLatexSign(char value) => "+-=<>/*!?:;|,()[]".IndexOf(value) >= 0;

    private static string SymbolToLatex(string symbol) => symbol switch {
        "{" => "\\{",
        "}" => "\\}",
        _ when symbol.Length == 1 && IsPlainLatexSign(symbol[0]) => symbol,
        _ => OfficeMathSymbols.TryGetValue(symbol, out string command, out _) && command.Length > 0 ? "\\" + command : symbol
    };

    private static string DelimiterToLatex(string? delimiter) {
        if (string.IsNullOrEmpty(delimiter)) return ".";
        if (delimiter == "\\") return "\\backslash ";
        // Documents may name a delimiter instead of giving its character.
        if (OfficeMathSymbols.TryGetCommand(delimiter!, out string value, out _)) delimiter = value;
        string latex = SymbolToLatex(delimiter!);
        return latex.Length > 2 ? latex + " " : latex;
    }

    // Digits read back as a number and letters as an identifier, so other text needs its exact form.
    private static bool TryAppendAlphabet(StringBuilder builder, string text, bool digits) {
        string? command = null;
        var letters = new StringBuilder();
        for (int index = 0; index < text.Length; index++) {
            string letter = char.IsHighSurrogate(text[index]) && index + 1 < text.Length ? text.Substring(index++, 2) : text[index].ToString(CultureInfo.InvariantCulture);
            if (!LatexAlphabets.TryGetValue(letter, out (string Command, char Letter) entry) || char.IsDigit(entry.Letter) != digits || command != null && command != entry.Command) return false;
            command = entry.Command;
            letters.Append(entry.Letter > '\u007F' ? SymbolToLatex(entry.Letter.ToString()) : entry.Letter.ToString());
            // A Greek letter is a command, and so an atom of its own.
            if (entry.Letter > '\u007F' && text.Length != letter.Length) return false;
        }
        if (command == null) return false;
        builder.Append('\\').Append(command).Append('{').Append(letters).Append('}');
        return true;
    }

    private static Dictionary<string, (string Command, char Letter)> CreateLatexAlphabets() {
        var letters = new Dictionary<string, (string Command, char Letter)>(StringComparer.Ordinal);
        void Add(string command, string source, OfficeMathAlphabet alphabet, bool bold = false, bool italic = false) {
            foreach (char letter in source) {
                string styled = OfficeMathTextTransform.Alphanumeric(letter, alphabet, bold, italic);
                if (styled != letter.ToString() && !letters.ContainsKey(styled)) letters.Add(styled, (command, letter));
            }
        }
        const string Latin = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz", Digits = "0123456789";
        Add("mathbf", Latin + Digits + "ΓΔΘΛΞΠΣΥΦΨΩ", OfficeMathAlphabet.Roman, bold: true);
        Add("mathbb", Latin + Digits, OfficeMathAlphabet.DoubleStruck);
        Add("mathcal", Latin, OfficeMathAlphabet.Script);
        Add("mathfrak", Latin, OfficeMathAlphabet.Fraktur);
        Add("mathsf", Latin + Digits, OfficeMathAlphabet.SansSerif);
        Add("mathtt", Latin + Digits, OfficeMathAlphabet.Monospace);
        Add("boldsymbol", Latin + "αβγδεζηθικλμνξπρςστυφχψω", OfficeMathAlphabet.Roman, bold: true, italic: true);
        return letters;
    }
}
