using System.Globalization;
using System.Text;

namespace OfficeIMO.Drawing;

public static partial class OfficeMathMarkup {
    private const string ThinSpace = "\u2009";

    /// <summary>Parses LaTeX and amsmath math notation without requiring a TeX runtime.</summary>
    /// <exception cref="FormatException">The source is malformed, or uses a command or environment the engine doesn't know.</exception>
    public static OfficeMathExpression FromLatex(string latex) => FromLatex(latex, DefaultMaxParseDepth);

    /// <summary>Parses LaTeX and amsmath math notation with bounded nesting and environment expansion.</summary>
    /// <exception cref="FormatException">The source is malformed, or uses a command or environment the engine doesn't know.</exception>
    public static OfficeMathExpression FromLatex(string latex, int maxDepth) {
        ArgumentNullException.ThrowIfNull(latex);
        ArgumentOutOfRangeException.ThrowIfLessThan(maxDepth, 1);
        return LatexParser.ParseFormula(latex, maxDepth);
    }

    private sealed partial class LatexParser {
        /// <summary>What an item does to the space around it, as TeX classifies its atoms.</summary>
        private enum Atom { Ordinary, Function, Large, Binary, Relation, Opening, Closing, Punctuation, Space }

        private enum LetterStyle { Variable, Word, Upright, Alphabet }

        private readonly struct Letters {
            internal Letters(LetterStyle style, OfficeMathAlphabet alphabet = OfficeMathAlphabet.Roman, bool bold = false, bool italic = false) {
                Style = style;
                Alphabet = alphabet;
                Bold = bold;
                Italic = italic;
            }

            internal LetterStyle Style { get; }
            internal OfficeMathAlphabet Alphabet { get; }
            internal bool Bold { get; }
            internal bool Italic { get; }
        }

        private static readonly HashSet<string> Functions = new HashSet<string>(StringComparer.Ordinal) {
            "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh", "coth",
            "log", "ln", "lg", "exp", "arg", "deg", "dim", "hom", "ker"
        };

        // Functions whose scripts are limits below and above the name.
        private static readonly Dictionary<string, string> LimitFunctions = new Dictionary<string, string>(StringComparer.Ordinal) {
            ["lim"] = "lim", ["max"] = "max", ["min"] = "min", ["sup"] = "sup", ["inf"] = "inf", ["det"] = "det", ["gcd"] = "gcd", ["Pr"] = "Pr",
            ["limsup"] = "lim" + ThinSpace + "sup", ["liminf"] = "lim" + ThinSpace + "inf",
            ["injlim"] = "inj" + ThinSpace + "lim", ["projlim"] = "proj" + ThinSpace + "lim", ["argmax"] = "arg" + ThinSpace + "max", ["argmin"] = "arg" + ThinSpace + "min"
        };

        private static readonly Dictionary<string, Letters> LetterCommands = new Dictionary<string, Letters>(StringComparer.Ordinal) {
            ["mathrm"] = new Letters(LetterStyle.Upright), ["mathup"] = new Letters(LetterStyle.Upright), ["rm"] = new Letters(LetterStyle.Upright),
            ["mathit"] = new Letters(LetterStyle.Word), ["it"] = new Letters(LetterStyle.Word), ["mathnormal"] = new Letters(LetterStyle.Variable),
            ["mathbf"] = new Letters(LetterStyle.Alphabet, bold: true), ["bf"] = new Letters(LetterStyle.Alphabet, bold: true),
            ["boldsymbol"] = new Letters(LetterStyle.Alphabet, bold: true, italic: true), ["bm"] = new Letters(LetterStyle.Alphabet, bold: true, italic: true),
            ["pmb"] = new Letters(LetterStyle.Alphabet, bold: true, italic: true),
            ["mathbb"] = new Letters(LetterStyle.Alphabet, OfficeMathAlphabet.DoubleStruck), ["Bbb"] = new Letters(LetterStyle.Alphabet, OfficeMathAlphabet.DoubleStruck),
            ["mathcal"] = new Letters(LetterStyle.Alphabet, OfficeMathAlphabet.Script), ["mathscr"] = new Letters(LetterStyle.Alphabet, OfficeMathAlphabet.Script),
            ["cal"] = new Letters(LetterStyle.Alphabet, OfficeMathAlphabet.Script),
            ["mathfrak"] = new Letters(LetterStyle.Alphabet, OfficeMathAlphabet.Fraktur), ["frak"] = new Letters(LetterStyle.Alphabet, OfficeMathAlphabet.Fraktur),
            ["mathsf"] = new Letters(LetterStyle.Alphabet, OfficeMathAlphabet.SansSerif), ["sf"] = new Letters(LetterStyle.Alphabet, OfficeMathAlphabet.SansSerif),
            ["mathtt"] = new Letters(LetterStyle.Alphabet, OfficeMathAlphabet.Monospace), ["tt"] = new Letters(LetterStyle.Alphabet, OfficeMathAlphabet.Monospace)
        };

        // The accent character, and whether it grows to the width of what it covers.
        internal static readonly Dictionary<string, (string Character, bool Wide)> Accents = new Dictionary<string, (string Character, bool Wide)>(StringComparer.Ordinal) {
            ["hat"] = ("\u0302", false), ["widehat"] = ("\u0302", true), ["tilde"] = ("\u0303", false), ["widetilde"] = ("\u0303", true),
            ["bar"] = ("\u0304", false), ["vec"] = ("\u20D7", false), ["overrightarrow"] = ("\u20D7", true), ["overleftarrow"] = ("\u20D6", true),
            ["overleftrightarrow"] = ("\u20E1", true), ["dot"] = ("\u0307", false), ["ddot"] = ("\u0308", false), ["dddot"] = ("\u20DB", false),
            ["ddddot"] = ("\u20DC", false), ["check"] = ("\u030C", false), ["widecheck"] = ("\u030C", true), ["breve"] = ("\u0306", false),
            ["acute"] = ("\u0301", false), ["grave"] = ("\u0300", false), ["mathring"] = ("\u030A", false),
            ["overbrace"] = ("\u23DE", true), ["overbracket"] = ("\u23B4", true), ["overparen"] = ("\u23DC", true),
            ["underbrace"] = ("\u23DF", true), ["underbracket"] = ("\u23B5", true), ["underparen"] = ("\u23DD", true)
        };

        // Commands that steer TeX's own line and size decisions or name an equation, and print nothing.
        private static readonly HashSet<string> SilentCommands = new HashSet<string>(StringComparer.Ordinal) {
            "displaystyle", "textstyle", "scriptstyle", "scriptscriptstyle", "displaylimits", "nonumber", "notag", "allowbreak", "nobreak", "relax",
            "strut", "mathstrut", "null", "!", "negthinspace", "negmedspace", "negthickspace", "/"
        };

        private static readonly Dictionary<string, string> Spaces = new Dictionary<string, string>(StringComparer.Ordinal) {
            [","] = ThinSpace, ["thinspace"] = ThinSpace, [":"] = "\u205F", [">"] = "\u205F", ["medspace"] = "\u205F", [";"] = "\u2004", ["thickspace"] = "\u2004",
            [" "] = "\u00A0", ["space"] = "\u00A0", ["nobreakspace"] = "\u00A0", ["enspace"] = "\u2002", ["enskip"] = "\u2002", ["quad"] = "\u2003", ["qquad"] = "\u2003\u2003"
        };

        private readonly string _text;
        private readonly int _maximumDepth;
        private readonly EnvironmentExpansionBudget _environmentBudget;
        private int _depth;
        private int _position;
        private Letters _letters;
        // The color a \color command gave the rest of its group; null leaves the color of what surrounds the formula.
        private OfficeColor? _color;
        // Set with every atom that is read: how it is spaced, and whether its scripts are limits below and above it.
        private Atom _atom;
        private bool _takesLimits;
        private bool _isLargeOperator;
        private OfficeMathExpression? _tag;

        private LatexParser(string text, int maximumDepth, int initialDepth, EnvironmentExpansionBudget environmentBudget, Letters letters) {
            _text = text;
            _maximumDepth = maximumDepth;
            _depth = initialDepth;
            _environmentBudget = environmentBudget;
            _letters = letters;
        }

        internal static bool IsKnownFunctionName(string name) =>
            Functions.Contains(name) || LimitFunctions.TryGetValue(name, out string? printed) && printed == name;

        internal static OfficeMathExpression ParseFormula(string latex, int maximumDepth) {
            string source = RemoveComments(latex);
            var parser = new LatexParser(source, maximumDepth, 0, new EnvironmentExpansionBudget(), default);
            // Lines of a formula that stand outside an environment are centered under each other.
            IReadOnlyList<IReadOnlyList<string>> rows = SplitEnvironmentBody(source);
            if (rows.Any(row => row.Count > 1)) throw parser.Error("The alignment mark '&' has no meaning outside an environment.");
            if (rows.Count == 1) return parser.ParseNested(rows[0][0]);
            return OfficeMath.Stack(rows.Select(row => parser.ParseNested(row[0])).ToArray());
        }

        private static string RemoveComments(string text) {
            if (text.IndexOf('%') < 0) return text;
            var builder = new StringBuilder(text.Length);
            for (int index = 0; index < text.Length; index++) {
                if (text[index] == '\\' && index + 1 < text.Length) builder.Append(text[index++]);
                else if (text[index] == '%') {
                    while (index < text.Length && text[index] is not ('\n' or '\r')) index++;
                    if (index == text.Length) break;
                }
                builder.Append(text[index]);
            }
            return builder.ToString();
        }

        private OfficeMathExpression ParseNested(string text) =>
            new LatexParser(text, _maximumDepth, _depth, _environmentBudget, _letters).Parse();

        private OfficeMathExpression Parse() {
            OfficeMathExpression expression = ParseSequence('\0');
            SkipWhitespace();
            if (_position != _text.Length) throw Error("Unexpected trailing input.");
            // The number of an equation stands after it.
            if (_tag == null) return expression;
            var items = new List<OfficeMathExpression>(Unwrap(expression));
            items.Add(OfficeMath.Text("\u2003\u2003"));
            items.AddRange(Unwrap(_tag));
            return OfficeMath.Row(items.ToArray());
        }

        private void EnterDepth() {
            if (_depth >= _maximumDepth) {
                throw new OfficeMathParseException("DRAWING_MATH_DEPTH", "The mathematical markup nesting depth limit was exceeded.");
            }
            _depth++;
        }

        private OfficeMathExpression ParseSequence(char terminator) {
            EnterDepth();
            Letters letters = _letters;
            OfficeColor? outer = _color;
            try {
                var items = new List<OfficeMathExpression>();
                // The first item of every run of items that share a color.
                var colors = new List<(int Start, OfficeColor? Color)> { (0, outer) };
                Atom previous = Atom.Opening;
                while (true) {
                    SkipWhitespace();
                    if (_position >= _text.Length || (terminator != '\0' && _text[_position] == terminator)) break;
                    OfficeColor? color = _color;
                    if (TryReadInfix(out string infix)) {
                        // A color that starts the group covers the whole fraction.
                        bool whole = items.Count == 0 || colors.Count == 1 && colors[0].Color == color;
                        OfficeMathExpression above = whole ? CollapseRow(items) : ColorItems(items, colors, outer);
                        _color = whole ? color : outer;
                        items.Clear();
                        items.Add(Infix(infix, above, ParseSequence(terminator)));
                        colors.Clear();
                        colors.Add((0, _color));
                        break;
                    }
                    bool group = Peek('{');
                    OfficeMathExpression? item = ParseItem(terminator);
                    if (item == null) continue;
                    Atom current = _atom;
                    // An empty group only ends what stands before it.
                    if (group && item.Kind == OfficeMathKind.Text && item.Text!.Length == 0) {
                        previous = Atom.Ordinary;
                        continue;
                    }
                    // Braces make a sign an ordinary symbol, as in 1{,}000.
                    if (group) item = WithClass(item, Atom.Ordinary);
                    if (NeedsThinSpace(previous, !group && item.Kind == OfficeMathKind.Function ? Atom.Function : current, item)) items.Add(OfficeMath.Text(ThinSpace));
                    // The renderer sees by itself that a sign starts the row, also after a space.
                    if (current == Atom.Binary && OfficeMathOperatorSpacing.Core(item) is { Kind: OfficeMathKind.Operator, Text: "+" or "-" or "−" or "±" or "∓" } &&
                        previous is not (Atom.Ordinary or Atom.Closing) && items.Exists(before => before.Kind != OfficeMathKind.Text)) {
                        item = WithClass(item, Atom.Ordinary);
                        current = Atom.Ordinary;
                    }
                    if (color != colors[colors.Count - 1].Color) {
                        if (colors[colors.Count - 1].Start == items.Count) colors.RemoveAt(colors.Count - 1);
                        colors.Add((items.Count, color));
                    }
                    // Only braces keep a row of its own.
                    if (group) items.Add(item);
                    else items.AddRange(Unwrap(item));
                    if (current != Atom.Space) previous = current;
                    else if (previous == Atom.Function) previous = Atom.Large;
                }
                _atom = Atom.Ordinary;
                _takesLimits = _isLargeOperator = false;
                return ColorItems(items, colors, outer);
            } finally {
                (_letters, _color) = (letters, outer);
                _depth--;
            }
        }

        /// <summary>The row of a group, in which every run of items stands in the color it was written in, side by side.</summary>
        private static OfficeMathExpression ColorItems(List<OfficeMathExpression> items, List<(int Start, OfficeColor? Color)> colors, OfficeColor? outer) {
            var row = new List<OfficeMathExpression>(items.Count);
            for (int index = 0; index < colors.Count; index++) {
                (int start, OfficeColor? color) = colors[index];
                List<OfficeMathExpression> run = items.GetRange(start, (index + 1 < colors.Count ? colors[index + 1].Start : items.Count) - start);
                row.AddRange(color == outer ? run : run.Select(item => Colored(item, color, outer)));
            }
            return colors.Count == 1 && colors[0].Color == outer ? CollapseRow(row) : GroupColors(row);
        }

        private static IReadOnlyList<OfficeMathExpression> Unwrap(OfficeMathExpression expression) =>
            expression.Kind == OfficeMathKind.Row && !expression.Color.HasValue ? expression.Children : new[] { expression };

        // The innermost color wins, and the color of the surroundings needs no mention.
        private static OfficeMathExpression Colored(OfficeMathExpression expression, OfficeColor? color, OfficeColor? outer = null) =>
            expression.Color.HasValue || color == outer ? expression : expression.WithColor(color);

        // TeX separates the name of a function from the values beside it, but not from a fence that holds its argument.
        private static bool NeedsThinSpace(Atom previous, Atom current, OfficeMathExpression item) =>
            current == Atom.Function ? previous is Atom.Ordinary or Atom.Closing or Atom.Function
            : previous == Atom.Function && current is Atom.Ordinary or Atom.Large &&
              item.Kind is not (OfficeMathKind.Delimited or OfficeMathKind.DelimiterList);

        /// <summary>One atom with the scripts, limits and primes written on it, or null when a command prints nothing.</summary>
        private OfficeMathExpression? ParseItem(char terminator) {
            OfficeMathExpression? atom = Peek('^') || Peek('_') || Peek('\'') ? OfficeMath.Text(string.Empty) : ParseAtom();
            if (atom == null) return null;
            if (atom.Kind == OfficeMathKind.Text && atom.Text!.Length == 0) (_atom, _takesLimits, _isLargeOperator) = (Atom.Ordinary, false, false);
            Atom kind = _atom;
            bool large = _isLargeOperator, integral = large && OfficeMathSymbols.IsIntegral(atom.Text), limits = large ? !integral : _takesLimits;
            OfficeMathExpression? subscript = null, superscript = null, prime = null;
            while (true) {
                SkipWhitespace();
                if (TryReadCommand("limits")) limits = true;
                else if (TryReadCommand("nolimits")) limits = false;
                else if (Peek('\'')) {
                    if (superscript != null || prime != null) throw Error("A base can have only one superscript.");
                    prime = ReadPrimes();
                } else if (Peek('_') || Peek('^')) {
                    bool sub = _text[_position++] == '_';
                    if ((sub ? subscript : superscript) != null) throw Error("A base can have only one subscript and one superscript.");
                    OfficeMathExpression script = ParseArgument();
                    if (sub) subscript = script; else superscript = script;
                } else break;
            }
            if (prime != null) superscript = superscript == null ? prime : OfficeMath.Row(prime, superscript);

            if (large) {
                OfficeMathExpression content = ParseOperand(terminator, scripts: true);
                atom = OfficeMath.Nary(atom.Text!, content, subscript, superscript);
                if (subscript != null || superscript != null) atom = atom.WithLayoutHint(limits ? OfficeMathLayoutHint.None : OfficeMathLayoutHint.SideLimits);
            } else if (limits) {
                if (subscript != null) atom = OfficeMath.LowerLimit(atom, subscript);
                if (superscript != null) atom = OfficeMath.UpperLimit(atom, superscript);
            } else if (subscript != null && superscript != null) {
                bool leading = atom.Kind == OfficeMathKind.Text && atom.Text!.Length == 0;
                if (leading && StartsOperand(terminator)) {
                    atom = OfficeMath.LeftSubSuperscript(ParseOperand(terminator, scripts: false), subscript, superscript);
                    kind = _atom;
                } else {
                    atom = OfficeMath.SubSuperscript(atom, subscript, superscript);
                }
            } else if (subscript != null) {
                atom = OfficeMath.Subscript(atom, subscript);
            } else if (superscript != null) {
                atom = OfficeMath.Superscript(atom, superscript);
            }
            if (large) kind = atom.Children[0].Kind == OfficeMathKind.Text && atom.Children[0].Text!.Length == 0 ? Atom.Large : Atom.Ordinary;
            // A space that carries a script is a symbol like any other.
            if (kind == Atom.Space && atom.Kind != OfficeMathKind.Text) kind = Atom.Ordinary;
            (_atom, _takesLimits, _isLargeOperator) = (kind, false, false);
            return atom;
        }

        // What a large operator applies to: the next item, unless the formula goes on with a relation, a separator or a closing fence.
        private bool StartsOperand(char terminator) {
            SkipWhitespace();
            if (_position >= _text.Length || terminator != '\0' && _text[_position] == terminator) return false;
            return "=<>+-,;.:)]|&".IndexOf(_text[_position]) < 0;
        }

        /// <summary>The item, or without <paramref name="scripts"/> the bare atom, that follows; empty when there is none.</summary>
        private OfficeMathExpression ParseOperand(char terminator, bool scripts) {
            EnterDepth();
            OfficeColor? outer = _color;
            try {
                while (StartsOperand(terminator)) {
                    OfficeColor? color = _color;
                    OfficeMathExpression? operand = scripts ? ParseItem(terminator) : ParseAtom();
                    if (operand != null) return Colored(operand, color, outer);
                }
                return OfficeMath.Text(string.Empty);
            } finally {
                _depth--;
            }
        }

        private OfficeMathExpression ReadPrimes() {
            int count = 0;
            while (Peek('\'')) {
                count++;
                _position++;
            }
            return count switch {
                1 => OfficeMath.Operator("′"),
                2 => OfficeMath.Operator("″"),
                3 => OfficeMath.Operator("‴"),
                4 => OfficeMath.Operator("⁗"),
                _ => throw Error("Too many primes follow one base.")
            };
        }

        /// <param name="single">Reads one letter even where the letters of a word belong together, as for an argument without braces.</param>
        private OfficeMathExpression? ParseAtom(bool single = false) {
            (_atom, _takesLimits, _isLargeOperator) = (Atom.Ordinary, false, false);
            char value = _text[_position++];
            switch (value) {
                case '{':
                    _position--;
                    return ParseGroup();
                case '\\': return ParseCommand();
                case '}': throw Error("Unexpected closing brace.");
                case '&':
                case '#':
                case '$': throw Error("The character '" + value + "' has no meaning at this place in a formula.");
                case '~':
                    _atom = Atom.Space;
                    return OfficeMath.Text("\u00A0");
            }
            if (char.IsDigit(value) || value == '.' && _position < _text.Length && char.IsDigit(_text[_position])) {
                int start = _position - 1;
                while (_position < _text.Length && (char.IsDigit(_text[_position]) || _text[_position] == '.')) _position++;
                // A full stop after the number ends the sentence.
                if (_text[_position - 1] == '.') _position--;
                return Digits(_text.Substring(start, _position - start));
            }
            if (value == '.') {
                _atom = Atom.Punctuation;
                return OfficeMath.Text(".");
            }
            string text = value.ToString(CultureInfo.InvariantCulture);
            if (char.IsHighSurrogate(value) && _position < _text.Length && char.IsLowSurrogate(_text[_position])) {
                return OfficeMath.Identifier(text + _text[_position++]);
            }
            if (OfficeMathSymbols.TryGetValue(text, out _, out OfficeMathSymbolClass kind) && kind != OfficeMathSymbolClass.Ordinary) return Symbol(text, kind);
            if (char.IsLetter(value)) {
                // Letters of a named alphabet or an upright word belong together; variables are one letter each.
                int start = _position - 1;
                while (_position < _text.Length && (CharUnicodeInfo.GetUnicodeCategory(_text[_position]) == UnicodeCategory.NonSpacingMark ||
                    !single && _letters.Style != LetterStyle.Variable && char.IsLetter(_text[_position]))) _position++;
                return Word(_text.Substring(start, _position - start));
            }
            return Symbol(text, OfficeMathSymbols.TryGetValue(text, out _, out kind) ? kind : null);
        }

        private OfficeMathExpression Word(string text) => _letters.Style switch {
            LetterStyle.Upright => OfficeMath.Identifier(text).WithLayoutHint(OfficeMathLayoutHint.Upright),
            LetterStyle.Alphabet => OfficeMath.Identifier(InAlphabet(text)),
            _ => OfficeMath.Identifier(text)
        };

        private OfficeMathExpression Digits(string text) => OfficeMath.Number(_letters.Style == LetterStyle.Alphabet ? InAlphabet(text) : text);

        private string InAlphabet(string text) => string.Concat(text.Select(letter =>
            // Capital Greek letters stay upright in a bold formula.
            OfficeMathTextTransform.Alphanumeric(letter, _letters.Alphabet, _letters.Bold, _letters.Italic && letter is not (>= 'Α' and <= 'Ω' or '∇'))));

        private OfficeMathExpression Symbol(string text, OfficeMathSymbolClass? kind) {
            switch (kind) {
                case OfficeMathSymbolClass.Ordinary when text == "/":
                    return OfficeMath.Operator(text);
                case OfficeMathSymbolClass.Ordinary:
                case OfficeMathSymbolClass.Upright:
                    // Only the bold symbol commands reach lowercase Greek letters; the other alphabets have none.
                    bool capital = text[0] is >= 'Α' and <= 'Ω' or '∇';
                    if (_letters.Style == LetterStyle.Alphabet && _letters.Alphabet == OfficeMathAlphabet.Roman && (_letters.Italic || capital)) {
                        string bold = InAlphabet(text);
                        if (bold != text) return OfficeMath.Identifier(bold);
                    }
                    OfficeMathExpression letter = OfficeMath.Identifier(text);
                    return _letters.Style == LetterStyle.Upright || kind == OfficeMathSymbolClass.Upright && _letters.Style != LetterStyle.Word ? letter.WithLayoutHint(OfficeMathLayoutHint.Upright) : letter;
                case OfficeMathSymbolClass.Large:
                    _isLargeOperator = true;
                    _atom = Atom.Large;
                    return OfficeMath.Operator(text);
                case OfficeMathSymbolClass.Opening:
                case OfficeMathSymbolClass.Closing when text is not ("!" or "′"):
                case OfficeMathSymbolClass.Fence:
                    _atom = kind == OfficeMathSymbolClass.Opening ? Atom.Opening : Atom.Closing;
                    // TeX sizes bare fences to their own glyph; only \left and \right grow with the content.
                    OfficeMathExpression fence = OfficeMath.Create(OfficeMathKind.Operator, text: text, stretchy: false);
                    return text == "|" ? fence.WithLayoutHint(OfficeMathLayoutHint.Unspaced) : fence;
            }
            _atom = AtomOf(text, kind);
            return Classified(OfficeMath.Operator(text), _atom);
        }

        /// <summary>The operand of a command or script: a braced group or, as in TeX, the single token that follows.</summary>
        private OfficeMathExpression ParseArgument() {
            SkipWhitespace();
            if (_position >= _text.Length) throw Error("An operand is missing.");
            if (Peek('{')) return ParseGroup();
            EnterDepth();
            OfficeColor? color = _color;
            try {
                OfficeMathExpression? argument = char.IsDigit(_text[_position]) ? Digits(_text[_position++].ToString()) : ParseAtom(single: true);
                if (_color != color) throw Error("The formula that \\color applies to needs braces here.");
                return argument ?? OfficeMath.Text(string.Empty);
            } finally {
                (_atom, _takesLimits, _isLargeOperator) = (Atom.Ordinary, false, false);
                _depth--;
            }
        }

        private OfficeMathExpression ParseGroup() {
            Require('{');
            OfficeMathExpression expression = ParseSequence('}');
            Require('}');
            return expression;
        }

        private OfficeMathExpression ParseArgument(Letters letters) {
            Letters previous = _letters;
            _letters = letters;
            try {
                return ParseArgument();
            } finally {
                _letters = previous;
            }
        }

        private OfficeMathExpression? ParseOption() {
            SkipWhitespace();
            if (!Peek('[')) return null;
            _position++;
            SkipWhitespace();
            // Braces around the whole option only protect its brackets.
            int end = Peek('{') ? FindGroupEnd(_text, _position) : -1;
            while (end >= 0 && end + 1 < _text.Length && char.IsWhiteSpace(_text[end + 1])) end++;
            OfficeMathExpression option = end >= 0 && end + 1 < _text.Length && _text[end + 1] == ']' ? ParseArgument() : ParseSequence(']');
            SkipWhitespace();
            Require(']');
            return option;
        }

        private void SkipWhitespace() { while (_position < _text.Length && char.IsWhiteSpace(_text[_position])) _position++; }
        private bool Peek(char value) => _position < _text.Length && _text[_position] == value;
        private void Require(char value) { if (!Peek(value)) throw Error("Expected '" + value + "'."); _position++; }
        private FormatException Error(string message) => new FormatException(message + " Position " + _position.ToString(CultureInfo.InvariantCulture) + ".");

        private bool TryReadCommand(string command) {
            if (!Peek('\\') || !MatchesCommand(_text, _position, command)) return false;
            _position += command.Length + 1;
            return true;
        }

        private static bool MatchesCommand(string source, int index, string command) {
            int start = index + 1;
            if (start + command.Length > source.Length ||
                string.Compare(source, start, command, 0, command.Length, StringComparison.Ordinal) != 0) return false;
            int end = start + command.Length;
            return end >= source.Length || !IsCommandLetter(source[end]);
        }

        private static bool IsCommandLetter(char value) => value is >= 'a' and <= 'z' or >= 'A' and <= 'Z';

        private string ReadCommandName() {
            if (_position >= _text.Length) throw Error("An incomplete command was found.");
            if (!IsCommandLetter(_text[_position])) return _text[_position++].ToString(CultureInfo.InvariantCulture);
            int start = _position;
            while (_position < _text.Length && IsCommandLetter(_text[_position])) _position++;
            return _text.Substring(start, _position - start);
        }

        private string ReadGroupSource() {
            SkipWhitespace();
            Require('{');
            int start = _position, end = FindGroupEnd(_text, _position - 1);
            if (end < 0) throw Error("A braced operand is missing its closing brace.");
            _position = end + 1;
            return _text.Substring(start, end - start);
        }

        private string? ReadOptionSource() {
            SkipWhitespace();
            if (!Peek('[')) return null;
            int end = _text.IndexOf(']', _position);
            if (end < 0) throw Error("An optional argument is missing its closing bracket.");
            string option = _text.Substring(_position + 1, end - _position - 1);
            _position = end + 1;
            return option;
        }

        private static int FindGroupEnd(string source, int groupStart) {
            int depth = 0;
            for (int index = groupStart; index < source.Length; index++) {
                if (source[index] == '\\') index++;
                else if (source[index] == '{') depth++;
                else if (source[index] == '}' && --depth == 0) return index;
            }
            return -1;
        }
    }
}
