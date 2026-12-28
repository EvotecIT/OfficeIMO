using System.Globalization;
using System.Text;

namespace OfficeIMO.Drawing;

public static partial class OfficeMathMarkup {
    private sealed partial class LatexParser {
        // Declarations that restyle the rest of their group instead of taking an operand.
        private static readonly HashSet<string> LetterDeclarations = new HashSet<string>(StringComparer.Ordinal) { "rm", "it", "bf", "cal", "sf", "tt" };

        // The commands of arrows that stretch to what is written above and below them.
        internal static readonly Dictionary<string, string> Arrows = new Dictionary<string, string>(StringComparer.Ordinal) {
            ["→"] = "xrightarrow", ["←"] = "xleftarrow", ["↔"] = "xleftrightarrow", ["⇒"] = "xRightarrow", ["⇐"] = "xLeftarrow",
            ["⇔"] = "xLeftrightarrow", ["↦"] = "xmapsto", ["="] = "xlongequal"
        };

        private OfficeMathExpression? ParseCommand() {
            string command = ReadCommandName();
            if (SilentCommands.Contains(command)) return null;
            if (Spaces.TryGetValue(command, out string? space)) return Space(space);
            if (LetterCommands.TryGetValue(command, out Letters letters)) {
                if (LetterDeclarations.Contains(command)) {
                    _letters = letters;
                    return null;
                }
                bool token = StartsWith("{\\text{");
                OfficeMathExpression styled = ParseArgument(letters);
                // ToLatex writes the exact text of a number or a name this way.
                if (token && styled.Kind == OfficeMathKind.Text && command is "mathrm" or "mathit") {
                    return command == "mathrm" ? OfficeMath.Number(styled.Text!) : OfficeMath.Identifier(styled.Text!);
                }
                return styled;
            }
            if (OfficeMathSymbols.TryGetCommand(command, out string symbol, out OfficeMathSymbolClass kind)) return Symbol(symbol, kind);
            if (Functions.Contains(command)) return FunctionName(command, false);
            if (LimitFunctions.TryGetValue(command, out string? printed)) return FunctionName(printed, true);
            if (Accents.TryGetValue(command, out (string Character, bool Wide) accent)) return ParseAccent(accent.Character, accent.Wide);
            foreach (KeyValuePair<string, string> arrow in Arrows) {
                if (arrow.Value == command) return ParseArrow(arrow.Key);
            }
            switch (command) {
                case "frac":
                case "dfrac":
                case "tfrac": return OfficeMath.Fraction(ParseArgument(), ParseArgument());
                case "cfrac":
                    if (ReadOptionSource() is { } side && side.Trim() is not ("" or "c")) throw Error("Unsupported position '" + side + "' of a numerator.");
                    return OfficeMath.Fraction(ParseArgument(), ParseArgument());
                case "sfrac":
                case "nicefrac": return OfficeMath.SlashedFraction(ParseArgument(), ParseArgument());
                case "binom":
                case "dbinom":
                case "tbinom": return Stacked(ParseArgument(), ParseArgument(), "(", ")");
                case "genfrac": return ParseGeneralFraction();
                case "sqrt":
                    OfficeMathExpression? index = ParseOption();
                    OfficeMathExpression radicand = ParseArgument();
                    return index == null ? OfficeMath.Radical(radicand) : OfficeMath.Radical(radicand, index);
                case "overline": return OfficeMath.Overbar(ParseArgument());
                case "underline":
                case "underbar": return OfficeMath.Underbar(ParseArgument());
                case "boxed":
                case "fbox":
                    return OfficeMath.Box(command == "fbox" ? ParseText() : ParseArgument());
                case "phantom": return OfficeMath.Phantom(ParseArgument());
                case "text":
                case "textrm":
                case "textnormal":
                case "textup":
                case "textmd":
                case "mbox":
                case "hbox": return ParseText();
                case "textbf": return ParseText(new Letters(LetterStyle.Alphabet, bold: true));
                case "textit":
                case "textsl":
                case "emph": return ParseText(new Letters(LetterStyle.Alphabet, italic: true));
                case "textsf": return ParseText(new Letters(LetterStyle.Alphabet, OfficeMathAlphabet.SansSerif));
                case "texttt": return ParseText(new Letters(LetterStyle.Alphabet, OfficeMathAlphabet.Monospace));
                case "mathbin": return WithClass(ParseArgument(), Atom.Binary);
                case "mathrel":
                    // ToLatex writes the exact text of an operator this way: an unlisted one is spaced as a relation by itself.
                    bool exact = StartsWith("{\\text{");
                    OfficeMathExpression relation = ParseArgument();
                    if (!exact || relation.Kind != OfficeMathKind.Text) return WithClass(relation, Atom.Relation);
                    _atom = Atom.Relation;
                    return OfficeMath.Operator(relation.Text!);
                case "mathpunct": return WithClass(ParseArgument(), Atom.Punctuation);
                case "mathopen": return WithClass(ParseArgument(), Atom.Opening);
                case "mathclose": return WithClass(ParseArgument(), Atom.Closing);
                case "mathord": return WithClass(ParseArgument(), Atom.Ordinary);
                case "mathinner": return Between(OfficeMath.Text(ThinSpace), ParseArgument());
                case "mathop":
                    OfficeMathExpression named = WithClass(ParseArgument(), Atom.Ordinary);
                    (_atom, _takesLimits) = (Atom.Function, true);
                    return named;
                case "operatorname":
                    bool starred = Peek('*');
                    if (starred) _position++;
                    return FunctionName(PlainName(ParseArgument(new Letters(LetterStyle.Upright))), starred);
                case "bmod":
                    _atom = Atom.Binary;
                    return OfficeMath.Row(OfficeMath.Text("\u2005"), Name("mod"), OfficeMath.Text("\u2005"));
                case "pmod": return InParentheses(Name("mod"), OfficeMath.Text(ThinSpace), ParseArgument());
                case "mod": return OfficeMath.Row(OfficeMath.Text("\u2003"), Name("mod"), OfficeMath.Text(ThinSpace), ParseArgument());
                case "pod": return InParentheses(ParseArgument());
                case "backslash": return OfficeMath.Text("\\");
                // Earlier versions wrote the exact token kinds this way.
                case "officeimoidentifier": return OfficeMath.Identifier(ParseGroup().ToPlainText());
                case "officeimonumber": return OfficeMath.Number(ParseGroup().ToPlainText());
                case "officeimooperator": return OfficeMath.Operator(ParseGroup().ToPlainText());
                case "officeimofunction": return OfficeMath.Function(ParseGroup().ToPlainText(), ParseArgument());
                case "{": return Symbol("{", OfficeMathSymbolClass.Opening);
                case "}": return Symbol("}", OfficeMathSymbolClass.Closing);
                case "|": return Symbol("‖", OfficeMathSymbolClass.Fence);
                case "_":
                case "#":
                case "%":
                case "&":
                case "$": return OfficeMath.Text(command);
                case "not": return ParseNegation();
                case "hspace":
                case "hskip":
                case "kern":
                case "mspace":
                case "mskip":
                case "mkern": return ParseSpacing(command);
                case "color":
                    OfficeColor declared = ReadColor();
                    SkipWhitespace();
                    // Older renderers take the colored part as an argument, and authors who write one mean only that part.
                    if (Peek('{')) return ColoredGroup(declared);
                    _color = declared;
                    return null;
                case "textcolor":
                    OfficeColor color = ReadColor();
                    return ColoredGroup(color);
                case "label":
                    ReadGroupSource();
                    return null;
                case "tag":
                    if (_tag != null) throw Error("A formula can have only one tag.");
                    bool bare = Peek('*');
                    if (bare) _position++;
                    _tag = ParseText();
                    if (!bare) _tag = CollapseRow(new[] { OfficeMath.Text("(") }.Concat(Unwrap(_tag)).Append(OfficeMath.Text(")")));
                    return null;
                case "prescript":
                    OfficeMathExpression leftSup = ParseArgument();
                    OfficeMathExpression leftSub = ParseArgument();
                    return OfficeMath.LeftSubSuperscript(ParseArgument(), leftSub, leftSup);
                case "underset":
                case "overset":
                case "stackrel":
                    bool accentToken = StartsWith("{\\mathord{\\text{");
                    OfficeMathExpression limit = ParseArgument();
                    OfficeMathExpression basis = ParseArgument();
                    // The form ToLatex gives an accent without a TeX command.
                    if (accentToken && command != "overset" && limit.Kind == OfficeMathKind.Text) {
                        return OfficeMath.Create(OfficeMathKind.Accent, children: new[] { basis }, character: limit.Text!)
                            .WithLayoutHint(command == "underset" ? OfficeMathLayoutHint.AccentBelow : OfficeMathLayoutHint.None);
                    }
                    basis = WithLimit(basis, limit, command != "underset");
                    return command == "stackrel" ? WithClass(basis, Atom.Relation) : basis;
                case "substack": return ParseSubstack();
                case "vcenter":
                    OfficeMathExpression centered = ParseArgument();
                    return centered.Kind == OfficeMathKind.Stack ? OfficeMath.StretchStack(centered.Children.ToArray())
                        : throw Error("\\vcenter is supported only for lines under each other.");
                case "begin": return ParseEnvironment();
                case "left": return ParseDelimited();
                case "big":
                case "Big":
                case "bigg":
                case "Bigg":
                case "bigl":
                case "Bigl":
                case "biggl":
                case "Biggl":
                case "bigr":
                case "Bigr":
                case "biggr":
                case "Biggr":
                case "bigm":
                case "Bigm":
                case "biggm":
                case "Biggm": return ParseBigDelimiter(command[command.Length - 1]);
                default: throw Error("Unsupported mathematical command \\" + command + ".");
            }
        }

        private OfficeMathExpression Space(string text) {
            _atom = Atom.Space;
            return OfficeMath.Text(text);
        }

        private bool StartsWith(string value) {
            SkipWhitespace();
            return string.CompareOrdinal(_text, _position, value, 0, value.Length) == 0;
        }

        private static OfficeMathExpression Name(string text) => OfficeMath.Identifier(text).WithLayoutHint(OfficeMathLayoutHint.Upright);

        private OfficeMathExpression FunctionName(string name, bool limits) {
            if (name.Trim().Length == 0) throw Error("A function needs a name.");
            SkipWhitespace();
            if (Peek('\\') && MatchesCommand(_text, _position, "left")) {
                int start = _position + 5;
                while (start < _text.Length && char.IsWhiteSpace(_text[start])) start++;
                if (start < _text.Length && _text[start] == '(') {
                    _position += 5;
                    OfficeMathExpression argument = ParseDelimited();
                    return argument.Kind == OfficeMathKind.Delimited && argument.SecondaryCharacter == ")"
                        ? OfficeMath.Function(name, argument.Children[0])
                        : OfficeMath.Row(Name(name), argument);
                }
            }
            (_atom, _takesLimits) = (Atom.Function, limits);
            return Name(name);
        }

        // A name is letters, digits, signs and spaces; anything with a structure of its own can't be one.
        private string PlainName(OfficeMathExpression expression) {
            if (expression.Kind == OfficeMathKind.Row) return string.Concat(expression.Children.Select(PlainName));
            if (expression.Kind is OfficeMathKind.Text or OfficeMathKind.Identifier or OfficeMathKind.Number or OfficeMathKind.Operator) return expression.Text!;
            throw Error("The name of a function can't contain a formula.");
        }

        private OfficeMathExpression ParseAccent(string character, bool wide) {
            OfficeMathExpression content = ParseArgument();
            // Braces, brackets and parentheses keep a note above or below them.
            if (character[0] is >= '\u23B4' and <= '\u23DF') _takesLimits = true;
            return AccentNode(content, character, wide);
        }

        // The note after a congruence, whose parentheses keep their size.
        private OfficeMathExpression InParentheses(params OfficeMathExpression[] content) {
            var items = new List<OfficeMathExpression> { OfficeMath.Text("\u2003"), Symbol("(", OfficeMathSymbolClass.Opening) };
            items.AddRange(content);
            items.Add(Symbol(")", OfficeMathSymbolClass.Closing));
            return CollapseRow(items);
        }

        internal static OfficeMathExpression AccentNode(OfficeMathExpression content, string character, bool wide) {
            // An accent that also exists in a wide form keeps its own size here.
            bool? stretchy = !wide && Accents.Values.Contains((character, true)) ? false : null;
            return OfficeMath.SetAccentSide(OfficeMath.Create(OfficeMathKind.Accent, children: new[] { content }, character: character, stretchy: stretchy));
        }

        private static OfficeMathExpression Stacked(OfficeMathExpression above, OfficeMathExpression below, string left, string right) {
            OfficeMathExpression stack = OfficeMath.Fraction(above, below).WithLayoutHint(OfficeMathLayoutHint.NoBar);
            return left.Length == 0 && right.Length == 0 ? stack : OfficeMath.Delimited(stack, left, right);
        }

        private OfficeMathExpression ParseGeneralFraction() {
            string left = ReadDelimiterGroup(), right = ReadDelimiterGroup(), rule = ReadGroupSource().Trim();
            ReadGroupSource();
            OfficeMathExpression above = ParseArgument(), below = ParseArgument();
            if (rule.Length > 0) {
                if (!TryReadLength(rule, out double thickness)) throw Error("The rule thickness '" + rule + "' is not a length.");
                if (thickness == 0D) return Stacked(above, below, left, right);
                if (Math.Abs(thickness - 0.04D) > 0.001D) throw Error("Unsupported rule thickness '" + rule + "'.");
            }
            OfficeMathExpression fraction = OfficeMath.Fraction(above, below);
            return left.Length == 0 && right.Length == 0 ? fraction : OfficeMath.Delimited(fraction, left, right);
        }

        private string ReadDelimiterGroup() {
            string source = ReadGroupSource();
            if (string.IsNullOrWhiteSpace(source)) return string.Empty;
            var parser = new LatexParser(source, _maximumDepth, _depth, _environmentBudget, default);
            string delimiter = parser.ReadDelimiter();
            parser.SkipWhitespace();
            return parser._position == source.Length ? delimiter : throw Error("One delimiter is expected.");
        }

        /// <summary>The older infix commands, which split the whole group they stand in.</summary>
        private bool TryReadInfix(out string command) {
            foreach (string candidate in new[] { "over", "atop", "choose", "brack", "brace" }) {
                if (!TryReadCommand(candidate)) continue;
                command = candidate;
                return true;
            }
            command = string.Empty;
            return false;
        }

        private static OfficeMathExpression Infix(string command, OfficeMathExpression above, OfficeMathExpression below) => command switch {
            "over" => OfficeMath.Fraction(above, below),
            "atop" => Stacked(above, below, string.Empty, string.Empty),
            "choose" => Stacked(above, below, "(", ")"),
            "brack" => Stacked(above, below, "[", "]"),
            _ => Stacked(above, below, "{", "}")
        };

        // A list is written with a plain separator, or with the exact text of another one. Any other \mathpunct belongs to the formula.
        private static bool MatchesSeparator(string source, int index) => Separators.Any(form => string.CompareOrdinal(source, index, form, 0, form.Length) == 0);

        private static readonly string[] Separators = { "\\mathpunct{}", "\\mathpunct{,}", "\\mathpunct{;}", "\\mathpunct{:}", "\\mathpunct{\\text{" };

        /// <summary>Gives a formula the spacing of a class of atoms.</summary>
        private OfficeMathExpression WithClass(OfficeMathExpression content, Atom atom) {
            _atom = atom;
            bool spaced = atom is Atom.Binary or Atom.Relation or Atom.Punctuation;
            switch (content.Kind) {
                case OfficeMathKind.Operator: return Classified(content, atom);
                case OfficeMathKind.Text when content.Text!.Length == 0: return content;
                case OfficeMathKind.Text or OfficeMathKind.Number or OfficeMathKind.Identifier when spaced:
                    // An operator stands upright, so the slant of a letter becomes part of its character.
                    string text = content.Kind == OfficeMathKind.Identifier && content.LayoutHint != OfficeMathLayoutHint.Upright
                        ? OfficeMathTextTransform.MathAuto(content.Text!) : content.Text!;
                    return Classified(OfficeMath.Operator(text).WithColor(content.Color), atom);
                case OfficeMathKind.UpperLimit or OfficeMathKind.LowerLimit when spaced && LimitBase(content).Text != null || LimitBase(content).Kind == OfficeMathKind.Operator:
                    OfficeMathExpression basis = WithClass(content.Children[0], atom);
                    return content.WithStructure(new[] { basis, content.Children[1] }, content.LayoutHint);
                case OfficeMathKind.Row when spaced && content.Children.All(sign => sign.Kind == OfficeMathKind.Operator && sign.Color == null):
                    return Classified(OfficeMath.Operator(string.Concat(content.Children.Select(sign => sign.Text))).WithColor(content.Color), atom);
            }
            return atom switch {
                Atom.Binary => Between(OfficeMath.Text("\u205F"), content),
                Atom.Relation => Between(OfficeMath.Text("\u2004"), content),
                Atom.Punctuation => OfficeMath.Row(content, OfficeMath.Text(ThinSpace)),
                _ => content
            };
        }

        // A formula with a structure of its own is no operator, but the space around it can be written down.
        private static OfficeMathExpression Between(OfficeMathExpression space, OfficeMathExpression content) => OfficeMath.Row(space, content, space);

        private static OfficeMathExpression LimitBase(OfficeMathExpression expression) {
            while (expression.Kind is OfficeMathKind.UpperLimit or OfficeMathKind.LowerLimit) expression = expression.Children[0];
            return expression;
        }

        /// <summary>Notes the class of an operator unless its character already has it.</summary>
        private static OfficeMathExpression Classified(OfficeMathExpression sign, Atom atom) {
            sign = sign.WithLayoutHint(OfficeMathLayoutHint.None);
            bool own = AtomOf(sign) == atom;
            return sign.WithLayoutHint(atom switch {
                Atom.Binary => own ? OfficeMathLayoutHint.None : OfficeMathLayoutHint.BinaryOperator,
                Atom.Relation => own ? OfficeMathLayoutHint.None : OfficeMathLayoutHint.RelationOperator,
                Atom.Punctuation => own ? OfficeMathLayoutHint.None : OfficeMathLayoutHint.SeparatorOperator,
                Atom.Opening or Atom.Closing when own && sign.Text != "|" => OfficeMathLayoutHint.None,
                _ => OfficeMathLayoutHint.Unspaced
            });
        }

        /// <summary>The class of an operator, or of the operator that carries limits or scripts. Everything else is ordinary.</summary>
        private static Atom AtomOf(OfficeMathExpression expression) {
            if (expression.Kind == OfficeMathKind.Nary && expression.Children[0].Text?.Length == 0) return Atom.Large;
            // Scripts on scripts need braces, which make an ordinary symbol of their base.
            while (expression.Kind is OfficeMathKind.UpperLimit or OfficeMathKind.LowerLimit || HasScripts(expression) && !HasScripts(expression.Children[0])) {
                expression = expression.Children[0];
            }
            if (expression.Kind != OfficeMathKind.Operator) return Atom.Ordinary;
            return expression.LayoutHint switch {
                OfficeMathLayoutHint.Unspaced => Atom.Ordinary,
                OfficeMathLayoutHint.BinaryOperator => Atom.Binary,
                OfficeMathLayoutHint.RelationOperator => Atom.Relation,
                OfficeMathLayoutHint.SeparatorOperator => Atom.Punctuation,
                _ => AtomOf(expression.Text!, OfficeMathSymbols.TryGetValue(expression.Text, out _, out OfficeMathSymbolClass kind) ? kind : null)
            };
        }

        private static bool HasScripts(OfficeMathExpression expression) =>
            expression.Kind is OfficeMathKind.Superscript or OfficeMathKind.Subscript or OfficeMathKind.SubSuperscript;

        /// <summary>Whether a sign after this operator belongs to the number it stands before.</summary>
        internal static bool TakesSign(OfficeMathExpression before) =>
            before.Kind == OfficeMathKind.Operator && AtomOf(before) is Atom.Binary or Atom.Relation or Atom.Punctuation or Atom.Opening;

        private static Atom AtomOf(string text, OfficeMathSymbolClass? kind) => kind switch {
            OfficeMathSymbolClass.Binary => Atom.Binary,
            OfficeMathSymbolClass.Opening => Atom.Opening,
            OfficeMathSymbolClass.Closing or OfficeMathSymbolClass.Fence => Atom.Closing,
            OfficeMathSymbolClass.Punctuation => Atom.Punctuation,
            OfficeMathSymbolClass.Relation => Atom.Relation,
            OfficeMathSymbolClass.Large => Atom.Large,
            // An unlisted mathematical sign is spaced as a relation, as MathML does; letters and ASCII signs are not.
            null when text.Length > 0 && text[0] > '\u007F' && !char.IsSurrogate(text[0]) && !char.IsLetter(text[0]) => Atom.Relation,
            _ => Atom.Ordinary
        };

        // Renderers keep the spacing of a sign that stands alone in its color.
        private OfficeMathExpression ColoredGroup(OfficeColor color) {
            OfficeMathExpression content = ParseGroup();
            _atom = content.Kind == OfficeMathKind.Text && LatexSpace(content.Text!) != null ? Atom.Space : AtomOf(content);
            return Colored(content, color);
        }

        private OfficeMathExpression WithLimit(OfficeMathExpression basis, OfficeMathExpression limit, bool over) {
            // A relation keeps its space when something is written over it.
            Atom atom = AtomOf(basis);
            _atom = atom is Atom.Relation or Atom.Binary ? atom : Atom.Ordinary;
            return over ? OfficeMath.UpperLimit(basis, limit) : OfficeMath.LowerLimit(basis, limit);
        }

        private OfficeMathExpression ParseArrow(string arrow) {
            OfficeMathExpression? below = ParseOption();
            OfficeMathExpression above = ParseArgument();
            OfficeMathExpression expression = OfficeMath.Create(OfficeMathKind.Operator, text: arrow, stretchy: true);
            if (below != null) expression = OfficeMath.LowerLimit(expression, below);
            _atom = Atom.Relation;
            return above.Kind == OfficeMathKind.Text && above.Text!.Length == 0 ? expression : OfficeMath.UpperLimit(expression, above);
        }

        private OfficeMathExpression ParseNegation() {
            SkipWhitespace();
            EnterDepth();
            OfficeMathExpression? relation = _position < _text.Length ? ParseAtom() : null;
            _depth--;
            string? negated = relation?.Kind is OfficeMathKind.Operator or OfficeMathKind.Identifier ? OfficeMathSymbols.Negate(relation.Text!) : null;
            if (negated == null) throw Error("\\not is supported only before a relation that has a negated form.");
            return Symbol(negated, OfficeMathSymbolClass.Relation);
        }

        private OfficeMathExpression ParseBigDelimiter(char side) {
            string delimiter = ReadDelimiter();
            OfficeMathSymbols.TryGetValue(delimiter, out _, out OfficeMathSymbolClass kind);
            _atom = side == 'l' || side == 'g' && kind == OfficeMathSymbolClass.Opening ? Atom.Opening
                : side == 'r' || side == 'g' && kind == OfficeMathSymbolClass.Closing ? Atom.Closing
                : side == 'm' ? Atom.Relation : Atom.Ordinary;
            return delimiter.Length == 0 ? OfficeMath.Text(string.Empty)
                : Classified(OfficeMath.Create(OfficeMathKind.Operator, text: delimiter, stretchy: true), _atom);
        }

        private OfficeMathExpression? ParseSpacing(string command) {
            string source;
            if (command is "hspace" or "mspace") {
                if (Peek('*')) _position++;
                source = ReadGroupSource();
            } else {
                SkipWhitespace();
                int start = _position;
                while (_position < _text.Length && (_text[_position] is '-' or '+' or '.' or ' ' || char.IsDigit(_text[_position]))) _position++;
                _position = Math.Min(_text.Length, _position + 2);
                source = _text.Substring(start, _position - start);
            }
            if (!TryReadLength(source, out double em)) throw Error("'" + source.Trim() + "' is not a length.");
            if (em <= 0D) return null;
            // The spaces of the text model come in fixed widths; the widest ones that fit add up to the length.
            var builder = new StringBuilder();
            int rest = (int)Math.Round(Math.Min(em, 100D) * 18D);
            foreach ((int width, char space) in new[] { (18, '\u2003'), (9, '\u2002'), (6, '\u2004'), (3, '\u2009'), (1, '\u200A') }) {
                for (; rest >= width; rest -= width) builder.Append(space);
            }
            return builder.Length == 0 ? null : Space(builder.ToString());
        }

        /// <summary>Reads a TeX length in em, taking a ten-point font.</summary>
        private static bool TryReadLength(string source, out double em) {
            em = 0D;
            string text = source.Replace(" ", string.Empty);
            if (text.Length < 3) return false;
            double unit = text.Substring(text.Length - 2) switch {
                "em" => 1D, "mu" => 1D / 18D, "ex" => 0.43D, "pt" => 0.1D, "px" => 0.075D,
                "cm" => 2.845D, "mm" => 0.2845D, "in" => 7.227D, "pc" => 1.2D, _ => 0D
            };
            if (unit == 0D || !double.TryParse(text.Substring(0, text.Length - 2), NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint,
                    CultureInfo.InvariantCulture, out double value)) return false;
            em = value * unit;
            return true;
        }

        private OfficeColor ReadColor() {
            string? model = ReadOptionSource()?.Trim();
            string value = ReadGroupSource().Trim();
            OfficeColor color = default;
            bool known;
            if (model == null) known = OfficeColor.TryParse(value, out color) && !color.IsThemeRole;
            else if (model == "HTML") known = OfficeColor.TryParse("#" + value.TrimStart('#'), OfficeColorSyntax.Hex, out color);
            else {
                string[] parts = value.Split(',');
                double scale = model == "RGB" ? 1D : 255D;
                var channels = new byte[3];
                known = model == "gray" ? parts.Length == 1 : model is "rgb" or "RGB" && parts.Length == 3;
                for (int index = 0; known && index < 3; index++) {
                    known = double.TryParse(parts[model == "gray" ? 0 : index].Trim(), NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out double channel) &&
                        channel * scale <= 255D;
                    if (known) channels[index] = (byte)Math.Round(channel * scale);
                }
                if (known) color = OfficeColor.FromRgb(channels[0], channels[1], channels[2]);
            }
            // TeX has no transparent colors.
            return known && color.A == 255 ? color : throw Error("Unsupported color '" + value + "'.");
        }

        private OfficeMathExpression ParseText(Letters letters = default) {
            string source = ReadGroupSource();
            var parts = new List<OfficeMathExpression>();
            var text = new StringBuilder();
            void Flush() {
                if (text.Length > 0) parts.Add(OfficeMath.Text(text.ToString()));
                text.Clear();
            }
            for (int index = 0; index < source.Length; index++) {
                char value = source[index];
                if (value is '{' or '}') continue;
                if (value == '~') {
                    text.Append(' ');
                } else if (value == '$') {
                    int end = source.IndexOf('$', index + 1);
                    if (end < 0) throw Error("A formula inside text is missing its closing dollar sign.");
                    Flush();
                    parts.AddRange(Unwrap(new LatexParser(source.Substring(index + 1, end - index - 1), _maximumDepth, _depth, _environmentBudget, default).ParseBounded()));
                    index = end;
                } else if (value != '\\') {
                    text.Append(letters.Style == LetterStyle.Alphabet
                        ? OfficeMathTextTransform.Alphanumeric(value, letters.Alphabet, letters.Bold, letters.Italic)
                        : value.ToString());
                } else {
                    var command = new LatexParser(source, _maximumDepth, _depth, _environmentBudget, default) { _position = index + 1 };
                    string name = command.ReadCommandName();
                    index = command._position - 1;
                    if (name is "backslash" or "textbackslash" or "textasciitilde" or "textasciicircum" or "ldots" or "dots") {
                        text.Append(name switch { "textasciitilde" => '~', "textasciicircum" => '^', "ldots" or "dots" => '…', _ => '\\' });
                        if (index + 1 < source.Length && char.IsWhiteSpace(source[index + 1])) index++;
                    } else if (name is "_" or "^" or "{" or "}" or "#" or "%" or "&" or "$") {
                        text.Append(name);
                    } else if (Spaces.TryGetValue(name, out string? space)) {
                        text.Append(space);
                    } else if (name is "textbf" or "textit" or "emph" or "texttt" or "textsf" or "textrm" or "text" or "mbox") {
                        Flush();
                        command._position = index - name.Length;
                        parts.Add(command.ParseAtomBounded());
                        index = command._position - 1;
                    } else {
                        throw Error("Unsupported command in mathematical text \\" + name + ".");
                    }
                }
            }
            Flush();
            _atom = Atom.Ordinary;
            return CollapseRow(parts);
        }

        private OfficeMathExpression ParseBounded() {
            EnterDepth();
            return Parse();
        }

        private OfficeMathExpression ParseAtomBounded() {
            EnterDepth();
            return ParseAtom()!;
        }

        private OfficeMathExpression ParseDelimited() {
            string left = ReadDelimiter();
            int rightIndex = FindMatchingRight();
            if (rightIndex < 0) throw Error("A \\left delimiter has no matching \\right.");
            string inner = _text.Substring(_position, rightIndex - _position);
            _position = rightIndex + 6;
            string right = ReadDelimiter();
            OfficeMathExpression expression = ParseDelimitedContent(inner, left, right);
            // The delimiters take the space of their outer sides, which is none.
            _atom = Atom.Closing;
            return expression;
        }

        /// <summary>Splits the content at the \middle delimiters or list separators of its own level.</summary>
        private OfficeMathExpression ParseDelimitedContent(string source, string left, string right) {
            var items = new List<string>();
            string? separator = null;
            int itemStart = 0, braceDepth = 0, delimiterDepth = 0;
            for (int index = 0; index < source.Length; index++) {
                char value = source[index];
                if (value == '{') braceDepth++;
                else if (value == '}' && braceDepth > 0) braceDepth--;
                if (value != '\\') continue;
                if (braceDepth == 0 && (MatchesCommand(source, index, "left") || MatchesCommand(source, index, "begin"))) delimiterDepth++;
                else if (braceDepth == 0 && (MatchesCommand(source, index, "right") || MatchesCommand(source, index, "end"))) delimiterDepth--;
                bool middle = MatchesCommand(source, index, "middle");
                if (braceDepth > 0 || delimiterDepth > 0 || !middle && !MatchesSeparator(source, index)) {
                    index++;
                    continue;
                }
                var parser = new LatexParser(source, _maximumDepth, _depth, _environmentBudget, _letters) { _position = index + (middle ? 7 : 10) };
                string current;
                if (middle) {
                    current = parser.ReadDelimiter();
                } else {
                    if (!parser.StartsWith("{")) continue;
                    current = ParseNested(parser.ReadGroupSource()).ToPlainText();
                }
                if (separator != null && !string.Equals(separator, current, StringComparison.Ordinal)) {
                    throw Error("A delimiter list must use one separator.");
                }
                separator = current;
                items.Add(source.Substring(itemStart, index - itemStart));
                itemStart = parser._position;
                index = itemStart - 1;
            }
            if (separator == null) return OfficeMath.Delimited(ParseNested(source), left, right);
            items.Add(source.Substring(itemStart));
            OfficeMathExpression[] parsed = items.Select(ParseNested).ToArray();
            return separator == "/" && parsed.Length == 2 && left.Length == 0 && right.Length == 0
                ? OfficeMath.SlashedFraction(parsed[0], parsed[1])
                : OfficeMath.DelimiterList(left, right, separator, parsed);
        }

        private string ReadDelimiter() {
            SkipWhitespace();
            if (_position >= _text.Length) throw Error("A delimiter is required.");
            char value = _text[_position++];
            if (value == '\\') {
                string command = ReadCommandName();
                if (command is "{" or "}") return command;
                if (command == "|") return "‖";
                if (command == "backslash") return "\\";
                if (OfficeMathSymbols.TryGetCommand(command, out string delimiter, out _) && IsDelimiter(delimiter)) return delimiter;
                throw Error("Unsupported named delimiter \\" + command + ".");
            }
            // \left. and \right. are TeX's invisible delimiters.
            return value switch {
                '.' => string.Empty,
                '<' => "⟨",
                '>' => "⟩",
                _ when IsDelimiter(value.ToString()) => value.ToString(),
                _ => throw Error("'" + value + "' is not a delimiter.")
            };
        }

        internal static bool IsDelimiter(string text) => text is "/" or "\\" or "↑" or "↓" or "↕" or "⇑" or "⇓" or "⇕" ||
            text is not ("!" or "′") && OfficeMathSymbols.TryGetValue(text, out _, out OfficeMathSymbolClass kind) &&
            kind is OfficeMathSymbolClass.Opening or OfficeMathSymbolClass.Closing or OfficeMathSymbolClass.Fence ||
            // Documents use other brackets too.
            text.Length == 1 && text[0] > '\u007F' && CharUnicodeInfo.GetUnicodeCategory(text[0]) is
                UnicodeCategory.OpenPunctuation or UnicodeCategory.ClosePunctuation;

        private int FindMatchingRight() {
            int braceDepth = 0;
            int delimiterDepth = 0;
            for (int index = _position; index < _text.Length - 5; index++) {
                if (_text[index] == '\\') {
                    if (braceDepth == 0 && MatchesCommand(_text, index, "left")) {
                        delimiterDepth++;
                    } else if (braceDepth == 0 && MatchesCommand(_text, index, "right")) {
                        if (delimiterDepth == 0) return index;
                        delimiterDepth--;
                    }
                    // Escaped braces must not affect structural brace depth.
                    index++;
                    continue;
                }
                if (_text[index] == '{') braceDepth++;
                else if (_text[index] == '}' && braceDepth > 0) braceDepth--;
            }
            return -1;
        }
    }
}
