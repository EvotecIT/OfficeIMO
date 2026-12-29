using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Globalization;
using System.Text;
using Expr = OfficeIMO.Drawing.OfficeMath;
using static OfficeIMO.OpenXml.Internal.OfficeMathText;

namespace OfficeIMO.Word {
    /// <summary>One stretch of an equation that is set on a single line; a long equation offers several.</summary>
    internal sealed class WordEquationLayoutPiece {
        internal WordEquationLayoutPiece(OfficeMathExpression expression, string text, bool startsLine, bool startsRelation, bool hasManualBreak, bool isAlignmentPoint,
            OfficeMathExpression lineStart) {
            Expression = expression;
            LineStart = lineStart;
            Text = text;
            StartsLine = startsLine;
            StartsRelation = startsRelation;
            HasManualBreak = hasManualBreak;
            IsAlignmentPoint = isAlignmentPoint;
        }

        internal OfficeMathExpression Expression { get; }
        /// <summary>The piece as it stands at the start of a line, where an operator keeps no space before it.</summary>
        internal OfficeMathExpression LineStart { get; }
        /// <summary>The part of <see cref="WordEquation.Text"/> this piece shows.</summary>
        internal string Text { get; }
        /// <summary>Whether the document breaks the line before this piece.</summary>
        internal bool StartsLine { get; }
        /// <summary>Whether the piece opens with a relation such as "=", where Word rather breaks a display equation.</summary>
        internal bool StartsRelation { get; }
        /// <summary>Whether the author chose this operator to break at. Word breaks there only when the equation is too long for its line.</summary>
        internal bool HasManualBreak { get; }
        /// <summary>Whether the piece opens at the point its line is aligned by with the document's other lines.</summary>
        internal bool IsAlignmentPoint { get; }
    }

    // How Word sets OMML on the page: letter shapes, spacing around operators, limits and hidden parts.
    // ToExpression keeps the plain structure for authoring and markup export.
    internal static partial class WordMath {
        private const double ThinSpace = 1D / 6D, MediumSpace = 2D / 9D, ThickSpace = 5D / 18D;
        private const string Relations = "=<>:∷∣∥⊂⊃⊆⊇⊥⊢⊣⊨∝∈∉∋";
        private const string BinaryOperators = "+-−±∓×÷*∗·⋅∘∙∪∩∧∨⊕⊖⊗⊙∖⊎⊓⊔";
        private const string Integrals = "∫∬∭∮∯∰∱∲∳";
        // Far more than a page holds. Rows of different lengths are padded, so a small file can describe an enormous grid.
        private const int MaximumLayoutGridCells = 10_000;

        private enum MathAtom { Ordinary, Binary, Relation, Opening, Closing, Punctuation, Break, Alignment }

        private sealed class MathItem {
            internal MathItem(MathAtom atom, OfficeMathExpression? expression, string text) {
                Atom = atom;
                Expression = expression;
                Text = text;
            }

            internal MathAtom Atom { get; set; }
            internal OfficeMathExpression? Expression { get; set; }
            internal string Text { get; }
            internal bool HasManualBreak { get; set; }
            internal bool IsAlignmentPoint { get; set; }
        }

        private readonly struct LayoutContext {
            internal LayoutContext(bool display, bool inDisplay, bool script, bool sideIntegrals, bool sideLimits, Func<OfficeXmlNode, OfficeColor?>? color) {
                Display = display;
                InDisplay = inDisplay;
                Script = script;
                SideIntegrals = sideIntegrals;
                SideLimits = sideLimits;
                Color = color;
            }

            internal bool Display { get; }
            /// <summary>Whether the whole equation is a display equation, whatever part of it this is.</summary>
            internal bool InDisplay { get; }
            internal bool Script { get; }
            internal bool SideIntegrals { get; }
            internal bool SideLimits { get; }
            /// <summary>The color of a run, or of the lines and fences of a structure; null when the whole equation has one.</summary>
            internal Func<OfficeXmlNode, OfficeColor?>? Color { get; }
            internal LayoutContext InScript => new LayoutContext(false, InDisplay, true, SideIntegrals, SideLimits, Color);
            internal LayoutContext Inline => new LayoutContext(false, InDisplay, Script, SideIntegrals, SideLimits, Color);
        }

        internal static double ReadWrapIndent(OfficeXmlNode settings) =>
            double.TryParse(ReadMathValue(FindFirstChild(settings.Child(MathNamespaceId, "mathPr"), "wrapIndent")), NumberStyles.Integer,
                CultureInfo.InvariantCulture, out double twips) && twips >= 0D ? twips / 20D : 72D;

        /// <summary>The equation as pieces that may wrap between them, in reading order; none when it holds a grid too large to lay out.</summary>
        /// <remarks><paramref name="color"/> tells the color of a run or a structure, for an equation whose parts have different ones.</remarks>
        internal static IReadOnlyList<WordEquationLayoutPiece> ToLayoutPieces(OfficeXmlNode element, OfficeXmlNode settings, bool display, Func<OfficeXmlNode, OfficeColor?>? color = null) {
            EnsureMaximumProjectionDepth(element, DefaultMaximumProjectionDepth);
            if (HasOversizedGrid(element)) return Array.Empty<WordEquationLayoutPiece>();
            OfficeXmlNode defaults = settings.Child(MathNamespaceId, "mathPr");
            var context = new LayoutContext(display, display, false,
                ReadMathValue(FindFirstChild(defaults, "intLim")) != "undOvr",
                ReadMathValue(FindFirstChild(defaults, "naryLim")) == "subSup", color);
            var pieces = new List<WordEquationLayoutPiece>();
            bool startsLine = false;
            IEnumerable<OfficeXmlNode> equations = element.Is(MathNamespaceId, "oMathPara")
                ? MathChildren(element).Where(child => !IsMathProperties(child))
                : new[] { element };
            foreach (OfficeXmlNode equation in equations) {
                List<MathItem> items = LayoutItems(equation, context);
                var current = new List<MathItem>();
                void Flush() {
                    if (current.Count == 0) return;
                    OfficeMathExpression piece = Collapse(current), lineStart = piece;
                    if (current[0].Atom is (MathAtom.Relation or MathAtom.Binary) && current[0].Expression is { Kind: OfficeMathKind.Operator } opening) {
                        current[0].Expression = SpacedOperator(opening.Text!, opening.PaintText, 0D,
                            current[0].Atom == MathAtom.Relation ? ThickSpace : MediumSpace, opening.LargeOperator).WithColor(opening.Color);
                        lineStart = Collapse(current);
                    }
                    pieces.Add(new WordEquationLayoutPiece(piece, string.Concat(current.Select(item => item.Text)), startsLine,
                        current[0].Atom == MathAtom.Relation, IsOperator(current[0]) && current[0].HasManualBreak,
                        IsOperator(current[0]) && current[0].IsAlignmentPoint, lineStart));
                    current.Clear();
                    startsLine = false;
                }

                int depth = 0;
                foreach (MathItem item in items) {
                    if (item.Atom == MathAtom.Break) {
                        Flush();
                        startsLine = pieces.Count > 0;
                        continue;
                    }
                    // Word breaks a long equation at an operator that no fence encloses: before it in a display equation, after it in a line of text.
                    bool breaks = depth == 0 && IsOperator(item);
                    if ((breaks || IsOperator(item) && item.HasManualBreak) && display && current.Count > 0) Flush();
                    if (item.Atom == MathAtom.Opening) depth++;
                    else if (item.Atom == MathAtom.Closing && depth > 0) depth--;
                    current.Add(item);
                    if (breaks && !display) Flush();
                }
                Flush();
            }
            return pieces;
        }

        private static bool IsOperator(MathItem item) => item.Atom is MathAtom.Relation or MathAtom.Binary;

        private static bool HasOversizedGrid(OfficeXmlNode equation) => equation.DescendantElements().Any(node => {
            bool array = node.Is(MathNamespaceId, "eqArr");
            if (!array && !node.Is(MathNamespaceId, "m")) return false;
            long rows = 0, columns = 1;
            foreach (OfficeXmlNode row in FindChildren(node, array ? "e" : "mr")) {
                rows++;
                columns = Math.Max(columns, array
                    ? 1 + CountAlignmentPoints(row)
                    : FindChildren(row, "e").Count());
            }
            return rows * columns > MaximumLayoutGridCells;
        });

        // The alignment points AppendLayoutItems finds in a row of an equation array, also those in tracked text.
        private static int CountAlignmentPoints(OfficeXmlNode container) {
            int points = 0;
            foreach (OfficeXmlNode child in MathChildren(container)) {
                if (IsMathProperties(child)) continue;
                if (IsAlignmentRun(child)) points++;
                else if (child.Is(MathNamespaceId, "r")) {
                    if (!IsNormalTextRun(child))
                        points += RunContent(child).Where(content => content.Is(MathNamespaceId, "t")).Sum(text => MathTokenText(text).Count(value => value == ArrayMarker));
                } else if (child.NamespaceId != MathNamespaceId || child.LocalName is "oMath" or "oMathPara") points += CountAlignmentPoints(child);
            }
            return points;
        }

        private static string LinearText(OfficeXmlNode node) {
            var builder = new BoundedStringBuilder(long.MaxValue);
            AppendText(builder, node);
            return builder.ToString();
        }

        private static List<MathItem> LayoutItems(OfficeXmlNode container, LayoutContext context, bool arrayRow = false) {
            var items = new List<MathItem>();
            AppendLayoutItems(items, container, context, arrayRow);
            // A sign without a left operand belongs to what follows it, and one without a right operand to what precedes it.
            MathAtom previous = MathAtom.Opening;
            for (int index = 0; index < items.Count; index++) {
                MathItem item = items[index];
                if (item.Atom == MathAtom.Binary &&
                    (previous is MathAtom.Opening or MathAtom.Binary or MathAtom.Relation or MathAtom.Punctuation or MathAtom.Break or MathAtom.Alignment && !HasLeftOperand(items, index) ||
                     index == items.Count - 1 || items[index + 1].Atom is MathAtom.Closing or MathAtom.Relation or MathAtom.Punctuation)) {
                    item.Atom = MathAtom.Ordinary;
                }
                previous = item.Atom;
            }
            foreach (MathItem item in items) {
                if (item.Expression is not { Kind: OfficeMathKind.Operator, OperatorForm: null } expression) continue;
                (double left, double right) = context.Script ? (0D, 0D) : item.Atom switch {
                    MathAtom.Relation => (ThickSpace, ThickSpace),
                    MathAtom.Binary => (MediumSpace, MediumSpace),
                    MathAtom.Punctuation => (0D, ThinSpace),
                    _ => (0D, 0D)
                };
                item.Expression = SpacedOperator(expression.Text!, expression.PaintText, left, right, expression.LargeOperator).WithColor(expression.Color);
            }
            return items;
        }

        // An alignment point sits inside a formula, as in "a &+ b"; the operand is before it.
        private static bool HasLeftOperand(List<MathItem> items, int index) {
            for (int previous = index - 1; previous >= 0; previous--) {
                if (items[previous].Atom == MathAtom.Alignment) continue;
                return items[previous].Atom is MathAtom.Ordinary or MathAtom.Closing;
            }
            return false;
        }

        private static OfficeMathExpression SpacedOperator(string text, string? paint, double left, double right, bool? large = false) {
            string Em(double value) => value.ToString("0.####", CultureInfo.InvariantCulture) + "em";
            OfficeMathExpression value = Expr.Create(OfficeMathKind.Operator, text: text, stretchy: false, largeOperator: large,
                operatorForm: "infix", operatorLeftSpace: Em(left), operatorRightSpace: Em(right));
            return paint == null ? value : value.WithPaintText(paint);
        }

        private static void AppendLayoutItems(List<MathItem> items, OfficeXmlNode container, LayoutContext context, bool arrayRow) {
            foreach (OfficeXmlNode child in MathChildren(container)) {
                if (IsMathProperties(child)) continue;
                if (child.Is(MathNamespaceId, "r")) {
                    // Earlier versions of OfficeIMO separated the columns of an equation array with empty marked runs.
                    if (arrayRow && IsAlignmentRun(child)) items.Add(new MathItem(MathAtom.Alignment, null, string.Empty));
                    else AppendRunItems(items, child, arrayRow, context.Color?.Invoke(child));
                } else if (child.NamespaceId != MathNamespaceId || child.LocalName is "oMath" or "oMathPara" or "box") {
                    if (child.IsW("br") || child.IsW("cr")) items.Add(new MathItem(MathAtom.Break, null, string.Empty));
                    else if (child.Is(MathNamespaceId, "box")) {
                        int first = items.Count;
                        AppendLayoutItems(items, FindFirstChild(child, "e"), context, arrayRow: false);
                        MarkFirst(items, first, FindFirstChild(FindFirstChild(child, "boxPr"), "brk").Exists, alignmentPoint: false);
                    } else AppendLayoutItems(items, child, context, arrayRow);
                } else if (child.LocalName != "t") {
                    OfficeMathExpression structure = LayoutComposite(child, context);
                    // A structure that draws nothing itself, such as a phantom that shows its content, can be its content, which has its own color.
                    items.Add(new MathItem(MathAtom.Ordinary, structure.Color == null ? structure.WithColor(context.Color?.Invoke(child)) : structure, LinearText(child)));
                }
            }
        }

        private static void MarkFirst(List<MathItem> items, int start, bool manualBreak, bool alignmentPoint) {
            while (start < items.Count && items[start].Atom == MathAtom.Break) start++;
            if (start == items.Count) return;
            items[start].HasManualBreak |= manualBreak;
            items[start].IsAlignmentPoint |= alignmentPoint;
        }

        private static void AppendRunItems(List<MathItem> items, OfficeXmlNode run, bool arrayRow, OfficeColor? color) {
            int first = items.Count;
            OfficeXmlNode properties = FindFirstChild(run, "rPr");
            List<OfficeXmlNode> content = RunContent(run).ToList();
            OfficeXmlNode format = content.FirstOrDefault(child => child.IsW("rPr"));
            bool normal = IsNormalTextRun(run);
            string? style = ReadMathValue(FindFirstChild(properties, "sty"));
            bool bold = normal ? format.Child(WordXml.W, "b") is { Exists: true } b && b.OnOff() == true : style is "b" or "bi";
            bool italic = normal ? format.Child(WordXml.W, "i") is { Exists: true } i && i.OnOff() == true : style is not ("p" or "b");
            OfficeMathAlphabet alphabet = ReadMathValue(FindFirstChild(properties, "scr")) switch {
                "script" => OfficeMathAlphabet.Script,
                "fraktur" => OfficeMathAlphabet.Fraktur,
                "double-struck" => OfficeMathAlphabet.DoubleStruck,
                "sans-serif" => OfficeMathAlphabet.SansSerif,
                "monospace" => OfficeMathAlphabet.Monospace,
                _ => OfficeMathAlphabet.Roman
            };
            foreach (OfficeXmlNode child in content) {
                if (child.IsW("br") || child.IsW("cr")) {
                    items.Add(new MathItem(MathAtom.Break, null, string.Empty));
                } else if (child.Is(MathNamespaceId, "t")) {
                    string text = MathTokenText(child);
                    if (normal) {
                        if (text.Length > 0) items.Add(new MathItem(MathAtom.Ordinary, Token(OfficeMathKind.Text, text, text, alphabet, bold, italic), text));
                    } else {
                        AppendTokens(items, text, alphabet, bold, italic, arrayRow);
                    }
                }
            }
            for (int index = first; index < items.Count; index++) items[index].Expression = items[index].Expression?.WithColor(color);
            MarkFirst(items, first, FindFirstChild(properties, "brk").Exists, FindFirstChild(properties, "aln") is { Exists: true } aligned && IsOn(aligned));
        }

        // Word tracks a change of a run inside a formula with a mark that holds the run's formatting and text.
        private static IEnumerable<OfficeXmlNode> RunContent(OfficeXmlNode run) {
            foreach (OfficeXmlNode child in MathChildren(run)) {
                if (!child.IsTrackedChangeContainer()) yield return child;
                else foreach (OfficeXmlNode content in MathChildren(child)) yield return content;
            }
        }

        private static void AppendTokens(List<MathItem> items, string text, OfficeMathAlphabet alphabet, bool bold, bool italic, bool arrayRow) {
            for (int start = 0; start < text.Length;) {
                char value = text[start];
                int end = start + 1;
                if (IsAsciiDigit(value)) {
                    while (end < text.Length && (IsAsciiDigit(text[end]) ||
                        text[end] is '.' or ',' && end + 1 < text.Length && IsAsciiDigit(text[end + 1]))) end++;
                    string number = text.Substring(start, end - start);
                    items.Add(new MathItem(MathAtom.Ordinary, Token(OfficeMathKind.Number, number, number, alphabet, bold, false), number));
                } else if (char.IsWhiteSpace(value)) {
                    while (end < text.Length && char.IsWhiteSpace(text[end])) end++;
                    // The punctuation already brings its own space.
                    if (items.Count > 0 && items[items.Count - 1].Atom == MathAtom.Punctuation) {
                        items.Add(new MathItem(MathAtom.Punctuation, null, text.Substring(start, end - start)));
                        start = end;
                        continue;
                    }
                    for (int space = start; space < end; space++)
                        items.Add(new MathItem(MathAtom.Ordinary, SmallSpace(), text.Substring(space, 1)));
                } else if (char.IsLetter(value) || char.IsSurrogate(value) || IsCombining(value)) {
                    while (end < text.Length && (char.IsLetter(text[end]) || char.IsSurrogate(text[end]) || IsCombining(text[end]))) end++;
                    string letters = text.Substring(start, end - start);
                    items.Add(new MathItem(MathAtom.Ordinary, Token(OfficeMathKind.Identifier, letters, letters, alphabet, bold, italic), letters));
                } else {
                    string symbol = value.ToString();
                    // An ampersand marks an alignment point only in the runs of an equation array's row; elsewhere it is a character.
                    MathAtom atom = arrayRow && value == ArrayMarker ? MathAtom.Alignment : Classify(value);
                    if (atom == MathAtom.Alignment) {
                        items.Add(new MathItem(atom, null, symbol));
                    } else {
                        string? paint = value switch { '-' => "−", '*' => "∗", '\'' => "′", _ => null };
                        OfficeMathExpression expression = Expr.Create(OfficeMathKind.Operator, text: symbol, stretchy: false,
                            largeOperator: value is '∑' or '∏' or '∐' || Integrals.IndexOf(value) >= 0);
                        items.Add(new MathItem(atom, paint == null ? expression : expression.WithPaintText(paint), symbol));
                    }
                }
                start = end;
            }
        }

        private static bool IsAsciiDigit(char value) => value is >= '0' and <= '9';

        private static bool IsCombining(char value) => value is >= '\u0300' and <= '\u036f' or >= '\u20d0' and <= '\u20ff';

        private static MathAtom Classify(char value) {
            if (value is ',' or ';') return MathAtom.Punctuation;
            if (value is '(' or '[' or '{' or '⟨' or '⌊' or '⌈') return MathAtom.Opening;
            if (value is ')' or ']' or '}' or '⟩' or '⌋' or '⌉' or '!') return MathAtom.Closing;
            if (BinaryOperators.IndexOf(value) >= 0) return MathAtom.Binary;
            if (Relations.IndexOf(value) >= 0 || value is >= '\u2190' and <= '\u21ff' or >= '\u223c' and <= '\u228b' or >= '\u27f5' and <= '\u27ff')
                return MathAtom.Relation;
            return MathAtom.Ordinary;
        }

        private static OfficeMathExpression Token(OfficeMathKind kind, string text, string letters, OfficeMathAlphabet alphabet, bool bold, bool italic) {
            OfficeMathExpression token = Expr.Create(kind, text: text);
            var painted = new StringBuilder(letters.Length * 2);
            foreach (char letter in letters) painted.Append(OfficeMathTextTransform.Alphanumeric(letter, alphabet, bold, italic));
            string paint = painted.ToString();
            return paint == text ? token : token.WithPaintText(paint);
        }

        // The math space nodes the shared tree has take a full line's height; an invisible full stop takes only its width.
        private static OfficeMathExpression SmallSpace() => Expr.Phantom(Expr.Text("."));

        private static OfficeMathExpression Collapse(IReadOnlyList<MathItem> items) {
            var row = new List<OfficeMathExpression>();
            for (int index = 0; index < items.Count; index++) {
                if (items[index].Expression is { } expression) row.Add(expression);
            }
            // Always a row, so an operator that stands alone keeps the spacing its form asks for.
            return row.Count == 0 ? Expr.Text(string.Empty)
                : row.Count == 1 && row[0].Kind != OfficeMathKind.Operator ? row[0] : Expr.Row(row.ToArray());
        }

        private static OfficeMathExpression LayoutChild(OfficeXmlNode element, string localName, LayoutContext context) {
            OfficeXmlNode child = FindFirstChild(element, localName);
            return child.IsNone ? Expr.Text(string.Empty) : Collapse(LayoutItems(child, context));
        }

        private static bool HasContent(OfficeXmlNode element, string localName) {
            OfficeXmlNode child = FindFirstChild(element, localName);
            return child.Exists && LinearText(child).Length > 0;
        }

        private static OfficeMathExpression LayoutComposite(OfficeXmlNode element, LayoutContext context) {
            LayoutContext script = context.InScript;
            switch (element.LocalName) {
                case "f":
                    // The parts of an inline fraction are script size and set tight like scripts.
                    LayoutContext part = context.Display || context.InDisplay || ReadFractionType(element) is MathFractionType.Skewed or MathFractionType.Linear
                        ? context.Inline : context.InScript;
                    OfficeMathExpression numerator = LayoutChild(element, "num", part);
                    OfficeMathExpression denominator = LayoutChild(element, "den", part);
                    return ReadFractionType(element) switch {
                        MathFractionType.Skewed => Expr.SlashedFraction(numerator, denominator),
                        MathFractionType.Linear => Expr.Row(numerator, SpacedOperator("/", null, 0D, 0D), denominator),
                        MathFractionType.NoBar => Expr.Stack(numerator, denominator),
                        _ => Expr.Fraction(numerator, denominator)
                    };
                case "rad":
                    OfficeMathExpression radicand = LayoutChild(element, "e", context);
                    return HasContent(element, "deg") && !IsHidden(element, "degHide")
                        ? Expr.Radical(radicand, LayoutChild(element, "deg", script)) : Expr.Radical(radicand);
                case "sSup":
                    return Expr.Superscript(LayoutChild(element, "e", context), LayoutChild(element, "sup", script));
                case "sSub":
                    return Expr.Subscript(LayoutChild(element, "e", context), LayoutChild(element, "sub", script));
                case "sSubSup":
                    return Expr.SubSuperscript(LayoutChild(element, "e", context), LayoutChild(element, "sub", script), LayoutChild(element, "sup", script));
                case "sPre":
                    return Expr.LeftSubSuperscript(LayoutChild(element, "e", context), LayoutChild(element, "sub", script), LayoutChild(element, "sup", script));
                case "nary":
                case "int":
                    return LayoutNary(element, context);
                case "func":
                    OfficeXmlNode name = FindFirstChild(element, "fName");
                    if (!HasContent(element, "fName")) return LayoutChild(element, "e", context);
                    // Word separates the name from its argument, except before a fence.
                    bool fenced = MathChildren(FindFirstChild(element, "e")).FirstOrDefault(child => !IsMathProperties(child)).Is(MathNamespaceId, "d");
                    return fenced || context.Script
                        ? Expr.Row(Collapse(LayoutItems(name, context)), LayoutChild(element, "e", context))
                        : Expr.Row(Collapse(LayoutItems(name, context)), SmallSpace(), LayoutChild(element, "e", context));
                case "acc":
                    return Expr.Accent(LayoutChild(element, "e", context), ReadCharacterOrDefault(element, "chr", "\u0302"));
                case "bar":
                    return ReadCharacter(element, "pos").Value == "top"
                        ? Expr.Overbar(LayoutChild(element, "e", context)) : Expr.Underbar(LayoutChild(element, "e", context));
                case "groupChr":
                    bool above = ReadCharacter(element, "pos").Value == "top";
                    string group = ReadCharacterOrDefault(element, "chr", above ? "\u23de" : "\u23df");
                    // The character itself stands on the line when it is aligned to its own side, as an arrow with its label does.
                    if (group.Length > 0 && above != (ReadCharacter(element, "vertJc").Value == "bot")) {
                        OfficeMathExpression sign = Expr.Create(OfficeMathKind.Operator, text: group, stretchy: true).WithLayoutHint(OfficeMathLayoutHint.Unspaced);
                        OfficeMathExpression label = LayoutChild(element, "e", script);
                        return above ? Expr.LowerLimit(sign, label) : Expr.UpperLimit(sign, label);
                    }
                    return Expr.Accent(LayoutChild(element, "e", context), group)
                        .WithLayoutHint(above ? OfficeMathLayoutHint.None : OfficeMathLayoutHint.AccentBelow);
                case "d":
                    return LayoutDelimited(element, context);
                case "m":
                    return LayoutMatrix(element, context);
                case "eqArr":
                    return LayoutEquationArray(element, context);
                case "limLow":
                    return Expr.LowerLimit(LayoutChild(element, "e", context), LayoutChild(element, "lim", script));
                case "limUpp":
                    return Expr.UpperLimit(LayoutChild(element, "e", context), LayoutChild(element, "lim", script));
                case "borderBox":
                    return BoxExpression(element, LayoutChild(element, "e", context), context.Color?.Invoke(element));
                case "phant":
                    return PhantomExpression(element, LayoutChild(element, "e", context));
                default:
                    return Collapse(LayoutItems(element, context));
            }
        }

        private static OfficeMathExpression LayoutNary(OfficeXmlNode element, LayoutContext context) {
            string character = ReadCharacterOrDefault(element, "chr", "∫");
            bool integral = character.Length == 1 && Integrals.IndexOf(character[0]) >= 0;
            string? location = ReadMathValue(FindFirstChild(FindFirstChild(element, "naryPr"), "limLoc"));
            bool side = !context.Display || (location ?? (integral ? context.SideIntegrals : context.SideLimits) switch {
                true => "subSup",
                _ => "undOvr"
            }) == "subSup";
            bool lower = HasContent(element, "sub") && !IsHidden(element, "subHide");
            bool upper = HasContent(element, "sup") && !IsHidden(element, "supHide");
            LayoutContext script = context.InScript;
            OfficeMathExpression content = LayoutChild(element, "e", context);
            if (character.Length == 0) return content;
            if (!side && (lower || upper)) {
                return Expr.Nary(character, content, lower ? LayoutChild(element, "sub", script) : null, upper ? LayoutChild(element, "sup", script) : null)
                    .WithLayoutHint(OfficeMathLayoutHint.None);
            }
            OfficeMathExpression sign = SpacedOperator(character, null, 0D, 0D, large: true);
            OfficeMathExpression limits = lower && upper
                ? Expr.SubSuperscript(sign, LayoutChild(element, "sub", script), LayoutChild(element, "sup", script))
                : lower ? Expr.Subscript(sign, LayoutChild(element, "sub", script))
                : upper ? Expr.Superscript(sign, LayoutChild(element, "sup", script)) : sign;
            return Expr.Row(limits, content);
        }

        private static OfficeMathExpression LayoutDelimited(OfficeXmlNode element, LayoutContext context) {
            string begin = ReadCharacterOrDefault(element, "begChr", "("), end = ReadCharacterOrDefault(element, "endChr", ")");
            string separator = ReadCharacterOrDefault(element, "sepChr", "|");
            OfficeMathExpression[] parts = FindChildren(element, "e").Select(part => Collapse(LayoutItems(part, context))).ToArray();
            if (parts.Length == 0) parts = new[] { Expr.Text(string.Empty) };
            return parts.Length > 1 ? Expr.DelimiterList(begin, end, separator, parts) : Expr.Delimited(parts[0], begin, end);
        }

        private static OfficeMathExpression LayoutMatrix(OfficeXmlNode element, LayoutContext context) {
            List<List<OfficeMathExpression>> rows = FindChildren(element, "mr")
                .Select(row => FindChildren(row, "e").Select(cell => Collapse(LayoutItems(cell, context.Inline))).ToList()).ToList();
            // The shared matrix always draws brackets; Word's matrix has only the fence its delimiter object gives it.
            OfficeMathExpression grid = Grid(rows);
            return grid.WithColumnAlignment(ReadColumnAlignment(element, grid.ColumnCount));
        }

        /// <summary>Whether an equation holds nothing but an equation array with maximum distribution.</summary>
        internal static bool FillsColumn(OfficeXmlNode math) {
            if (math.IsNone) return false;
            OfficeXmlNode[] content = MathChildren(math).Where(child => !IsMathProperties(child)).ToArray();
            if (content.Length != 1) return false;
            if (content[0].Is(MathNamespaceId, "oMath")) return FillsColumn(content[0]);
            OfficeXmlNode distribution = FindFirstChild(FindFirstChild(content[0], "eqArrPr"), "maxDist");
            return content[0].Is(MathNamespaceId, "eqArr") && distribution.Exists && ReadMathValue(distribution) is not ("0" or "off" or "false");
        }

        private static OfficeMathExpression LayoutEquationArray(OfficeXmlNode element, LayoutContext context) {
            var rows = new List<List<OfficeMathExpression>>();
            foreach (OfficeXmlNode row in FindChildren(element, "e")) {
                var cells = new List<OfficeMathExpression>();
                var current = new List<MathItem>();
                foreach (MathItem item in LayoutItems(row, context, arrayRow: true)) {
                    if (item.Atom == MathAtom.Alignment) {
                        cells.Add(Collapse(current));
                        current.Clear();
                    } else {
                        current.Add(item);
                    }
                }
                cells.Add(Collapse(current));
                rows.Add(cells);
            }
            return Grid(rows).WithLayoutHint(OfficeMathLayoutHint.AlignedColumns);
        }

        private static OfficeMathExpression Grid(List<List<OfficeMathExpression>> rows) {
            int columns = Math.Max(1, rows.Count == 0 ? 1 : rows.Max(row => row.Count));
            var cells = new List<OfficeMathExpression>();
            foreach (List<OfficeMathExpression> row in rows) {
                for (int column = 0; column < columns; column++) cells.Add(column < row.Count ? row[column]
                    : Expr.Text(string.Empty).WithLayoutHint(OfficeMathLayoutHint.MissingCell));
            }
            if (cells.Count == 0) cells.Add(Expr.Text(string.Empty));
            return Expr.Create(OfficeMathKind.EquationArray, children: cells, rowCount: cells.Count / columns, columnCount: columns);
        }
    }
}
