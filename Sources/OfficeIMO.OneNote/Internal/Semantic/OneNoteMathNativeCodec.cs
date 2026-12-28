using OfficeIMO.Drawing;
using System.Text;

namespace OfficeIMO.OneNote;

internal static class OneNoteMathNativeCodec {
    internal const char ObjectStart = '\uFDD0';
    internal const char ObjectSeparator = '\uFDEE';
    internal const char ObjectEnd = '\uFDEF';
    private const byte TextAtomMarker = 0xF0;
    private const byte IdentifierAtomMarker = 0xF1;
    private const byte NumberAtomMarker = 0xF2;
    private const byte OperatorAtomMarker = 0xF3;
    // An operator or accent that is told to keep its size or to grow.
    private const byte FixedSizeMarker = 0xF4;
    private const byte StretchedMarker = 0xF5;
    // The alignment byte of a grid keeps the value OneNote writes in its low bits. The high bits hold the position in this
    // list, from one, of the alignment that all columns share.
    private const byte GridAlignment = 1;
    private const string SharedColumnAlignments = "clr";
    // The alignment byte of a boxed formula and of a phantom holds the flags of the Text Object Model.
    private const byte BoxHidesFrame = 0x0F, BoxOtherStrikes = 0x30, BoxFallingStrike = 0x40, BoxRisingStrike = 0x80;
    private const byte PhantomShows = 1, PhantomZeroWidth = 2, PhantomZeroAscent = 4, PhantomZeroDescent = 8;

    internal sealed class EncodedRun {
        internal EncodedRun(string text, OneNoteMathInlineDescriptor descriptor) { Text = text; Descriptor = descriptor; }
        internal string Text { get; }
        internal OneNoteMathInlineDescriptor Descriptor { get; }
    }

    internal static IReadOnlyList<EncodedRun> Encode(OfficeMathExpression expression) {
        ArgumentNullException.ThrowIfNull(expression);
        var runs = new List<EncodedRun>();
        AppendBoundaryGroup(expression, runs);
        return runs;
    }

    private static void AppendBoundaryGroup(OfficeMathExpression expression, IList<EncodedRun> runs) {
        var descriptor = new OneNoteMathInlineDescriptor { Type = 12, Count = 1 };
        runs.Add(new EncodedRun(ObjectStart.ToString(), descriptor));
        AppendTopLevel(expression, runs);
        runs.Add(new EncodedRun(ObjectEnd.ToString(), new OneNoteMathInlineDescriptor { Type = 12 }));
    }

    internal static OfficeMathExpression Canonicalize(OfficeMathExpression expression) {
        var runs = new List<OneNoteTextRun>();
        foreach (EncodedRun encoded in Encode(expression)) {
            var run = new OneNoteTextRun { Text = encoded.Text, MathDescriptor = encoded.Descriptor };
            run.Style.IsMath = true;
            runs.Add(run);
        }
        return Decode(runs);
    }

    internal static OfficeMathExpression CanonicalizeLosslessly(OfficeMathExpression expression) {
        expression = NativeStructure(expression);
        OfficeMathExpression canonical = Canonicalize(expression);
        if (!expression.Equals(canonical)) {
            throw new OneNoteFormatException(
                "ONENOTE_WRITE_MATH_LOSS",
                "The structured expression cannot be represented by native OneNote math without changing its semantic tree.");
        }
        return canonical;
    }

    internal static bool SameNativeStructure(OfficeMathExpression? expected, OfficeMathExpression? actual) =>
        expected == null || actual == null ? expected == actual : NativeStructure(expected).Equals(NativeStructure(actual));

    /// <summary>
    /// The expression without the details of its setting that OneNote decides itself: upright names and limits beside a sign.
    /// Stretching and the alignment of columns stay, so a write that would lose them fails.
    /// </summary>
    private static OfficeMathExpression NativeStructure(OfficeMathExpression expression) {
        OfficeMathExpression[] children = expression.Children.Select(NativeStructure).ToArray();
        if (expression.Kind == OfficeMathKind.Row) {
            // Native math has no nested rows.
            children = children.SelectMany(child => child.Kind == OfficeMathKind.Row && child.Color == null ? child.Children : new[] { child }).ToArray();
        }
        OfficeMathLayoutHint hint = expression.Kind is OfficeMathKind.Box or OfficeMathKind.Phantom || expression.LayoutHint is OfficeMathLayoutHint.NoBar or OfficeMathLayoutHint.AccentBelow or OfficeMathLayoutHint.AlignedColumns
            ? expression.LayoutHint : OfficeMathLayoutHint.None;
        return expression.WithStructure(children, hint);
    }

    internal static OfficeMathExpression Decode(
        IList<OneNoteTextRun> runs,
        int? depthLimit = null) {
        int maximumDepth = depthLimit ?? OneNoteLoadOptions.DefaultMaxPropertySetDepth;
        ArgumentNullException.ThrowIfNull(runs);
        ArgumentOutOfRangeException.ThrowIfLessThan(maximumDepth, 1);
        var text = new StringBuilder();
        var descriptors = new Dictionary<int, OneNoteMathInlineDescriptor>();
        for (int index = 0; index < runs.Count; index++) {
            OneNoteTextRun run = runs[index];
            int start = text.Length;
            string value = (run.Text ?? string.Empty).TrimEnd('\0');
            text.Append(value);
            if (value.Length > 0 && value[0] == ObjectStart && run.MathDescriptor != null) descriptors[start] = run.MathDescriptor;
        }
        if (text.Length == 0) return OfficeMath.Text(string.Empty);
        var parser = new NativeParser(text.ToString(), descriptors, maximumDepth);
        return parser.Parse();
    }

    private static void AppendTopLevel(OfficeMathExpression expression, IList<EncodedRun> runs) {
        if (expression.Kind == OfficeMathKind.Row) {
            for (int index = 0; index < expression.Children.Count; index++) AppendTopLevel(expression.Children[index], runs);
        } else if (IsSimple(expression)) {
            AppendSimpleObject(expression, runs);
        } else {
            AppendObject(expression, runs);
        }
    }

    private static void AppendSimpleObject(OfficeMathExpression expression, IList<EncodedRun> runs) {
        var descriptor = new OneNoteMathInlineDescriptor {
            Type = 12,
            Count = 1,
            Alignment = SimpleAtomMarker(expression)
        };
        runs.Add(new EncodedRun(ObjectStart.ToString(), descriptor));
        runs.Add(new EncodedRun(Sanitize(expression.ToPlainText()) + ObjectEnd, descriptor.Clone()));
    }

    private static void AppendObject(OfficeMathExpression expression, IList<EncodedRun> runs) {
        uint type = NativeType(expression.Kind);
        IReadOnlyList<OfficeMathExpression> children = NativeChildren(expression);
        OneNoteMathInlineDescriptor root = Descriptor(expression, type);
        root.Count = (uint)children.Count;
        runs.Add(new EncodedRun(ObjectStart.ToString(), root));
        for (int index = 0; index < children.Count; index++) {
            char terminal = index == children.Count - 1 ? ObjectEnd : ObjectSeparator;
            OfficeMathExpression child = children[index];
            OneNoteMathInlineDescriptor parentDescriptor = Descriptor(expression, type);
            if (index > 0) parentDescriptor.Count = (uint)index;
            AppendTopLevel(child, runs);
            runs.Add(new EncodedRun(terminal.ToString(), parentDescriptor));
        }
    }

    private static byte SimpleAtomMarker(OfficeMathExpression expression) {
        switch (expression.Kind) {
            case OfficeMathKind.Text: return TextAtomMarker;
            case OfficeMathKind.Identifier: return IdentifierAtomMarker;
            case OfficeMathKind.Number: return NumberAtomMarker;
            case OfficeMathKind.Operator: return StretchMarker(expression) ?? OperatorAtomMarker;
            default: throw new ArgumentOutOfRangeException(nameof(expression));
        }
    }

    private static byte? StretchMarker(OfficeMathExpression expression) =>
        expression.Stretchy switch { true => StretchedMarker, false => FixedSizeMarker, null => null };

    private static OneNoteMathInlineDescriptor Descriptor(OfficeMathExpression expression, uint type) {
        var descriptor = new OneNoteMathInlineDescriptor { Type = type };
        string? primary = expression.Character;
        string? secondary = expression.SecondaryCharacter;
        string? tertiary = expression.SeparatorCharacter;
        if (expression.Kind == OfficeMathKind.Fraction) primary = "/";
        else if (expression.Kind == OfficeMathKind.Superscript) primary = "^";
        else if (expression.Kind == OfficeMathKind.Subscript) primary = "_";
        else if (expression.Kind == OfficeMathKind.SubSuperscript) primary = "^";
        else if (expression.Kind == OfficeMathKind.Function) primary = "\u2061";
        descriptor.Character = NativeCharacter(primary, "primary");
        descriptor.Character1 = NativeCharacter(secondary, "secondary");
        descriptor.Character2 = NativeCharacter(tertiary, "separator");
        if (expression.Kind == OfficeMathKind.Accent) descriptor.Alignment = StretchMarker(expression);
        if (expression.LayoutHint != OfficeMathLayoutHint.None && expression.Kind == OfficeMathKind.Box) {
            (bool rising, bool falling) = OfficeMathForms.BoxStrikes(expression.LayoutHint);
            descriptor.Alignment = (byte)(BoxHidesFrame | (rising ? BoxRisingStrike : 0) | (falling ? BoxFallingStrike : 0));
        }
        if (expression.LayoutHint != OfficeMathLayoutHint.None && expression.Kind == OfficeMathKind.Phantom) {
            OfficeMathPhantomForm form = OfficeMathForms.PhantomForm(expression);
            descriptor.Alignment = (byte)((form.Visible ? PhantomShows : 0) | (form.ZeroWidth ? PhantomZeroWidth : 0) |
                (form.ZeroAscent ? PhantomZeroAscent : 0) | (form.ZeroDescent ? PhantomZeroDescent : 0));
        }
        if (expression.Kind == OfficeMathKind.Matrix || expression.Kind == OfficeMathKind.EquationArray) {
            descriptor.Column = (byte)Math.Min(byte.MaxValue, expression.ColumnCount);
            descriptor.Alignment = (byte)(GridAlignment | SharedAlignmentIndex(expression) << 4);
        }
        return descriptor;
    }

    /// <summary>One more than the position of the alignment all columns share, or zero for the native layout. Mixed columns have no native form.</summary>
    private static int SharedAlignmentIndex(OfficeMathExpression grid) {
        if (grid.Kind == OfficeMathKind.EquationArray) return grid.LayoutHint == OfficeMathLayoutHint.AlignedColumns ? 0 : 1;
        string? columns = grid.ColumnAlignment;
        return columns == null || columns.Any(column => column != columns[0]) ? 0 : SharedColumnAlignments.IndexOf(columns[0]) + 1;
    }

    internal static void ValidateNativeCharacters(OfficeMathExpression expression) {
        ArgumentNullException.ThrowIfNull(expression);
        NativeCharacter(expression.Character, "primary");
        NativeCharacter(expression.SecondaryCharacter, "secondary");
        NativeCharacter(expression.SeparatorCharacter, "separator");
    }

    private static ushort? NativeCharacter(string? value, string role) {
        if (value == null) return null;
        if (value.Length != 1 || char.IsSurrogate(value[0])) {
            throw new OneNoteFormatException(
                "ONENOTE_WRITE_MATH_CHARACTER",
                "A native OneNote math " + role + " character must be exactly one non-surrogate UTF-16 code unit.");
        }
        return value[0];
    }

    private static IReadOnlyList<OfficeMathExpression> NativeChildren(OfficeMathExpression expression) {
        if (expression.Kind == OfficeMathKind.Function) {
            return new[] { OfficeMath.Identifier(expression.Text ?? string.Empty), expression.Children[0] };
        }
        if (expression.Kind == OfficeMathKind.Radical && expression.Children.Count == 2) {
            return new[] { expression.Children[1], expression.Children[0] };
        }
        if (expression.Kind == OfficeMathKind.Nary) {
            var values = new List<OfficeMathExpression>();
            if (expression.NaryLowerLimit != null) values.Add(expression.NaryLowerLimit);
            if (expression.NaryUpperLimit != null) {
                if (expression.NaryLowerLimit == null) values.Add(OfficeMath.Text(string.Empty));
                values.Add(expression.NaryUpperLimit);
            }
            values.Add(expression.Children[0]);
            return values;
        }
        return expression.Children;
    }

    private static uint NativeType(OfficeMathKind kind) {
        switch (kind) {
            case OfficeMathKind.Accent: return 10;
            case OfficeMathKind.Box: return 11;
            case OfficeMathKind.Delimited: return 13;
            case OfficeMathKind.DelimiterList: return 14;
            case OfficeMathKind.EquationArray: return 15;
            case OfficeMathKind.Fraction: return 16;
            case OfficeMathKind.LeftSubSuperscript: return 18;
            case OfficeMathKind.LowerLimit: return 19;
            case OfficeMathKind.Function: return 17;
            case OfficeMathKind.Matrix: return 20;
            case OfficeMathKind.Nary: return 21;
            case OfficeMathKind.Overbar: return 23;
            case OfficeMathKind.Phantom: return 24;
            case OfficeMathKind.Radical: return 25;
            case OfficeMathKind.SlashedFraction: return 26;
            case OfficeMathKind.Stack: return 27;
            case OfficeMathKind.StretchStack: return 28;
            case OfficeMathKind.Subscript: return 29;
            case OfficeMathKind.SubSuperscript: return 30;
            case OfficeMathKind.Superscript: return 31;
            case OfficeMathKind.Underbar: return 32;
            case OfficeMathKind.UpperLimit: return 33;
            default: return 12;
        }
    }

    private static bool IsSimple(OfficeMathExpression expression) =>
        expression.Kind == OfficeMathKind.Text || expression.Kind == OfficeMathKind.Identifier ||
        expression.Kind == OfficeMathKind.Number || expression.Kind == OfficeMathKind.Operator;

    private static string Sanitize(string value) => value.Replace(ObjectStart, ' ').Replace(ObjectSeparator, ' ').Replace(ObjectEnd, ' ');

    private sealed class NativeParser {
        private readonly string _text;
        private readonly IReadOnlyDictionary<int, OneNoteMathInlineDescriptor> _descriptors;
        private readonly int _maximumDepth;
        private int _position;

        internal NativeParser(
            string text,
            IReadOnlyDictionary<int, OneNoteMathInlineDescriptor> descriptors,
            int maximumDepth) {
            _text = text;
            _descriptors = descriptors;
            _maximumDepth = maximumDepth;
        }

        internal OfficeMathExpression Parse() => Collapse(ParseSequence(0));

        private IList<OfficeMathExpression> ParseSequence(int depth) {
            var expressions = new List<OfficeMathExpression>();
            var plain = new StringBuilder();
            while (_position < _text.Length && _text[_position] != ObjectSeparator && _text[_position] != ObjectEnd) {
                if (_text[_position] == ObjectStart) {
                    FlushPlain(expressions, plain);
                    expressions.Add(ParseObject(depth));
                } else {
                    plain.Append(_text[_position++]);
                }
            }
            FlushPlain(expressions, plain);
            return expressions;
        }

        private OfficeMathExpression ParseObject(int depth) {
            if (depth >= _maximumDepth) {
                throw OneNoteInput.Invalid(
                    "ONENOTE_MATH_DEPTH",
                    "The native OneNote math nesting depth limit was exceeded.");
            }
            int start = _position++;
            _descriptors.TryGetValue(start, out OneNoteMathInlineDescriptor? descriptor);
            descriptor ??= new OneNoteMathInlineDescriptor { Type = 12 };
            var children = new List<OfficeMathExpression>();
            while (_position <= _text.Length) {
                children.Add(Collapse(ParseSequence(depth + 1)));
                if (_position >= _text.Length) break;
                char terminal = _text[_position++];
                if (terminal == ObjectEnd) break;
            }
            return Build(descriptor, children);
        }

        private static OfficeMathExpression Build(OneNoteMathInlineDescriptor descriptor, IReadOnlyList<OfficeMathExpression> children) {
            OfficeMathExpression Empty() => OfficeMath.Text(string.Empty);
            OfficeMathExpression Child(int index) => index < children.Count ? children[index] : Empty();
            string character = descriptor.Character.HasValue ? ((char)descriptor.Character.Value).ToString() : string.Empty;
            int flags = descriptor.Alignment ?? 0;
            switch (descriptor.Type) {
                case 10: return OfficeMath.Accent(Child(0), string.IsNullOrEmpty(character) ? "^" : character).WithStretchy(Stretchy(descriptor));
                case 11:
                    return OfficeMathForms.Box(Child(0), (flags & BoxHidesFrame) != BoxHidesFrame || (flags & BoxOtherStrikes) != 0,
                        (flags & BoxRisingStrike) != 0, (flags & BoxFallingStrike) != 0);
                case 12:
                    OfficeMathExpression grouped = Collapse(children);
                    string groupedText = grouped.ToPlainText();
                    switch (descriptor.Alignment) {
                        case TextAtomMarker: return OfficeMath.Text(groupedText);
                        case IdentifierAtomMarker: return OfficeMath.Identifier(groupedText);
                        case NumberAtomMarker: return OfficeMath.Number(groupedText);
                        case OperatorAtomMarker: return OfficeMath.Operator(groupedText);
                        case FixedSizeMarker:
                        case StretchedMarker:
                            return OfficeMath.Operator(groupedText).WithStretchy(Stretchy(descriptor));
                        default: return grouped;
                    }
                case 13:
                    return OfficeMath.Delimited(Collapse(children), string.IsNullOrEmpty(character) ? "(" : character,
                        descriptor.Character1.HasValue ? ((char)descriptor.Character1.Value).ToString() : ")");
                case 14:
                    return OfficeMath.DelimiterList(
                        string.IsNullOrEmpty(character) ? "(" : character,
                        descriptor.Character1.HasValue ? ((char)descriptor.Character1.Value).ToString() : ")",
                        descriptor.Character2.HasValue ? ((char)descriptor.Character2.Value).ToString() : ",",
                        children.ToArray());
                case 15: return Matrix(OfficeMathKind.EquationArray, descriptor, children);
                case 16: return OfficeMath.Fraction(Child(0), Child(1));
                case 26: return OfficeMath.SlashedFraction(Child(0), Child(1));
                case 17: {
                    string functionName = Child(0).ToPlainText();
                    return string.IsNullOrWhiteSpace(functionName) ? Child(1) : OfficeMath.Function(functionName, Child(1));
                }
                case 18: return OfficeMath.LeftSubSuperscript(Child(0), Child(1), Child(2));
                case 30: return OfficeMath.SubSuperscript(Child(0), Child(1), Child(2));
                case 19: return OfficeMath.LowerLimit(Child(0), Child(1));
                case 29: return OfficeMath.Subscript(Child(0), Child(1));
                case 20: return Matrix(OfficeMathKind.Matrix, descriptor, children);
                case 21:
                    if (children.Count >= 3) {
                        OfficeMathExpression lower = Child(0);
                        OfficeMathExpression upper = Child(1);
                        return OfficeMath.Nary(
                            string.IsNullOrEmpty(character) ? "∑" : character,
                            Child(2),
                            lower.ToPlainText().Length == 0 ? null : lower,
                            upper.ToPlainText().Length == 0 ? null : upper);
                    }
                    if (children.Count == 2) return OfficeMath.Nary(string.IsNullOrEmpty(character) ? "∑" : character, Child(1), Child(0));
                    return OfficeMath.Nary(string.IsNullOrEmpty(character) ? "∑" : character, Child(0));
                case 22: return OfficeMath.Operator(string.IsNullOrEmpty(character) ? Child(0).ToPlainText() : character);
                case 23: return OfficeMath.Overbar(Child(0));
                case 24:
                    return OfficeMathForms.Phantom(Child(0), new OfficeMathPhantomForm((flags & PhantomShows) != 0, (flags & PhantomZeroWidth) != 0,
                        (flags & PhantomZeroAscent) != 0, (flags & PhantomZeroDescent) != 0));
                case 25: return children.Count > 1 ? OfficeMath.Radical(Child(1), Child(0)) : OfficeMath.Radical(Child(0));
                case 27: return OfficeMath.Stack(children.ToArray());
                case 28: return OfficeMath.StretchStack(children.ToArray());
                case 31: return OfficeMath.Superscript(Child(0), Child(1));
                case 33: return OfficeMath.UpperLimit(Child(0), Child(1));
                case 32: return OfficeMath.Underbar(Child(0));
                default: return Collapse(children);
            }
        }

        private static bool? Stretchy(OneNoteMathInlineDescriptor descriptor) =>
            descriptor.Alignment switch { StretchedMarker => true, FixedSizeMarker => false, _ => null };

        private static OfficeMathExpression Matrix(OfficeMathKind kind, OneNoteMathInlineDescriptor descriptor, IReadOnlyList<OfficeMathExpression> children) {
            int columns = Math.Max(1, Math.Min(children.Count, descriptor.Column ?? (byte)1));
            int rows = Math.Max(1, (int)Math.Ceiling(children.Count / (double)columns));
            var cells = new List<OfficeMathExpression>(rows * columns);
            cells.AddRange(children);
            while (cells.Count < rows * columns) cells.Add(OfficeMath.Text(string.Empty));
            int shared = (descriptor.Alignment ?? 0) >> 4;
            string? alignment = shared > 0 && shared <= SharedColumnAlignments.Length ? new string(SharedColumnAlignments[shared - 1], columns) : null;
            return kind == OfficeMathKind.Matrix ? OfficeMath.Matrix(rows, columns, cells.ToArray()).WithColumnAlignment(alignment)
                : alignment != null ? OfficeMath.EquationArray(rows, columns, cells.ToArray()).WithLayoutHint(OfficeMathLayoutHint.None)
                : OfficeMath.EquationArray(rows, columns, cells.ToArray());
        }

        private static OfficeMathExpression Collapse(IEnumerable<OfficeMathExpression> values) {
            OfficeMathExpression[] expressions = values.Where(value => value != null).ToArray();
            if (expressions.Length == 0) return OfficeMath.Text(string.Empty);
            return expressions.Length == 1 ? expressions[0] : OfficeMath.Row(expressions);
        }

        private static void FlushPlain(ICollection<OfficeMathExpression> output, StringBuilder plain) {
            if (plain.Length == 0) return;
            string value = plain.ToString();
            plain.Clear();
            int position = 0;
            while (position < value.Length) {
                char current = value[position];
                if (IsOperator(current)) {
                    output.Add(OfficeMath.Operator(current.ToString()));
                    position++;
                    continue;
                }

                int start = position;
                if (char.IsLetter(current)) {
                    while (position < value.Length && (char.IsLetterOrDigit(value[position]) || value[position] == '_')) position++;
                    output.Add(OfficeMath.Identifier(value.Substring(start, position - start)));
                } else if (char.IsDigit(current) || (current == '.' && position + 1 < value.Length && char.IsDigit(value[position + 1]))) {
                    bool decimalPoint = false;
                    while (position < value.Length && (char.IsDigit(value[position]) || (!decimalPoint && value[position] == '.'))) {
                        if (value[position] == '.') decimalPoint = true;
                        position++;
                    }
                    output.Add(OfficeMath.Number(value.Substring(start, position - start)));
                } else {
                    while (position < value.Length && !char.IsLetterOrDigit(value[position]) && !IsOperator(value[position]) &&
                           !(value[position] == '.' && position + 1 < value.Length && char.IsDigit(value[position + 1]))) position++;
                    output.Add(OfficeMath.Text(value.Substring(start, position - start)));
                }
            }
        }

        private static bool IsOperator(char value) => "+-=×÷±→<>≤≥≠,.;:*/^_()[]{}|∑∏∫".IndexOf(value) >= 0;
    }
}
