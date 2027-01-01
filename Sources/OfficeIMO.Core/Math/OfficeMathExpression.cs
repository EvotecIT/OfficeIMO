using System.Collections.ObjectModel;
using System.Text;

namespace OfficeIMO.Drawing;

/// <summary>Format-neutral mathematical structure shared by Office document engines.</summary>
public enum OfficeMathKind {
    /// <summary>An ordered horizontal sequence.</summary>
    Row = 0,
    /// <summary>Literal text.</summary>
    Text = 1,
    /// <summary>A mathematical identifier.</summary>
    Identifier = 2,
    /// <summary>A number.</summary>
    Number = 3,
    /// <summary>An operator or punctuation token.</summary>
    Operator = 4,
    /// <summary>A numerator over a denominator.</summary>
    Fraction = 5,
    /// <summary>A square or indexed root.</summary>
    Radical = 6,
    /// <summary>A base with a superscript.</summary>
    Superscript = 7,
    /// <summary>A base with a subscript.</summary>
    Subscript = 8,
    /// <summary>A base with subscript and superscript.</summary>
    SubSuperscript = 9,
    /// <summary>A large operator with optional limits.</summary>
    Nary = 10,
    /// <summary>An expression surrounded by delimiters.</summary>
    Delimited = 11,
    /// <summary>A named function and its argument.</summary>
    Function = 12,
    /// <summary>A rectangular matrix.</summary>
    Matrix = 13,
    /// <summary>Vertically aligned equations.</summary>
    EquationArray = 14,
    /// <summary>An accent placed above content.</summary>
    Accent = 15,
    /// <summary>A bar placed above content.</summary>
    Overbar = 16,
    /// <summary>A bar placed below content.</summary>
    Underbar = 17,
    /// <summary>Content enclosed by a box, or crossed out.</summary>
    Box = 18,
    /// <summary>Invisible content that retains its layout space, or content that takes only part of its space.</summary>
    Phantom = 19,
    /// <summary>A base with left-side subscript and superscript.</summary>
    LeftSubSuperscript = 20,
    /// <summary>A limit centered below its base.</summary>
    LowerLimit = 21,
    /// <summary>A limit centered above its base.</summary>
    UpperLimit = 22,
    /// <summary>A numerator and denominator separated by a diagonal slash.</summary>
    SlashedFraction = 23,
    /// <summary>Expressions stacked vertically.</summary>
    Stack = 24,
    /// <summary>Expressions stacked vertically with stretch semantics.</summary>
    StretchStack = 25,
    /// <summary>Multiple expressions separated inside one delimiter pair.</summary>
    DelimiterList = 26
}

/// <summary>Setting details that a source format states on a node and the shared node kinds do not carry.</summary>
internal enum OfficeMathLayoutHint {
    /// <summary>The node is set as its kind says.</summary>
    None = 0,
    /// <summary>The accent character goes below its base and stretches to the base's width.</summary>
    AccentBelow = 1,
    /// <summary>The columns of an equation array meet at alignment points: they alternate right and left with no gap.</summary>
    AlignedColumns = 2,
    /// <summary>The row ends before this column. An empty cell without this hint comes after an alignment point.</summary>
    MissingCell = 3,
    /// <summary>The letters of an identifier stand upright, as in the name of a function, instead of in math italic.</summary>
    Upright = 4,
    /// <summary>The operator takes no space of its own, like the sign of a number or the bar of an absolute value.</summary>
    Unspaced = 5,
    /// <summary>The limits of a large operator stand beside it rather than below and above.</summary>
    SideLimits = 6,
    /// <summary>The fraction has no bar, as in a binomial coefficient.</summary>
    NoBar = 7,
    /// <summary>The operator is spaced as a binary operator, whatever its character is.</summary>
    BinaryOperator = 8,
    /// <summary>The operator is spaced as a relation, whatever its character is.</summary>
    RelationOperator = 9,
    /// <summary>The operator is spaced as a separator, whatever its character is.</summary>
    SeparatorOperator = 10,
    /// <summary>The box is a line from the lower left to the upper right corner of its content instead of a frame.</summary>
    RisingStrike = 11,
    /// <summary>The box is a line from the upper left to the lower right corner of its content instead of a frame.</summary>
    FallingStrike = 12,
    /// <summary>The box is both diagonal lines instead of a frame.</summary>
    CrossedStrikes = 13,
    /// <summary>The phantom takes only the width of its content.</summary>
    HorizontalPhantom = 14,
    /// <summary>The phantom takes only the height and depth of its content.</summary>
    VerticalPhantom = 15,
    /// <summary>The phantom shows its content, which takes no height and depth.</summary>
    Smash = 16,
    /// <summary>The phantom shows its content, which takes no height.</summary>
    SmashTop = 17,
    /// <summary>The phantom shows its content, which takes no depth.</summary>
    SmashBottom = 18,
    /// <summary>The delimiters are one end of a bracket whose other end stands elsewhere: a missing side takes no width.</summary>
    FencePart = 19
}

/// <summary>An immutable node in a reusable mathematical expression tree.</summary>
public sealed class OfficeMathExpression : IEquatable<OfficeMathExpression> {
    private readonly ReadOnlyCollection<OfficeMathExpression> _children;
    private readonly bool _naryUpperOnly;

    internal OfficeMathExpression(
        OfficeMathKind kind,
        string? text,
        IEnumerable<OfficeMathExpression>? children,
        string? character,
        string? secondaryCharacter,
        int rowCount,
        int columnCount,
        string? separatorCharacter,
        bool naryUpperOnly,
        bool? stretchy = null,
        bool? largeOperator = null,
        string? operatorForm = null,
        string? operatorLeftSpace = null,
        string? operatorRightSpace = null) {
        Kind = kind;
        Text = text;
        Character = character;
        SecondaryCharacter = secondaryCharacter;
        RowCount = rowCount;
        ColumnCount = columnCount;
        SeparatorCharacter = separatorCharacter;
        _naryUpperOnly = naryUpperOnly;
        Stretchy = stretchy;
        LargeOperator = largeOperator;
        OperatorForm = operatorForm;
        OperatorLeftSpace = operatorLeftSpace;
        OperatorRightSpace = operatorRightSpace;
        _children = new ReadOnlyCollection<OfficeMathExpression>(children?.ToList() ?? new List<OfficeMathExpression>());
        Validate();
    }

    /// <summary>Node kind.</summary>
    public OfficeMathKind Kind { get; }

    /// <summary>Token text for text, identifier, number, operator, or function nodes.</summary>
    public string? Text { get; }

    // Selected MathML operator overrides stay with the immutable, format-neutral node.
    // For scalar accents/bars they describe the represented mo operand.
    internal bool? Stretchy { get; }
    internal bool? LargeOperator { get; }
    internal string? OperatorForm { get; }
    internal string? OperatorLeftSpace { get; }
    internal string? OperatorRightSpace { get; }
    /// <summary>How a format adapter wants the node set, when the node kind alone doesn't say.</summary>
    internal OfficeMathLayoutHint LayoutHint { get; init; }
    /// <summary>The glyph text a token is painted with, such as math italic letters; <see cref="Text"/> stays the readable text.</summary>
    internal string? PaintText { get; init; }
    /// <summary>The alignment of each column, as the letters l, c and r, of a matrix that stands without brackets; null for a matrix in brackets.</summary>
    internal string? ColumnAlignment { get; init; }
    /// <summary>The color of this part of an expression, or null for the color of what surrounds it.</summary>
    internal OfficeColor? Color { get; init; }
    internal bool HasOperatorSpacingOverrides => OperatorForm != null || OperatorLeftSpace != null || OperatorRightSpace != null;

    /// <summary>Primary delimiter, accent, or n-ary operator character.</summary>
    public string? Character { get; }

    /// <summary>Secondary delimiter character.</summary>
    public string? SecondaryCharacter { get; }

    /// <summary>Separator used by a delimiter list.</summary>
    public string? SeparatorCharacter { get; }

    /// <summary>Child expressions in semantic order.</summary>
    public IReadOnlyList<OfficeMathExpression> Children => _children;

    /// <summary>Lower limit for an n-ary expression, or <see langword="null"/> when omitted.</summary>
    public OfficeMathExpression? NaryLowerLimit =>
        Kind == OfficeMathKind.Nary && !_naryUpperOnly && _children.Count > 1 ? _children[1] : null;

    /// <summary>Upper limit for an n-ary expression, or <see langword="null"/> when omitted.</summary>
    public OfficeMathExpression? NaryUpperLimit =>
        Kind != OfficeMathKind.Nary ? null : _naryUpperOnly ? _children[1] : _children.Count > 2 ? _children[2] : null;

    /// <summary>Row count for matrix-like structures.</summary>
    public int RowCount { get; }

    /// <summary>Column count for matrix-like structures.</summary>
    public int ColumnCount { get; }

    /// <summary>Returns a readable plain-text projection.</summary>
    public string ToPlainText() {
        switch (Kind) {
            case OfficeMathKind.Text:
            case OfficeMathKind.Identifier:
            case OfficeMathKind.Number:
            case OfficeMathKind.Operator:
                return Text ?? string.Empty;
            case OfficeMathKind.Row:
                return string.Concat(_children.Select(child => child.ToPlainText()));
            case OfficeMathKind.Fraction when LayoutHint == OfficeMathLayoutHint.NoBar:
                return _children[0].ToPlainText() + "; " + _children[1].ToPlainText();
            case OfficeMathKind.Fraction:
                return "(" + _children[0].ToPlainText() + ")/(" + _children[1].ToPlainText() + ")";
            case OfficeMathKind.Radical:
                return _children.Count == 2
                    ? "root[" + _children[1].ToPlainText() + "](" + _children[0].ToPlainText() + ")"
                    : "sqrt(" + _children[0].ToPlainText() + ")";
            case OfficeMathKind.Superscript:
                return _children[0].ToPlainText() + "^(" + _children[1].ToPlainText() + ")";
            case OfficeMathKind.Subscript:
                return _children[0].ToPlainText() + "_(" + _children[1].ToPlainText() + ")";
            case OfficeMathKind.SubSuperscript:
                return _children[0].ToPlainText() + "_(" + _children[1].ToPlainText() + ")^(" + _children[2].ToPlainText() + ")";
            case OfficeMathKind.LeftSubSuperscript:
                return "_(" + _children[1].ToPlainText() + ")^(" + _children[2].ToPlainText() + ")" + _children[0].ToPlainText();
            case OfficeMathKind.LowerLimit:
                return _children[0].ToPlainText() + "_(" + _children[1].ToPlainText() + ")";
            case OfficeMathKind.UpperLimit:
                return _children[0].ToPlainText() + "^(" + _children[1].ToPlainText() + ")";
            case OfficeMathKind.SlashedFraction:
                return "(" + _children[0].ToPlainText() + ")/(" + _children[1].ToPlainText() + ")";
            case OfficeMathKind.Nary:
                return (Character ?? "∑") + LimitsPlainText() + _children[0].ToPlainText();
            case OfficeMathKind.Delimited:
                return (Character ?? "(") + _children[0].ToPlainText() + (SecondaryCharacter ?? ")");
            case OfficeMathKind.DelimiterList:
                return (Character ?? "(") + string.Join(SeparatorCharacter ?? ",", _children.Select(child => child.ToPlainText())) + (SecondaryCharacter ?? ")");
            case OfficeMathKind.Function:
                return (Text ?? string.Empty) + "(" + _children[0].ToPlainText() + ")";
            case OfficeMathKind.Matrix:
            case OfficeMathKind.EquationArray:
                return MatrixPlainText();
            case OfficeMathKind.Accent:
                return _children[0].ToPlainText() + (Character ?? "̂");
            case OfficeMathKind.Overbar:
                return "overbar(" + _children[0].ToPlainText() + ")";
            case OfficeMathKind.Underbar:
                return "underbar(" + _children[0].ToPlainText() + ")";
            case OfficeMathKind.Box:
                return LayoutHint == OfficeMathLayoutHint.None ? "[" + _children[0].ToPlainText() + "]" : "cancel(" + _children[0].ToPlainText() + ")";
            case OfficeMathKind.Phantom:
                return _children[0].ToPlainText();
            case OfficeMathKind.Stack:
            case OfficeMathKind.StretchStack:
                return string.Join("; ", _children.Select(child => child.ToPlainText()));
            default:
                return string.Empty;
        }
    }

    /// <inheritdoc />
    public override string ToString() => ToPlainText();

    /// <summary>Returns a structurally equivalent expression with cased text and identifier tokens transformed.</summary>
    /// <param name="textCase">Transformation to apply.</param>
    /// <param name="culture">Culture used for casing. The current culture is used when omitted.</param>
    public OfficeMathExpression TransformTextCase(OfficeTextCase textCase, System.Globalization.CultureInfo? culture = null) {
        if (textCase == OfficeTextCase.None) return this;
        return TransformTextCaseCore(this, textCase, culture);
    }

    private static OfficeMathExpression TransformTextCaseCore(
        OfficeMathExpression expression,
        OfficeTextCase textCase,
        System.Globalization.CultureInfo? culture) {
        string? transformedText = expression.Kind is OfficeMathKind.Text or OfficeMathKind.Identifier or OfficeMathKind.Function
            ? OfficeTextCaseTransformer.Apply(expression.Text ?? string.Empty, textCase, culture)
            : expression.Text;
        var transformedChildren = new OfficeMathExpression[expression._children.Count];
        if (expression.Kind == OfficeMathKind.Row) {
            for (int start = 0; start < expression._children.Count;) {
                if (expression._children[start].Text == null) {
                    transformedChildren[start] = TransformTextCaseCore(expression._children[start], textCase, culture);
                    start++;
                    continue;
                }

                int end = start + 1;
                while (end < expression._children.Count && expression._children[end].Text != null) end++;
                IReadOnlyList<string> rowTokens = OfficeTextCaseTransformer.ApplySegments(
                    expression._children.Skip(start).Take(end - start).Select(child => child.Text!).ToArray(),
                    textCase,
                    culture);
                for (int index = start; index < end; index++) {
                    transformedChildren[index] = TransformTextCaseCore(expression._children[index], textCase, culture)
                        .WithText(rowTokens[index - start]);
                }
                start = end;
            }
        } else {
            for (int index = 0; index < expression._children.Count; index++) {
                transformedChildren[index] = TransformTextCaseCore(expression._children[index], textCase, culture);
            }
        }
        return new OfficeMathExpression(
            expression.Kind,
            transformedText,
            transformedChildren,
            expression.Character,
            expression.SecondaryCharacter,
            expression.RowCount,
            expression.ColumnCount,
            expression.SeparatorCharacter,
            expression._naryUpperOnly,
            expression.Stretchy,
            expression.LargeOperator,
            expression.OperatorForm,
            expression.OperatorLeftSpace,
            expression.OperatorRightSpace) { LayoutHint = expression.LayoutHint, ColumnAlignment = expression.ColumnAlignment, Color = expression.Color };
    }

    internal OfficeMathExpression WithPaintText(string paintText) => Copy(Text, paintText, LayoutHint, Color);

    internal OfficeMathExpression WithLayoutHint(OfficeMathLayoutHint hint) => Copy(Text, PaintText, hint, Color);

    internal OfficeMathExpression WithColumnAlignment(string? alignment) => new OfficeMathExpression(
        Kind, Text, _children, Character, SecondaryCharacter, RowCount, ColumnCount, SeparatorCharacter, _naryUpperOnly) {
        LayoutHint = LayoutHint, ColumnAlignment = alignment, Color = Color
    };

    internal OfficeMathExpression WithColor(OfficeColor? color) => Copy(Text, PaintText, LayoutHint, color);

    /// <summary>The node with other children and layout hint.</summary>
    internal OfficeMathExpression WithStructure(IEnumerable<OfficeMathExpression> children, OfficeMathLayoutHint hint) => new OfficeMathExpression(
        Kind, Text, children, Character, SecondaryCharacter, RowCount, ColumnCount, SeparatorCharacter, _naryUpperOnly, Stretchy, LargeOperator,
        OperatorForm, OperatorLeftSpace, OperatorRightSpace) { LayoutHint = hint, ColumnAlignment = ColumnAlignment, Color = Color };

    internal OfficeMathExpression WithStretchy(bool? stretchy) => new OfficeMathExpression(
        Kind, Text, _children, Character, SecondaryCharacter, RowCount, ColumnCount, SeparatorCharacter, _naryUpperOnly, stretchy, LargeOperator,
        OperatorForm, OperatorLeftSpace, OperatorRightSpace) { LayoutHint = LayoutHint, PaintText = PaintText, ColumnAlignment = ColumnAlignment, Color = Color };

    private OfficeMathExpression WithText(string text) => Copy(text, null, LayoutHint, Color);

    private OfficeMathExpression Copy(string? text, string? paintText, OfficeMathLayoutHint hint, OfficeColor? color) => new OfficeMathExpression(
        Kind,
        text,
        _children,
        Character,
        SecondaryCharacter,
        RowCount,
        ColumnCount,
        SeparatorCharacter,
        _naryUpperOnly,
        Stretchy,
        LargeOperator,
        OperatorForm,
        OperatorLeftSpace,
        OperatorRightSpace) { LayoutHint = hint, PaintText = paintText, ColumnAlignment = ColumnAlignment, Color = color };

    /// <inheritdoc />
    public bool Equals(OfficeMathExpression? other) {
        if (other == null || Kind != other.Kind || Text != other.Text || Character != other.Character ||
            SecondaryCharacter != other.SecondaryCharacter || SeparatorCharacter != other.SeparatorCharacter || RowCount != other.RowCount ||
            ColumnCount != other.ColumnCount || _naryUpperOnly != other._naryUpperOnly || Stretchy != other.Stretchy ||
            LargeOperator != other.LargeOperator || OperatorForm != other.OperatorForm ||
            OperatorLeftSpace != other.OperatorLeftSpace || OperatorRightSpace != other.OperatorRightSpace ||
            LayoutHint != other.LayoutHint || PaintText != other.PaintText ||
            ColumnAlignment != other.ColumnAlignment || Color != other.Color ||
            _children.Count != other._children.Count) return false;
        for (int index = 0; index < _children.Count; index++) {
            if (!_children[index].Equals(other._children[index])) return false;
        }
        return true;
    }

    /// <inheritdoc />
    public override bool Equals(object? obj) => Equals(obj as OfficeMathExpression);

    /// <inheritdoc />
    public override int GetHashCode() {
        unchecked {
            int hash = (int)Kind;
            hash = (hash * 397) ^ (Text?.GetHashCode() ?? 0);
            hash = (hash * 397) ^ (Character?.GetHashCode() ?? 0);
            hash = (hash * 397) ^ (SecondaryCharacter?.GetHashCode() ?? 0);
            hash = (hash * 397) ^ (SeparatorCharacter?.GetHashCode() ?? 0);
            hash = (hash * 397) ^ RowCount;
            hash = (hash * 397) ^ ColumnCount;
            hash = (hash * 397) ^ _naryUpperOnly.GetHashCode();
            hash = (hash * 397) ^ Stretchy.GetHashCode();
            hash = (hash * 397) ^ LargeOperator.GetHashCode();
            hash = (hash * 397) ^ (OperatorForm?.GetHashCode() ?? 0);
            hash = (hash * 397) ^ (OperatorLeftSpace?.GetHashCode() ?? 0);
            hash = (hash * 397) ^ (OperatorRightSpace?.GetHashCode() ?? 0);
            for (int index = 0; index < _children.Count; index++) hash = (hash * 397) ^ _children[index].GetHashCode();
            return hash;
        }
    }

    private string LimitsPlainText() {
        var builder = new StringBuilder();
        if (NaryLowerLimit != null) builder.Append("_(").Append(NaryLowerLimit.ToPlainText()).Append(')');
        if (NaryUpperLimit != null) builder.Append("^(").Append(NaryUpperLimit.ToPlainText()).Append(')');
        return builder.ToString();
    }

    private string MatrixPlainText() {
        var builder = new StringBuilder();
        builder.Append('[');
        for (int row = 0; row < RowCount; row++) {
            if (row > 0) builder.Append("; ");
            for (int column = 0; column < ColumnCount; column++) {
                if (column > 0) builder.Append(", ");
                int index = row * ColumnCount + column;
                if (index < _children.Count) builder.Append(_children[index].ToPlainText());
            }
        }
        return builder.Append(']').ToString();
    }

    private void Validate() {
        if ((Kind == OfficeMathKind.Text || Kind == OfficeMathKind.Identifier || Kind == OfficeMathKind.Number ||
             Kind == OfficeMathKind.Operator) && Text == null) throw new ArgumentNullException(nameof(Text));
        int count = _children.Count;
        switch (Kind) {
            case OfficeMathKind.Fraction:
            case OfficeMathKind.SlashedFraction:
            case OfficeMathKind.Superscript:
            case OfficeMathKind.Subscript:
            case OfficeMathKind.LowerLimit:
            case OfficeMathKind.UpperLimit:
                RequireChildren(count, 2); break;
            case OfficeMathKind.SubSuperscript:
            case OfficeMathKind.LeftSubSuperscript:
                RequireChildren(count, 3); break;
            case OfficeMathKind.Radical:
                if (count < 1 || count > 2) throw new ArgumentException("A radical requires content and an optional index.");
                break;
            case OfficeMathKind.Nary:
                if (count < 1 || count > 3) throw new ArgumentException("An n-ary expression requires content and optional lower and upper limits.");
                if (_naryUpperOnly && count != 2) throw new ArgumentException("An upper-only n-ary expression requires content and one upper limit.");
                break;
            case OfficeMathKind.Delimited:
            case OfficeMathKind.Function:
            case OfficeMathKind.Accent:
            case OfficeMathKind.Overbar:
            case OfficeMathKind.Underbar:
            case OfficeMathKind.Box:
            case OfficeMathKind.Phantom:
                RequireChildren(count, 1); break;
            case OfficeMathKind.DelimiterList:
            case OfficeMathKind.Stack:
            case OfficeMathKind.StretchStack:
                if (count < 1) throw new ArgumentException("The mathematical structure requires at least one child.");
                break;
            case OfficeMathKind.Matrix:
            case OfficeMathKind.EquationArray:
                if (RowCount < 1 || ColumnCount < 1 || count != checked(RowCount * ColumnCount)) {
                    throw new ArgumentException("Matrix dimensions must match the number of cells.");
                }
                break;
        }
        if (_naryUpperOnly && Kind != OfficeMathKind.Nary) {
            throw new ArgumentException("Only n-ary expressions can declare an upper-only limit.");
        }
    }

    private static void RequireChildren(int actual, int expected) {
        if (actual != expected) throw new ArgumentException("The mathematical structure has an invalid number of children.");
    }
}
