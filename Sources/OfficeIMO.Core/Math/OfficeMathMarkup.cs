using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Drawing;

/// <summary>MathML and LaTeX conversion for the shared mathematical expression tree.</summary>
public static partial class OfficeMathMarkup {
    private static readonly XNamespace MathMlNamespace = "http://www.w3.org/1998/Math/MathML";
    // Tells apart the nodes that share one MathML element, so that they read back as they were.
    private const string KindAttribute = "data-officeimo-kind";

    private const int MaximumEnvironmentCells = 32 * 1024;

    /// <summary>Default maximum nested structure depth accepted by portable math parsers.</summary>
    public static int DefaultMaxParseDepth => 128;

    /// <summary>Serializes an expression as presentation MathML.</summary>
    public static string ToMathMl(OfficeMathExpression expression, bool display = false) =>
        WriteMathMl(expression, display, browser: false);

    /// <summary>Serializes an expression for a browser, and stops with an <see cref="OfficeLimitExceededException"/> at the character limit.</summary>
    internal static string ToBrowserMathMl(OfficeMathExpression expression, bool display, long maximumCharacters = long.MaxValue) =>
        WriteMathMl(expression, display, browser: true, maximumCharacters);

    private static string WriteMathMl(OfficeMathExpression expression, bool display, bool browser, long maximumCharacters = long.MaxValue) {
        ArgumentNullException.ThrowIfNull(expression);
        var output = new BoundedStringWriter(maximumCharacters);
        // Elements take memory before they are written, so what they need at least counts first.
        if (maximumCharacters < long.MaxValue) output.Require(CountMathMlCharacters(expression, output));
        var root = new XElement(MathMlNamespace + "math", ToMathMlElement(expression));
        if (display) root.SetAttributeValue("display", "block");
        if (browser) {
            UseBrowserPresentation(root);
            ExpandMathMlFences(root);
        }
        using (XmlWriter writer = XmlWriter.Create(output, new XmlWriterSettings { OmitXmlDeclaration = true })) root.WriteTo(writer);
        return output.ToString();
    }

    /// <summary>The characters the markup of an expression has at least: an element for every node, and its text.</summary>
    private static long CountMathMlCharacters(OfficeMathExpression expression, BoundedStringWriter output, long characters = 0) {
        characters += "<mi />".Length + (expression.Text?.Length ?? 0);
        output.Require(characters);
        foreach (OfficeMathExpression child in expression.Children) characters = CountMathMlCharacters(child, output, characters);
        return characters;
    }

    private sealed class BoundedStringWriter : StringWriter {
        private readonly long _maximum;

        internal BoundedStringWriter(long maximum) : base(System.Globalization.CultureInfo.InvariantCulture) => _maximum = maximum;

        internal void Require(long characters) {
            if (characters > _maximum) throw new OfficeLimitExceededException(OfficeLimitOwners.Output, "MaximumMathMlCharacters", _maximum, characters);
        }

        public override void Write(char value) { Require(GetStringBuilder().Length + 1L); base.Write(value); }
        public override void Write(char[] buffer, int index, int count) { Require((long)GetStringBuilder().Length + count); base.Write(buffer, index, count); }
        public override void Write(string? value) { Require(GetStringBuilder().Length + (value?.Length ?? 0L)); base.Write(value); }
    }

    /// <summary>The character that stands on its own for a combining accent; other text is returned as it is.</summary>
    internal static string SpacingAccent(string text) {
        const string Combining = "\u0302\u0303\u0304\u0307\u0308\u20D7\u20D6\u20E1\u030C\u0306\u0301\u0300\u030A", Spacing = "^~¯˙¨→←↔ˇ˘´`˚";
        int index = text.Length == 1 ? Combining.IndexOf(text[0]) : -1;
        return index < 0 ? text : Spacing[index].ToString();
    }

    // Browsers draw accents from spacing characters, take a hyphen for a hyphen, drop the outer spaces of text,
    // know no menclose, and align table cells only through CSS.
    private static void UseBrowserPresentation(XElement root) {
        foreach (XElement mark in root.Descendants(MathMlNamespace + "mo")) {
            string value = mark.Value == "-" ? "\u2212" : SpacingAccent(mark.Value);
            if (value != mark.Value) mark.Value = value;
        }
        foreach (XElement text in root.Descendants(MathMlNamespace + "mtext")) {
            string value = text.Value, start = value.TrimStart(' '), content = start.TrimEnd(' ');
            if (content.Length != value.Length)
                text.Value = new string('\u00A0', value.Length - start.Length) + content + new string('\u00A0', start.Length - content.Length);
        }
        foreach (XElement box in root.Descendants(MathMlNamespace + "menclose")) {
            OfficeMathForms.TryReadNotation((string?)box.Attribute("notation"), out bool frame, out bool rising, out bool falling);
            // The middle of a gradient to a corner joins the two other corners.
            var strikes = new List<string>();
            foreach (string corner in new[] { rising ? "right" : "", falling ? "left" : "" }.Where(corner => corner.Length > 0)) {
                strikes.Add("linear-gradient(to bottom " + corner + ",transparent calc(50% - 0.04em),currentColor calc(50% - 0.04em),currentColor calc(50% + 0.04em),transparent calc(50% + 0.04em))");
            }
            box.SetAttributeValue("style", frame ? "border:1px solid;padding:0.2em" : "background:" + string.Join(",", strikes));
        }
        foreach (XElement table in root.Descendants(MathMlNamespace + "mtable")) {
            string[]? columns = ((string?)table.Attribute("columnalign"))?.Split(' ');
            if (columns == null) continue;
            bool aligned = (string?)table.Attribute(KindAttribute) == "aligned";
            foreach (XElement row in table.Elements()) {
                int column = 0;
                foreach (XElement cell in row.Elements()) {
                    // Browsers move the content of a cell, a block, only with the prefixed value.
                    string style = columns[column] == "center" ? string.Empty : "text-align:" + columns[column] + ";text-align:-webkit-" + columns[column];
                    // The two sides of an alignment point meet; pairs of columns stand an em apart.
                    if (aligned) style += column % 2 == 0 ? (column == 0 ? ";padding-left:0" : ";padding-left:1em") + ";padding-right:0" : ";padding-left:0;padding-right:0";
                    if (style.Length > 0) cell.SetAttributeValue("style", style);
                    column++;
                }
            }
        }
    }

    // MathML Core expects explicit operators rather than the presentation MathML mfenced shorthand.
    private static void ExpandMathMlFences(XElement root) {
        foreach (XElement fence in root.Descendants(MathMlNamespace + "mfenced").ToArray()) {
            string open = (string?)fence.Attribute("open") ?? "(";
            string close = (string?)fence.Attribute("close") ?? ")";
            string separator = (string?)fence.Attribute("separators") ?? ",";
            fence.Name = MathMlNamespace + "mrow";
            fence.Attributes().Where(attribute => attribute.Name != "mathcolor").Remove();
            if (fence.FirstNode?.NextNode != null && separator.Length > 0) {
                XElement[] items = fence.Elements().ToArray();
                fence.RemoveNodes();
                var list = Element("mrow", items[0]);
                for (int i = 1; i < items.Length; i++) {
                    list.Add(Element("mo", new XAttribute("separator", "true"), separator), items[i]);
                }
                fence.Add(list);
            }
            if (open.Length > 0) fence.AddFirst(MathMlFenceOperator(open, "prefix"));
            if (close.Length > 0) fence.Add(MathMlFenceOperator(close, "postfix"));
        }
    }

    private static XElement MathMlFenceOperator(string text, string form) =>
        Element("mo", new XAttribute("fence", "true"), new XAttribute("stretchy", "true"), new XAttribute("form", form), text);

    /// <summary>Parses presentation MathML into the shared expression tree.</summary>
    public static OfficeMathExpression FromMathMl(string mathMl) => FromMathMl(mathMl, DefaultMaxParseDepth);

    /// <summary>Parses presentation MathML with a hard nesting-depth limit.</summary>
    public static OfficeMathExpression FromMathMl(string mathMl, int maxDepth) {
        ArgumentException.ThrowIfNullOrWhiteSpace(mathMl);
        ArgumentOutOfRangeException.ThrowIfLessThan(maxDepth, 1);
        ValidateXmlDepth(mathMl, maxDepth);
        XDocument document;
        try {
            document = XDocument.Parse(mathMl, LoadOptions.PreserveWhitespace);
        } catch (Exception exception) when (exception is System.Xml.XmlException || exception is ArgumentException) {
            throw new FormatException("The MathML is not well formed.", exception);
        }
        if (document.Root == null) throw new FormatException("The MathML has no root element.");
        return new MathMlParser().ParseMathMlElement(document.Root);
    }

    internal static void ValidateXmlDepth(string mathMl, int maximumDepth) {
        var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };
        try {
            using var text = new StringReader(mathMl);
            using XmlReader reader = XmlReader.Create(text, settings);
            while (reader.Read()) {
                if (reader.Depth >= maximumDepth) {
                    throw new OfficeMathParseException("DRAWING_MATH_DEPTH", "The mathematical markup nesting depth limit was exceeded.");
                }
            }
        } catch (OfficeMathParseException) {
            throw;
        } catch (XmlException exception) {
            throw new FormatException("The MathML is not well formed.", exception);
        }
    }

    private static XElement OperatorMathMl(OfficeMathExpression expression, string? text, string rowForm = "infix") {
        XElement op = Element("mo", text);
        if (expression.Stretchy.HasValue) op.SetAttributeValue("stretchy", expression.Stretchy.Value ? "true" : "false");
        if (expression.LargeOperator.HasValue) op.SetAttributeValue("largeop", expression.LargeOperator.Value ? "true" : "false");
        if (expression.OperatorForm != null) op.SetAttributeValue("form", expression.OperatorForm);
        (string? left, string? right) = OfficeMathOperatorSpacing.ClassLengths(expression.LayoutHint, expression.OperatorForm ?? rowForm) ?? default;
        op.SetAttributeValue("lspace", expression.OperatorLeftSpace ?? left);
        op.SetAttributeValue("rspace", expression.OperatorRightSpace ?? right);
        op.SetAttributeValue(KindAttribute, OfficeMathOperatorSpacing.ClassName(expression.LayoutHint));
        return op;
    }

    private static XElement ToMathMlElement(OfficeMathExpression expression) => ToMathMlElement(expression, "infix");

    private static XElement ToMathMlElement(OfficeMathExpression expression, string rowForm) {
        XElement element = ToUncoloredMathMl(expression, rowForm);
        if (expression.Color is { } color) element.SetAttributeValue("mathcolor", "#" + (color.A == 255 ? color.ToRgbHex() : color.ToHex()));
        return element;
    }

    private static XElement ToUncoloredMathMl(OfficeMathExpression expression, string rowForm) {
        switch (expression.Kind) {
            case OfficeMathKind.Text: return Element("mtext", expression.Text);
            case OfficeMathKind.Identifier when expression.LayoutHint == OfficeMathLayoutHint.Upright:
                return Element("mi", new XAttribute("mathvariant", "normal"), expression.Text);
            case OfficeMathKind.Identifier: return Element("mi", expression.Text);
            case OfficeMathKind.Number: return Element("mn", expression.Text);
            case OfficeMathKind.Operator:
                return OperatorMathMl(expression, expression.Text, rowForm);
            case OfficeMathKind.Row:
                string[] forms = OfficeMathOperatorSpacing.RowForms(expression.Children);
                return Element("mrow", expression.Children.Select((child, index) => ToMathMlElement(child, forms[index])));
            case OfficeMathKind.Fraction:
                return Element("mfrac", expression.LayoutHint == OfficeMathLayoutHint.NoBar ? new XAttribute("linethickness", "0") : null,
                    ToMathMlElement(expression.Children[0]), ToMathMlElement(expression.Children[1]));
            case OfficeMathKind.SlashedFraction:
                return new XElement(MathMlNamespace + "mfrac", new XAttribute("bevelled", "true"),
                    ToMathMlElement(expression.Children[0]), ToMathMlElement(expression.Children[1]));
            case OfficeMathKind.Radical:
                return expression.Children.Count == 1
                    ? Element("msqrt", ToMathMlElement(expression.Children[0]))
                    : Element("mroot", ToMathMlElement(expression.Children[0]), ToMathMlElement(expression.Children[1]));
            case OfficeMathKind.Superscript:
                return Element("msup", ToMathMlElement(expression.Children[0], rowForm), ToMathMlElement(expression.Children[1]));
            case OfficeMathKind.Subscript:
                return Element("msub", ToMathMlElement(expression.Children[0], rowForm), ToMathMlElement(expression.Children[1]));
            case OfficeMathKind.SubSuperscript:
                return Element("msubsup", ToMathMlElement(expression.Children[0], rowForm), ToMathMlElement(expression.Children[1]), ToMathMlElement(expression.Children[2]));
            case OfficeMathKind.LeftSubSuperscript:
                return Element("mmultiscripts", ToMathMlElement(expression.Children[0]),
                    new XElement(MathMlNamespace + "mprescripts"),
                    ToMathMlElement(expression.Children[1]), ToMathMlElement(expression.Children[2]));
            case OfficeMathKind.LowerLimit:
                return Element("munder", ToMathMlElement(expression.Children[0], rowForm), ToMathMlElement(expression.Children[1]));
            case OfficeMathKind.UpperLimit:
                return Element("mover", ToMathMlElement(expression.Children[0], rowForm), ToMathMlElement(expression.Children[1]));
            case OfficeMathKind.Delimited:
                return new XElement(MathMlNamespace + "mfenced",
                    new XAttribute("open", expression.Character ?? "("),
                    new XAttribute("close", expression.SecondaryCharacter ?? ")"),
                    ToMathMlElement(expression.Children[0]));
            case OfficeMathKind.DelimiterList:
                return new XElement(MathMlNamespace + "mfenced",
                    new XAttribute("open", expression.Character ?? "("),
                    new XAttribute("close", expression.SecondaryCharacter ?? ")"),
                    new XAttribute("separators", expression.SeparatorCharacter ?? ","),
                    expression.Children.Select(ToMathMlElement));
            case OfficeMathKind.Function:
                return Element("mrow", Element("mi", expression.Text), new XElement(MathMlNamespace + "mo", "⁡"),
                    new XElement(MathMlNamespace + "mfenced", ToMathMlElement(expression.Children[0])));
            case OfficeMathKind.Nary:
                return NaryMathMl(expression);
            case OfficeMathKind.Matrix:
            case OfficeMathKind.EquationArray:
                return MatrixMathMl(expression);
            case OfficeMathKind.Accent when expression.LayoutHint == OfficeMathLayoutHint.AccentBelow:
                return new XElement(MathMlNamespace + "munder", new XAttribute("accentunder", "true"),
                    ToMathMlElement(expression.Children[0]), OperatorMathMl(expression, expression.Character));
            case OfficeMathKind.Accent:
                return new XElement(MathMlNamespace + "mover", new XAttribute("accent", "true"),
                    ToMathMlElement(expression.Children[0]), OperatorMathMl(expression, expression.Character ?? "^"));
            case OfficeMathKind.Overbar:
                return new XElement(MathMlNamespace + "mover", new XAttribute("accent", "true"),
                    ToMathMlElement(expression.Children[0]), OperatorMathMl(expression, "¯"));
            case OfficeMathKind.Underbar:
                return new XElement(MathMlNamespace + "munder", new XAttribute("accentunder", "true"),
                    ToMathMlElement(expression.Children[0]), OperatorMathMl(expression, "_"));
            case OfficeMathKind.Box:
                return Element("menclose", new XAttribute("notation", OfficeMathForms.BoxStrikes(expression.LayoutHint) switch {
                    (true, false) => "updiagonalstrike", (false, true) => "downdiagonalstrike", (true, true) => "updiagonalstrike downdiagonalstrike", _ => "box"
                }), ToMathMlElement(expression.Children[0]));
            case OfficeMathKind.Phantom:
                OfficeMathPhantomForm form = OfficeMathForms.PhantomForm(expression);
                XElement content = ToMathMlElement(expression.Children[0]);
                if (!form.Visible) content = Element("mphantom", content);
                return expression.LayoutHint == OfficeMathLayoutHint.None ? content : Element("mpadded", form.ZeroWidth ? new XAttribute("width", "0") : null,
                    form.ZeroAscent ? new XAttribute("height", "0") : null, form.ZeroDescent ? new XAttribute("depth", "0") : null, content);
            case OfficeMathKind.Stack:
            case OfficeMathKind.StretchStack:
                return StackMathMl(expression);
            default:
                throw new NotSupportedException("Unsupported mathematical node: " + expression.Kind + ".");
        }
    }

    private static XElement NaryMathMl(OfficeMathExpression expression) {
        XElement symbol = Element("mo", expression.Character ?? "∑");
        XElement withLimits = symbol;
        bool side = expression.LayoutHint == OfficeMathLayoutHint.SideLimits;
        if (expression.NaryLowerLimit != null && expression.NaryUpperLimit != null) {
            withLimits = Element(side ? "msubsup" : "munderover", symbol, ToMathMlElement(expression.NaryLowerLimit), ToMathMlElement(expression.NaryUpperLimit));
        } else if (expression.NaryLowerLimit != null) {
            withLimits = Element(side ? "msub" : "munder", symbol, ToMathMlElement(expression.NaryLowerLimit));
        } else if (expression.NaryUpperLimit != null) {
            withLimits = Element(side ? "msup" : "mover", symbol, ToMathMlElement(expression.NaryUpperLimit));
        }
        if (side) withLimits.SetAttributeValue(KindAttribute, "nary");
        return Element("mrow", withLimits, ToMathMlElement(expression.Children[0]));
    }

    private static XElement MatrixMathMl(OfficeMathExpression expression) {
        var table = new XElement(MathMlNamespace + "mtable");
        bool aligned = expression.LayoutHint == OfficeMathLayoutHint.AlignedColumns;
        if (aligned || expression.ColumnAlignment != null) {
            IEnumerable<string> columns = aligned
                ? Enumerable.Range(0, expression.ColumnCount).Select(column => column % 2 == 0 && expression.ColumnCount > 1 ? "right" : "left")
                : expression.ColumnAlignment!.Select(letter => letter == 'l' ? "left" : letter == 'r' ? "right" : "center");
            table.Add(new XAttribute(KindAttribute, aligned ? "aligned" : "matrix"), new XAttribute("columnalign", string.Join(" ", columns)));
        }
        for (int row = 0; row < expression.RowCount; row++) {
            var tableRow = new XElement(MathMlNamespace + "mtr");
            for (int column = 0; column < expression.ColumnCount; column++) {
                tableRow.Add(Element("mtd", ToMathMlElement(expression.Children[row * expression.ColumnCount + column])));
            }
            table.Add(tableRow);
        }
        return expression.Kind == OfficeMathKind.Matrix && expression.ColumnAlignment == null
            ? new XElement(MathMlNamespace + "mfenced", new XAttribute("open", "["), new XAttribute("close", "]"), table)
            : table;
    }

    private static XElement StackMathMl(OfficeMathExpression expression) {
        var table = new XElement(MathMlNamespace + "mtable",
            new XAttribute(KindAttribute, expression.Kind == OfficeMathKind.StretchStack ? "stretch-stack" : "stack"));
        foreach (OfficeMathExpression row in expression.Children) {
            table.Add(Element("mtr", Element("mtd", ToMathMlElement(row))));
        }
        return table;
    }

    private static OfficeMathExpression CollapseRow(IEnumerable<OfficeMathExpression> expressions) {
        OfficeMathExpression[] values = expressions.ToArray();
        if (values.Length == 0) return OfficeMath.Text(string.Empty);
        return values.Length == 1 ? values[0] : OfficeMath.Row(values);
    }

    private static XElement Element(string name, params object?[] content) => new XElement(MathMlNamespace + name, content);
}
