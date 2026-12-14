using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Drawing;

/// <summary>MathML and LaTeX conversion for the shared mathematical expression tree.</summary>
public static partial class OfficeMathMarkup {
    private static readonly XNamespace MathMlNamespace = "http://www.w3.org/1998/Math/MathML";
    /// <summary>Default maximum nested structure depth accepted by portable math parsers.</summary>
    public static int DefaultMaximumParseDepth => 128;

    /// <summary>Serializes an expression as presentation MathML.</summary>
    public static string ToMathMl(OfficeMathExpression expression, bool display = false) =>
        WriteMathMl(expression, display, expandFences: false);

    internal static string ToBrowserMathMl(OfficeMathExpression expression, bool display) =>
        WriteMathMl(expression, display, expandFences: true);

    private static string WriteMathMl(OfficeMathExpression expression, bool display, bool expandFences) {
        ArgumentNullException.ThrowIfNull(expression);
        var root = new XElement(MathMlNamespace + "math", ToMathMlElement(expression));
        if (display) root.SetAttributeValue("display", "block");
        if (expandFences) ExpandMathMlFences(root);
        return root.ToString(SaveOptions.DisableFormatting);
    }

    // MathML Core expects explicit operators rather than the presentation MathML mfenced shorthand.
    private static void ExpandMathMlFences(XElement root) {
        foreach (XElement fence in root.Descendants(MathMlNamespace + "mfenced").ToArray()) {
            string open = (string?)fence.Attribute("open") ?? "(";
            string close = (string?)fence.Attribute("close") ?? ")";
            string separator = (string?)fence.Attribute("separators") ?? ",";
            fence.Name = MathMlNamespace + "mrow";
            fence.RemoveAttributes();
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
    public static OfficeMathExpression FromMathMl(string mathMl) => FromMathMl(mathMl, DefaultMaximumParseDepth);

    /// <summary>Parses presentation MathML with a hard nesting-depth limit.</summary>
    public static OfficeMathExpression FromMathMl(string mathMl, int maximumDepth) {
        ArgumentException.ThrowIfNullOrWhiteSpace(mathMl);
        ArgumentOutOfRangeException.ThrowIfLessThan(maximumDepth, 1);
        ValidateXmlDepth(mathMl, maximumDepth);
        XDocument document;
        try {
            document = XDocument.Parse(mathMl, LoadOptions.None);
        } catch (Exception exception) when (exception is System.Xml.XmlException || exception is ArgumentException) {
            throw new FormatException("The MathML is not well formed.", exception);
        }
        if (document.Root == null) throw new FormatException("The MathML has no root element.");
        return new MathMlParser().ParseMathMlElement(document.Root);
    }

    /// <summary>Serializes an expression as portable LaTeX math source.</summary>
    public static string ToLatex(OfficeMathExpression expression) {
        ArgumentNullException.ThrowIfNull(expression);
        var builder = new StringBuilder();
        AppendLatex(builder, expression);
        return builder.ToString();
    }

    /// <summary>Parses common LaTeX math constructs without requiring a TeX runtime.</summary>
    public static OfficeMathExpression FromLatex(string latex) => FromLatex(latex, DefaultMaximumParseDepth);

    /// <summary>Parses common LaTeX math constructs with bounded nesting and environment expansion.</summary>
    public static OfficeMathExpression FromLatex(string latex, int maximumDepth) {
        ArgumentNullException.ThrowIfNull(latex);
        ArgumentOutOfRangeException.ThrowIfLessThan(maximumDepth, 1);
        return new LatexParser(latex, maximumDepth).Parse();
    }

    internal static OfficeMathExpression FromLatexStrict(string latex) =>
        new LatexParser(latex, DefaultMaximumParseDepth, rejectUnknownCommands: true).Parse();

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

    private static XElement OperatorMathMl(OfficeMathExpression expression, string? text) {
        XElement op = Element("mo", text);
        if (expression.Stretchy.HasValue) op.SetAttributeValue("stretchy", expression.Stretchy.Value ? "true" : "false");
        if (expression.LargeOperator.HasValue) op.SetAttributeValue("largeop", expression.LargeOperator.Value ? "true" : "false");
        if (expression.OperatorForm != null) op.SetAttributeValue("form", expression.OperatorForm);
        if (expression.OperatorLeftSpace != null) op.SetAttributeValue("lspace", expression.OperatorLeftSpace);
        if (expression.OperatorRightSpace != null) op.SetAttributeValue("rspace", expression.OperatorRightSpace);
        return op;
    }

    private static XElement ToMathMlElement(OfficeMathExpression expression) {
        switch (expression.Kind) {
            case OfficeMathKind.Text: return Element("mtext", expression.Text);
            case OfficeMathKind.Identifier: return Element("mi", expression.Text);
            case OfficeMathKind.Number: return Element("mn", expression.Text);
            case OfficeMathKind.Operator:
                return OperatorMathMl(expression, expression.Text);
            case OfficeMathKind.Row: return Element("mrow", expression.Children.Select(ToMathMlElement));
            case OfficeMathKind.Fraction:
                return Element("mfrac", ToMathMlElement(expression.Children[0]), ToMathMlElement(expression.Children[1]));
            case OfficeMathKind.SlashedFraction:
                return new XElement(MathMlNamespace + "mfrac", new XAttribute("bevelled", "true"),
                    ToMathMlElement(expression.Children[0]), ToMathMlElement(expression.Children[1]));
            case OfficeMathKind.Radical:
                return expression.Children.Count == 1
                    ? Element("msqrt", ToMathMlElement(expression.Children[0]))
                    : Element("mroot", ToMathMlElement(expression.Children[0]), ToMathMlElement(expression.Children[1]));
            case OfficeMathKind.Superscript:
                return Element("msup", ToMathMlElement(expression.Children[0]), ToMathMlElement(expression.Children[1]));
            case OfficeMathKind.Subscript:
                return Element("msub", ToMathMlElement(expression.Children[0]), ToMathMlElement(expression.Children[1]));
            case OfficeMathKind.SubSuperscript:
                return Element("msubsup", ToMathMlElement(expression.Children[0]), ToMathMlElement(expression.Children[1]), ToMathMlElement(expression.Children[2]));
            case OfficeMathKind.LeftSubSuperscript:
                return Element("mmultiscripts", ToMathMlElement(expression.Children[0]),
                    new XElement(MathMlNamespace + "mprescripts"),
                    ToMathMlElement(expression.Children[1]), ToMathMlElement(expression.Children[2]));
            case OfficeMathKind.LowerLimit:
                return Element("munder", ToMathMlElement(expression.Children[0]), ToMathMlElement(expression.Children[1]));
            case OfficeMathKind.UpperLimit:
                return Element("mover", ToMathMlElement(expression.Children[0]), ToMathMlElement(expression.Children[1]));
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
                return new XElement(MathMlNamespace + "menclose", new XAttribute("notation", "box"), ToMathMlElement(expression.Children[0]));
            case OfficeMathKind.Phantom:
                return Element("mphantom", ToMathMlElement(expression.Children[0]));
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
        if (expression.NaryLowerLimit != null && expression.NaryUpperLimit != null) {
            withLimits = Element("munderover", symbol, ToMathMlElement(expression.NaryLowerLimit), ToMathMlElement(expression.NaryUpperLimit));
        } else if (expression.NaryLowerLimit != null) {
            withLimits = Element("munder", symbol, ToMathMlElement(expression.NaryLowerLimit));
        } else if (expression.NaryUpperLimit != null) {
            withLimits = Element("mover", symbol, ToMathMlElement(expression.NaryUpperLimit));
        }
        return Element("mrow", withLimits, ToMathMlElement(expression.Children[0]));
    }

    private static XElement MatrixMathMl(OfficeMathExpression expression) {
        var table = new XElement(MathMlNamespace + "mtable");
        for (int row = 0; row < expression.RowCount; row++) {
            var tableRow = new XElement(MathMlNamespace + "mtr");
            for (int column = 0; column < expression.ColumnCount; column++) {
                tableRow.Add(Element("mtd", ToMathMlElement(expression.Children[row * expression.ColumnCount + column])));
            }
            table.Add(tableRow);
        }
        return expression.Kind == OfficeMathKind.Matrix
            ? new XElement(MathMlNamespace + "mfenced", new XAttribute("open", "["), new XAttribute("close", "]"), table)
            : table;
    }

    private static XElement StackMathMl(OfficeMathExpression expression) {
        var table = new XElement(MathMlNamespace + "mtable",
            new XAttribute("data-officeimo-kind", expression.Kind == OfficeMathKind.StretchStack ? "stretch-stack" : "stack"));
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

    private static void AppendLatex(StringBuilder builder, OfficeMathExpression expression) {
        switch (expression.Kind) {
            case OfficeMathKind.Text: builder.Append("\\text{").Append(EscapeLatexText(expression.Text ?? string.Empty)).Append('}'); break;
            case OfficeMathKind.Identifier:
                AppendLatexToken(builder, "mathit", expression.Text ?? string.Empty, IsSafeLatexIdentifier);
                break;
            case OfficeMathKind.Number:
                AppendLatexToken(builder, "mathrm", expression.Text ?? string.Empty, IsSafeLatexNumber);
                break;
            case OfficeMathKind.Operator:
                string operatorText = expression.Text ?? string.Empty;
                string operatorLatex = SymbolToLatex(operatorText);
                if (!IsNarySymbol(operatorText) &&
                    (!string.Equals(operatorLatex, operatorText, StringComparison.Ordinal) || IsSafeLatexOperator(operatorText))) builder.Append(operatorLatex);
                else AppendStyledLatexToken(builder, "mathbin", operatorText);
                break;
            case OfficeMathKind.Row:
                for (int index = 0; index < expression.Children.Count; index++) {
                    if (index > 0) builder.Append(' ');
                    AppendLatex(builder, expression.Children[index]);
                }
                break;
            case OfficeMathKind.Fraction:
                builder.Append("\\frac{"); AppendLatex(builder, expression.Children[0]); builder.Append("}{"); AppendLatex(builder, expression.Children[1]); builder.Append('}'); break;
            case OfficeMathKind.SlashedFraction:
                builder.Append("\\left."); AppendLatex(builder, expression.Children[0]); builder.Append("\\middle/"); AppendLatex(builder, expression.Children[1]); builder.Append("\\right."); break;
            case OfficeMathKind.Radical:
                builder.Append("\\sqrt");
                if (expression.Children.Count == 2) { builder.Append('['); AppendLatex(builder, expression.Children[1]); builder.Append(']'); }
                builder.Append('{'); AppendLatex(builder, expression.Children[0]); builder.Append('}'); break;
            case OfficeMathKind.Superscript:
                AppendGroupedBase(builder, expression.Children[0]); builder.Append("^{"); AppendLatex(builder, expression.Children[1]); builder.Append('}'); break;
            case OfficeMathKind.Subscript:
                AppendGroupedBase(builder, expression.Children[0]); builder.Append("_{"); AppendLatex(builder, expression.Children[1]); builder.Append('}'); break;
            case OfficeMathKind.SubSuperscript:
                AppendGroupedBase(builder, expression.Children[0]); builder.Append("_{"); AppendLatex(builder, expression.Children[1]); builder.Append("}^{"); AppendLatex(builder, expression.Children[2]); builder.Append('}'); break;
            case OfficeMathKind.LeftSubSuperscript:
                builder.Append("{}_{"); AppendLatex(builder, expression.Children[1]); builder.Append("}^{"); AppendLatex(builder, expression.Children[2]); builder.Append("}{"); AppendLatex(builder, expression.Children[0]); builder.Append('}'); break;
            case OfficeMathKind.LowerLimit:
                builder.Append("\\underset{"); AppendLatex(builder, expression.Children[1]); builder.Append("}{"); AppendLatex(builder, expression.Children[0]); builder.Append('}'); break;
            case OfficeMathKind.UpperLimit:
                builder.Append("\\overset{"); AppendLatex(builder, expression.Children[1]); builder.Append("}{"); AppendLatex(builder, expression.Children[0]); builder.Append('}'); break;
            case OfficeMathKind.Delimited:
                builder.Append("\\left").Append(DelimiterToLatex(expression.Character)); AppendLatex(builder, expression.Children[0]); builder.Append("\\right").Append(DelimiterToLatex(expression.SecondaryCharacter)); break;
            case OfficeMathKind.DelimiterList:
                builder.Append("\\left").Append(DelimiterToLatex(expression.Character ?? "("));
                for (int index = 0; index < expression.Children.Count; index++) {
                    if (index > 0) {
                        builder.Append("\\mathpunct{");
                        AppendLatexText(builder, expression.SeparatorCharacter ?? ",");
                        builder.Append('}');
                    }
                    AppendLatex(builder, expression.Children[index]);
                }
                builder.Append("\\right").Append(DelimiterToLatex(expression.SecondaryCharacter ?? ")"));
                break;
            case OfficeMathKind.Function:
                string functionName = expression.Text ?? string.Empty;
                if (LatexParser.IsKnownFunctionName(functionName)) {
                    builder.Append('\\').Append(functionName).Append("\\left("); AppendLatex(builder, expression.Children[0]); builder.Append("\\right)");
                } else {
                    AppendStyledLatexToken(builder, "operatorname", functionName);
                    builder.Append("\\left("); AppendLatex(builder, expression.Children[0]); builder.Append("\\right)");
                }
                break;
            case OfficeMathKind.Nary:
                builder.Append(SymbolToLatex(expression.Character));
                if (expression.NaryLowerLimit != null) { builder.Append("_{"); AppendLatex(builder, expression.NaryLowerLimit); builder.Append('}'); }
                if (expression.NaryUpperLimit != null) { builder.Append("^{"); AppendLatex(builder, expression.NaryUpperLimit); builder.Append('}'); }
                builder.Append(" {"); AppendLatex(builder, expression.Children[0]); builder.Append('}'); break;
            case OfficeMathKind.Matrix:
            case OfficeMathKind.EquationArray:
                AppendLatexMatrix(builder, expression); break;
            case OfficeMathKind.Accent:
                builder.Append("\\stackrel{"); AppendLatexText(builder, expression.Character ?? "^"); builder.Append("}{"); AppendLatex(builder, expression.Children[0]); builder.Append('}'); break;
            case OfficeMathKind.Overbar:
                builder.Append("\\overline{"); AppendLatex(builder, expression.Children[0]); builder.Append('}'); break;
            case OfficeMathKind.Underbar:
                builder.Append("\\underline{"); AppendLatex(builder, expression.Children[0]); builder.Append('}'); break;
            case OfficeMathKind.Box:
                builder.Append("\\boxed{"); AppendLatex(builder, expression.Children[0]); builder.Append('}'); break;
            case OfficeMathKind.Phantom:
                builder.Append("\\phantom{"); AppendLatex(builder, expression.Children[0]); builder.Append('}'); break;
            case OfficeMathKind.Stack:
            case OfficeMathKind.StretchStack:
                AppendLatexStack(builder, expression); break;
        }
    }

    private static void AppendLatexMatrix(StringBuilder builder, OfficeMathExpression expression) {
        string environment = expression.Kind == OfficeMathKind.Matrix ? "bmatrix" : "aligned";
        builder.Append("\\begin{").Append(environment).Append('}');
        for (int row = 0; row < expression.RowCount; row++) {
            if (row > 0) builder.Append("\\\\");
            for (int column = 0; column < expression.ColumnCount; column++) {
                if (column > 0) builder.Append('&');
                AppendLatex(builder, expression.Children[row * expression.ColumnCount + column]);
            }
        }
        builder.Append("\\end{").Append(environment).Append('}');
    }

    private static void AppendLatexStack(StringBuilder builder, OfficeMathExpression expression) {
        bool stretch = expression.Kind == OfficeMathKind.StretchStack;
        builder.Append(stretch ? "\\substack{" : "\\begin{gathered}");
        for (int index = 0; index < expression.Children.Count; index++) {
            if (index > 0) builder.Append("\\\\");
            AppendLatex(builder, expression.Children[index]);
        }
        builder.Append(stretch ? "}" : "\\end{gathered}");
    }

    private static void AppendGroupedBase(StringBuilder builder, OfficeMathExpression expression) {
        bool group = expression.Kind == OfficeMathKind.Row || expression.Kind == OfficeMathKind.Fraction;
        if (group) builder.Append('{');
        AppendLatex(builder, expression);
        if (group) builder.Append('}');
    }

    private static string EscapeLatexText(string text) => text.Replace("\\", "\\backslash ").Replace("{", "\\{").Replace("}", "\\}").Replace("#", "\\#").Replace("%", "\\%").Replace("&", "\\&").Replace("$", "\\$").Replace("_", "\\_").Replace("^", "\\^").Replace("~", "\\textasciitilde ");

    private static void AppendLatexToken(StringBuilder builder, string command, string text, Func<string, bool> canWriteRaw) {
        if (canWriteRaw(text)) builder.Append(text);
        else AppendStyledLatexToken(builder, command, text);
    }

    private static void AppendStyledLatexToken(StringBuilder builder, string command, string text) =>
        builder.Append('\\').Append(command).Append('{').Append("\\text{").Append(EscapeLatexText(text)).Append("}}");

    private static void AppendLatexText(StringBuilder builder, string text) =>
        builder.Append("\\text{").Append(EscapeLatexText(text)).Append('}');

    private static bool IsSafeLatexIdentifier(string text) =>
        text.Length > 0 && char.IsLetter(text[0]) && text.Skip(1).All(char.IsLetterOrDigit);

    private static bool IsSafeLatexNumber(string text) =>
        text.Length > 0 && text.All(character => char.IsDigit(character) || character == '.');

    private static bool IsSafeLatexOperator(string text) {
        if (text.Length != 1) return false;
        char value = text[0];
        if (value > 127) return !char.IsLetterOrDigit(value) && !char.IsWhiteSpace(value);
        return "+-=<>/*!?:;|,()[]".IndexOf(value) >= 0;
    }

    private static string SymbolToLatex(string? symbol) {
        switch (symbol) {
            case "∑": return "\\sum";
            case "∏": return "\\prod";
            case "∫": return "\\int";
            case "∞": return "\\infty";
            case "≤": return "\\le";
            case "≥": return "\\ge";
            case "≠": return "\\ne";
            case "×": return "\\times";
            case "÷": return "\\div";
            case "±": return "\\pm";
            case "→": return "\\to";
            default: return symbol ?? string.Empty;
        }
    }

    private static string DelimiterToLatex(string? delimiter) {
        switch (delimiter) {
            case "": return ".";
            case "{": return "\\{";
            case "}": return "\\}";
            case "⟨":
            case "langle": return "\\langle ";
            case "⟩":
            case "rangle": return "\\rangle ";
            case "⌊":
            case "lfloor": return "\\lfloor ";
            case "⌋":
            case "rfloor": return "\\rfloor ";
            case "⌈":
            case "lceil": return "\\lceil ";
            case "⌉":
            case "rceil": return "\\rceil ";
            case "‖":
            case "Vert":
            case "lVert":
            case "rVert": return "\\Vert ";
            case "vert":
            case "lvert":
            case "rvert": return "\\vert ";
            case "\\":
            case "backslash": return "\\backslash ";
            default: return delimiter ?? ".";
        }
    }

    private static string? DelimiterFromLatexCommand(string command) {
        switch (command) {
            case "{": return "{";
            case "}": return "}";
            case "langle": return "⟨";
            case "rangle": return "⟩";
            case "lfloor": return "⌊";
            case "rfloor": return "⌋";
            case "lceil": return "⌈";
            case "rceil": return "⌉";
            case "vert":
            case "lvert":
            case "rvert": return "|";
            case "Vert":
            case "lVert":
            case "rVert": return "‖";
            case "backslash": return "\\";
            default: return null;
        }
    }

    private static bool IsNarySymbol(string? value) => value == "∑" || value == "∏" || value == "∫" || value == "⋂" || value == "⋃";

    private sealed class LatexParser {
        private static readonly Dictionary<string, (string Value, OfficeMathKind Kind)> Symbols =
            new Dictionary<string, (string Value, OfficeMathKind Kind)>(StringComparer.Ordinal) {
                ["sum"] = ("∑", OfficeMathKind.Operator), ["prod"] = ("∏", OfficeMathKind.Operator), ["int"] = ("∫", OfficeMathKind.Operator),
                ["infty"] = ("∞", OfficeMathKind.Operator), ["le"] = ("≤", OfficeMathKind.Operator), ["leq"] = ("≤", OfficeMathKind.Operator),
                ["ge"] = ("≥", OfficeMathKind.Operator), ["geq"] = ("≥", OfficeMathKind.Operator), ["ne"] = ("≠", OfficeMathKind.Operator),
                ["neq"] = ("≠", OfficeMathKind.Operator), ["times"] = ("×", OfficeMathKind.Operator), ["div"] = ("÷", OfficeMathKind.Operator),
                ["pm"] = ("±", OfficeMathKind.Operator), ["to"] = ("→", OfficeMathKind.Operator),
                ["alpha"] = ("α", OfficeMathKind.Identifier), ["beta"] = ("β", OfficeMathKind.Identifier),
                ["gamma"] = ("γ", OfficeMathKind.Identifier), ["delta"] = ("δ", OfficeMathKind.Identifier),
                ["theta"] = ("θ", OfficeMathKind.Identifier), ["lambda"] = ("λ", OfficeMathKind.Identifier),
                ["mu"] = ("μ", OfficeMathKind.Identifier), ["pi"] = ("π", OfficeMathKind.Identifier),
                ["sigma"] = ("σ", OfficeMathKind.Identifier), ["phi"] = ("φ", OfficeMathKind.Identifier),
                ["omega"] = ("ω", OfficeMathKind.Identifier)
            };
        private static readonly HashSet<string> Functions = new HashSet<string>(new[] { "sin", "cos", "tan", "log", "ln", "exp", "lim", "min", "max" }, StringComparer.Ordinal);
        private readonly string _text;
        private readonly int _maximumDepth;
        private readonly EnvironmentExpansionBudget _environmentBudget;
        private readonly bool _rejectUnknownCommands;
        private int _depth;
        private int _position;
        private bool _preserveNextOperatorKind;

        internal LatexParser(string text, int maximumDepth, bool rejectUnknownCommands = false)
            : this(text, maximumDepth, 0, new EnvironmentExpansionBudget(), rejectUnknownCommands) { }

        private LatexParser(string text, int maximumDepth, int initialDepth, EnvironmentExpansionBudget environmentBudget,
            bool rejectUnknownCommands) {
            _text = text;
            _maximumDepth = maximumDepth;
            _depth = initialDepth;
            _environmentBudget = environmentBudget;
            _rejectUnknownCommands = rejectUnknownCommands;
        }

        private OfficeMathExpression ParseNested(string text) =>
            new LatexParser(text, _maximumDepth, _depth, _environmentBudget, _rejectUnknownCommands).Parse();

        internal static bool IsKnownFunctionName(string name) => Functions.Contains(name);

        internal OfficeMathExpression Parse() {
            OfficeMathExpression expression = ParseSequence('\0');
            SkipWhitespace();
            if (_position != _text.Length) throw Error("Unexpected trailing input.");
            return expression;
        }

        private void EnterDepth() {
            if (_depth >= _maximumDepth) {
                throw new OfficeMathParseException("DRAWING_MATH_DEPTH", "The mathematical markup nesting depth limit was exceeded.");
            }
            _depth++;
        }

        private OfficeMathExpression ParseSequence(char terminator) {
            EnterDepth();
            try {
                var items = new List<OfficeMathExpression>();
                while (_position < _text.Length) {
                    SkipWhitespace();
                    if (_position >= _text.Length || (terminator != '\0' && _text[_position] == terminator)) break;
                    OfficeMathExpression atom = ParseAtom();
                    bool preserveOperatorKind = _preserveNextOperatorKind;
                    _preserveNextOperatorKind = false;
                    OfficeMathExpression? subscript = null;
                    OfficeMathExpression? superscript = null;
                    while (true) {
                        SkipWhitespace();
                        if (_position >= _text.Length || (_text[_position] != '_' && _text[_position] != '^')) break;
                        char marker = _text[_position++];
                        OfficeMathExpression script = ParseScript();
                        if (marker == '_') subscript = script; else superscript = script;
                    }
                    if (!preserveOperatorKind && IsNaryExpression(atom)) {
                        SkipWhitespace();
                        OfficeMathExpression content = _position < _text.Length &&
                            (terminator == '\0' || _text[_position] != terminator)
                            ? ParseScriptedOperand()
                            : OfficeMath.Text(string.Empty);
                        atom = OfficeMath.Nary(atom.Text!, content, subscript, superscript);
                    } else if (subscript != null && superscript != null) atom = OfficeMath.SubSuperscript(atom, subscript, superscript);
                    else if (subscript != null) atom = OfficeMath.Subscript(atom, subscript);
                    else if (superscript != null) atom = OfficeMath.Superscript(atom, superscript);
                    if (atom.Kind == OfficeMathKind.SubSuperscript && atom.Children[0].ToPlainText().Length == 0) {
                        SkipWhitespace();
                        if (_position < _text.Length && (terminator == '\0' || _text[_position] != terminator)) {
                            OfficeMathExpression basis = Peek('{') ? ParseRequiredGroup() : ParseAtom();
                            atom = OfficeMath.LeftSubSuperscript(basis, atom.Children[1], atom.Children[2]);
                        }
                    }
                    items.Add(atom);
                }
                return CollapseRow(items);
            } finally {
                _depth--;
            }
        }

        // An n-ary body such as the x_i^2 in \sum x_i^2 keeps the scripts written on it.
        private OfficeMathExpression ParseScriptedOperand() {
            OfficeMathExpression operand = Peek('{') ? ParseRequiredGroup() : ParseAtom();
            OfficeMathExpression? subscript = null;
            OfficeMathExpression? superscript = null;
            while (true) {
                SkipWhitespace();
                if (_position >= _text.Length || (_text[_position] != '_' && _text[_position] != '^')) break;
                char marker = _text[_position++];
                OfficeMathExpression script = ParseScript();
                if (marker == '_') subscript = script; else superscript = script;
            }
            if (subscript != null && superscript != null) return OfficeMath.SubSuperscript(operand, subscript, superscript);
            if (subscript != null) return OfficeMath.Subscript(operand, subscript);
            return superscript != null ? OfficeMath.Superscript(operand, superscript) : operand;
        }

        private OfficeMathExpression ParseAtom() {
            if (_position >= _text.Length) return OfficeMath.Text(string.Empty);
            char value = _text[_position++];
            if (value == '{') {
                OfficeMathExpression group = ParseSequence('}');
                Require('}');
                return group;
            }
            if (value == '}') throw Error("Unexpected closing brace.");
            if (value == '\\') return ParseCommand();
            if (char.IsDigit(value) || value == '.') return OfficeMath.Number(ReadWhile(value, character => char.IsDigit(character) || character == '.'));
            if (char.IsLetter(value)) return OfficeMath.Identifier(ReadWhile(value, char.IsLetterOrDigit));
            string operatorText = value.ToString(CultureInfo.InvariantCulture);
            // TeX sizes bare fences to their own glyph; only \left and \right grow with the content.
            return operatorText is "(" or ")" or "[" or "]" or "|"
                ? OfficeMath.Create(OfficeMathKind.Operator, text: operatorText, stretchy: false)
                : OfficeMath.Operator(operatorText);
        }

        private OfficeMathExpression ParseCommand() {
            string command = ReadCommandName();
            switch (command) {
                case "frac": return OfficeMath.Fraction(ParseRequiredGroup(), ParseRequiredGroup());
                case "sfrac": return OfficeMath.SlashedFraction(ParseRequiredGroup(), ParseRequiredGroup());
                case "sqrt":
                    OfficeMathExpression? index = null;
                    SkipWhitespace();
                    if (Peek('[')) { _position++; index = ParseSequence(']'); Require(']'); }
                    OfficeMathExpression radicand = ParseRequiredGroup();
                    return index == null ? OfficeMath.Radical(radicand) : OfficeMath.Radical(radicand, index);
                case "overline": return OfficeMath.Overbar(ParseRequiredGroup());
                case "underline": return OfficeMath.Underbar(ParseRequiredGroup());
                case "boxed": return OfficeMath.Box(ParseRequiredGroup());
                case "phantom": return OfficeMath.Phantom(ParseRequiredGroup());
                case "text": return OfficeMath.Text(ParseTextGroupValue());
                case "mathit":
                case "officeimoidentifier":
                    return OfficeMath.Identifier(ParseRequiredGroup().ToPlainText());
                case "mathrm":
                case "officeimonumber":
                    return OfficeMath.Number(ParseRequiredGroup().ToPlainText());
                case "mathbin":
                case "officeimooperator":
                    string operatorValue = ParseRequiredGroup().ToPlainText();
                    _preserveNextOperatorKind = true;
                    return OfficeMath.Operator(operatorValue);
                case "operatorname":
                case "officeimofunction":
                    string functionName = ParseRequiredGroup().ToPlainText();
                    return OfficeMath.Function(functionName, ParseFunctionArgument());
                case "backslash": return OfficeMath.Text("\\");
                case ",": return OfficeMath.Text("\u2009");
                case ":":
                case ">": return OfficeMath.Text("\u205F");
                case ";": return OfficeMath.Text("\u2004");
                case " ": return OfficeMath.Text(" ");
                case "quad": return OfficeMath.Text("\u2003");
                case "qquad": return OfficeMath.Text("\u2003\u2003");
                case "!": return OfficeMath.Text(string.Empty);
                case "_":
                case "^":
                case "{":
                case "}":
                case "#":
                case "%":
                case "&":
                case "$": return OfficeMath.Text(command);
                case "prescript":
                    OfficeMathExpression leftSup = ParseRequiredGroup();
                    OfficeMathExpression leftSub = ParseRequiredGroup();
                    return OfficeMath.LeftSubSuperscript(ParseRequiredGroup(), leftSub, leftSup);
                case "underset":
                    OfficeMathExpression lower = ParseRequiredGroup();
                    return OfficeMath.LowerLimit(ParseRequiredGroup(), lower);
                case "overset":
                    OfficeMathExpression upper = ParseRequiredGroup();
                    return OfficeMath.UpperLimit(ParseRequiredGroup(), upper);
                case "stackrel":
                    OfficeMathExpression accent = ParseRequiredGroup();
                    return OfficeMath.Accent(ParseRequiredGroup(), accent.ToPlainText());
                case "substack": return ParseSubstack();
                case "vcenter":
                    OfficeMathExpression centered = ParseRequiredGroup();
                    return centered.Kind == OfficeMathKind.Stack
                        ? OfficeMath.StretchStack(centered.Children.ToArray())
                        : centered;
                case "begin": return ParseEnvironment();
                case "left":
                    string left = ReadDelimiter();
                    int rightIndex = FindMatchingRight();
                    if (rightIndex < 0) throw Error("A \\left delimiter has no matching \\right.");
                    string inner = _text.Substring(_position, rightIndex - _position);
                    _position = rightIndex + 6;
                    string right = ReadDelimiter();
                    if (TryParseSlashedFraction(inner, left, right, out OfficeMathExpression? slashed)) return slashed!;
                    if (TryParseDelimiterList(inner, left, right, out OfficeMathExpression? delimiterList)) return delimiterList!;
                    return OfficeMath.Delimited(ParseNested(inner), left, right);
                default:
                    if (Symbols.TryGetValue(command, out (string Value, OfficeMathKind Kind) symbol)) {
                        return symbol.Kind == OfficeMathKind.Identifier ? OfficeMath.Identifier(symbol.Value) : OfficeMath.Operator(symbol.Value);
                    }
                    if (Functions.Contains(command)) {
                        return OfficeMath.Function(command, ParseFunctionArgument());
                    }
                    if (_rejectUnknownCommands) throw Error("Unsupported mathematical command \\" + command + ".");
                    if (NextIsLeftDelimiter()) return OfficeMath.Function(command, ParseFunctionArgument());
                    return OfficeMath.Identifier(command);
            }
        }

        private OfficeMathExpression ParseFunctionArgument() {
            SkipWhitespace();
            if (_position >= _text.Length) return OfficeMath.Text(string.Empty);
            OfficeMathExpression argument;
            if (Peek('{')) {
                argument = ParseRequiredGroup();
            } else {
                EnterDepth();
                try {
                    argument = ParseAtom();
                } finally {
                    _depth--;
                }
            }
            return argument.Kind == OfficeMathKind.Delimited && argument.Character == "(" && argument.SecondaryCharacter == ")"
                ? argument.Children[0]
                : argument;
        }

        private bool NextIsLeftDelimiter() {
            SkipWhitespace();
            return _position + 5 <= _text.Length &&
                string.Compare(_text, _position, "\\left", 0, 5, StringComparison.Ordinal) == 0;
        }

        private static bool IsSupportedEnvironment(string environment) =>
            environment == "bmatrix" || environment == "aligned" || environment == "gathered" || environment == "matrix" ||
            TryGetEnvironmentDelimiters(environment, out _, out _);

        // Delimited matrix environments keep their fences around the plain cell grid.
        private static bool TryGetEnvironmentDelimiters(string environment, out string left, out string right) {
            switch (environment) {
                case "pmatrix": left = "("; right = ")"; return true;
                case "Bmatrix": left = "{"; right = "}"; return true;
                case "vmatrix": left = "|"; right = "|"; return true;
                case "Vmatrix": left = "\u2016"; right = "\u2016"; return true;
                case "cases": left = "{"; right = string.Empty; return true;
                default: left = right = string.Empty; return false;
            }
        }

        private OfficeMathExpression ParseEnvironment() {
            string environment = ReadRequiredGroupName();
            if (!IsSupportedEnvironment(environment)) {
                throw Error("Unsupported mathematical environment '" + environment + "'.");
            }
            int end = FindMatchingEnvironmentEnd(environment);
            if (end < 0) throw Error("The \\begin{" + environment + "} environment has no matching end.");
            string body = _text.Substring(_position, end - _position);
            _position = end + 4;
            string closing = ReadRequiredGroupName();
            if (!string.Equals(environment, closing, StringComparison.Ordinal)) throw Error("Mismatched mathematical environment end.");

            IReadOnlyList<IReadOnlyList<string>> sourceRows = SplitEnvironmentBody(body);
            int rows = sourceRows.Count;
            int columns = sourceRows.Max(row => row.Count);
            var cells = new List<OfficeMathExpression>(_environmentBudget.ReserveCells(rows, columns));
            foreach (IReadOnlyList<string> row in sourceRows) {
                for (int column = 0; column < columns; column++) {
                    cells.Add(column < row.Count && !string.IsNullOrWhiteSpace(row[column])
                        ? ParseNested(row[column])
                        : OfficeMath.Text(string.Empty));
                }
            }
            if (environment == "bmatrix") return OfficeMath.Matrix(rows, columns, cells.ToArray());
            if (environment == "aligned" || environment == "matrix") return OfficeMath.EquationArray(rows, columns, cells.ToArray());
            if (TryGetEnvironmentDelimiters(environment, out string left, out string right)) {
                return OfficeMath.Delimited(OfficeMath.EquationArray(rows, columns, cells.ToArray()), left, right);
            }
            OfficeMathExpression[] stackRows = Enumerable.Range(0, rows)
                .Select(row => CollapseRow(Enumerable.Range(0, columns).Select(column => cells[row * columns + column])))
                .ToArray();
            return OfficeMath.Stack(stackRows);
        }

        private OfficeMathExpression ParseSubstack() {
            string body = ReadRequiredGroupSource();
            IReadOnlyList<IReadOnlyList<string>> sourceRows = SplitEnvironmentBody(body);
            OfficeMathExpression[] rows = sourceRows
                .Select(row => CollapseRow(row.Select(cell => string.IsNullOrWhiteSpace(cell)
                    ? OfficeMath.Text(string.Empty)
                    : ParseNested(cell))))
                .ToArray();
            return OfficeMath.StretchStack(rows);
        }

        private bool TryParseSlashedFraction(string source, string left, string right, out OfficeMathExpression? expression) {
            expression = null;
            if (left.Length != 0 || right.Length != 0) return false;
            int braceDepth = 0;
            int delimiterDepth = 0;
            for (int index = 0; index < source.Length; index++) {
                char value = source[index];
                if (value == '\\') {
                    if (braceDepth == 0 && MatchesCommand(source, index, "left")) {
                        delimiterDepth++;
                        index += 4;
                        continue;
                    }
                    if (braceDepth == 0 && MatchesCommand(source, index, "right")) {
                        if (delimiterDepth > 0) delimiterDepth--;
                        index += 5;
                        continue;
                    }
                    if (braceDepth == 0 && delimiterDepth == 0 && MatchesCommand(source, index, "middle")) {
                        int delimiterIndex = index + "\\middle".Length;
                        while (delimiterIndex < source.Length && char.IsWhiteSpace(source[delimiterIndex])) delimiterIndex++;
                        if (delimiterIndex >= source.Length || source[delimiterIndex] != '/') return false;
                        expression = OfficeMath.SlashedFraction(
                            ParseNested(source.Substring(0, index)),
                            ParseNested(source.Substring(delimiterIndex + 1)));
                        return true;
                    }
                    if (index + 1 < source.Length && (source[index + 1] == '{' || source[index + 1] == '}')) index++;
                    continue;
                }
                if (value == '{') braceDepth++;
                else if (value == '}' && braceDepth > 0) braceDepth--;
            }
            return false;
        }

        private bool TryParseDelimiterList(string source, string left, string right, out OfficeMathExpression? expression) {
            var itemSources = new List<string>();
            string? separator = null;
            int itemStart = 0;
            int braceDepth = 0;
            int delimiterDepth = 0;
            for (int index = 0; index < source.Length; index++) {
                char value = source[index];
                if (value == '\\') {
                    if (braceDepth == 0 && MatchesCommand(source, index, "left")) {
                        delimiterDepth++;
                        index += 4;
                        continue;
                    }
                    if (braceDepth == 0 && MatchesCommand(source, index, "right")) {
                        if (delimiterDepth > 0) delimiterDepth--;
                        index += 5;
                        continue;
                    }
                    if (braceDepth == 0 && delimiterDepth == 0 && MatchesCommand(source, index, "mathpunct")) {
                        int groupStart = index + "\\mathpunct".Length;
                        while (groupStart < source.Length && char.IsWhiteSpace(source[groupStart])) groupStart++;
                        if (groupStart >= source.Length || source[groupStart] != '{') continue;
                        int groupEnd = FindGroupEnd(source, groupStart);
                        if (groupEnd < 0) throw Error("A \\mathpunct separator is missing a closing brace.");
                        string separatorSource = source.Substring(groupStart + 1, groupEnd - groupStart - 1);
                        string currentSeparator = ParseNested(separatorSource).ToPlainText();
                        if (separator != null && !string.Equals(separator, currentSeparator, StringComparison.Ordinal)) {
                            throw Error("A delimiter list must use one separator.");
                        }
                        separator = currentSeparator;
                        itemSources.Add(source.Substring(itemStart, index - itemStart));
                        itemStart = groupEnd + 1;
                        index = groupEnd;
                        continue;
                    }
                    if (index + 1 < source.Length && (source[index + 1] == '{' || source[index + 1] == '}')) index++;
                    continue;
                }
                if (value == '{') braceDepth++;
                else if (value == '}' && braceDepth > 0) braceDepth--;
            }
            if (separator == null) {
                expression = null;
                return false;
            }
            itemSources.Add(source.Substring(itemStart));
            OfficeMathExpression[] items = itemSources.Select(ParseNested).ToArray();
            expression = OfficeMath.DelimiterList(left, right, separator, items);
            return true;
        }

        private static int FindGroupEnd(string source, int groupStart) {
            int depth = 0;
            for (int index = groupStart; index < source.Length; index++) {
                if (source[index] == '\\' && index + 1 < source.Length && (source[index + 1] == '{' || source[index + 1] == '}')) {
                    index++;
                    continue;
                }
                if (source[index] == '{') depth++;
                else if (source[index] == '}' && --depth == 0) return index;
            }
            return -1;
        }

        private static bool MatchesCommand(string source, int index, string command) {
            int start = index + 1;
            if (start + command.Length > source.Length ||
                string.Compare(source, start, command, 0, command.Length, StringComparison.Ordinal) != 0) return false;
            int end = start + command.Length;
            return end >= source.Length || !char.IsLetter(source[end]);
        }

        private string ReadRequiredGroupName() {
            SkipWhitespace();
            Require('{');
            int start = _position;
            while (_position < _text.Length && _text[_position] != '}') _position++;
            if (_position >= _text.Length) throw Error("An environment name is missing a closing brace.");
            string value = _text.Substring(start, _position - start);
            _position++;
            return value;
        }

        private string ReadRequiredGroupSource() {
            SkipWhitespace();
            Require('{');
            int start = _position;
            int depth = 1;
            while (_position < _text.Length) {
                char value = _text[_position++];
                if (value == '\\' && _position < _text.Length) {
                    _position++;
                    continue;
                }
                if (value == '{') depth++;
                else if (value == '}' && --depth == 0) return _text.Substring(start, _position - start - 1);
            }
            throw Error("A braced operand is missing its closing brace.");
        }

        private int FindMatchingEnvironmentEnd(string environment) {
            var stack = new Stack<string>();
            stack.Push(environment);
            for (int index = _position; index < _text.Length; index++) {
                if (_text[index] != '\\' || !TryReadEnvironmentCommand(_text, index, out bool begin, out string? name, out int next)) continue;
                if (begin) stack.Push(name!);
                else {
                    if (stack.Count == 0 || !string.Equals(stack.Peek(), name, StringComparison.Ordinal)) return -1;
                    stack.Pop();
                    if (stack.Count == 0) return index;
                }
                index = next - 1;
            }
            return -1;
        }

        private static IReadOnlyList<IReadOnlyList<string>> SplitEnvironmentBody(string body) {
            var rows = new List<IReadOnlyList<string>>();
            var row = new List<string>();
            var cell = new StringBuilder();
            int braceDepth = 0;
            int environmentDepth = 0;
            for (int index = 0; index < body.Length; index++) {
                char value = body[index];
                if (value == '\\' && TryReadEnvironmentCommand(body, index, out bool begin, out _, out int next)) {
                    environmentDepth += begin ? 1 : -1;
                    cell.Append(body, index, next - index);
                    index = next - 1;
                    continue;
                }
                if (value == '\\' && index + 1 < body.Length) {
                    if (body[index + 1] == '\\' && braceDepth == 0 && environmentDepth == 0) {
                        row.Add(cell.ToString());
                        cell.Clear();
                        rows.Add(row.ToArray());
                        row = new List<string>();
                        index++;
                        continue;
                    }
                    cell.Append(value).Append(body[++index]);
                    continue;
                }
                if (value == '{') braceDepth++;
                else if (value == '}' && braceDepth > 0) braceDepth--;
                if (value == '&' && braceDepth == 0 && environmentDepth == 0) {
                    row.Add(cell.ToString());
                    cell.Clear();
                } else cell.Append(value);
            }
            row.Add(cell.ToString());
            rows.Add(row.ToArray());
            return rows;
        }

        private sealed class EnvironmentExpansionBudget {
            private int _remainingCells = 32 * 1024;

            internal int ReserveCells(int rows, int columns) {
                long cellCount = (long)rows * columns;
                if (cellCount > _remainingCells) {
                    throw new OfficeMathParseException("DRAWING_MATH_ENVIRONMENT_CELLS",
                        "The mathematical environment cell limit was exceeded.");
                }
                _remainingCells -= (int)cellCount;
                return (int)cellCount;
            }
        }

        private static bool TryReadEnvironmentCommand(string text, int index, out bool begin, out string? name, out int next) {
            begin = false;
            name = null;
            next = index;
            string prefix;
            if (index + 7 <= text.Length && string.Compare(text, index, "\\begin{", 0, 7, StringComparison.Ordinal) == 0) {
                begin = true;
                prefix = "\\begin{";
            } else if (index + 5 <= text.Length && string.Compare(text, index, "\\end{", 0, 5, StringComparison.Ordinal) == 0) {
                prefix = "\\end{";
            } else return false;
            int start = index + prefix.Length;
            int close = text.IndexOf('}', start);
            if (close < 0) return false;
            name = text.Substring(start, close - start);
            next = close + 1;
            return true;
        }

        private OfficeMathExpression ParseScript() {
            SkipWhitespace();
            if (_position >= _text.Length) throw Error("A script marker requires an operand.");
            return Peek('{') ? ParseRequiredGroup() : ParseAtom();
        }

        private OfficeMathExpression ParseRequiredGroup() {
            SkipWhitespace();
            if (!Peek('{')) throw Error("A braced operand is required.");
            _position++;
            OfficeMathExpression expression = ParseSequence('}');
            Require('}');
            return expression;
        }

        private string ParseTextGroupValue() {
            SkipWhitespace();
            Require('{');
            var builder = new StringBuilder();
            int nestedBraces = 0;
            while (_position < _text.Length) {
                char value = _text[_position++];
                if (value == '{') {
                    nestedBraces++;
                    builder.Append(value);
                    continue;
                }
                if (value == '}') {
                    if (nestedBraces == 0) return builder.ToString();
                    nestedBraces--;
                    builder.Append(value);
                    continue;
                }
                if (value != '\\') {
                    builder.Append(value);
                    continue;
                }

                string escaped = ReadCommandName();
                if (escaped == "backslash" || escaped == "textasciitilde") {
                    builder.Append(escaped == "backslash" ? '\\' : '~');
                    if (_position < _text.Length && char.IsWhiteSpace(_text[_position])) _position++;
                } else if (escaped == "_" || escaped == "^" || escaped == "{" || escaped == "}" ||
                    escaped == "#" || escaped == "%" || escaped == "&" || escaped == "$") {
                    builder.Append(escaped);
                } else {
                    if (_rejectUnknownCommands) throw Error("Unsupported command in mathematical text \\" + escaped + ".");
                    builder.Append('\\').Append(escaped);
                }
            }
            throw Error("A text group is missing a closing brace.");
        }

        private string ReadCommandName() {
            if (_position >= _text.Length) throw Error("An incomplete command was found.");
            if (!char.IsLetter(_text[_position])) return _text[_position++].ToString(CultureInfo.InvariantCulture);
            int start = _position;
            while (_position < _text.Length && char.IsLetter(_text[_position])) _position++;
            return _text.Substring(start, _position - start);
        }

        private string ReadDelimiter() {
            SkipWhitespace();
            if (_position >= _text.Length) throw Error("A delimiter is required.");
            if (_text[_position] == '\\') {
                _position++;
                string command = ReadCommandName();
                string? delimiter = DelimiterFromLatexCommand(command);
                if (delimiter == null) throw Error("Unsupported named delimiter \\" + command + ".");
                return delimiter;
            }
            // \left. and \right. are TeX's invisible delimiters.
            char value = _text[_position++];
            return value == '.' ? string.Empty : value.ToString(CultureInfo.InvariantCulture);
        }

        private int FindMatchingRight() {
            int braceDepth = 0;
            int delimiterDepth = 0;
            for (int index = _position; index < _text.Length - 5; index++) {
                if (_text[index] == '\\') {
                    if (braceDepth == 0 && MatchesCommand(index, "left")) {
                        delimiterDepth++;
                        index += 4;
                        continue;
                    }
                    if (braceDepth == 0 && MatchesCommand(index, "right")) {
                        if (delimiterDepth == 0) return index;
                        delimiterDepth--;
                        index += 5;
                        continue;
                    }
                    // Escaped braces and command arguments must not affect structural brace depth.
                    if (index + 1 < _text.Length && (_text[index + 1] == '{' || _text[index + 1] == '}')) index++;
                    continue;
                }
                if (_text[index] == '{') braceDepth++;
                else if (_text[index] == '}' && braceDepth > 0) braceDepth--;
            }
            return -1;
        }

        private bool MatchesCommand(int index, string command) {
            int start = index + 1;
            if (start + command.Length > _text.Length ||
                string.Compare(_text, start, command, 0, command.Length, StringComparison.Ordinal) != 0) return false;
            int end = start + command.Length;
            return end >= _text.Length || !char.IsLetter(_text[end]);
        }

        private string ReadWhile(char first, Func<char, bool> predicate) {
            int start = _position - 1;
            while (_position < _text.Length && predicate(_text[_position])) _position++;
            return _text.Substring(start, _position - start);
        }

        private void SkipWhitespace() { while (_position < _text.Length && char.IsWhiteSpace(_text[_position])) _position++; }
        private bool Peek(char value) => _position < _text.Length && _text[_position] == value;
        private void Require(char value) { if (!Peek(value)) throw Error("Expected '" + value + "'."); _position++; }
        private FormatException Error(string message) => new FormatException(message + " Position " + _position.ToString(CultureInfo.InvariantCulture) + ".");
        private static bool IsNaryExpression(OfficeMathExpression expression) => expression.Kind == OfficeMathKind.Operator && IsNarySymbol(expression.Text);
    }
}
