using System.Xml.Linq;

namespace OfficeIMO.Drawing;

public static partial class OfficeMathMarkup {
    // The HTML adapter supplies bounded, namespace-aware XML with DOM annotations.
    // This hook records token presentation in the shared expression model.
    internal static OfficeMathExpression FromMathMl(XElement root, Action<XElement, OfficeMathExpression> tokenParsed) =>
        new MathMlParser(tokenParsed).ParseMathMlElement(root);

    private sealed class MathMlParser {
        private readonly Action<XElement, OfficeMathExpression>? _tokenParsed;
        private static bool? OperatorBoolean(XElement element, string attribute) =>
            bool.TryParse((string?)element.Attribute(attribute), out bool value) ? value : (bool?)null;
        internal MathMlParser(Action<XElement, OfficeMathExpression>? tokenParsed = null) => _tokenParsed = tokenParsed;
        internal OfficeMathExpression ParseMathMlElement(XElement element) {
            OfficeMathExpression expression = ParseElementCore(element);
            // The HTML adapter resolves colors itself. A container that stands for its only child keeps the child's own color.
            if (_tokenParsed == null && expression.Color == null && (string?)element.Attribute("mathcolor") is { } value && OfficeColor.TryParse(value, OfficeColorSyntax.Css, out OfficeColor color)) {
                expression = expression.WithColor(color);
            }
            if (element.Name.LocalName is "mi" or "mtext" or "mn" or "mo")
                _tokenParsed?.Invoke(element, expression);
            return expression;
        }

        private OfficeMathExpression ParseElementCore(XElement element) {
            string name = element.Name.LocalName.ToLowerInvariant();
            List<XElement> children = element.Elements().Where(item =>
                !string.Equals(item.Name.LocalName, "annotation", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(item.Name.LocalName, "annotation-xml", StringComparison.OrdinalIgnoreCase)).ToList();
            switch (name) {
                case "math":
                case "mstyle":
                    return CollapseRow(children.Select(ParseMathMlElement));
                case "semantics":
                    return children.Count == 0 ? OfficeMath.Text(string.Empty) : ParseMathMlElement(children[0]);
                case "mrow":
                    if (TryParseFunctionRow(children, out OfficeMathExpression? function)) return function!;
                    OfficeMathExpression[] parsedChildren = children.Select(ParseMathMlElement).ToArray();
                    // An operator in a row of its own, such as the sum in "∑ = x", has said what it applies to.
                    if (children.Count == 2 && children[0].Name.LocalName != "mrow" && TryParseNaryRow(parsedChildren, out OfficeMathExpression? nary)) return nary!;
                    return CollapseRow(parsedChildren);
                case "mtext": return OfficeMath.Text(element.Value);
                case "mi":
                    OfficeMathExpression identifier = OfficeMath.Identifier(element.Value);
                    return (string?)element.Attribute("mathvariant") == "normal" ? identifier.WithLayoutHint(OfficeMathLayoutHint.Upright) : identifier;
                case "mn": return OfficeMath.Number(element.Value);
                case "mo":
                    OfficeMathLayoutHint operatorClass = OfficeMathOperatorSpacing.ReadClass((string?)element.Attribute(KindAttribute));
                    string? left = OfficeMathOperatorSpacing.NormalizeLength((string?)element.Attribute("lspace"));
                    string? right = OfficeMathOperatorSpacing.NormalizeLength((string?)element.Attribute("rspace"));
                    // ToMathMl writes the space of a class for other readers. Only another one is stated by the source.
                    if ((left, right) == OfficeMathOperatorSpacing.ClassLengths(operatorClass, "prefix")) left = right = null;
                    if (OfficeMathOperatorSpacing.ClassLengths(operatorClass, "infix") is { } own) {
                        if (left == own.Left) left = null;
                        if (right == own.Right) right = null;
                    }
                    return OfficeMath.Create(OfficeMathKind.Operator, text: element.Value,
                        stretchy: OperatorBoolean(element, "stretchy"), largeOperator: OperatorBoolean(element, "largeop"),
                        operatorForm: OfficeMathOperatorSpacing.NormalizeForm((string?)element.Attribute("form")),
                        operatorLeftSpace: left, operatorRightSpace: right).WithLayoutHint(operatorClass);
                case "mfrac":
                    if (OfficeMathForms.IsZeroLength((string?)element.Attribute("linethickness"))) {
                        return OfficeMath.Fraction(ParseRequired(children, 0, name), ParseRequired(children, 1, name)).WithLayoutHint(OfficeMathLayoutHint.NoBar);
                    }
                    return string.Equals((string?)element.Attribute("bevelled"), "true", StringComparison.OrdinalIgnoreCase)
                        ? OfficeMath.SlashedFraction(ParseRequired(children, 0, name), ParseRequired(children, 1, name))
                        : OfficeMath.Fraction(ParseRequired(children, 0, name), ParseRequired(children, 1, name));
                case "msqrt": return OfficeMath.Radical(CollapseRow(children.Select(ParseMathMlElement)));
                case "mroot": return OfficeMath.Radical(ParseRequired(children, 0, name), ParseRequired(children, 1, name));
                case "msup" or "msub" or "msubsup" when (string?)element.Attribute(KindAttribute) == "nary":
                    return OfficeMath.Nary(ParseRequired(children, 0, name).Text ?? string.Empty, OfficeMath.Text(string.Empty),
                        name == "msup" ? null : ParseRequired(children, 1, name),
                        name == "msub" ? null : ParseRequired(children, children.Count - 1, name)).WithLayoutHint(OfficeMathLayoutHint.SideLimits);
                case "msup": return OfficeMath.Superscript(ParseRequired(children, 0, name), ParseRequired(children, 1, name));
                case "msub": return OfficeMath.Subscript(ParseRequired(children, 0, name), ParseRequired(children, 1, name));
                case "msubsup": return OfficeMath.SubSuperscript(ParseRequired(children, 0, name), ParseRequired(children, 1, name), ParseRequired(children, 2, name));
                case "mmultiscripts": return ParseMultiScripts(children, name);
                case "mfenced":
                    string open = (string?)element.Attribute("open") ?? "(";
                    string close = (string?)element.Attribute("close") ?? ")";
                    OfficeMathExpression[] fencedItems = children.Select(ParseMathMlElement).ToArray();
                    OfficeMathExpression fencedContent = CollapseRow(fencedItems);
                    if (children.Count == 1 && children[0].Name.LocalName == "mtable" && open == "[" && close == "]" &&
                        fencedContent.Kind == OfficeMathKind.EquationArray && fencedContent.LayoutHint == OfficeMathLayoutHint.None && fencedContent.Color == null) {
                        return OfficeMath.Create(OfficeMathKind.Matrix, children: fencedContent.Children,
                            rowCount: fencedContent.RowCount, columnCount: fencedContent.ColumnCount);
                    }
                    if (children.Count > 1 || children.Count == 1 && element.Attribute("separators") != null) {
                        return OfficeMath.DelimiterList(open, close, (string?)element.Attribute("separators") ?? ",", fencedItems);
                    }
                    return OfficeMath.Delimited(fencedContent, open, close);
                case "mtable": return ParseMathMlTable(element);
                case "menclose":
                    OfficeMathExpression enclosed = CollapseRow(children.Select(ParseMathMlElement));
                    return OfficeMathForms.TryReadNotation((string?)element.Attribute("notation"), out bool frame, out bool rising, out bool falling)
                        ? OfficeMathForms.Box(enclosed, frame, rising, falling) : OfficeMath.Box(enclosed);
                case "mpadded":
                    return OfficeMathForms.Phantom(CollapseRow(children.Select(ParseMathMlElement)),
                        OfficeMathForms.ReadPadding(attribute => (string?)element.Attribute(attribute), hidden: false, out _));
                case "mphantom": return OfficeMath.Phantom(CollapseRow(children.Select(ParseMathMlElement)));
                case "mover": return ParseOverUnder(children, over: true, both: false, element);
                case "munder": return ParseOverUnder(children, over: false, both: false, element);
                case "munderover": return ParseOverUnder(children, over: true, both: true, element);
                default:
                    if (children.Count > 0) return CollapseRow(children.Select(ParseMathMlElement));
                    return OfficeMath.Text(element.Value);
            }
        }

        private bool TryParseFunctionRow(IReadOnlyList<XElement> children, out OfficeMathExpression? expression) {
            expression = null;
            if (children.Count != 3 || children[0].Name.LocalName != "mi" || children[1].Name.LocalName != "mo" ||
                children[1].Value != "⁡" || children[2].Name.LocalName != "mfenced" ||
                OfficeMathOperatorSpacing.NormalizeForm((string?)children[1].Attribute("form")) != null ||
                OfficeMathOperatorSpacing.NormalizeLength((string?)children[1].Attribute("lspace")) != null ||
                OfficeMathOperatorSpacing.NormalizeLength((string?)children[1].Attribute("rspace")) != null) return false;
            OfficeMathExpression argument = ParseMathMlElement(children[2]);
            if (argument.Kind == OfficeMathKind.Delimited && argument.Character == "(" && argument.SecondaryCharacter == ")") {
                argument = argument.Children[0];
            }
            expression = OfficeMath.Function(children[0].Value, argument);
            _tokenParsed?.Invoke(children[0], expression);
            return true;
        }

        private static bool TryParseNaryRow(IReadOnlyList<OfficeMathExpression> children, out OfficeMathExpression? expression) {
            expression = null;
            if (children.Count != 2) return false;
            OfficeMathExpression head = children[0];
            OfficeMathExpression content = children[1];
            // A color of the sign alone must not spread to its content.
            if (head.Color != null) return false;
            if (head.Kind == OfficeMathKind.Operator && head.LayoutHint == OfficeMathLayoutHint.None && !head.HasOperatorSpacingOverrides && head.LargeOperator != false && OfficeMathSymbols.IsLargeOperator(head.Text)) {
                expression = OfficeMath.Nary(head.Text!, content);
                return true;
            }
            if (head.Kind != OfficeMathKind.Nary || head.Children.Count == 0 || head.Children[0].ToPlainText().Length != 0) return false;
            expression = OfficeMath.Nary(head.Character ?? "∑", content, head.NaryLowerLimit, head.NaryUpperLimit).WithLayoutHint(head.LayoutHint);
            return true;
        }

        private OfficeMathExpression ParseOverUnder(List<XElement> children, bool over, bool both, XElement source) {
            OfficeMathExpression basis = ParseRequired(children, 0, source.Name.LocalName);
            OfficeMathExpression first = ParseRequired(children, 1, source.Name.LocalName);
            bool accent = !both && string.Equals((string?)source.Attribute(over ? "accent" : "accentunder"), "true", StringComparison.OrdinalIgnoreCase);
            if (!accent && basis.Kind == OfficeMathKind.Operator && basis.LayoutHint == OfficeMathLayoutHint.None && basis.Color == null && !basis.HasOperatorSpacingOverrides && basis.LargeOperator != false && OfficeMathSymbols.IsLargeOperator(basis.Text)) {
                OfficeMathExpression content = OfficeMath.Text(string.Empty);
                OfficeMathExpression nary = both
                    ? OfficeMath.Nary(basis.Text!, content, first, ParseRequired(children, 2, source.Name.LocalName))
                    : over ? OfficeMath.Nary(basis.Text!, content, null, first) : OfficeMath.Nary(basis.Text!, content, first);
                return nary.WithLayoutHint(OfficeMathLayoutHint.None);
            }
            if (both && basis.Color != null) return OfficeMath.UpperLimit(OfficeMath.LowerLimit(basis, first), ParseRequired(children, 2, source.Name.LocalName));
            if (both) return OfficeMath.SubSuperscript(basis, first, ParseRequired(children, 2, source.Name.LocalName));
            bool bar = accent && first.Stretchy != false && first.ToPlainText() == (over ? "¯" : "_");
            if ((bar || (accent && over)) && first.Kind != OfficeMathKind.Operator && ContainsOperatorSpacing(first)) {
                throw new OfficeMathParseException("DRAWING_MATH_OPERATOR_PRESENTATION",
                    "A composite accent operand with authored operator presentation cannot be represented by a scalar accent.");
            }
            if (bar) return OfficeMath.Create(over ? OfficeMathKind.Overbar : OfficeMathKind.Underbar,
                children: new[] { basis }, operatorForm: first.OperatorForm,
                operatorLeftSpace: first.OperatorLeftSpace, operatorRightSpace: first.OperatorRightSpace);
            if (accent && (over || first.Kind == OfficeMathKind.Operator)) {
                OfficeMathExpression accented = OfficeMath.Create(OfficeMathKind.Accent, children: new[] { basis },
                    character: first.ToPlainText(), stretchy: first.Stretchy, operatorForm: first.OperatorForm,
                    operatorLeftSpace: first.OperatorLeftSpace, operatorRightSpace: first.OperatorRightSpace)
                    .WithLayoutHint(over ? OfficeMathLayoutHint.None : OfficeMathLayoutHint.AccentBelow);
                _tokenParsed?.Invoke(children[1], accented);
                return accented;
            }
            return over ? OfficeMath.UpperLimit(basis, first) : OfficeMath.LowerLimit(basis, first);
        }

        // Scalar accents cannot retain distinct presentation owners inside a composite operand.
        private static bool ContainsOperatorSpacing(OfficeMathExpression expression) =>
            expression.HasOperatorSpacingOverrides || expression.Children.Any(ContainsOperatorSpacing);

        private OfficeMathExpression ParseMultiScripts(IReadOnlyList<XElement> children, string owner) {
            int marker = -1;
            for (int index = 0; index < children.Count; index++) {
                if (children[index].Name.LocalName == "mprescripts") { marker = index; break; }
            }
            if (marker < 0) {
                if (children.Count != 3) throw new FormatException("MathML element '" + owner + "' has invalid postscripts.");
                return ApplyPostScripts(ParseMathMlElement(children[0]), children[1], children[2]);
            }
            if ((marker != 1 && marker != 3) || marker + 3 != children.Count) {
                throw new FormatException("MathML element '" + owner + "' has invalid script pairs.");
            }
            OfficeMathExpression basis = ParseMathMlElement(children[0]);
            if (marker == 3) basis = ApplyPostScripts(basis, children[1], children[2]);
            return OfficeMath.LeftSubSuperscript(
                basis,
                ParseMathMlElement(children[marker + 1]),
                ParseMathMlElement(children[marker + 2]));
        }

        private OfficeMathExpression ApplyPostScripts(
            OfficeMathExpression basis,
            XElement subscript,
            XElement superscript) {
            bool hasSubscript = subscript.Name.LocalName != "none";
            bool hasSuperscript = superscript.Name.LocalName != "none";
            if (hasSubscript && hasSuperscript) {
                return OfficeMath.SubSuperscript(basis, ParseMathMlElement(subscript), ParseMathMlElement(superscript));
            }
            if (hasSubscript) return OfficeMath.Subscript(basis, ParseMathMlElement(subscript));
            if (hasSuperscript) return OfficeMath.Superscript(basis, ParseMathMlElement(superscript));
            return basis;
        }

        private OfficeMathExpression ParseMathMlTable(XElement table) {
            List<XElement> rows = table.Elements().Where(item => item.Name.LocalName == "mtr" || item.Name.LocalName == "mlabeledtr").ToList();
            if (rows.Count == 0) return OfficeMath.Create(OfficeMathKind.EquationArray, children: new[] { OfficeMath.Text(string.Empty) }, rowCount: 1, columnCount: 1);
            string? kind = (string?)table.Attribute(KindAttribute);
            if (kind == "stack" || kind == "stretch-stack") {
                OfficeMathExpression[] stackRows = rows.Select(row => CollapseRow(
                    row.Elements().Where(item => item.Name.LocalName == "mtd").SelectMany(cell => cell.Elements()).Select(ParseMathMlElement))).ToArray();
                return kind == "stretch-stack" ? OfficeMath.StretchStack(stackRows) : OfficeMath.Stack(stackRows);
            }
            int[] counts = rows.Select(row => row.Elements().Count(item => item.Name.LocalName == "mtd")).ToArray();
            int columns = Math.Max(1, counts.Max());
            // Rows of very different lengths would fill the grid with empty cells.
            if (counts.Sum(count => (long)columns - count) > MaximumEnvironmentCells) {
                throw new OfficeMathParseException("DRAWING_MATH_ENVIRONMENT_CELLS", "The mathematical environment cell limit was exceeded.");
            }
            var cells = new List<OfficeMathExpression>(rows.Count * columns);
            foreach (XElement row in rows) {
                List<XElement> rowCells = row.Elements().Where(item => item.Name.LocalName == "mtd").ToList();
                for (int column = 0; column < columns; column++) {
                    cells.Add(column < rowCells.Count
                        ? CollapseRow(rowCells[column].Elements().Select(ParseMathMlElement))
                        : OfficeMath.Text(string.Empty));
                }
            }
            if (kind == "matrix") {
                string[] alignment = ((string?)table.Attribute("columnalign") ?? string.Empty).Split(' ');
                return Grid(rows.Count, columns, string.Concat(Enumerable.Range(0, columns).Select(column =>
                    column >= alignment.Length ? 'c' : alignment[column] == "left" ? 'l' : alignment[column] == "right" ? 'r' : 'c')), cells);
            }
            return kind == "aligned"
                ? OfficeMath.EquationArray(rows.Count, columns, cells.ToArray())
                // A table that doesn't say more is a grid of centered cells.
                : OfficeMath.Create(OfficeMathKind.EquationArray, children: cells, rowCount: rows.Count, columnCount: columns);
        }

        private OfficeMathExpression ParseRequired(IReadOnlyList<XElement> children, int index, string owner) {
            if (index >= children.Count) throw new FormatException("MathML element '" + owner + "' has too few operands.");
            return ParseMathMlElement(children[index]);
        }

    }
}
