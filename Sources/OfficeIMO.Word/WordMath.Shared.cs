using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Drawing;
using System.Globalization;
using System.Xml.Linq;

namespace OfficeIMO.Word {
    internal static partial class WordMath {
        private static readonly XNamespace OmmlNamespace = MathNamespace;
        private static readonly XNamespace MarkupCompatibilityNamespace = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        private static readonly XNamespace OfficeImoMathNamespace = "https://schemas.evotec.xyz/officeimo/math";
        private const string OfficeImoMathPrefix = "oim";
        private const string OfficeImoTokenKindAttribute = "kind";

        internal static OfficeMathExpression ToExpression(OfficeXmlNode element) {
            EnsureMaximumProjectionDepth(element, DefaultMaximumProjectionDepth);
            return ProjectExpression(element);
        }

        private static OfficeMathExpression ProjectExpression(OfficeXmlNode element) {
            if (element.Is(MathNamespaceId, "t")) return ClassifyToken(element, MathTokenText(element));

            switch (element.LocalName) {
                case "f":
                    OfficeMathExpression numerator = ExpressionFromChild(element, "num");
                    OfficeMathExpression denominator = ExpressionFromChild(element, "den");
                    return IsSkewedFraction(element)
                        ? OfficeIMO.Drawing.OfficeMath.SlashedFraction(numerator, denominator)
                        : OfficeIMO.Drawing.OfficeMath.Fraction(numerator, denominator);
                case "rad":
                    OfficeMathExpression radicand = ExpressionFromChild(element, "e");
                    OfficeMathExpression degree = ExpressionFromChild(element, "deg");
                    return degree.ToPlainText().Length == 0
                        ? OfficeIMO.Drawing.OfficeMath.Radical(radicand)
                        : OfficeIMO.Drawing.OfficeMath.Radical(radicand, degree);
                case "sSup":
                    return OfficeIMO.Drawing.OfficeMath.Superscript(ExpressionFromChild(element, "e"), ExpressionFromChild(element, "sup"));
                case "sSub":
                    return OfficeIMO.Drawing.OfficeMath.Subscript(ExpressionFromChild(element, "e"), ExpressionFromChild(element, "sub"));
                case "sSubSup":
                    return OfficeIMO.Drawing.OfficeMath.SubSuperscript(
                        ExpressionFromChild(element, "e"),
                        ExpressionFromChild(element, "sub"),
                        ExpressionFromChild(element, "sup"));
                case "sPre":
                    return OfficeIMO.Drawing.OfficeMath.LeftSubSuperscript(
                        ExpressionFromChild(element, "e"),
                        ExpressionFromChild(element, "sub"),
                        ExpressionFromChild(element, "sup"));
                case "nary":
                case "int":
                    return NaryExpression(element);
                case "func":
                    string functionName = ReadChildText(element, "fName");
                    return string.IsNullOrWhiteSpace(functionName)
                        ? ExpressionFromChild(element, "e")
                        : OfficeIMO.Drawing.OfficeMath.Function(functionName, ExpressionFromChild(element, "e"));
                case "acc":
                    return OfficeIMO.Drawing.OfficeMath.Accent(ExpressionFromChild(element, "e"), ReadCharacterOrDefault(element, "chr", "\u0302"));
                case "bar":
                    return string.Equals(ReadCharacter(element, "pos").Value, "bot", StringComparison.OrdinalIgnoreCase)
                        ? OfficeIMO.Drawing.OfficeMath.Underbar(ExpressionFromChild(element, "e"))
                        : OfficeIMO.Drawing.OfficeMath.Overbar(ExpressionFromChild(element, "e"));
                case "d":
                    return DelimitedExpression(element);
                case "groupChr":
                    return OfficeIMO.Drawing.OfficeMath.Accent(ExpressionFromChild(element, "e"), ReadCharacterOrDefault(element, "chr", "\u23df"));
                case "m":
                    return MatrixExpression(element);
                case "eqArr":
                    return EquationArrayExpression(element);
                case "limLow":
                    return OfficeIMO.Drawing.OfficeMath.LowerLimit(ExpressionFromChild(element, "e"), ExpressionFromChild(element, "lim"));
                case "limUpp":
                    return OfficeIMO.Drawing.OfficeMath.UpperLimit(ExpressionFromChild(element, "e"), ExpressionFromChild(element, "lim"));
                case "borderBox":
                    return OfficeIMO.Drawing.OfficeMath.Box(ExpressionFromChild(element, "e"));
                case "phant":
                    return IsHiddenPhantom(element) ? OfficeIMO.Drawing.OfficeMath.Phantom(ExpressionFromChild(element, "e")) : ExpressionFromChild(element, "e");
                default:
                    return CollapseExpressions(MathChildren(element)
                        .Where(child => !child.LocalName.EndsWith("Pr", StringComparison.Ordinal))
                        .Select(ProjectExpression));
            }
        }

        internal static string ToOmml(OfficeMathExpression expression, bool display) {
            ArgumentNullException.ThrowIfNull(expression);
            var officeMath = new XElement(
                OmmlNamespace + "oMath",
                new XAttribute(XNamespace.Xmlns + "m", OmmlNamespace),
                new XAttribute(XNamespace.Xmlns + "mc", MarkupCompatibilityNamespace),
                new XAttribute(XNamespace.Xmlns + OfficeImoMathPrefix, OfficeImoMathNamespace),
                new XAttribute(MarkupCompatibilityNamespace + "Ignorable", OfficeImoMathPrefix));
            AppendOmml(officeMath, expression);
            if (!display) return officeMath.ToString(SaveOptions.DisableFormatting);
            var paragraph = new XElement(OmmlNamespace + "oMathPara", new XAttribute(XNamespace.Xmlns + "m", OmmlNamespace), officeMath);
            return paragraph.ToString(SaveOptions.DisableFormatting);
        }

        internal static void SetAuthoredCompatibilityMetadata(OfficeXmlNode target) {
            target.DeclareNamespace("m", MathNamespace);
            target.DeclareNamespace("mc", MarkupCompatibilityNamespace.NamespaceName);
            target.DeclareNamespace(OfficeImoMathPrefix, OfficeImoMathNamespace.NamespaceName);
            const int compatibility = OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.MarkupCompatibility;
            string? previous = target.Attribute(compatibility, "Ignorable");
            string ignorable = string.Join(" ", ((previous ?? string.Empty) + " " + OfficeImoMathPrefix)
                .Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries).Distinct(StringComparer.Ordinal));
            target.SetAttribute(compatibility, "Ignorable", ignorable);
        }

        private static void AppendOmml(XElement parent, OfficeMathExpression expression) {
            if (HasUnsupportedNativeOperatorProperties(expression.OperatorForm, expression.OperatorLeftSpace, expression.OperatorRightSpace)) {
                throw new NotSupportedException(
                    "Authored MathML operator form and spacing have no lossless OMML mapping. Retain MathML or use the shared drawing renderer.");
            }
            switch (expression.Kind) {
                case OfficeMathKind.Text:
                case OfficeMathKind.Identifier:
                case OfficeMathKind.Number:
                case OfficeMathKind.Operator:
                    parent.Add(MathRun(expression.Text ?? string.Empty, expression.Kind));
                    return;
                case OfficeMathKind.Row:
                    foreach (OfficeMathExpression child in expression.Children) AppendOmml(parent, child);
                    return;
                case OfficeMathKind.Fraction:
                    parent.Add(Composite("f", Container("num", expression.Children[0]), Container("den", expression.Children[1])));
                    return;
                case OfficeMathKind.SlashedFraction:
                    parent.Add(Composite("f", CharacterProperties("fPr", "type", "skw"),
                        Container("num", expression.Children[0]), Container("den", expression.Children[1])));
                    return;
                case OfficeMathKind.Radical:
                    XElement degree = new XElement(OmmlNamespace + "deg");
                    if (expression.Children.Count == 2) AppendOmml(degree, expression.Children[1]);
                    // A square root hides its empty degree; otherwise Office shows an empty index placeholder.
                    parent.Add(expression.Children.Count == 2
                        ? Composite("rad", degree, Container("e", expression.Children[0]))
                        : Composite("rad", CharacterProperties("radPr", "degHide", "1"), degree, Container("e", expression.Children[0])));
                    return;
                case OfficeMathKind.Superscript:
                    parent.Add(Composite("sSup", Container("e", expression.Children[0]), Container("sup", expression.Children[1])));
                    return;
                case OfficeMathKind.Subscript:
                    parent.Add(Composite("sSub", Container("e", expression.Children[0]), Container("sub", expression.Children[1])));
                    return;
                case OfficeMathKind.SubSuperscript:
                    parent.Add(Composite("sSubSup", Container("e", expression.Children[0]), Container("sub", expression.Children[1]), Container("sup", expression.Children[2])));
                    return;
                case OfficeMathKind.LeftSubSuperscript:
                    parent.Add(Composite("sPre", Container("sub", expression.Children[1]), Container("sup", expression.Children[2]), Container("e", expression.Children[0])));
                    return;
                case OfficeMathKind.LowerLimit:
                    parent.Add(Composite("limLow", Container("e", expression.Children[0]), Container("lim", expression.Children[1])));
                    return;
                case OfficeMathKind.UpperLimit:
                    parent.Add(Composite("limUpp", Container("e", expression.Children[0]), Container("lim", expression.Children[1])));
                    return;
                case OfficeMathKind.Nary:
                    AppendNaryOmml(parent, expression);
                    return;
                case OfficeMathKind.Delimited:
                    AppendDelimitedOmml(parent, expression);
                    return;
                case OfficeMathKind.DelimiterList:
                    AppendDelimiterListOmml(parent, expression);
                    return;
                case OfficeMathKind.Function:
                    parent.Add(Composite("func", Container("fName", OfficeIMO.Drawing.OfficeMath.Identifier(expression.Text ?? string.Empty)), Container("e", expression.Children[0])));
                    return;
                case OfficeMathKind.Matrix:
                    AppendMatrixOmml(parent, expression);
                    return;
                case OfficeMathKind.EquationArray:
                    AppendEquationArrayOmml(parent, expression);
                    return;
                case OfficeMathKind.Accent:
                    parent.Add(Composite("acc", CharacterProperties("accPr", "chr", expression.Character ?? "\u0302"), Container("e", expression.Children[0])));
                    return;
                case OfficeMathKind.Overbar:
                case OfficeMathKind.Underbar:
                    parent.Add(Composite("bar", CharacterProperties("barPr", "pos", expression.Kind == OfficeMathKind.Underbar ? "bot" : "top"), Container("e", expression.Children[0])));
                    return;
                case OfficeMathKind.Box:
                    parent.Add(Composite("borderBox", Container("e", expression.Children[0])));
                    return;
                case OfficeMathKind.Phantom:
                    parent.Add(Composite("phant", CharacterProperties("phantPr", "show", "0"), Container("e", expression.Children[0])));
                    return;
                case OfficeMathKind.Stack:
                case OfficeMathKind.StretchStack:
                    throw new NotSupportedException(
                        "Word OMML has no lossless representation for shared math node " + expression.Kind + ". " +
                        "Use an equation array explicitly when that lossy projection is intended.");
                default:
                    throw new NotSupportedException("Unsupported shared math node for OMML: " + expression.Kind + ".");
            }
        }

        private static void AppendNaryOmml(XElement parent, OfficeMathExpression expression) {
            var properties = CharacterProperties("naryPr", "chr", expression.Character ?? "∑");
            var nary = Composite("nary", properties);
            var subscript = new XElement(OmmlNamespace + "sub");
            var superscript = new XElement(OmmlNamespace + "sup");
            if (expression.NaryLowerLimit != null) AppendOmml(subscript, expression.NaryLowerLimit);
            if (expression.NaryUpperLimit != null) AppendOmml(superscript, expression.NaryUpperLimit);
            nary.Add(subscript, superscript, Container("e", expression.Children[0]));
            parent.Add(nary);
        }

        private static void AppendDelimitedOmml(XElement parent, OfficeMathExpression expression) {
            var properties = new XElement(OmmlNamespace + "dPr",
                CharacterValue("begChr", expression.Character ?? "("),
                CharacterValue("endChr", expression.SecondaryCharacter ?? ")"));
            parent.Add(Composite("d", properties, Container("e", expression.Children[0])));
        }

        private static void AppendDelimiterListOmml(XElement parent, OfficeMathExpression expression) {
            var properties = new XElement(OmmlNamespace + "dPr",
                CharacterValue("begChr", expression.Character ?? "("),
                CharacterValue("sepChr", expression.SeparatorCharacter ?? ","),
                CharacterValue("endChr", expression.SecondaryCharacter ?? ")"));
            var delimiter = Composite("d", properties);
            foreach (OfficeMathExpression child in expression.Children) delimiter.Add(Container("e", child));
            parent.Add(delimiter);
        }

        private static void AppendMatrixOmml(XElement parent, OfficeMathExpression expression) {
            var matrix = new XElement(OmmlNamespace + "m");
            for (int row = 0; row < expression.RowCount; row++) {
                var matrixRow = new XElement(OmmlNamespace + "mr");
                for (int column = 0; column < expression.ColumnCount; column++) {
                    matrixRow.Add(Container("e", expression.Children[row * expression.ColumnCount + column]));
                }
                matrix.Add(matrixRow);
            }
            parent.Add(matrix);
        }

        private static void AppendEquationArrayOmml(XElement parent, OfficeMathExpression expression) {
            var array = new XElement(OmmlNamespace + "eqArr");
            for (int row = 0; row < expression.RowCount; row++) {
                var rowExpression = new XElement(OmmlNamespace + "e");
                for (int column = 0; column < expression.ColumnCount; column++) {
                    if (column > 0) rowExpression.Add(ArrayMarkerRun());
                    var cell = new XElement(OmmlNamespace + "e");
                    AppendOmml(cell, expression.Children[row * expression.ColumnCount + column]);
                    foreach (XElement child in cell.Elements()) {
                        // Word shows an ampersand of the row's own runs only as a marker, and as a character inside a box.
                        rowExpression.Add(child.Name == OmmlNamespace + "r" && child.Value.IndexOf(ArrayMarker) >= 0
                            ? Composite("box", new XElement(OmmlNamespace + "e", child)) : child);
                    }
                }
                array.Add(rowExpression);
            }
            parent.Add(array);
        }

        private static OfficeMathExpression NaryExpression(OfficeXmlNode element) {
            string character = ReadCharacterOrDefault(element, "chr", "∫");
            OfficeMathExpression content = ExpressionFromChild(element, "e");
            OfficeMathExpression lower = ExpressionFromChild(element, "sub");
            OfficeMathExpression upper = ExpressionFromChild(element, "sup");
            return OfficeIMO.Drawing.OfficeMath.Nary(
                character,
                content,
                lower.ToPlainText().Length == 0 ? null : lower,
                upper.ToPlainText().Length == 0 ? null : upper);
        }

        private static OfficeMathExpression DelimitedExpression(OfficeXmlNode element) {
            MathCharacter begin = ReadCharacter(element, "begChr");
            MathCharacter end = ReadCharacter(element, "endChr");
            string separator = ReadDelimiterSeparator(element);
            OfficeMathExpression[] content = FindChildren(element, "e").Select(ProjectExpression).ToArray();
            if (content.Length > 1) {
                return OfficeIMO.Drawing.OfficeMath.DelimiterList(
                    begin.Present ? begin.Value : "(",
                    end.Present ? end.Value : ")",
                    separator,
                    content);
            }
            return OfficeIMO.Drawing.OfficeMath.Delimited(
                content.Length == 0 ? OfficeIMO.Drawing.OfficeMath.Text(string.Empty) : content[0],
                begin.Present ? begin.Value : "(",
                end.Present ? end.Value : ")");
        }

        private static bool IsSkewedFraction(OfficeXmlNode element) {
            return ReadFractionType(element) == MathFractionType.Skewed;
        }

        private static OfficeMathExpression MatrixExpression(OfficeXmlNode element) {
            List<OfficeXmlNode> rows = FindChildren(element, "mr").ToList();
            int columns = rows.Count == 0 ? 1 : Math.Max(1, rows.Max(row => FindChildren(row, "e").Count()));
            var cells = new List<OfficeMathExpression>(Math.Max(1, rows.Count) * columns);
            if (rows.Count == 0) cells.Add(OfficeIMO.Drawing.OfficeMath.Text(string.Empty));
            foreach (OfficeXmlNode row in rows) {
                List<OfficeXmlNode> rowCells = FindChildren(row, "e").ToList();
                for (int column = 0; column < columns; column++) {
                    cells.Add(column < rowCells.Count ? ProjectExpression(rowCells[column]) : OfficeIMO.Drawing.OfficeMath.Text(string.Empty));
                }
            }
            return OfficeIMO.Drawing.OfficeMath.Matrix(Math.Max(1, rows.Count), columns, cells.ToArray());
        }

        private static OfficeMathExpression EquationArrayExpression(OfficeXmlNode element) {
            List<List<List<ArrayRowPart>>> rows = SplitArrayRows(element);
            if (rows.Count == 0) return OfficeIMO.Drawing.OfficeMath.EquationArray(1, 1, OfficeIMO.Drawing.OfficeMath.Text(string.Empty));
            int columns = CountArrayColumns(rows);
            var cells = new List<OfficeMathExpression>(rows.Count * columns);
            foreach (List<List<ArrayRowPart>> row in rows) {
                if (columns == 1) {
                    cells.Add(ArrayCellExpression(row.SelectMany(cell => cell)));
                    continue;
                }
                for (int column = 0; column < columns; column++) {
                    cells.Add(column < row.Count ? ArrayCellExpression(row[column]) : OfficeIMO.Drawing.OfficeMath.Text(string.Empty));
                }
            }
            return OfficeIMO.Drawing.OfficeMath.EquationArray(rows.Count, columns, cells.ToArray());
        }

        private static OfficeMathExpression ArrayCellExpression(IEnumerable<ArrayRowPart> parts) =>
            CollapseExpressions(parts.Select(part => part.Text == null ? ProjectExpression(part.Node) : ClassifyToken(part.Node, part.Text)));

        private static bool IsAlignmentRun(OfficeXmlNode element) {
            if (element.NamespaceUri != MathNamespace) return false;
            if (element.LocalName == "aln") return true;
            if (element.LocalName != "r") return false;
            // A run that has text keeps it: Word marks no alignment point there.
            return FindFirstChild(FindFirstChild(element, "rPr"), "aln") is { Exists: true } mark && IsOn(mark) &&
                MathChildren(element).All(child => child.LocalName == "rPr" || child.Is(MathNamespaceId, "t") && MathTokenText(child).Length == 0);
        }

        private static OfficeMathExpression ExpressionFromChild(OfficeXmlNode element, string localName) {
            OfficeXmlNode child = FindFirstChild(element, localName);
            return child.IsNone ? OfficeIMO.Drawing.OfficeMath.Text(string.Empty) : ProjectExpression(child);
        }

        private static OfficeMathExpression CollapseExpressions(IEnumerable<OfficeMathExpression> expressions) {
            OfficeMathExpression[] values = expressions.ToArray();
            if (values.Length == 0) return OfficeIMO.Drawing.OfficeMath.Text(string.Empty);
            return values.Length == 1 ? values[0] : OfficeIMO.Drawing.OfficeMath.Row(values);
        }

        private static OfficeMathExpression ClassifyToken(OfficeXmlNode element, string value) {
            string? serializedKind = element.Parent.Attributes()
                .FirstOrDefault(attribute => attribute.LocalName == OfficeImoTokenKindAttribute &&
                    attribute.NamespaceUri == OfficeImoMathNamespace.NamespaceName).Value;
            if (Enum.TryParse(serializedKind, true, out OfficeMathKind kind)) {
                switch (kind) {
                    case OfficeMathKind.Text: return OfficeIMO.Drawing.OfficeMath.Text(value);
                    case OfficeMathKind.Identifier: return OfficeIMO.Drawing.OfficeMath.Identifier(value);
                    case OfficeMathKind.Number: return OfficeIMO.Drawing.OfficeMath.Number(value);
                    case OfficeMathKind.Operator: return OfficeIMO.Drawing.OfficeMath.Operator(value);
                }
            }
            return ClassifyToken(value);
        }

        private static OfficeMathExpression ClassifyToken(string value) {
            if (value.Length > 0 && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double _)) return OfficeIMO.Drawing.OfficeMath.Number(value);
            if (value.Length > 0 && char.IsLetter(value[0]) && value.Skip(1).All(character => char.IsLetterOrDigit(character))) return OfficeIMO.Drawing.OfficeMath.Identifier(value);
            if (value.Length > 0 && value.All(character => "+-−=*/×÷±∑∏∫≤≥≠→∞,.;:|()[]{}⟨⟩".IndexOf(character) >= 0)) return OfficeIMO.Drawing.OfficeMath.Operator(value);
            return OfficeIMO.Drawing.OfficeMath.Text(value);
        }

        private static XElement Container(string name, OfficeMathExpression expression) {
            var container = new XElement(OmmlNamespace + name);
            AppendOmml(container, expression);
            return container;
        }

        private static XElement Composite(string name, params object[] content) => new XElement(OmmlNamespace + name, content);

        private static XElement CharacterProperties(string propertyName, string characterName, string value) =>
            new XElement(OmmlNamespace + propertyName, CharacterValue(characterName, value));

        private static XElement CharacterValue(string name, string value) =>
            new XElement(OmmlNamespace + name, new XAttribute(OmmlNamespace + "val", value));

        private static XElement MathRun(string value, OfficeMathKind kind) {
            var text = new XElement(OmmlNamespace + "t", value);
            if (value.Length > 0 && (char.IsWhiteSpace(value[0]) || char.IsWhiteSpace(value[value.Length - 1]))) {
                text.SetAttributeValue(XNamespace.Xml + "space", "preserve");
            }
            return new XElement(OmmlNamespace + "r", new XAttribute(OfficeImoMathNamespace + OfficeImoTokenKindAttribute, kind), text);
        }

        private static XElement ArrayMarkerRun() =>
            new XElement(OmmlNamespace + "r", new XElement(OmmlNamespace + "t", ArrayMarker.ToString()));
    }
}
