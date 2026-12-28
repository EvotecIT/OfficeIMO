using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Word.OpenXml;
using System.Globalization;
using System.Xml.Linq;
using static OfficeIMO.OpenXml.Internal.OfficeMathText;

namespace OfficeIMO.Word {
    internal static partial class WordMath {
        private static readonly XNamespace OmmlNamespace = MathNamespace;
        private static readonly XNamespace MarkupCompatibilityNamespace = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        private static readonly XNamespace OfficeImoMathNamespace = "https://schemas.evotec.xyz/officeimo/math";
        private const string OfficeImoMathPrefix = "oim";
        private const string OfficeImoTokenKindAttribute = "kind";
        private const string OfficeImoOperatorClassAttribute = "class";

        internal static OfficeMathExpression ToExpression(OfficeXmlNode element, int maxDepth = DefaultMaximumProjectionDepth) {
            EnsureMaximumProjectionDepth(element, maxDepth);
            return ProjectExpression(element);
        }

        internal static string ToMathMl(OfficeMathExpression expression, long maxCharacters) {
            try {
                return OfficeMathMarkup.ToBrowserMathMl(expression, display: false, maxCharacters);
            } catch (OfficeLimitExceededException exception) {
                throw new OfficeMathOutputLimitExceededException(exception.Actual!.Value, maxCharacters);
            }
        }

        private static OfficeMathExpression ProjectExpression(OfficeXmlNode element) {
            if (element.Is(MathNamespaceId, "t")) return ClassifyToken(element, MathTokenText(element));
            OfficeMathExpression expression = ProjectStructure(element);
            if (expression.Color != null || expression.Children.Count == 0) return expression;
            OfficeColor? color = ReadControlColor(element);
            // A structure that draws nothing itself has the color its parts share.
            if (color == null && DrawsNothing(expression)) {
                color = expression.Children.FirstOrDefault(child => child.Color != null)?.Color;
                if (expression.Children.Any(child => child.Color != color && !IsEmptyText(child))) return expression;
            }
            return WithSharedColor(expression, color);
        }

        /// <summary>Gives a structure its color, unless a part without a color would take it over.</summary>
        private static OfficeMathExpression WithSharedColor(OfficeMathExpression expression, OfficeColor? color) =>
            color == null || !expression.Children.All(StatesColor) ? expression : expression.WithStructure(
                expression.Children.Select(child => child.Color == color ? child.WithColor(null) : child), expression.LayoutHint).WithColor(color);

        private static bool StatesColor(OfficeMathExpression expression) =>
            expression.Color != null || IsEmptyText(expression) || DrawsNothing(expression) && expression.Children.All(StatesColor);

        private static bool DrawsNothing(OfficeMathExpression expression) => expression.Kind is OfficeMathKind.Row or OfficeMathKind.Superscript
            or OfficeMathKind.Subscript or OfficeMathKind.SubSuperscript or OfficeMathKind.LeftSubSuperscript or OfficeMathKind.LowerLimit
            or OfficeMathKind.UpperLimit or OfficeMathKind.Phantom or OfficeMathKind.EquationArray;

        private static bool IsEmptyText(OfficeMathExpression expression) => expression.Kind == OfficeMathKind.Text && string.IsNullOrEmpty(expression.Text);

        private static OfficeColor? ReadControlColor(OfficeXmlNode element) =>
            ReadColor(FindFirstChild(FindFirstChild(element, element.LocalName + "Pr"), "ctrlPr").Child(WordXml.W, "rPr"));

        private static OfficeColor? ReadColor(OfficeXmlNode runProperties) =>
            runProperties.Child(WordXml.W, "color").Attribute(WordXml.W, "val") is { Length: 6 } value &&
            OfficeColor.TryParse("#" + value, OfficeColorSyntax.Hex, out OfficeColor color) ? color : null;

        private static OfficeMathExpression ProjectStructure(OfficeXmlNode element) {
            switch (element.LocalName) {
                case "f":
                    OfficeMathExpression numerator = ExpressionFromChild(element, "num");
                    OfficeMathExpression denominator = ExpressionFromChild(element, "den");
                    return ReadFractionType(element) switch {
                        MathFractionType.Skewed => OfficeIMO.Drawing.OfficeMath.SlashedFraction(numerator, denominator),
                        MathFractionType.Linear => OfficeIMO.Drawing.OfficeMath.Row(numerator, OfficeIMO.Drawing.OfficeMath.Operator("/"), denominator),
                        MathFractionType.NoBar => OfficeIMO.Drawing.OfficeMath.Fraction(numerator, denominator).WithLayoutHint(OfficeMathLayoutHint.NoBar),
                        _ => OfficeIMO.Drawing.OfficeMath.Fraction(numerator, denominator)
                    };
                case "rad":
                    OfficeMathExpression radicand = ExpressionFromChild(element, "e");
                    OfficeMathExpression degree = ExpressionFromChild(element, "deg");
                    return IsHidden(element, "degHide") || degree.ToPlainText().Length == 0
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
                    OfficeMathExpression argument = ExpressionFromChild(element, "e");
                    if (string.IsNullOrWhiteSpace(functionName)) return argument;
                    // A name with a structure of its own, such as a limit, can't be the text of a function.
                    OfficeMathExpression name = ExpressionFromChild(element, "fName");
                    if (!IsPlain(name)) {
                        return argument.Kind is OfficeMathKind.Delimited or OfficeMathKind.DelimiterList
                            ? OfficeIMO.Drawing.OfficeMath.Row(name, argument)
                            : OfficeIMO.Drawing.OfficeMath.Row(name, OfficeIMO.Drawing.OfficeMath.Text("\u2009"), argument);
                    }
                    // The shared function draws the parentheses of its argument itself.
                    if (argument.Kind == OfficeMathKind.Delimited && argument.Character == "(" && argument.SecondaryCharacter == ")") {
                        OfficeMathExpression content = argument.Children[0];
                        argument = content.Color == null && !IsEmptyText(content) ? content.WithColor(argument.Color) : content;
                    }
                    return WithSharedColor(OfficeIMO.Drawing.OfficeMath.Function(functionName, argument), name.Color);
                case "acc":
                    return OfficeIMO.Drawing.OfficeMath.Accent(ExpressionFromChild(element, "e"), ReadCharacterOrDefault(element, "chr", "\u0302")).WithLayoutHint(OfficeMathLayoutHint.None);
                case "bar":
                    return ReadCharacter(element, "pos").Value == "top"
                        ? OfficeIMO.Drawing.OfficeMath.Overbar(ExpressionFromChild(element, "e"))
                        : OfficeIMO.Drawing.OfficeMath.Underbar(ExpressionFromChild(element, "e"));
                case "d":
                    return DelimitedExpression(element);
                case "groupChr":
                    return OfficeIMO.Drawing.OfficeMath.Accent(ExpressionFromChild(element, "e"), ReadCharacterOrDefault(element, "chr", "\u23df"))
                        .WithLayoutHint(ReadCharacter(element, "pos").Value == "top" ? OfficeMathLayoutHint.None : OfficeMathLayoutHint.AccentBelow);
                case "m":
                    return MatrixExpression(element);
                case "eqArr":
                    return EquationArrayExpression(element);
                case "limLow":
                    return OfficeIMO.Drawing.OfficeMath.LowerLimit(ExpressionFromChild(element, "e"), ExpressionFromChild(element, "lim"));
                case "limUpp":
                    return OfficeIMO.Drawing.OfficeMath.UpperLimit(ExpressionFromChild(element, "e"), ExpressionFromChild(element, "lim"));
                case "borderBox":
                    return BoxExpression(element, ExpressionFromChild(element, "e"), ReadControlColor(element));
                case "phant":
                    return PhantomExpression(element, ExpressionFromChild(element, "e"));
                default:
                    return ProjectParts(MathChildren(element)
                        .Where(child => !child.LocalName.EndsWith("Pr", StringComparison.Ordinal))
                        .Select(child => new ArrayRowPart(child)));
            }
        }

        private static OfficeMathExpression BoxExpression(OfficeXmlNode element, OfficeMathExpression content, OfficeColor? color) {
            OfficeXmlNode properties = FindFirstChild(element, "borderBoxPr");
            // Word can also hide some of the edges or draw level and upright lines; such a box is read as a whole frame.
            bool frame = new[] { "hideTop", "hideBot", "hideLeft", "hideRight" }.Any(edge => !IsSet(properties, edge)) || IsSet(properties, "strikeH") || IsSet(properties, "strikeV");
            bool rising = IsSet(properties, "strikeBLTR"), falling = IsSet(properties, "strikeTLBR");
            // The frame has the color of the lines around it.
            if (frame) content = WithSharedColor(OfficeIMO.Drawing.OfficeMath.Box(content), color);
            return OfficeMathForms.Box(content, false, rising, falling);
        }

        /// <summary>The properties of a box with a frame, diagonal lines or both.</summary>
        internal static XElement? BoxProperties(bool frame, bool rising, bool falling) {
            string[] names = (frame ? Array.Empty<string>() : new[] { "hideTop", "hideBot", "hideLeft", "hideRight" })
                .Concat(rising ? new[] { "strikeBLTR" } : Array.Empty<string>()).Concat(falling ? new[] { "strikeTLBR" } : Array.Empty<string>()).ToArray();
            return names.Length == 0 ? null : new XElement(OmmlNamespace + "borderBoxPr", names.Select(name => CharacterValue(name, "1")));
        }

        private static OfficeMathExpression PhantomExpression(OfficeXmlNode element, OfficeMathExpression content) {
            OfficeXmlNode properties = FindFirstChild(element, "phantPr");
            return OfficeMathForms.Phantom(content, new OfficeMathPhantomForm(!IsHiddenPhantom(element), IsSet(properties, "zeroWid"), IsSet(properties, "zeroAsc"), IsSet(properties, "zeroDesc")));
        }

        internal static XElement PhantomProperties(OfficeMathPhantomForm form) => new XElement(OmmlNamespace + "phantPr",
            CharacterValue("show", form.Visible ? "1" : "0"), form.ZeroWidth ? CharacterValue("zeroWid", "1") : null,
            form.ZeroAscent ? CharacterValue("zeroAsc", "1") : null, form.ZeroDescent ? CharacterValue("zeroDesc", "1") : null);

        private static bool IsSet(OfficeXmlNode properties, string name) => FindFirstChild(properties, name) is { Exists: true } node && IsOn(node);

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
            if (expression.Color is not { } color) {
                AppendUncoloredOmml(parent, expression);
                return;
            }
            var colored = new XElement(parent.Name);
            AppendUncoloredOmml(colored, expression);
            foreach (XElement element in colored.Descendants().ToArray()) {
                bool run = element.Name == OmmlNamespace + "r";
                if (!run && !ColoredStructures.Contains(element.Name.LocalName)) continue;
                XElement? owner = element;
                if (!run) {
                    // The color of a fraction bar, a fence or a root is the color of the control properties, which come last.
                    XName propertiesName = OmmlNamespace + (element.Name.LocalName + "Pr");
                    owner = element.Element(propertiesName);
                    if (owner == null) element.AddFirst(owner = new XElement(propertiesName));
                    if (owner.Element(OmmlNamespace + "ctrlPr") != null) continue;
                    var control = new XElement(OmmlNamespace + "ctrlPr");
                    owner.Add(control);
                    owner = control;
                }
                // The innermost color wins.
                if (owner.Element(WordNamespace + "rPr") != null) continue;
                var properties = new XElement(WordNamespace + "rPr", new XAttribute(XNamespace.Xmlns + "w", WordNamespace.NamespaceName),
                    new XElement(WordNamespace + "rFonts", new XAttribute(WordNamespace + "ascii", "Cambria Math"), new XAttribute(WordNamespace + "hAnsi", "Cambria Math")),
                    new XElement(WordNamespace + "color", new XAttribute(WordNamespace + "val", color.ToRgbHex())));
                if (run && owner.Element(OmmlNamespace + "rPr") is { } mathProperties) mathProperties.AddAfterSelf(properties);
                else owner.AddFirst(properties);
            }
            foreach (XElement element in colored.Elements().ToArray()) {
                element.Remove();
                parent.Add(element);
            }
        }

        private static readonly XNamespace WordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private static readonly HashSet<string> ColoredStructures = new HashSet<string>(StringComparer.Ordinal) {
            "f", "rad", "nary", "d", "acc", "bar", "groupChr", "m", "eqArr", "borderBox"
        };

        private static void AppendUncoloredOmml(XElement parent, OfficeMathExpression expression) {
            if (HasUnsupportedNativeOperatorProperties(expression.OperatorForm, expression.OperatorLeftSpace, expression.OperatorRightSpace)) {
                throw new NotSupportedException(
                    "Authored MathML operator form and spacing have no lossless OMML mapping. Retain MathML or use the shared drawing renderer.");
            }
            switch (expression.Kind) {
                case OfficeMathKind.Text:
                case OfficeMathKind.Identifier:
                case OfficeMathKind.Number:
                case OfficeMathKind.Operator:
                    parent.Add(MathRun(expression.Text ?? string.Empty, expression.Kind, expression.LayoutHint));
                    return;
                case OfficeMathKind.Row:
                    foreach (OfficeMathExpression child in expression.Children) AppendOmml(parent, child);
                    return;
                case OfficeMathKind.Fraction when expression.LayoutHint == OfficeMathLayoutHint.NoBar:
                    parent.Add(Composite("f", CharacterProperties("fPr", "type", "noBar"),
                        Container("num", expression.Children[0]), Container("den", expression.Children[1])));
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
                    parent.Add(Composite("func", Container("fName",
                        OfficeIMO.Drawing.OfficeMath.Identifier(expression.Text ?? string.Empty).WithLayoutHint(OfficeMathLayoutHint.Upright)),
                        Container("e", OfficeIMO.Drawing.OfficeMath.Delimited(expression.Children[0]))));
                    return;
                case OfficeMathKind.Matrix when expression.ColumnAlignment == null:
                    // Office Math keeps the brackets of a matrix outside it.
                    var matrixBrackets = Composite("d", new XElement(OmmlNamespace + "dPr", CharacterValue("begChr", "["), CharacterValue("endChr", "]")));
                    var matrixContent = new XElement(OmmlNamespace + "e");
                    AppendMatrixOmml(matrixContent, expression);
                    matrixBrackets.Add(matrixContent);
                    parent.Add(matrixBrackets);
                    return;
                case OfficeMathKind.Matrix:
                    AppendMatrixOmml(parent, expression);
                    return;
                case OfficeMathKind.EquationArray:
                    AppendEquationArrayOmml(parent, expression);
                    return;
                case OfficeMathKind.Accent when expression.LayoutHint == OfficeMathLayoutHint.AccentBelow ||
                    expression.Character is { Length: 1 } character && character[0] is >= '\u23B4' and <= '\u23DF':
                    bool below = expression.LayoutHint == OfficeMathLayoutHint.AccentBelow;
                    parent.Add(Composite("groupChr", new XElement(OmmlNamespace + "groupChrPr", CharacterValue("chr", expression.Character ?? "\u23DF"),
                        CharacterValue("pos", below ? "bot" : "top"), CharacterValue("vertJc", below ? "top" : "bot")), Container("e", expression.Children[0])));
                    return;
                case OfficeMathKind.Accent:
                    parent.Add(Composite("acc", CharacterProperties("accPr", "chr", expression.Character ?? "\u0302"), Container("e", expression.Children[0])));
                    return;
                case OfficeMathKind.Overbar:
                case OfficeMathKind.Underbar:
                    parent.Add(Composite("bar", CharacterProperties("barPr", "pos", expression.Kind == OfficeMathKind.Underbar ? "bot" : "top"), Container("e", expression.Children[0])));
                    return;
                case OfficeMathKind.Box:
                    (bool rising, bool falling) = OfficeMathForms.BoxStrikes(expression.LayoutHint);
                    parent.Add(Composite("borderBox", BoxProperties(!rising && !falling, rising, falling), Container("e", expression.Children[0])));
                    return;
                case OfficeMathKind.Phantom:
                    parent.Add(Composite("phant", PhantomProperties(OfficeMathForms.PhantomForm(expression)), Container("e", expression.Children[0])));
                    return;
                case OfficeMathKind.Stack:
                case OfficeMathKind.StretchStack:
                    // A stack is an equation array of one column; the ignorable attribute keeps the two apart.
                    var stack = Composite("eqArr", new XAttribute(OfficeImoMathNamespace + OfficeImoTokenKindAttribute, expression.Kind));
                    foreach (OfficeMathExpression row in expression.Children) stack.Add(ArrayRow(new[] { row }));
                    parent.Add(stack);
                    return;
                default:
                    throw new NotSupportedException("Unsupported shared math node for OMML: " + expression.Kind + ".");
            }
        }

        private static void AppendNaryOmml(XElement parent, OfficeMathExpression expression) {
            var properties = CharacterProperties("naryPr", "chr", expression.Character ?? "∑");
            // Word sets the limits of an integral beside the sign and those of other operators below and above it, unless told otherwise.
            if (expression.LayoutHint == OfficeMathLayoutHint.SideLimits) properties.Add(CharacterValue("limLoc", "subSup"));
            else if (expression.Children.Count > 1 && OfficeMathSymbols.IsIntegral(expression.Character)) properties.Add(CharacterValue("limLoc", "undOvr"));
            // Word shows a placeholder for a limit that is missing but not hidden.
            if (expression.NaryLowerLimit == null) properties.Add(CharacterValue("subHide", "1"));
            if (expression.NaryUpperLimit == null) properties.Add(CharacterValue("supHide", "1"));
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
            var properties = new XElement(OmmlNamespace + "mPr");
            // An empty cell would show a placeholder.
            if (expression.Children.Any(cell => cell.Kind == OfficeMathKind.Text && string.IsNullOrEmpty(cell.Text))) properties.Add(CharacterValue("plcHide", "1"));
            if (expression.ColumnAlignment is { } alignment && alignment.Any(letter => letter != 'c')) {
                properties.Add(new XElement(OmmlNamespace + "mcs", alignment.Select(letter => new XElement(OmmlNamespace + "mc", new XElement(OmmlNamespace + "mcPr",
                    CharacterValue("count", "1"), CharacterValue("mcJc", letter == 'l' ? "left" : letter == 'r' ? "right" : "center"))))));
            }
            if (properties.HasElements) matrix.Add(properties);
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
                array.Add(ArrayRow(expression.Children.Skip(row * expression.ColumnCount).Take(expression.ColumnCount)));
            }
            parent.Add(array);
        }

        private static XElement ArrayRow(IEnumerable<OfficeMathExpression> cells) {
            var row = new XElement(OmmlNamespace + "e");
            bool first = true;
            foreach (OfficeMathExpression cellExpression in cells) {
                if (!first) row.Add(ArrayMarkerRun());
                first = false;
                var cell = new XElement(OmmlNamespace + "e");
                AppendOmml(cell, cellExpression);
                foreach (XElement child in cell.Elements()) {
                    // Word shows an ampersand of the row's own runs only as a marker, and as a character inside a box.
                    row.Add(child.Name == OmmlNamespace + "r" && child.Value.IndexOf(ArrayMarker) >= 0
                        ? Composite("box", new XElement(OmmlNamespace + "e", child)) : child);
                }
            }
            return row;
        }

        private static OfficeMathExpression NaryExpression(OfficeXmlNode element) {
            string character = ReadCharacterOrDefault(element, "chr", "∫");
            OfficeMathExpression content = ExpressionFromChild(element, "e");
            // An operator that names no character shows nothing.
            if (character.Length == 0) return content;
            OfficeMathExpression lower = ExpressionFromChild(element, "sub");
            OfficeMathExpression upper = ExpressionFromChild(element, "sup");
            OfficeMathExpression nary = OfficeIMO.Drawing.OfficeMath.Nary(
                character,
                content,
                IsHidden(element, "subHide") || lower.ToPlainText().Length == 0 ? null : lower,
                IsHidden(element, "supHide") || upper.ToPlainText().Length == 0 ? null : upper);
            return ReadMathValue(FindFirstChild(FindFirstChild(element, "naryPr"), "limLoc")) switch {
                "subSup" => nary.WithLayoutHint(OfficeMathLayoutHint.SideLimits),
                "undOvr" => nary.WithLayoutHint(OfficeMathLayoutHint.None),
                _ => nary
            };
        }

        private static OfficeMathExpression DelimitedExpression(OfficeXmlNode element) {
            MathCharacter begin = ReadCharacter(element, "begChr");
            MathCharacter end = ReadCharacter(element, "endChr");
            string separator = ReadCharacterOrDefault(element, "sepChr", "|");
            OfficeMathExpression[] content = FindChildren(element, "e").Select(ProjectExpression).ToArray();
            if (content.Length > 1) {
                return OfficeIMO.Drawing.OfficeMath.DelimiterList(
                    begin.Present ? begin.Value : "(",
                    end.Present ? end.Value : ")",
                    separator,
                    content);
            }
            if (content.Length == 1 && content[0].Kind == OfficeMathKind.Matrix && content[0].Color == ReadControlColor(element) && begin.Value == "[" && end.Value == "]" && content[0].ColumnAlignment?.All(letter => letter == 'c') == true) {
                return OfficeIMO.Drawing.OfficeMath.Matrix(content[0].RowCount, content[0].ColumnCount, content[0].Children.ToArray()).WithColor(content[0].Color);
            }
            return OfficeIMO.Drawing.OfficeMath.Delimited(
                content.Length == 0 ? OfficeIMO.Drawing.OfficeMath.Text(string.Empty) : content[0],
                begin.Present ? begin.Value : "(",
                end.Present ? end.Value : ")");
        }

        private static OfficeMathExpression MatrixExpression(OfficeXmlNode element) {
            List<List<OfficeXmlNode>> rows = FindChildren(element, "mr").Select(row => FindChildren(row, "e").ToList()).ToList();
            int columns = CountArrayColumns(rows);
            var cells = new List<OfficeMathExpression>(Math.Max(1, rows.Count) * columns);
            if (rows.Count == 0) cells.Add(OfficeIMO.Drawing.OfficeMath.Text(string.Empty));
            foreach (List<OfficeXmlNode> rowCells in rows) {
                if (columns == 1) {
                    cells.Add(CollapseExpressions(rowCells.Select(ProjectExpression)));
                    continue;
                }
                for (int column = 0; column < columns; column++) {
                    cells.Add(column < rowCells.Count ? ProjectExpression(rowCells[column]) : OfficeIMO.Drawing.OfficeMath.Text(string.Empty));
                }
            }
            return OfficeIMO.Drawing.OfficeMath.Create(OfficeMathKind.Matrix, children: cells, rowCount: Math.Max(1, rows.Count), columnCount: columns)
                .WithColumnAlignment(ReadColumnAlignment(element, columns));
        }

        /// <summary>The alignment of each column of a matrix, which Word centers unless its column properties say otherwise.</summary>
        private static string ReadColumnAlignment(OfficeXmlNode matrix, int columns) {
            var alignment = new System.Text.StringBuilder(columns);
            foreach (OfficeXmlNode column in FindChildren(FindFirstChild(FindFirstChild(matrix, "mPr"), "mcs"), "mc")) {
                OfficeXmlNode properties = FindFirstChild(column, "mcPr");
                char letter = ReadMathValue(FindFirstChild(properties, "mcJc")) switch { "left" => 'l', "right" => 'r', _ => 'c' };
                int count = int.TryParse(ReadMathValue(FindFirstChild(properties, "count")), NumberStyles.None, CultureInfo.InvariantCulture, out int value) ? value : 1;
                alignment.Append(letter, Math.Max(0, Math.Min(count, columns - alignment.Length)));
            }
            return alignment.Append('c', columns - alignment.Length).ToString();
        }

        private static OfficeMathExpression EquationArrayExpression(OfficeXmlNode element) {
            if (Enum.TryParse(ReadAuthoredKind(element), out OfficeMathKind stackKind) && stackKind is OfficeMathKind.Stack or OfficeMathKind.StretchStack) {
                OfficeMathExpression[] stacked = FindChildren(element, "e").Select(ProjectExpression).ToArray();
                return stackKind == OfficeMathKind.Stack ? OfficeIMO.Drawing.OfficeMath.Stack(stacked) : OfficeIMO.Drawing.OfficeMath.StretchStack(stacked);
            }
            List<List<List<ArrayRowPart>>> rows = SplitArrayRows(element);
            if (rows.Count == 0) return OfficeIMO.Drawing.OfficeMath.EquationArray(1, 1, OfficeIMO.Drawing.OfficeMath.Text(string.Empty));
            int columns = CountArrayColumns(rows);
            var cells = new List<OfficeMathExpression>(rows.Count * columns);
            foreach (List<List<ArrayRowPart>> row in rows) {
                if (columns == 1) {
                    cells.Add(ProjectParts(row.SelectMany(cell => cell)));
                    continue;
                }
                for (int column = 0; column < columns; column++) {
                    cells.Add(column < row.Count ? ProjectParts(row[column]) : OfficeIMO.Drawing.OfficeMath.Text(string.Empty));
                }
            }
            return OfficeIMO.Drawing.OfficeMath.EquationArray(rows.Count, columns, cells.ToArray());
        }

        /// <summary>The parts of a row. Word may have split a number, a name or the primes on a base over several runs.</summary>
        private static OfficeMathExpression ProjectParts(IEnumerable<ArrayRowPart> parts) {
            var expressions = new List<OfficeMathExpression>();
            OfficeXmlNode first = default;
            var joined = new System.Text.StringBuilder();
            foreach (ArrayRowPart part in parts) {
                (OfficeXmlNode Node, string Text)? text = part.Text != null ? (part.Node, part.Text) : ReadPlainText(part.Node);
                if (text is { } run && ReadAuthoredKind(run.Node.Parent) == null && !IsNormalTextRun(run.Node.Parent)) {
                    if (joined.Length > 0 && ReadRunColor(first.Parent) == ReadRunColor(run.Node.Parent) && IsUpright(first.Parent) == IsUpright(run.Node.Parent)) {
                        joined.Append(run.Text);
                        continue;
                    }
                    Flush();
                    first = run.Node;
                    joined.Append(run.Text);
                    continue;
                }
                Flush();
                expressions.Add(part.Text == null ? ProjectExpression(part.Node) : ClassifyToken(part.Node, part.Text));
            }
            Flush();
            return CollapseExpressions(expressions);

            void Flush() {
                if (joined.Length > 0) expressions.Add(ClassifyToken(first, joined.ToString()));
                joined.Clear();
            }
        }

        /// <summary>The only text of a run, or null when the element is something else.</summary>
        private static (OfficeXmlNode Node, string Text)? ReadPlainText(OfficeXmlNode element) {
            if (element.Is(MathNamespaceId, "t")) return (element, MathTokenText(element));
            if (!element.Is(MathNamespaceId, "r")) return null;
            List<OfficeXmlNode> content = MathChildren(element).Where(child => !child.LocalName.EndsWith("Pr", StringComparison.Ordinal)).ToList();
            return content.Count == 1 && content[0].Is(MathNamespaceId, "t") ? (content[0], MathTokenText(content[0])) : null;
        }

        private static bool IsUpright(OfficeXmlNode run) => ReadMathValue(FindFirstChild(FindFirstChild(run, "rPr"), "sty")) == "p";

        private static OfficeMathExpression ExpressionFromChild(OfficeXmlNode element, string localName) {
            OfficeXmlNode child = FindFirstChild(element, localName);
            return child.IsNone ? OfficeIMO.Drawing.OfficeMath.Text(string.Empty) : ProjectExpression(child);
        }

        private static OfficeMathExpression CollapseExpressions(IEnumerable<OfficeMathExpression> expressions) {
            var values = new List<OfficeMathExpression>();
            foreach (OfficeMathExpression expression in expressions) {
                // An operator is spaced by its neighbors, so the tokens of several runs stand in one row.
                if (expression.Kind != OfficeMathKind.Row) AppendToRow(values, expression);
                else foreach (OfficeMathExpression child in expression.Children) AppendToRow(values, child.Color == null ? child.WithColor(expression.Color) : child);
            }
            return OfficeMathMarkup.GroupColors(values);
        }

        private static void AppendToRow(List<OfficeMathExpression> row, OfficeMathExpression expression) {
            // Prime signs that a document writes as characters belong to what stands before them.
            if (row.Count > 0 && expression.Kind == OfficeMathKind.Operator && expression.Stretchy == false && Primes.IndexOf(expression.Text!, StringComparison.Ordinal) >= 0 &&
                row[row.Count - 1] is { Kind: not OfficeMathKind.Text } basis && (basis.Kind != OfficeMathKind.Operator || basis.Text is ")" or "]" or "}" or "|")) {
                var primes = new List<OfficeMathExpression>();
                // Those of the run before are in the superscript already.
                if (basis.Kind == OfficeMathKind.Superscript && ReadPrimes(basis.Children[1], basis.Color) is { } written) {
                    primes.AddRange(written);
                    basis = basis.Children[0].WithColor(basis.Children[0].Color ?? basis.Color);
                }
                string text = expression.Text!;
                if (primes.Count > 0 && primes[primes.Count - 1] is var last && last.Color == expression.Color &&
                    Primes.IndexOf(last.Text!, StringComparison.Ordinal) + Primes.IndexOf(text, StringComparison.Ordinal) + 1 is var count && count < Primes.Length) {
                    primes.RemoveAt(primes.Count - 1);
                    text = Primes.Substring(count, 1);
                }
                primes.Add(OfficeIMO.Drawing.OfficeMath.Operator(text).WithColor(expression.Color));
                bool shared = primes.All(prime => prime.Color == basis.Color);
                OfficeMathExpression script = OfficeMathMarkup.GroupColors(shared ? primes.ConvertAll(prime => prime.WithColor(null)) : primes);
                row[row.Count - 1] = shared
                    ? OfficeIMO.Drawing.OfficeMath.Superscript(basis.WithColor(null), script).WithColor(basis.Color)
                    : OfficeIMO.Drawing.OfficeMath.Superscript(basis, script);
                return;
            }
            row.Add(expression);
        }

        /// <summary>The primes of a superscript in their own colors, or null when it holds anything else.</summary>
        private static IEnumerable<OfficeMathExpression>? ReadPrimes(OfficeMathExpression script, OfficeColor? color) {
            color = script.Color ?? color;
            IReadOnlyList<OfficeMathExpression> signs = script.Kind == OfficeMathKind.Row ? script.Children : new[] { script };
            return signs.All(sign => sign.Kind == OfficeMathKind.Operator && sign.Text!.Length == 1 && Primes.IndexOf(sign.Text[0]) >= 0)
                ? signs.Select(sign => sign.WithColor(sign.Color ?? color)) : null;
        }

        private const string Primes = "′″‴⁗";

        private static OfficeMathExpression ClassifyToken(OfficeXmlNode element, string value) {
            OfficeMathExpression token = ReadToken(element, value);
            return IsEmptyText(token) ? token : token.WithColor(ReadRunColor(element.Parent));
        }

        private static OfficeColor? ReadRunColor(OfficeXmlNode run) => ReadColor(RunContent(run).FirstOrDefault(child => child.IsW("rPr")));

        private static OfficeMathExpression ReadToken(OfficeXmlNode element, string value) {
            if (Enum.TryParse(ReadAuthoredKind(element.Parent), true, out OfficeMathKind kind)) {
                switch (kind) {
                    case OfficeMathKind.Text: return OfficeIMO.Drawing.OfficeMath.Text(value);
                    case OfficeMathKind.Identifier:
                        OfficeMathExpression identifier = OfficeIMO.Drawing.OfficeMath.Identifier(value);
                        return IsUpright(element.Parent)
                            ? identifier.WithLayoutHint(OfficeMathLayoutHint.Upright) : identifier;
                    case OfficeMathKind.Number: return OfficeIMO.Drawing.OfficeMath.Number(value);
                    case OfficeMathKind.Operator: return OfficeIMO.Drawing.OfficeMath.Operator(value)
                        .WithLayoutHint(OfficeMathOperatorSpacing.ReadClass(ReadAuthored(element.Parent, OfficeImoOperatorClassAttribute)));
                }
            }
            OfficeXmlNode run = element.Parent;
            if (value.Length == 0 || IsNormalTextRun(run)) return OfficeIMO.Drawing.OfficeMath.Text(value);
            return CollapseExpressions(ReadTokens(value, IsUpright(run)));
        }

        // The node kind that ToOmml writes on an element whose own name doesn't tell it.
        private static string? ReadAuthoredKind(OfficeXmlNode element) => ReadAuthored(element, OfficeImoTokenKindAttribute);

        private static string? ReadAuthored(OfficeXmlNode element, string name) => element.Attributes()
            .FirstOrDefault(attribute => attribute.LocalName == name &&
                attribute.NamespaceUri == OfficeImoMathNamespace.NamespaceName).Value;

        /// <summary>The numbers, names, signs and spaces of a run, which a document may write as one text.</summary>
        private static IEnumerable<OfficeMathExpression> ReadTokens(string text, bool upright) {
            for (int start = 0, end; start < text.Length; start = end) {
                end = start + 1;
                // A number may start with its decimal point; the last dot of an ellipsis is none.
                if (IsAsciiDigit(text[start]) || text[start] == '.' && end < text.Length && IsAsciiDigit(text[end]) && (start == 0 || text[start - 1] != '.')) {
                    while (end < text.Length && (IsAsciiDigit(text[end]) || text[end] == '.' && end + 1 < text.Length && IsAsciiDigit(text[end + 1]))) end++;
                    yield return OfficeIMO.Drawing.OfficeMath.Number(text.Substring(start, end - start));
                } else if (char.IsWhiteSpace(text[start])) {
                    while (end < text.Length && char.IsWhiteSpace(text[end])) end++;
                    yield return OfficeIMO.Drawing.OfficeMath.Text(text.Substring(start, end - start));
                } else if (IsNameCharacter(text[start])) {
                    while (end < text.Length && IsNameCharacter(text[end])) end++;
                    OfficeMathExpression name = OfficeIMO.Drawing.OfficeMath.Identifier(text.Substring(start, end - start));
                    yield return upright ? name.WithLayoutHint(OfficeMathLayoutHint.Upright) : name;
                } else if (text[start] == '\'' || Primes.IndexOf(text[start]) >= 0) {
                    while (text[start] == '\'' && end < text.Length && text[end] == '\'' && end - start < Primes.Length) end++;
                    string prime = text[start] == '\'' ? Primes.Substring(end - start - 1, 1) : text.Substring(start, 1);
                    // The row attaches it to its base, which may be in another run.
                    yield return OfficeIMO.Drawing.OfficeMath.Create(OfficeMathKind.Operator, text: prime, stretchy: false);
                } else {
                    string sign = text.Substring(start, 1);
                    bool known = OfficeMathSymbols.TryGetValue(sign, out _, out OfficeMathSymbolClass kind);
                    yield return kind is OfficeMathSymbolClass.Ordinary or OfficeMathSymbolClass.Upright && known && sign != "/"
                        ? OfficeIMO.Drawing.OfficeMath.Identifier(sign)
                        // The fences of a run keep their size.
                        : kind is OfficeMathSymbolClass.Opening or OfficeMathSymbolClass.Closing or OfficeMathSymbolClass.Fence
                            ? OfficeIMO.Drawing.OfficeMath.Create(OfficeMathKind.Operator, text: sign, stretchy: false)
                        : known || sign is "<" or ">" || sign[0] > '\u007F' ? OfficeIMO.Drawing.OfficeMath.Operator(sign)
                        : OfficeIMO.Drawing.OfficeMath.Text(sign);
                }
            }
        }

        private static bool IsNameCharacter(char value) => char.IsLetter(value) || char.IsSurrogate(value) || IsCombining(value);

        private static bool IsPlain(OfficeMathExpression expression) =>
            expression.Kind is OfficeMathKind.Text or OfficeMathKind.Identifier or OfficeMathKind.Number or OfficeMathKind.Operator ||
            expression.Kind == OfficeMathKind.Row && expression.Children.All(IsPlain);

        private static XElement Container(string name, OfficeMathExpression expression) {
            var container = new XElement(OmmlNamespace + name);
            AppendOmml(container, expression);
            return container;
        }

        private static XElement Composite(string name, params object?[] content) => new XElement(OmmlNamespace + name, content);

        private static XElement CharacterProperties(string propertyName, string characterName, string value) =>
            new XElement(OmmlNamespace + propertyName, CharacterValue(characterName, value));

        private static XElement CharacterValue(string name, string value) =>
            new XElement(OmmlNamespace + name, new XAttribute(OmmlNamespace + "val", value));

        private static XElement MathRun(string value, OfficeMathKind kind, OfficeMathLayoutHint hint) {
            var text = new XElement(OmmlNamespace + "t", value);
            if (value.Length > 0 && (char.IsWhiteSpace(value[0]) || char.IsWhiteSpace(value[value.Length - 1]))) {
                text.SetAttributeValue(XNamespace.Xml + "space", "preserve");
            }
            return new XElement(OmmlNamespace + "r", new XAttribute(OfficeImoMathNamespace + OfficeImoTokenKindAttribute, kind),
                OfficeMathOperatorSpacing.ClassName(hint) is { } name ? new XAttribute(OfficeImoMathNamespace + OfficeImoOperatorClassAttribute, name) : null,
                // Without these properties Word slants every letter.
                kind == OfficeMathKind.Text && value.Any(char.IsLetter) ? new XElement(OmmlNamespace + "rPr", new XElement(OmmlNamespace + "nor"))
                    : hint == OfficeMathLayoutHint.Upright ? CharacterProperties("rPr", "sty", "p") : null,
                text);
        }

        private static XElement ArrayMarkerRun() =>
            new XElement(OmmlNamespace + "r", new XElement(OmmlNamespace + "t", ArrayMarker.ToString()));
    }
}
