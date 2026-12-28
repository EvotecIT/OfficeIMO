using System.Text;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.OpenXml.Internal {
    internal sealed class OfficeMathOutputLimitExceededException : InvalidOperationException {
        internal OfficeMathOutputLimitExceededException(long actual, long limit)
            : base("MathML output exceeds the configured " + limit + " character limit.") {
            Actual = actual;
            Limit = limit;
        }

        internal long Actual { get; }
        internal long Limit { get; }
    }

    /// <summary>
    /// Reads equations stored as Office Math Markup and writes them as text on one line, such as <c>(a)/(b)</c>, for
    /// Word and PowerPoint. What the equation marks as hidden stays out of the text.
    /// </summary>
    internal static partial class OfficeMathText {
        internal const string MathNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        internal const int MathNamespaceId = OfficeXmlNamespaces.Math;
        internal const int DefaultMaximumProjectionDepth = 256;

        // The children an equation shows: each package picks its branch of alternate content, and Word also leaves out deleted revisions.
        internal static partial IEnumerable<OfficeXmlNode> MathChildren(OfficeXmlNode element);

        internal static string GetText(OfficeXmlNode element, int maxDepth = DefaultMaximumProjectionDepth) =>
            GetText(element, long.MaxValue, maxDepth);

        internal static string GetText(OfficeXmlNode element, long maxCharacters, int maxDepth) {
            EnsureMaximumProjectionDepth(element, maxDepth);
            return GetTextValidated(element, maxCharacters);
        }

        internal static string GetTextValidated(OfficeXmlNode element, long maxCharacters = long.MaxValue) {
            var builder = new BoundedStringBuilder(maxCharacters);
            AppendText(builder, element);
            return builder.ToString();
        }

        internal static string MathTokenText(OfficeXmlNode element) =>
            element.Tree is { } tree ? tree.GetInnerText(element.Node) : element.InnerText;

        internal static void AppendText(BoundedStringBuilder builder, OfficeXmlNode element) {
            if (element.Is(MathNamespaceId, "t")) {
                if (element.Tree is { } tree) {
                    for (int child = tree.FirstChildOf(element.Node); child != OfficeXmlTree.NoNode; child = tree.NextSiblingOf(child)) {
                        if (tree.KindOf(child) == OfficeXmlTreeNodeKind.Text) builder.Append(tree.GetText(child));
                    }
                } else {
                    builder.Append(MathTokenText(element));
                }
                return;
            }

            // Wrappers can contain OMML, but similarly named drawing elements
            // such as VML's geometry formula v:f are not math fractions.
            if (element.NamespaceUri != MathNamespace) {
                foreach (OfficeXmlNode child in MathChildren(element)) AppendText(builder, child);
                return;
            }

            switch (element.LocalName) {
                case "f":
                    AppendFractionText(builder, element);
                    return;
                case "sSup":
                    AppendChildText(builder, element, "e");
                    AppendScriptText(builder, "^", element, "sup");
                    return;
                case "sSub":
                    AppendChildText(builder, element, "e");
                    AppendScriptText(builder, "_", element, "sub");
                    return;
                case "sSubSup":
                    AppendChildText(builder, element, "e");
                    AppendScriptText(builder, "_", element, "sub");
                    AppendScriptText(builder, "^", element, "sup");
                    return;
                case "sPre":
                    AppendScriptText(builder, "^", element, "sup");
                    AppendScriptText(builder, "_", element, "sub");
                    AppendChildText(builder, element, "e");
                    return;
                case "rad":
                    int degreeStart = builder.Length;
                    if (!IsHidden(element, "degHide")) AppendChildText(builder, element, "deg");
                    if (builder.Length == degreeStart) {
                        builder.Append("sqrt(");
                    } else {
                        builder.Insert(degreeStart, "root(");
                        builder.Append(',');
                    }
                    AppendChildText(builder, element, "e");
                    builder.Append(')');
                    return;
                case "nary":
                case "int":
                    AppendNaryText(builder, element);
                    return;
                case "func":
                    int functionStart = builder.Length;
                    AppendChildText(builder, element, "fName");
                    if (builder.Length > functionStart && !IsInParentheses(FindFirstChild(element, "e"))) {
                        builder.Append('(');
                        AppendChildText(builder, element, "e");
                        builder.Append(')');
                    } else {
                        AppendChildText(builder, element, "e");
                    }
                    return;
                case "acc":
                    AppendAccentText(builder, element);
                    return;
                case "phant" when IsHiddenPhantom(element):
                    return;
                case "bar":
                    AppendFunctionText(builder, "bar", element, "e");
                    return;
                case "d":
                    AppendDelimiterText(builder, element);
                    return;
                case "groupChr":
                    AppendGroupCharacterText(builder, element);
                    return;
                case "m":
                    AppendMatrixText(builder, element);
                    return;
                case "eqArr":
                    AppendEquationArrayText(builder, element);
                    return;
                case "limLow":
                    AppendChildText(builder, element, "e");
                    AppendScriptText(builder, "_", element, "lim");
                    return;
                case "limUpp":
                    AppendChildText(builder, element, "e");
                    AppendScriptText(builder, "^", element, "lim");
                    return;
            }

            foreach (OfficeXmlNode child in MathChildren(element)) {
                AppendText(builder, child);
            }
        }

        /// <summary>Whether the argument of a function is a single pair of parentheses.</summary>
        internal static bool IsInParentheses(OfficeXmlNode argument) {
            List<OfficeXmlNode> content = MathChildren(argument).Where(child => !IsMathProperties(child)).ToList();
            return content.Count == 1 && content[0].Is(MathNamespaceId, "d") &&
                ReadCharacterOrDefault(content[0], "begChr", "(") == "(" && ReadCharacterOrDefault(content[0], "endChr", ")") == ")";
        }

        internal static void AppendFractionText(BoundedStringBuilder builder, OfficeXmlNode element) {
            switch (ReadFractionType(element)) {
                case MathFractionType.Linear:
                    AppendChildText(builder, element, "num");
                    builder.Append('/');
                    AppendChildText(builder, element, "den");
                    return;
                case MathFractionType.NoBar:
                    builder.Append("stack(");
                    AppendChildText(builder, element, "num");
                    builder.Append(',');
                    AppendChildText(builder, element, "den");
                    builder.Append(')');
                    return;
                case MathFractionType.Skewed:
                    AppendChildText(builder, element, "num");
                    builder.Append('\u2044');
                    AppendChildText(builder, element, "den");
                    return;
                default:
                    builder.Append('(');
                    AppendChildText(builder, element, "num");
                    builder.Append(")/(");
                    AppendChildText(builder, element, "den");
                    builder.Append(')');
                    return;
            }
        }

        internal static void AppendAccentText(BoundedStringBuilder builder, OfficeXmlNode element) {
            string accent = ReadCharacterOrDefault(element, "chr", "\u0302");
            string functionName = accent switch {
                "^" => "hat",
                "\u0302" => "hat",
                "~" => "tilde",
                "\u0303" => "tilde",
                "." => "dot",
                "\u0307" => "dot",
                "\u00a8" => "ddot",
                "\u0308" => "ddot",
                _ => string.Empty
            };
            if (functionName.Length > 0) {
                AppendFunctionText(builder, functionName, element, "e");
            } else {
                builder.Append("accent(");
                builder.Append(accent);
                builder.Append(',');
                AppendChildText(builder, element, "e");
                builder.Append(')');
            }
        }

        internal static void AppendDelimiterText(BoundedStringBuilder builder, OfficeXmlNode element) {
            MathCharacter begin = ReadCharacter(element, "begChr");
            MathCharacter end = ReadCharacter(element, "endChr");
            builder.Append(begin.Present ? begin.Value : "(");
            AppendJoinedChildText(builder, element, "e", ReadDelimiterSeparator(element));
            builder.Append(end.Present ? end.Value : ")");
        }

        internal static void AppendGroupCharacterText(BoundedStringBuilder builder, OfficeXmlNode element) {
            string character = ReadCharacterOrDefault(element, "chr", "\u23df");
            string functionName = character switch {
                "\u23de" => "overbrace",
                "\u23df" => "underbrace",
                "\u23b4" => "overbracket",
                "\u23b5" => "underbracket",
                _ => "group"
            };
            AppendFunctionText(builder, functionName, element, "e");
        }

        internal static void AppendMatrixText(BoundedStringBuilder builder, OfficeXmlNode element) {
            builder.Append("matrix(");
            bool firstRow = true;
            foreach (OfficeXmlNode row in FindChildren(element, "mr")) {
                if (!firstRow) builder.Append(';');
                bool firstCell = true;
                foreach (OfficeXmlNode cell in FindChildren(row, "e")) {
                    if (!firstCell) builder.Append(',');
                    AppendText(builder, cell);
                    firstCell = false;
                }
                firstRow = false;
            }
            builder.Append(')');
        }

        internal static void AppendFunctionText(
            BoundedStringBuilder builder,
            string functionName,
            OfficeXmlNode element,
            string expressionLocalName) {
            builder.Append(functionName);
            builder.Append('(');
            AppendChildText(builder, element, expressionLocalName);
            builder.Append(')');
        }

        internal static void AppendNaryText(BoundedStringBuilder builder, OfficeXmlNode element) {
            builder.Append(ReadNaryOperatorText(element));
            if (!IsHidden(element, "subHide")) AppendScriptText(builder, "_", element, "sub");
            if (!IsHidden(element, "supHide")) AppendScriptText(builder, "^", element, "sup");
            int expressionStart = builder.Length;
            AppendChildText(builder, element, "e");
            if (builder.Length > expressionStart) {
                builder.Insert(expressionStart, "(");
                builder.Append(')');
            }
        }

        internal static void AppendJoinedChildText(BoundedStringBuilder builder, OfficeXmlNode element, string localName, string separator) {
            bool first = true;
            foreach (OfficeXmlNode child in FindChildren(element, localName)) {
                if (!first) builder.Append(separator);
                AppendText(builder, child);
                first = false;
            }
        }

        internal static void AppendScriptText(
            BoundedStringBuilder builder,
            string marker,
            OfficeXmlNode element,
            string valueLocalName) {
            int valueStart = builder.Length;
            AppendChildText(builder, element, valueLocalName);
            if (builder.Length == valueStart) return;
            builder.Insert(valueStart, marker + "(");
            builder.Append(')');
        }

        internal static void AppendChildText(BoundedStringBuilder builder, OfficeXmlNode element, string localName) {
            OfficeXmlNode child = FindFirstChild(element, localName);
            if (!child.IsNone) AppendText(builder, child);
        }

        internal static string ReadChildText(OfficeXmlNode element, string localName) {
            OfficeXmlNode child = FindFirstChild(element, localName);
            return child.IsNone ? string.Empty : GetTextValidated(child);
        }

        internal static void EnsureMaximumProjectionDepth(OfficeXmlNode element, int maxDepth) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxDepth);
            bool configured = maxDepth < DefaultMaximumProjectionDepth;
            maxDepth = Math.Min(maxDepth, DefaultMaximumProjectionDepth);
            var pending = new Stack<(OfficeXmlNode Element, int Depth)>();
            pending.Push((element, 1));
            while (pending.Count > 0) {
                (OfficeXmlNode current, int depth) = pending.Pop();
                if (depth > maxDepth) {
                    string message = "OMML equation nesting exceeds the " + maxDepth + "-level projection limit.";
                    throw configured
                        ? new OfficeLimitExceededException(OfficeLimitOwners.HtmlWord, "MaxEquationNestingDepth", maxDepth, message: message)
                        : new InvalidDataException(message);
                }
                foreach (OfficeXmlNode child in MathChildren(current)) pending.Push((child, depth + 1));
            }
        }

        internal static string ReadNaryOperatorText(OfficeXmlNode element) {
            if (element.LocalName == "int") return "int";
            MathCharacter character = ReadCharacter(element, "chr");
            // Office leaves the character out for an integral.
            if (!character.Present) return "int";
            return character.Value switch {
                "\u2211" => "sum",
                "\u220F" => "prod",
                "\u222B" => "int",
                _ => character.Value
            };
        }

        internal static string ReadCharacterOrDefault(OfficeXmlNode element, string localName, string defaultValue) {
            MathCharacter character = ReadCharacter(element, localName);
            return character.Present ? character.Value : defaultValue;
        }

        internal static string ReadDelimiterSeparator(OfficeXmlNode element) =>
            ReadCharacterOrDefault(element, "sepChr", "\u2502");

        internal static MathFractionType ReadFractionType(OfficeXmlNode element) {
            OfficeXmlNode type = FindFirstChild(FindFirstChild(element, "fPr"), "type");
            string? value = ReadMathValue(type);
            return value switch {
                "lin" => MathFractionType.Linear,
                "noBar" => MathFractionType.NoBar,
                "skw" => MathFractionType.Skewed,
                _ => MathFractionType.Bar
            };
        }

        internal static MathCharacter ReadCharacter(OfficeXmlNode element, string localName) {
            OfficeXmlNode properties = MathChildren(element).FirstOrDefault(child =>
                child.NamespaceUri == MathNamespace && child.LocalName.EndsWith("Pr", StringComparison.Ordinal));
            OfficeXmlNode character = FindFirstChild(properties, localName);
            return character.IsNone ? new MathCharacter(false, string.Empty) :
                new MathCharacter(true, ReadMathValue(character) ?? string.Empty);
        }

        internal static string? ReadMathValue(OfficeXmlNode element) =>
            element.Attribute(MathNamespaceId, "val") ?? element.Attribute("val");

        internal static IEnumerable<OfficeXmlNode> FindChildren(OfficeXmlNode element, string localName) {
            foreach (OfficeXmlNode child in MathChildren(element)) {
                if (child.Is(MathNamespaceId, localName)) yield return child;
            }
        }

        internal static OfficeXmlNode FindFirstChild(OfficeXmlNode element, string localName) {
            foreach (OfficeXmlNode child in MathChildren(element)) {
                if (child.Is(MathNamespaceId, localName)) return child;
            }
            return default;
        }

        internal readonly struct MathCharacter {
            internal MathCharacter(bool present, string value) {
                Present = present;
                Value = value;
            }

            internal bool Present { get; }
            internal string Value { get; }
        }

        internal enum MathFractionType {
            Bar,
            Linear,
            NoBar,
            Skewed
        }

        internal const char ArrayMarker = '&';

        /// <summary>A piece of an equation array's row: a math node, or the text between two markers when <see cref="Text"/> is set.</summary>
        internal readonly struct ArrayRowPart {
            internal ArrayRowPart(OfficeXmlNode node, string? text = null) {
                Node = node;
                Text = text;
            }

            /// <summary>The math node, or the <c>m:t</c> the text comes from.</summary>
            internal OfficeXmlNode Node { get; }
            internal string? Text { get; }
        }

        /// <summary>
        /// Splits each row of an equation array where Word does: at an ampersand in the row's own runs. The markers alternate,
        /// so the first aligns the columns on both sides of it and the second starts the next pair of columns. An ampersand in
        /// normal text (<c>m:nor</c>) or inside a nested object is a character.
        /// </summary>
        internal static List<List<List<ArrayRowPart>>> SplitArrayRows(OfficeXmlNode array) => FindChildren(array, "e").Select(SplitArrayRow).ToList();

        internal static List<List<ArrayRowPart>> SplitArrayRow(OfficeXmlNode row) {
            var cells = new List<List<ArrayRowPart>> { new List<ArrayRowPart>() };
            AppendArrayRowParts(cells, row);
            return cells;
        }

        internal static void AppendArrayRowParts(List<List<ArrayRowPart>> cells, OfficeXmlNode container) {
            foreach (OfficeXmlNode child in MathChildren(container)) {
                if (IsMathProperties(child)) continue;
                // Word ignores m:aln in an array, but earlier versions of OfficeIMO separated columns with empty marked runs.
                if (IsAlignmentRun(child)) cells.Add(new List<ArrayRowPart>());
                else if (child.Is(MathNamespaceId, "r") && !IsNormalTextRun(child)) AppendArrayRunParts(cells, child);
                else if (child.NamespaceId != MathNamespaceId || child.LocalName is "oMath" or "oMathPara") AppendArrayRowParts(cells, child);
                else cells[cells.Count - 1].Add(new ArrayRowPart(child));
            }
        }

        internal static void AppendArrayRunParts(List<List<ArrayRowPart>> cells, OfficeXmlNode run) {
            foreach (OfficeXmlNode child in MathChildren(run)) {
                if (IsMathProperties(child) || child.Is(OfficeXmlNamespaces.WordprocessingML, "rPr")) continue;
                string text = child.Is(MathNamespaceId, "t") ? MathTokenText(child) : string.Empty;
                if (text.IndexOf(ArrayMarker) < 0) {
                    cells[cells.Count - 1].Add(new ArrayRowPart(child));
                    continue;
                }
                string[] fragments = text.Split(ArrayMarker);
                for (int index = 0; index < fragments.Length; index++) {
                    if (index > 0) cells.Add(new List<ArrayRowPart>());
                    if (fragments[index].Length > 0) cells[cells.Count - 1].Add(new ArrayRowPart(child, fragments[index]));
                }
            }
        }

        internal static bool IsNormalTextRun(OfficeXmlNode run) =>
            FindFirstChild(FindFirstChild(run, "rPr"), "nor") is { Exists: true } normal && IsOn(normal);

        internal static void AppendEquationArrayText(BoundedStringBuilder builder, OfficeXmlNode element) {
            builder.Append("eqarray(");
            bool firstRow = true;
            foreach (List<List<ArrayRowPart>> row in SplitArrayRows(element)) {
                if (!firstRow) builder.Append(';');
                firstRow = false;
                for (int column = 0; column < row.Count; column++) {
                    // An alignment point shows nothing; only the start of another pair of columns leaves space.
                    if (column > 0 && column % 2 == 0) builder.Append(' ');
                    foreach (ArrayRowPart part in row[column]) {
                        if (part.Text != null) builder.Append(part.Text);
                        else AppendText(builder, part.Node);
                    }
                }
            }
            builder.Append(')');
        }

        internal static bool IsAlignmentRun(OfficeXmlNode element) {
            if (element.NamespaceUri != MathNamespace) return false;
            if (element.LocalName == "aln") return true;
            if (element.LocalName != "r") return false;
            // A run that has text keeps it: Word marks no alignment point there.
            return FindFirstChild(FindFirstChild(element, "rPr"), "aln") is { Exists: true } mark && IsOn(mark) &&
                MathChildren(element).All(child => child.LocalName == "rPr" || child.Is(MathNamespaceId, "t") && MathTokenText(child).Length == 0);
        }

        internal static bool IsMathProperties(OfficeXmlNode node) =>
            node.NamespaceId == MathNamespaceId && node.LocalName.EndsWith("Pr", StringComparison.Ordinal);

        internal static bool IsOn(OfficeXmlNode node) => ReadMathValue(node) is not ("0" or "false" or "off");

        internal static bool IsHidden(OfficeXmlNode element, string property) =>
            FindFirstChild(element.LocalName == "rad" ? FindFirstChild(element, "radPr") : FindFirstChild(element, "naryPr"), property)
                is { Exists: true } node && IsOn(node);

        // Word shows a phantom unless its properties turn that off.
        internal static bool IsHiddenPhantom(OfficeXmlNode element) =>
            FindFirstChild(FindFirstChild(element, "phantPr"), "show") is { Exists: true } show && !IsOn(show);

        internal sealed class BoundedStringBuilder {
            private readonly StringBuilder _builder = new StringBuilder();
            private readonly long _maxCharacters;

            internal BoundedStringBuilder(long maxCharacters) {
                ArgumentOutOfRangeException.ThrowIfNegative(maxCharacters);
                _maxCharacters = maxCharacters;
            }

            internal int Length => _builder.Length;

            internal BoundedStringBuilder Append(string? value) {
                if (string.IsNullOrEmpty(value)) return this;
                EnsureCapacity(value!.Length);
                _builder.Append(value);
                return this;
            }

            internal BoundedStringBuilder Append(char value) {
                EnsureCapacity(1);
                _builder.Append(value);
                return this;
            }

            internal BoundedStringBuilder Insert(int index, string value) {
                ArgumentNullException.ThrowIfNull(value);
                EnsureCapacity(value.Length);
                _builder.Insert(index, value);
                return this;
            }

            public override string ToString() => _builder.ToString();

            private void EnsureCapacity(int characters) {
                long projected = (long)_builder.Length + characters;
                if (projected > _maxCharacters) {
                    throw new OfficeMathOutputLimitExceededException(projected, _maxCharacters);
                }
            }
        }
    }
}
