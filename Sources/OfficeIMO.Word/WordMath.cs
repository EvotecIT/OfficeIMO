using OfficeIMO.Word.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    /// <summary>
    /// Shared projections for Word mathematical content. OMML remains the editable source of truth;
    /// the other representations are deterministic fallbacks for text, legacy fields, and converters.
    /// </summary>
    internal static partial class WordMath {
        internal const string MathNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        private const int MathNamespaceId = OfficeXmlNamespaces.Math;
        internal const int DefaultMaximumProjectionDepth = 256;

        internal static string GetText(OfficeXmlNode element) =>
            GetText(element, DefaultMaximumProjectionDepth);

        internal static string GetText(OfficeXmlNode element, int maxDepth) {
            return GetText(element, long.MaxValue, maxDepth);
        }

        internal static string GetText(OfficeXmlNode element, long maxCharacters, int maxDepth) {
            EnsureMaximumProjectionDepth(element, maxDepth);
            return GetTextValidated(element, maxCharacters);
        }

        private static string GetTextValidated(OfficeXmlNode element, long maxCharacters = long.MaxValue) {
            var builder = new BoundedStringBuilder(maxCharacters);
            AppendText(builder, element);
            return builder.ToString();
        }

        internal static void SetText(OfficeXmlNode element, string? value) {
            string normalized = (value ?? string.Empty).Replace("\r\n", "\n").Replace("\r", "\n");
            bool isDisplay = element.Is(MathNamespaceId, "oMathPara");
            if (!isDisplay && !element.Is(MathNamespaceId, "oMath")) return;

            OfficeXmlNode run = OfficeXmlNode.None.CreateElement(MathNamespaceId, "r");
            run.Append(run.CreateElement(MathNamespaceId, "t")).SetInnerText(normalized);
            if (isDisplay) {
                OfficeXmlNode equation = OfficeXmlNode.None.CreateElement(MathNamespaceId, "oMath");
                equation.Append(run);
                ReplaceMathContents(element, new[] { equation }, preserveDisplayProperties: true);
            } else {
                ReplaceMathContents(element, new[] { run }, preserveDisplayProperties: false);
            }
        }

        /// <summary>Replaces selected content while keeping extension lists and inactive compatibility markup.</summary>
        private static void ReplaceMathContents(OfficeXmlNode target, IEnumerable<OfficeXmlNode> replacement,
            bool preserveDisplayProperties) {
            List<OfficeXmlNode> previous = target.SelectedChildren()
                .Where(node => !preserveDisplayProperties || !node.Is(MathNamespaceId, "oMathParaPr")).ToList();
            OfficeXmlNode first = previous.Count == 0 ? default : previous[0];
            foreach (OfficeXmlNode child in replacement) {
                if (first.IsNone) WordParagraph.InsertBeforeTerminalExtension(target, child.Clone());
                else first.Parent.InsertBefore(child.Clone(), first);
            }
            foreach (OfficeXmlNode child in previous) child.Remove();
        }

        internal static void ReplaceWithExpression(OfficeXmlNode target, OfficeXmlNode authored) {
            bool display = target.Is(MathNamespaceId, "oMathPara");
            ReplaceMathContents(target, display ? new[] { authored } : authored.Elements(), display);
            if (!display) SetAuthoredCompatibilityMetadata(target);
        }

        private static string MathTokenText(OfficeXmlNode element) =>
            element.Tree is { } tree ? tree.GetInnerText(element.Node) : element.InnerText;

        private static void AppendText(BoundedStringBuilder builder, OfficeXmlNode element) {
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
                    AppendChildText(builder, element, "deg");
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
                    if (builder.Length > functionStart) {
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
                    builder.Append("eqarray(");
                    AppendJoinedChildText(builder, element, "e", ";");
                    builder.Append(')');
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

        private static void AppendFractionText(BoundedStringBuilder builder, OfficeXmlNode element) {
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

        private static void AppendAccentText(BoundedStringBuilder builder, OfficeXmlNode element) {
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

        private static void AppendDelimiterText(BoundedStringBuilder builder, OfficeXmlNode element) {
            MathCharacter begin = ReadCharacter(element, "begChr");
            MathCharacter end = ReadCharacter(element, "endChr");
            builder.Append(begin.Present ? begin.Value : "(");
            AppendJoinedChildText(builder, element, "e", ReadDelimiterSeparator(element));
            builder.Append(end.Present ? end.Value : ")");
        }

        private static void AppendGroupCharacterText(BoundedStringBuilder builder, OfficeXmlNode element) {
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

        private static void AppendMatrixText(BoundedStringBuilder builder, OfficeXmlNode element) {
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

        private static void AppendFunctionText(
            BoundedStringBuilder builder,
            string functionName,
            OfficeXmlNode element,
            string expressionLocalName) {
            builder.Append(functionName);
            builder.Append('(');
            AppendChildText(builder, element, expressionLocalName);
            builder.Append(')');
        }

        private static void AppendNaryText(BoundedStringBuilder builder, OfficeXmlNode element) {
            builder.Append(ReadNaryOperatorText(element));
            AppendScriptText(builder, "_", element, "sub");
            AppendScriptText(builder, "^", element, "sup");
            int expressionStart = builder.Length;
            AppendChildText(builder, element, "e");
            if (builder.Length > expressionStart) {
                builder.Insert(expressionStart, "(");
                builder.Append(')');
            }
        }

        private static void AppendJoinedChildText(BoundedStringBuilder builder, OfficeXmlNode element, string localName, string separator) {
            bool first = true;
            foreach (OfficeXmlNode child in FindChildren(element, localName)) {
                if (!first) builder.Append(separator);
                AppendText(builder, child);
                first = false;
            }
        }

        private static void AppendScriptText(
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

        private static void AppendChildText(BoundedStringBuilder builder, OfficeXmlNode element, string localName) {
            OfficeXmlNode child = FindFirstChild(element, localName);
            if (!child.IsNone) AppendText(builder, child);
        }

        private static string ReadChildText(OfficeXmlNode element, string localName) {
            OfficeXmlNode child = FindFirstChild(element, localName);
            return child.IsNone ? string.Empty : GetTextValidated(child);
        }

        private static void EnsureMaximumProjectionDepth(OfficeXmlNode element, int maxDepth) {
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

        private static string ReadNaryOperatorText(OfficeXmlNode element) {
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

        private static string ReadCharacterOrDefault(OfficeXmlNode element, string localName, string defaultValue) {
            MathCharacter character = ReadCharacter(element, localName);
            return character.Present ? character.Value : defaultValue;
        }

        private static string ReadDelimiterSeparator(OfficeXmlNode element) =>
            ReadCharacterOrDefault(element, "sepChr", "\u2502");

        private static MathFractionType ReadFractionType(OfficeXmlNode element) {
            OfficeXmlNode type = FindFirstChild(FindFirstChild(element, "fPr"), "type");
            string? value = ReadMathValue(type);
            return value switch {
                "lin" => MathFractionType.Linear,
                "noBar" => MathFractionType.NoBar,
                "skw" => MathFractionType.Skewed,
                _ => MathFractionType.Bar
            };
        }

        private static MathCharacter ReadCharacter(OfficeXmlNode element, string localName) {
            OfficeXmlNode properties = MathChildren(element).FirstOrDefault(child =>
                child.NamespaceUri == MathNamespace && child.LocalName.EndsWith("Pr", StringComparison.Ordinal));
            OfficeXmlNode character = FindFirstChild(properties, localName);
            return character.IsNone ? new MathCharacter(false, string.Empty) :
                new MathCharacter(true, ReadMathValue(character) ?? string.Empty);
        }

        private static string? ReadMathValue(OfficeXmlNode element) =>
            element.Attribute(MathNamespaceId, "val") ?? element.Attribute("val");

        // The element names in the Office Math namespace. Authoring rejects unknown names while reading
        // existing documents can retain producer extensions that the projection does not interpret.
        // Math children that the WordprocessingML schema recognizes under each composite.
        private static string? AuthoredChildNames(string parent) => parent switch {
            "acc" => "accPr e",
            "accPr" => "chr ctrlPr",
            "argPr" => "argSz",
            "bar" => "barPr e",
            "barPr" => "ctrlPr pos",
            "borderBox" => "borderBoxPr e",
            "borderBoxPr" => "ctrlPr hideBot hideLeft hideRight hideTop strikeBLTR strikeH strikeTLBR strikeV",
            "box" => "boxPr e",
            "boxPr" => "aln brk ctrlPr diff noBreak opEmu",
            "ctrlPr" => "",
            "d" => "dPr e",
            "deg" or "den" or "e" or "fName" or "lim" or "num" or "sub" or "sup" => "acc argPr bar borderBox box ctrlPr d eqArr f func groupChr limLow limUpp m nary oMath oMathPara phant r rad sPre sSub sSubSup sSup",
            "dPr" => "begChr ctrlPr endChr grow sepChr shp",
            "eqArr" => "e eqArrPr",
            "eqArrPr" => "baseJc ctrlPr maxDist objDist rSp rSpRule",
            "f" => "den fPr num",
            "fPr" => "ctrlPr type",
            "func" => "e fName funcPr",
            "funcPr" or "limLowPr" or "limUppPr" or "sPrePr" or "sSubPr" or "sSupPr" => "ctrlPr",
            "groupChr" => "e groupChrPr",
            "groupChrPr" => "chr ctrlPr pos vertJc",
            "limLow" => "e lim limLowPr",
            "limUpp" => "e lim limUppPr",
            "m" => "mPr mr",
            "mathPr" => "brkBin brkBinSub defJc dispDef interSp intLim intraSp lMargin mathFont naryLim postSp preSp rMargin smallFrac wrapIndent wrapRight",
            "mc" => "mcPr",
            "mcPr" => "count mcJc",
            "mcs" => "mc",
            "mPr" => "baseJc cGp cGpRule cSp ctrlPr mcs plcHide rSp rSpRule",
            "mr" => "e",
            "nary" => "e naryPr sub sup",
            "naryPr" => "chr ctrlPr grow limLoc subHide supHide",
            "oMath" => "acc bar borderBox box d eqArr f func groupChr limLow limUpp m nary oMath oMathPara phant r rad sPre sSub sSubSup sSup",
            "oMathPara" => "oMath oMathParaPr r",
            "oMathParaPr" => "jc",
            "phant" => "e phantPr",
            "phantPr" => "ctrlPr show transp zeroAsc zeroDesc zeroWid",
            "r" => "rPr t",
            "rad" => "deg e radPr",
            "radPr" => "ctrlPr degHide",
            "rPr" => "aln brk lit nor scr sty",
            "sPre" => "e sPrePr sub sup",
            "sSub" => "e sSubPr sub",
            "sSubSup" => "e sSubSupPr sub sup",
            "sSubSupPr" => "alnScr ctrlPr",
            "sSup" => "e sSupPr sup",
            _ => null
        };

        private static bool IsAuthoredChild(string parent, string child) {
            string? names = AuthoredChildNames(parent);
            if (names == null) return false;
            int position = names.IndexOf(child, StringComparison.Ordinal);
            while (position >= 0) {
                int end = position + child.Length;
                if ((position == 0 || names[position - 1] == ' ') && (end == names.Length || names[end] == ' ')) return true;
                position = names.IndexOf(child, position + 1, StringComparison.Ordinal);
            }
            return false;
        }

        internal static void ValidateAuthoredElements(OfficeXmlNode root, string parameterName) {
            var unknown = new List<string>();
            var pending = new Stack<(OfficeXmlNode Node, string? MathParent)>();
            pending.Push((root, null));
            while (pending.Count > 0) {
                var (node, parent) = pending.Pop();
                string? mathParent = parent;
                if (node.NamespaceId == MathNamespaceId) {
                    if (parent != null && !IsAuthoredChild(parent, node.LocalName) && !unknown.Contains(node.LocalName))
                        unknown.Add(node.LocalName);
                    mathParent = node.LocalName;
                }
                foreach (OfficeXmlNode child in MathChildren(node)) pending.Push((child, mathParent));
            }
            if (unknown.Count > 0) {
                throw new ArgumentException(
                    "The OMML fragment contains elements that are not part of Office Math: " +
                    string.Join(", ", unknown.Select(localName => "<m:" + localName + ">")) +
                    ". Integrals and other n-ary operators use <m:nary> with an <m:chr> character.", parameterName);
            }
        }

        // Deleted math is not part of the equation's text, as deleted runs are not part of a paragraph's;
        // a view that shows revisions opts in through the owned-paragraph revision scope.
        private static IEnumerable<OfficeXmlNode> MathChildren(OfficeXmlNode element) {
            bool includeDeleted = WordOwnedParagraphs.IncludesDeletedRevisions;
            foreach (OfficeXmlNode child in element.SelectedChildren()) {
                if (includeDeleted || !IsDeletedMathRevision(child)) yield return child;
            }
        }

        private static bool IsDeletedMathRevision(OfficeXmlNode node) {
            if (node.IsTrackedChangeContainer()) return node.LocalName is "del" or "moveFrom";
            if (!node.Is(MathNamespaceId, "r")) return false;
            OfficeXmlNode properties = node.Child(WordXml.W, "rPr");
            return properties.Child(WordXml.W, "del").Exists || properties.Child(WordXml.W, "moveFrom").Exists;
        }

        private static IEnumerable<OfficeXmlNode> FindChildren(OfficeXmlNode element, string localName) {
            foreach (OfficeXmlNode child in MathChildren(element)) {
                if (child.Is(MathNamespaceId, localName)) yield return child;
            }
        }

        private static OfficeXmlNode FindFirstChild(OfficeXmlNode element, string localName) {
            foreach (OfficeXmlNode child in MathChildren(element)) {
                if (child.Is(MathNamespaceId, localName)) return child;
            }
            return default;
        }

        private readonly struct MathCharacter {
            internal MathCharacter(bool present, string value) {
                Present = present;
                Value = value;
            }

            internal bool Present { get; }
            internal string Value { get; }
        }

        private enum MathFractionType {
            Bar,
            Linear,
            NoBar,
            Skewed
        }
    }
}
