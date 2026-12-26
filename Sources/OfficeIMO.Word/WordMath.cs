using OfficeIMO.Word.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.OpenXml.Internal.OfficeMathText;

namespace OfficeIMO.Word {
    /// <summary>
    /// Shared projections for Word mathematical content. OMML remains the editable source of truth;
    /// the other representations are deterministic fallbacks for text, legacy fields, and converters.
    /// </summary>
    internal static partial class WordMath {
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

    }
}

namespace OfficeIMO.OpenXml.Internal {
    internal static partial class OfficeMathText {
        // Deleted math is not part of the equation's text, as deleted runs are not part of a paragraph's;
        // a view that shows revisions opts in through the owned-paragraph revision scope.
        internal static partial IEnumerable<OfficeXmlNode> MathChildren(OfficeXmlNode element) {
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
    }
}
