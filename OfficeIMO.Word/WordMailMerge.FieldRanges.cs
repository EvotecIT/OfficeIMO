using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    public static partial class WordMailMerge {
        private static bool ReplaceComplexFieldRangeWithText(ComplexFieldFrame field, string value, OfficeXmlNode sourceRun) {
            OfficeXmlNode beginRun = field.BeginMarker.Parent;
            OfficeXmlNode endRun = field.EndMarker.Parent;
            if (!beginRun.Is(W, "r") || !endRun.Is(W, "r")) return false;

            List<OfficeXmlNode> beginChildren = beginRun.Elements().ToList();
            List<OfficeXmlNode> endChildren = beginRun == endRun ? beginChildren : endRun.Elements().ToList();
            int beginIndex = beginChildren.IndexOf(field.BeginMarker);
            int endIndex = endChildren.IndexOf(field.EndMarker);
            int beginRunIndex = field.Runs.IndexOf(beginRun);
            int endRunIndex = field.Runs.IndexOf(endRun);
            if (beginIndex < 0 || endIndex < 0 || beginRunIndex < 0 || endRunIndex < beginRunIndex) return false;

            if (beginRun == endRun) {
                if (endIndex < beginIndex) return false;
                OfficeXmlNode reference = field.EndMarker.NextSibling;
                RemoveChildren(beginChildren, beginIndex, endIndex, skipProperties: false);
                beginRun.InsertBefore(CreateMergeText(beginRun, value),
                    reference.Exists ? reference : WordTableXml.TerminalExtension(beginRun));
                return true;
            }

            OfficeXmlNode replacementRun = CreateReplacementRun(beginRun, value, sourceRun);
            RemoveChildren(beginChildren, beginIndex, beginChildren.Count - 1, skipProperties: false);
            if (beginRun.Elements().Any(child => !child.Is(W, "rPr"))) {
                beginRun.InsertAfterSelf(replacementRun);
            } else {
                beginRun.Parent.InsertBefore(replacementRun, beginRun);
                beginRun.Remove();
            }

            for (int index = beginRunIndex + 1; index < endRunIndex; index++) {
                OfficeXmlNode run = field.Runs[index];
                if (run.Elements().Any(child => child.IsExtensionMarkup())) {
                    RemoveChildren(run.Elements().ToList(), 0, run.Children().Count - 1, skipProperties: true);
                } else {
                    run.Remove();
                }
            }

            RemoveChildren(endChildren, 0, endIndex, skipProperties: true);
            if (!endRun.Elements().Any(child => !child.Is(W, "rPr"))) endRun.Remove();
            return true;
        }

        private static void RemoveChildren(IReadOnlyList<OfficeXmlNode> children, int first, int last, bool skipProperties) {
            for (int index = last; index >= first; index--) {
                OfficeXmlNode child = children[index];
                if (child.Is(Mc, "AlternateContent")) {
                    WordTemplateStories.ClearSelectedChildren(WordAlternateContentResolver.SelectBranch(child));
                } else if (child.LocalName != "extLst" && (!skipProperties || !child.Is(W, "rPr"))) {
                    child.Remove();
                }
            }
        }
    }
}
