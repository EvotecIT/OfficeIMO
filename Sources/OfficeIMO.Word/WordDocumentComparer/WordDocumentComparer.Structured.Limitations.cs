using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public static partial class WordDocumentComparer {
        private static void AnalyzeKnownComparisonLimitations(
            WordPackageView source,
            WordPackageView target,
            WordComparisonResult result,
            WordComparisonOptions options,
            ComparisonWorkBudget comparisonWorkBudget) {
            WordPartView? sourcePart = source.Main;
            WordPartView? targetPart = target.Main;
            if (sourcePart == null || targetPart == null) return;

            if (options.CompareRevisions) {
                AddShapeLimitation(
                    result,
                    "move-semantics-revision-metadata-only",
                    "Existing move-from and move-to markup is compared as review metadata; generated redlines use insert/delete revisions and do not synthesize Word move-range semantics.",
                    ContainsMoveMarkup(sourcePart, comparisonWorkBudget),
                    ContainsMoveMarkup(targetPart, comparisonWorkBudget));
            }
        }

        private static void AddShapeLimitation(
            WordComparisonResult result,
            string code,
            string message,
            ShapeScanResult sourceScan,
            ShapeScanResult targetScan) {
            bool sourceContainsShape = sourceScan == ShapeScanResult.Present;
            bool targetContainsShape = targetScan == ShapeScanResult.Present;
            if (sourceScan == ShapeScanResult.ResourceLimitExceeded || targetScan == ShapeScanResult.ResourceLimitExceeded) {
                result.AddLimitation(new WordComparisonLimitation(
                    code + ".ResourceLimit",
                    "The bounded comparison-disclosure scan could not determine this shape for every input; increase or simplify the document before relying on shape-presence evidence.",
                    sourceContainsShape,
                    targetContainsShape));
                return;
            }
            if (!sourceContainsShape && !targetContainsShape) return;
            result.AddLimitation(new WordComparisonLimitation(code, message, sourceContainsShape, targetContainsShape));
        }

        private enum ShapeScanResult {
            Absent,
            Present,
            ResourceLimitExceeded
        }

        private static ShapeScanResult ContainsMoveMarkup(WordPartView mainPart, ComparisonWorkBudget comparisonWorkBudget) =>
            ScanComparisonElements(mainPart, comparisonWorkBudget, element =>
                element.LocalName.StartsWith("moveFrom", StringComparison.Ordinal) ||
                element.LocalName.StartsWith("moveTo", StringComparison.Ordinal));

        private static ShapeScanResult ScanComparisonElements(
            WordPartView mainPart,
            ComparisonWorkBudget comparisonWorkBudget,
            Func<OfficeXmlNode, bool> predicate) => ScanComparisonElements(
                mainPart,
                comparisonWorkBudget,
                element => predicate(element) ? ShapeScanResult.Present : ShapeScanResult.Absent);

        private static ShapeScanResult ScanComparisonElements(
            WordPartView mainPart,
            ComparisonWorkBudget comparisonWorkBudget,
            Func<OfficeXmlNode, ShapeScanResult> inspect) {
            foreach (OfficeXmlNode root in EnumerateComparisonRoots(mainPart)) {
                if (!comparisonWorkBudget.TryConsume(1)) return ShapeScanResult.ResourceLimitExceeded;
                ShapeScanResult rootResult = inspect(root);
                if (rootResult != ShapeScanResult.Absent) return rootResult;
                foreach (OfficeXmlNode element in Descendants(root)) {
                    if (!comparisonWorkBudget.TryConsume(1)) return ShapeScanResult.ResourceLimitExceeded;
                    ShapeScanResult elementResult = inspect(element);
                    if (elementResult != ShapeScanResult.Absent) return elementResult;
                }
            }
            return ShapeScanResult.Absent;
        }

        /// <summary>The styles part's then the styles-with-effects part's styles.</summary>
        private static IEnumerable<ComparisonStyle> EnumerateComparisonStyles(WordPartView mainPart) =>
            GetComparisonStyles(mainPart).Definitions
                .Concat(GetComparisonStyles(mainPart, WordPackageView.StylesWithEffectsRelationshipType).Definitions);

        private static IEnumerable<OfficeXmlNode> EnumerateComparisonRoots(WordPartView mainPart) =>
            WordFieldInventory.EnumerateFieldRoots(mainPart).Select(root => root.Root);
    }
}
