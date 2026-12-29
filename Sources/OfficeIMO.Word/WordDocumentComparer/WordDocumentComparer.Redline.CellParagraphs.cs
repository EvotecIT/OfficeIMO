using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Diff;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // Tracked changes inside a table cell of several paragraphs. The paragraphs are matched like those of the body, so kept
    // ones stay as they are and the others keep their formatting. Where new paragraphs replace old ones, the first old text
    // follows the last new one in its paragraph and the last old mark is the mark both sides keep, as Word's compare writes
    // it: the cell then has the right number of paragraphs whether the changes are accepted or rejected.
    public static partial class WordDocumentComparer {
        // Above this many combinations the paragraphs of one place aren't matched by their words.
        private const int CellParagraphPairLimit = 10_000;

        /// <summary>
        /// Tracks the change of a cell holding only paragraphs of text. False, leaving the cell untouched, when either cell
        /// holds something else.
        /// </summary>
        private static bool TryTrackCellParagraphs(OfficeXmlNode source, OfficeXmlNode target, WordPackageView document, WordComparisonOptions options) {
            if (!HoldsTextParagraphs(source) || !HoldsTextParagraphs(target)) return false;
            List<OfficeXmlNode> original = ChildrenW(source, "p"), edited = ChildrenW(target, "p");
            if (original.Count == 0 || edited.Count == 0) return false;

            var pairs = new List<(int Old, int New)>();
            OfficeDiffResult<string> diff = OfficeDiff.Compare(
                original.Select(paragraph => NormalizeComparisonText(GetParagraphText(paragraph), options)).ToArray(),
                edited.Select(paragraph => NormalizeComparisonText(GetParagraphText(paragraph), options)).ToArray(), StringComparer.Ordinal);
            foreach (OfficeDiffEdit edit in diff.Edits) {
                if (edit.Operation is OfficeDiffOperation.Delete or OfficeDiffOperation.Insert) continue;
                for (int index = 0; index < edit.OldLength; index++) pairs.Add((edit.OldStart + index, edit.NewStart + index));
            }

            int oldStart = 0, newStart = 0;
            OfficeXmlNode previousOld = default, previousNew = default;
            foreach ((int oldEnd, int newEnd) in pairs.Concat(new[] { (original.Count, edited.Count) }).ToList()) {
                List<OfficeXmlNode> oldBlock = original.GetRange(oldStart, oldEnd - oldStart), newBlock = edited.GetRange(newStart, newEnd - newStart);
                int oldDone = 0, newDone = 0;
                foreach ((int oldIndex, int newIndex) in PairSimilarParagraphs(oldBlock, newBlock)) {
                    ReplaceBlock(oldBlock.GetRange(oldDone, oldIndex - oldDone), newBlock.GetRange(newDone, newIndex - newDone), newBlock[newIndex]);
                    Pair(oldBlock[oldIndex], newBlock[newIndex]);
                    (oldDone, newDone) = (oldIndex + 1, newIndex + 1);
                }
                bool last = oldEnd == original.Count;
                ReplaceBlock(oldBlock.GetRange(oldDone, oldBlock.Count - oldDone), newBlock.GetRange(newDone, newBlock.Count - newDone),
                    newEnd < edited.Count ? edited[newEnd] : default);
                if (last) break;
                Pair(original[oldEnd], edited[newEnd]);
                (oldStart, newStart) = (oldEnd + 1, newEnd + 1);
            }
            return true;

            void Pair(OfficeXmlNode old, OfficeXmlNode paragraph) {
                RewriteTextParagraph(old, paragraph, options);
                KeepPreviousProperties(old, paragraph);
                (previousOld, previousNew) = (old, paragraph);
            }

            void KeepPreviousProperties(OfficeXmlNode old, OfficeXmlNode paragraph) {
                if (!options.TrackFormattingFindings) return;
                ApplyParagraphFormattingFinding(old, paragraph, options);
                TrackKeptMarkFormatting(old, paragraph, options);
                CarryDeletedParagraphNumbering(document, paragraph.Child(W, "pPr").Child(W, "pPrChange").Child(W, "pPr"));
            }

            OfficeXmlNode Deleted(OfficeXmlNode old, OfficeXmlNode before) {
                OfficeXmlNode copy = CreateDeletedParagraph(target, old, GetParagraphText(old), options);
                CopyDeletedParagraphProperties(document, copy, old);
                return target.InsertBefore(copy, before);
            }

            void ReplaceBlock(List<OfficeXmlNode> removed, List<OfficeXmlNode> added, OfficeXmlNode following) {
                if (removed.Count > 0 && added.Count > 0) {
                    OfficeXmlNode shared = added[added.Count - 1];
                    for (int index = 0; index < added.Count - 1; index++) TrackInsertedParagraph(added[index], GetParagraphText(added[index]), options);
                    if (removed.Count > 1) {
                        OfficeXmlNode reference = shared;
                        OfficeXmlNode first = Deleted(removed[0], reference);
                        for (int index = 1; index < removed.Count - 1; index++) Deleted(removed[index], reference);
                        TrackInsertedParagraphContent(shared, options);
                        OfficeXmlNode start = first.Children().ToList().FirstOrDefault(child => !child.Is(W, "pPr"));
                        foreach (OfficeXmlNode child in shared.Children().ToList()) {
                            if (child.Is(W, "pPr")) continue;
                            child.Remove();
                            first.InsertBefore(child, start);
                        }
                    }
                    OfficeXmlNode lastRemoved = removed[removed.Count - 1];
                    RewriteTextParagraph(lastRemoved, shared, options);
                    KeepPreviousProperties(lastRemoved, shared);
                    (previousOld, previousNew) = (lastRemoved, shared);
                    return;
                }

                foreach (OfficeXmlNode old in removed) {
                    OfficeXmlNode copy = Deleted(old, following);
                    PlaceDeletedParagraphMark(copy, options);
                }
                foreach (OfficeXmlNode paragraph in added) TrackInsertedParagraph(paragraph, GetParagraphText(paragraph), options);
                if (following.Exists || !previousNew.Exists || removed.Count + added.Count == 0) return;

                // The cell's last mark stays, so it is the mark of the paragraph before on the side that ended there.
                OfficeXmlNode end = ChildrenW(target, "p").Last();
                if (removed.Count > 0) {
                    OfficeXmlNode kept = Without(previousNew.Child(W, "pPr"), "pPrChange");
                    if (kept.Exists) {
                        // The mark's record describes the paragraph it was copied from.
                        foreach (string name in new[] { "del", "rPrChange" }) kept.Child(W, "rPr").RemoveChildren(W, name);
                    }
                    end.RemoveChildren(W, "pPr");
                    if (kept.Exists) end.InsertBefore(kept, end.FirstChild);
                    KeepPreviousProperties(removed[removed.Count - 1], end);
                } else {
                    KeepPreviousProperties(previousOld, end);
                }
            }
        }

        private static void RewriteTextParagraph(OfficeXmlNode source, OfficeXmlNode target, WordComparisonOptions options) {
            if (!TryRewriteParagraphWithWordDiff(source, target, options)) RewriteParagraphWithTrackedContent(source, target, options);
        }

        // The pairs of alike paragraphs, in order, that share the most words.
        private static List<(int Old, int New)> PairSimilarParagraphs(List<OfficeXmlNode> source, List<OfficeXmlNode> target) {
            var pairs = new List<(int Old, int New)>();
            if (source.Count == 0 || target.Count == 0 || (long)source.Count * target.Count > CellParagraphPairLimit) return pairs;
            string[] oldTexts = source.Select(GetParagraphText).ToArray(), newTexts = target.Select(GetParagraphText).ToArray();
            var alike = new double[oldTexts.Length, newTexts.Length];
            var best = new double[oldTexts.Length + 1, newTexts.Length + 1];
            for (int left = oldTexts.Length - 1; left >= 0; left--) {
                for (int right = newTexts.Length - 1; right >= 0; right--) {
                    double similarity = GetWordSimilarity(oldTexts[left], newTexts[right]);
                    alike[left, right] = similarity >= ReplacedParagraphSimilarity ? similarity : 0;
                    best[left, right] = Math.Max(Math.Max(best[left + 1, right], best[left, right + 1]), alike[left, right] + best[left + 1, right + 1]);
                }
            }
            for (int left = 0, right = 0; left < oldTexts.Length && right < newTexts.Length;) {
                if (alike[left, right] > 0 && best[left, right] == alike[left, right] + best[left + 1, right + 1]) pairs.Add((left++, right++));
                else if (best[left + 1, right] >= best[left, right + 1]) left++;
                else right++;
            }
            return pairs;
        }

        // Pictures, controls and equations have passes of their own. The word diff reads links and smart tags too.
        private static bool HoldsTextParagraphs(OfficeXmlNode cell) {
            foreach (OfficeXmlNode block in cell.Children()) {
                if (block.Is(W, "tcPr")) continue;
                if (!block.Is(W, "p") || !HoldsTextRuns(block, 0)) return false;
            }
            return true;

            static bool HoldsTextRuns(OfficeXmlNode container, int depth) {
                if (depth > MaximumSpanDepth) return false;
                foreach (OfficeXmlNode child in container.Children()) {
                    if (child.NamespaceId == W && (WordDiffNeutralParagraphChildren.Contains(child.LocalName) || child.LocalName == "smartTagPr")) continue;
                    if (child.Is(W, "hyperlink") || child.Is(W, "smartTag")) {
                        if (!HoldsTextRuns(child, depth + 1)) return false;
                        continue;
                    }
                    if (!child.Is(W, "r")) return false;
                    foreach (OfficeXmlNode content in child.Children()) {
                        if (content.NamespaceId != W || content.LocalName is not ("rPr" or "t" or "tab" or "br" or "cr" or "sym" or
                            "noBreakHyphen" or "softHyphen" or "lastRenderedPageBreak")) return false;
                    }
                }
                return true;
            }
        }
    }
}
