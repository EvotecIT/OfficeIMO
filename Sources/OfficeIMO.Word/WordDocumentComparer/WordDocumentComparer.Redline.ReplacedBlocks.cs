using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // The order of paragraphs that replace others. Word's compare shows all new paragraphs and then all removed ones: the
    // first removed text follows the last new one in its paragraph, and the mark both sides keep comes last.
    public static partial class WordDocumentComparer {
        /// <summary>
        /// Puts every run of wholly replaced paragraphs in <paramref name="container"/> in Word's order. A run ends with the
        /// paragraph whose mark neither side changed. Accepting still gives the new paragraphs and rejecting the old ones.
        /// </summary>
        private static void OrderReplacedParagraphs(OfficeXmlNode container, WordComparisonOptions options) {
            if (container.IsNone) return;
            var block = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode child in container.Children().ToList()) {
                if (!child.Is(W, "p") || !IsReplacedParagraph(child)) {
                    block.Clear();
                    continue;
                }
                block.Add(child);
                if (HasParagraphMarkRevision(child.Child(W, "pPr").Child(W, "rPr"))) continue;
                if (block.Count > 1) OrderReplacedBlock(block, options);
                block.Clear();
            }
        }

        /// <summary>
        /// Tracks the marks of paragraphs that hold nothing but new pictures, so rejecting the changes takes the whole
        /// paragraph away and not only its pictures. The last paragraph of a story keeps its mark, and so do those in
        /// <paramref name="placed"/>, which the original has without the pictures.
        /// </summary>
        private static void TrackAddedPictureParagraphs(OfficeXmlNode container, HashSet<OfficeXmlNode> placed, WordComparisonOptions options) {
            if (!container.Is(W, "body") || !options.TrackTextFindings || !RedlineStories.IncludesScope(options, WordComparisonScope.Paragraph)) return;
            foreach (OfficeXmlNode paragraph in container.Children(W, "p").ToList()) {
                List<OfficeXmlNode> added = paragraph.Children(W, "ins").ToList();
                if (placed.Contains(paragraph) || added.Count == 0 || !added.All(HasPicture) || GetParagraphText(paragraph).Length != 0 ||
                    paragraph.Child(W, "del").Exists || !IsReplacedParagraph(paragraph) || !HasFollowingParagraph(paragraph)) continue;
                TrackParagraphMark(paragraph, "ins", options);
            }
        }

        /// <summary>
        /// Gives the story's last mark, which no revision can remove, to the edited document's last paragraph when removed
        /// paragraphs follow its text: accepting then keeps that paragraph's formatting, and rejecting gives the mark the
        /// properties of the last removed paragraph back. <paramref name="merged"/> holds the inserted paragraphs whose text
        /// already moved into the removed paragraph after them, and <paramref name="edited"/> the edited document's own. Returns the
        /// paragraph before a removed table whose mark goes whether the changes are accepted or rejected, if there is one.
        /// </summary>
        private static OfficeXmlNode KeepEditedStoryEnd(OfficeXmlNode container, Dictionary<OfficeXmlNode, OfficeXmlNode> merged, RedlineParagraphList edited, WordComparisonOptions options) {
            if (container.IsNone) return default;
            OfficeXmlNode last = container.LastChild;
            if (last.Is(W, "sectPr")) last = last.PreviousSibling;
            // The original's last paragraph is removed text or blank.
            if (!IsRemovedParagraph(last) && !(last.Is(W, "p") && HasOnlyRemovedContent(last) && !HasParagraphMarkRevision(Mark(last)))) return default;

            // Back to the paragraph holding the end of the edited text, over the removed ones after it.
            var kept = new List<OfficeXmlNode>();
            OfficeXmlNode end = last.PreviousSibling;
            for (; IsRemovedParagraph(end) || IsRemovedBreak(end) || IsRemovedTable(end) || end.Exists && IsParagraphNeighbor(end); end = end.PreviousSibling) {
                if (end.Is(W, "p") && !Mark(end).Child(W, "del").Exists) kept.Add(end);
            }
            // A blank paragraph the edited document ends with can be the one that held the original's section break.
            if (kept.Count == 1 && IsRemovedBreak(kept[0]) && end.Is(W, "p") && !HasParagraphMarkRevision(Mark(end))) {
                end = kept[0];
                kept.Clear();
            }
            // Where no edited paragraph is left to end the story, the mark just moves from the removed break to the end.
            if (kept.Count > 0 && IsRemovedBreak(kept[0]) && Mark(last).Child(W, "del").Exists && (kept.Count > 1 || !end.Is(W, "p"))) {
                TrackParagraphMark(kept[0], "del", options);
                Mark(last).Child(W, "del").RemoveKeepingLeadingMarkup();
                return default;
            }
            OfficeXmlNode endMark = Mark(end);
            // An added blank paragraph before removed ones is the edited document's last: the story's last mark becomes its mark.
            bool addedEnd = kept.Count == 0 && Mark(last).Child(W, "del").Exists && endMark.Child(W, "ins").Exists && end.Children().ToList().All(child => child.Is(W, "pPr"));
            // A removed paragraph or the original's section break can hold the mark too, after added content. The mark moves to the end.
            bool keptRemoved = kept.Count == 1 && (endMark.Child(W, "ins").Exists || !IsRemovedBreak(kept[0]) && end.Is(W, "tbl"));
            // Every removed mark can be tracked. The last one still ends the story, and added text goes ahead of the first removed text.
            bool addedText = kept.Count == 0 && Mark(last).Child(W, "del").Exists && !addedEnd && (endMark.Child(W, "ins").Exists || end.Is(W, "tbl"));
            // Added paragraphs or a table before removed ones can already have their own marks, or nothing is left before them.
            // The edited document's last paragraph still formats the story's end.
            // A section break on the last paragraph stays there, with its own formatting.
            bool addedBefore = kept.Count == 0 && last.Child(W, "pPr").Child(W, "sectPr").IsNone && !edited.Any(entry => entry.Paragraph == last) && !Mark(last).Child(W, "del").Exists && (endMark.Child(W, "ins").Exists || end.Is(W, "tbl") || end.IsNone);
            if (!end.Is(W, "p") && !addedBefore && !addedText && !keptRemoved || end.Child(W, "pPr").Child(W, "sectPr").Exists && !IsRemovedBreak(end) ||
                HasParagraphMarkRevision(endMark) && !endMark.Child(W, "del").Exists && !addedEnd && !addedText && !addedBefore && !keptRemoved) return default;
            bool endKept = !keptRemoved && !addedText && !addedBefore && !endMark.Child(W, "del").Exists;
            // The mark has to be on one of these paragraphs, once.
            if (!addedText && kept.Count + (!Mark(last).Child(W, "del").Exists ? 1 : 0) + (endKept ? 1 : 0) != 1) return default;

            // New text moves in front of the removed text after it, which a removed table doesn't take.
            bool newText = endKept && end.Child(W, "ins").Exists && !end.Child(W, "del").Exists && IsReplacedParagraph(end);
            if (newText && !end.NextSibling.Is(W, "p")) return default;
            newText |= addedText && end.Is(W, "p") && end.NextSibling.Is(W, "p");

            if (!edited.EndProperties.TryGetValue(container, out OfficeXmlNode shown)) shown = (merged.TryGetValue(end, out OfficeXmlNode inserted) ? inserted : end).Child(W, "pPr");
            shown = shown.Exists ? Without(shown, "pPrChange") : last.CreateElement(W, "pPr");
            shown.RemoveChildren(W, "sectPr");
            foreach (string name in new[] { "ins", "del", "rPrChange" }) shown.Child(W, "rPr").RemoveChildren(W, name);

            if (kept.Count > 0) TrackParagraphMark(kept[0], "del", options);
            // Accepting takes the removed table away, so the edited text before it has to join the story's last mark.
            OfficeXmlNode passing = addedBefore && end.Is(W, "p") && endMark.Child(W, "ins").Exists && IsRemovedTable(end.NextSibling) ? end : default;
            if (passing.Exists) TrackPassingMark(passing, options);
            if (addedEnd) {
                end.Remove();
            } else if (endKept || newText) {
                OfficeXmlNode next = end.NextSibling;
                if (newText) {
                    OfficeXmlNode start = next.Children().ToList().FirstOrDefault(child => !child.Is(W, "pPr"));
                    foreach (OfficeXmlNode child in end.Children().ToList()) {
                        if (child.Is(W, "pPr")) continue;
                        child.Remove();
                        next.InsertBefore(child, start);
                    }
                    end.Remove();
                    merged[next] = end;
                } else {
                    TrackParagraphMark(end, "del", options);
                }
            }

            OfficeXmlNode properties = last.Child(W, "pPr");
            OfficeXmlNode original = properties.Child(W, "pPrChange").Child(W, "pPr");
            if (original.IsNone) original = properties;
            OfficeXmlNode previous = original.Exists ? Without(original, "rPr", "sectPr", "pPrChange") : last.CreateElement(W, "pPr");
            OfficeXmlNode previousMark = Without(properties.Child(W, "rPr"), "ins", "del", "rPrChange");
            if (properties.Exists) properties.Remove();
            OfficeXmlNode current = InsertRedlineCopy(last, shown, last.FirstChild);
            if (!options.TrackFormattingFindings) return passing;
            if (options.CompareEffectiveFormatting && !SameProperties(previousMark, current.Child(W, "rPr"))) {
                OfficeXmlNode mark = current.Child(W, "rPr");
                if (mark.IsNone) mark = current.InsertOrdered(current.CreateElement(W, "rPr"), WPPrView.Order);
                SetPropertyChild(mark, CreatePropertiesChange(mark, "rPrChange", previousMark, options), order: null);
            }
            if (!SameProperties(previous, Without(current, "rPr"))) {
                SetPropertyChild(current, CreatePropertiesChange(current, "pPrChange", previous, options), order: null);
            }
            return passing;

            static OfficeXmlNode Mark(OfficeXmlNode paragraph) => paragraph.Child(W, "pPr").Child(W, "rPr");

            // Only removed text is in the paragraph, and its mark is either removed as well or kept.
            static bool IsRemovedParagraph(OfficeXmlNode paragraph) =>
                paragraph.Is(W, "p") && paragraph.Child(W, "pPr").Child(W, "sectPr").IsNone && HasOnlyRemovedContent(paragraph) &&
                !HasOtherMarkRevision(Mark(paragraph)) && (paragraph.Child(W, "del").Exists || Mark(paragraph).Child(W, "del").Exists);
        }

        /// <summary>
        /// The edited document's last paragraph takes the removed mark of the original's, and a removed table can come to stand
        /// between them. The original has no paragraph there, so rejecting has to take that one away as well.
        /// </summary>
        private static void TrackAddedParagraphsBeforeRemovedTables(OfficeXmlNode container, HashSet<OfficeXmlNode> placed, WordComparisonOptions options) {
            foreach (OfficeXmlNode paragraph in container.Children(W, "p").ToList()) {
                OfficeXmlNode mark = paragraph.Child(W, "pPr").Child(W, "rPr");
                if (!mark.Child(W, "del").Exists || mark.Child(W, "ins").Exists || placed.Contains(paragraph) || !HasOnlyAddedContent(paragraph)) continue;
                OfficeXmlNode next = paragraph.NextSibling;
                while (next.Exists && (IsParagraphNeighbor(next) || next.Is(W, "p") && next.Child(W, "pPr").Child(W, "rPr") is var other && other.Child(W, "ins").Exists && other.Child(W, "del").Exists)) next = next.NextSibling;
                if (!IsRemovedTable(next)) continue;
                mark.Child(W, "del").RemoveKeepingLeadingMarkup();
                TrackPassingMark(paragraph, options);
            }
        }

        /// <summary>
        /// A new last paragraph borrows the mark of the kept paragraph before it, which is right when the original ends with
        /// that one. Where the original goes on, the kept paragraph has a mark of its own, and rejecting would join it to the
        /// text after it. A new paragraph further on that couldn't be marked, such as a blank one before a content control, still
        /// needs the borrowed mark.
        /// </summary>
        private static void ReturnBorrowedMarks(IReadOnlyList<RedlineParagraphEntry> sourceParagraphs, HashSet<OfficeXmlNode> placed, Func<OfficeXmlNode, OfficeXmlNode> targetForSourceParagraph) {
            foreach (RedlineParagraphEntry entry in sourceParagraphs) {
                if (!entry.Paragraph.Parent.Is(W, "body") || !HasFollowingParagraph(entry.Paragraph)) continue;
                OfficeXmlNode kept = targetForSourceParagraph(entry.Paragraph);
                if (!kept.Exists || !kept.IsAttached || !kept.Parent.Is(W, "body") || kept.Child(W, "pPr").Child(W, "sectPr").Exists || GetParagraphText(entry.Paragraph).Length == 0 ||
                    !kept.Children().ToList().Any(child => child.Is(W, "del") || child.Is(W, "r"))) continue;
                OfficeXmlNode mark = kept.Child(W, "pPr").Child(W, "rPr").Child(W, "ins");
                if (!mark.Exists) continue;
                OfficeXmlNode next = kept.NextSibling;
                while (next.Exists && !(next.Is(W, "p") && !HasParagraphMarkRevision(next.Child(W, "pPr").Child(W, "rPr")))) next = next.NextSibling;
                if (next.Exists && !placed.Contains(next) && !next.Child(W, "del").Exists) continue;
                mark.RemoveKeepingLeadingMarkup();
            }
        }

        /// <summary>
        /// Gives paragraphs whose mark is removed the original's formatting, which goes with that mark: accepting joins the
        /// text to the next paragraph and takes that one's formatting, so there is no change of formatting to track.
        /// </summary>
        private static void KeepRemovedMarkProperties(OfficeXmlNode container) {
            foreach (OfficeXmlNode paragraph in container.Children(W, "p").ToList()) {
                OfficeXmlNode properties = paragraph.Child(W, "pPr"), mark = properties.Child(W, "rPr");
                if (!mark.Child(W, "del").Exists) continue;
                Restore(properties, "pPrChange", "pPr");
                Restore(mark, "rPrChange", "rPr");
            }

            static void Restore(OfficeXmlNode properties, string changeName, string name) {
                OfficeXmlNode change = properties.Child(W, changeName);
                if (!change.Exists) return;
                List<OfficeXmlNode> original = change.Child(W, name).Children().ToList();
                foreach (OfficeXmlNode child in properties.Children().ToList()) {
                    if (!(child.NamespaceId == W && child.LocalName is "rPr" or "sectPr" or "ins" or "del")) child.Remove();
                }
                OfficeXmlNode first = name == "pPr" ? properties.FirstChild : default;
                foreach (OfficeXmlNode child in original) {
                    child.Remove();
                    if (first.Exists) properties.InsertBefore(child, first);
                    else properties.Append(child);
                }
            }
        }

        private static bool IsRemovedTable(OfficeXmlNode table) =>
            table.Is(W, "tbl") && table.Children(W, "tr").ToList() is { Count: > 0 } rows && rows.All(row => row.Child(W, "trPr").Child(W, "del").Exists);

        // A section break without new text that only the original has.
        private static bool IsRemovedBreak(OfficeXmlNode paragraph) =>
            paragraph.Is(W, "p") && paragraph.Child(W, "pPr").Child(W, "sectPr") is { Exists: true } section && RedlineStories.Active?.IsEditedSection(section) == false &&
            HasOnlyRemovedContent(paragraph) && !HasOtherMarkRevision(paragraph.Child(W, "pPr").Child(W, "rPr"));

        private static bool HasOnlyRemovedContent(OfficeXmlNode paragraph) => paragraph.Children().ToList().All(child =>
            child.Is(W, "pPr") || child.Is(W, "del") || IsCommentReferenceRun(child) ||
            child.Is(W, "hyperlink") && child.Children().ToList().All(content => content.Is(W, "del") || IsNeutral(content)) || IsNeutral(child));

        private static bool HasOnlyAddedContent(OfficeXmlNode paragraph) =>
            paragraph.Child(W, "ins").Exists && paragraph.Children().ToList().All(child => child.Is(W, "pPr") || child.Is(W, "ins") || IsNeutral(child));

        private static bool IsNeutral(OfficeXmlNode child) => child.NamespaceId == W && WordDiffNeutralParagraphChildren.Contains(child.LocalName) || IsEmptyRun(child);

        private static bool IsEmptyRun(OfficeXmlNode child) =>
            child.Is(W, "r") && child.Children().ToList().All(content => content.Is(W, "rPr") || content.Is(W, "t") && content.InnerText.Length == 0);

        private static bool HasOtherMarkRevision(OfficeXmlNode mark) => HasParagraphMarkRevision(mark) && !mark.Child(W, "del").Exists;

        /// <summary>
        /// Tracks the marks of paragraphs with new text that stand for no paragraph of the original, so rejecting the changes leaves
        /// no blank ones. <paramref name="placed"/> holds what the original's paragraphs became, and <paramref name="blanks"/> new
        /// paragraphs without text.
        /// </summary>
        private static void TrackAddedParagraphMarks(OfficeXmlNode container, HashSet<OfficeXmlNode> placed, HashSet<OfficeXmlNode> blanks, WordComparisonOptions options) {
            if (!container.Is(W, "body") || !options.TrackTextFindings || !RedlineStories.IncludesScope(options, WordComparisonScope.Paragraph)) return;
            foreach (OfficeXmlNode paragraph in container.Children(W, "p").ToList()) {
                if (placed.Contains(paragraph) || HasParagraphMarkRevision(paragraph.Child(W, "pPr").Child(W, "rPr")) || !IsReplacedParagraph(paragraph) ||
                    paragraph.Child(W, "del").Exists || !paragraph.Child(W, "ins").Exists && !blanks.Contains(paragraph) ||
                    !HasFollowingParagraph(paragraph) && !StandsBeforeAControl(paragraph)) continue;
                TrackParagraphMark(paragraph, "ins", options);
            }
        }

        private static bool StandsBeforeAControl(OfficeXmlNode paragraph) {
            OfficeXmlNode next = paragraph.NextSibling;
            while (next.Exists && (IsParagraphNeighbor(next) || next.Is(W, "customXmlDelRangeStart"))) next = next.NextSibling;
            return next.Is(W, "sdt") && next.DescendantElements(W, "p").Any();
        }

        /// <summary>
        /// Moves new text whose paragraph mark is removed into the paragraph of the original after it, which can be blank or
        /// end the story, so rejecting doesn't leave an empty paragraph where the new text was. The removed marks in
        /// <paramref name="merged"/> are the original's own. A new blank paragraph with a removed mark, which is one of
        /// <paramref name="addedBlanks"/>, stood for the end of the edited document and goes for the same reason.
        /// </summary>
        private static void JoinNewTextWithRemovedParagraphs(OfficeXmlNode container, Dictionary<OfficeXmlNode, OfficeXmlNode> merged, HashSet<OfficeXmlNode> addedBlanks, OfficeXmlNode passingEnd, WordComparisonOptions options) {
            if (container.IsNone) return;
            foreach (OfficeXmlNode paragraph in container.Children(W, "p").ToList()) {
                OfficeXmlNode next = paragraph.NextSibling;
                if (addedBlanks.Contains(paragraph) && paragraph.Child(W, "pPr").Child(W, "rPr").Child(W, "del").Exists &&
                    !paragraph.Child(W, "pPr").Child(W, "sectPr").Exists && paragraph.Children().ToList().All(child => child.Is(W, "pPr") || IsEmptyRun(child)) && HasFollowingParagraph(paragraph)) {
                    paragraph.Remove();
                    continue;
                }
                if (merged.ContainsKey(paragraph) || !paragraph.Child(W, "pPr").Child(W, "rPr").Child(W, "del").Exists || !IsReplacedParagraph(paragraph) ||
                    !paragraph.Child(W, "ins").Exists || paragraph.Child(W, "del").Exists) continue;
                if (IsRemovedTable(next)) {
                    if (paragraph == passingEnd) continue;
                    // Text can't move into a removed table. Its paragraph is new as a whole, as Word's compare writes it.
                    paragraph.Child(W, "pPr").Child(W, "rPr").Child(W, "del").RemoveKeepingLeadingMarkup();
                    TrackParagraphMark(paragraph, "ins", options);
                    // The removed mark stood for the one that was left on the first of the new paragraphs.
                    OfficeXmlNode start = paragraph.PreviousSibling;
                    while (start.Is(W, "p") && start.Child(W, "pPr").Child(W, "rPr").Child(W, "ins").Exists) start = start.PreviousSibling;
                    if (start.Is(W, "p") && IsReplacedParagraph(start) && start.Child(W, "ins").Exists && !start.Child(W, "del").Exists) TrackParagraphMark(start, "ins", options);
                    continue;
                }
                if (!next.Is(W, "p") || !(IsReplacedParagraph(next) || IsRemovedBreak(next) && next.Child(W, "pPr").Child(W, "rPr").Child(W, "del").Exists) || next.Child(W, "ins").Exists || next.Child(W, "pPr").Child(W, "rPr").Child(W, "ins").Exists) continue;
                OfficeXmlNode content = next.Children().ToList().FirstOrDefault(child => !child.Is(W, "pPr"));
                foreach (OfficeXmlNode child in paragraph.Children().ToList()) {
                    if (child.Is(W, "pPr")) continue;
                    child.Remove();
                    next.InsertBefore(child, content);
                }
                paragraph.Remove();
                merged[next] = paragraph;
            }
        }

        /// <summary>
        /// Tracks the mark before new paragraphs that end a story when the original ended with the text before them. The
        /// story's last mark can't be tracked, so it stands for the original's last one, and rejecting leaves no blank
        /// paragraph behind.
        /// </summary>
        private static void TrackAddedStoryEnd(OfficeXmlNode container, OfficeXmlNode sourceEnd, WordComparisonOptions options) {
            if (container.IsNone || !options.TrackTextFindings || !RedlineStories.IncludesScope(options, WordComparisonScope.Paragraph) ||
                sourceEnd.IsNone || sourceEnd.Parent.AncestorOrSelf(W, "p").Exists || HasFollowingParagraph(sourceEnd) ||
                sourceEnd.Child(W, "pPr").Child(W, "sectPr").Exists || GetParagraphText(sourceEnd).Length == 0 && !HasPicture(sourceEnd)) return;
            OfficeXmlNode last = container.LastChild;
            if (last.Is(W, "sectPr")) last = last.PreviousSibling;
            if (!last.Is(W, "p") || !IsReplacedParagraph(last) || HasParagraphMarkRevision(last.Child(W, "pPr").Child(W, "rPr")) ||
                !last.Child(W, "ins").Exists || last.Child(W, "del").Exists) return;
            OfficeXmlNode end = last.PreviousSibling;
            while (end.Is(W, "p") && end.Child(W, "pPr").Child(W, "rPr").Child(W, "ins").Exists) {
                // Original content before an added mark already ends with the story's last mark.
                if (!IsReplacedParagraph(end) || end.Child(W, "del").Exists) return;
                end = end.PreviousSibling;
            }
            OfficeXmlNode properties = end.Child(W, "pPr");
            if (!end.Is(W, "p") || HasParagraphMarkRevision(properties.Child(W, "rPr")) || properties.Child(W, "sectPr").Exists) return;

            OfficeXmlNode change = properties.Child(W, "pPrChange");
            OfficeXmlNode original = change.Child(W, "pPr");
            if (original.IsNone) original = properties;
            OfficeXmlNode previous = original.Exists ? Without(original, "rPr", "sectPr", "pPrChange") : last.CreateElement(W, "pPr");
            if (change.Exists) change.Remove();
            TrackParagraphMark(end, "ins", options);
            if (!options.TrackFormattingFindings) return;
            OfficeXmlNode current = last.Child(W, "pPr");
            if (current.IsNone) current = last.InsertOrdered(last.CreateElement(W, "pPr"), WPView.Order);
            current.RemoveChildren(W, "pPrChange");
            if (!SameProperties(previous, Without(current, "rPr", "sectPr"))) {
                SetPropertyChild(current, CreatePropertiesChange(current, "pPrChange", previous, options), order: null);
            }
        }

        // Whether nothing but tracked insertions and deletions, and markers without content, is in the paragraph.
        private static bool IsReplacedParagraph(OfficeXmlNode paragraph) {
            OfficeXmlNode properties = paragraph.Child(W, "pPr"), mark = properties.Child(W, "rPr");
            if (properties.Child(W, "sectPr").Exists || mark.Child(W, "moveFrom").Exists || mark.Child(W, "moveTo").Exists) return false;
            return paragraph.Children().ToList().All(child => child.Is(W, "pPr") || child.Is(W, "ins") || child.Is(W, "del") ||
                child.NamespaceId == W && WordDiffNeutralParagraphChildren.Contains(child.LocalName) || IsCommentReferenceRun(child) ||
                // Word reads no break that isn't in a run.
                child.Is(W, "br") || child.Is(W, "r") && child.Children().ToList().All(content => content.Is(W, "rPr") || content.Is(W, "lastRenderedPageBreak") || content.Is(W, "t") && content.InnerText.Length == 0));
        }

        private static void OrderReplacedBlock(List<OfficeXmlNode> block, WordComparisonOptions options) {
            OfficeXmlNode last = block[block.Count - 1];
            if (!last.Child(W, "ins").Exists && !last.Child(W, "del").Exists) return;

            // The contents of the new and of the removed paragraphs, split where a mark ends a paragraph on that side.
            var added = new List<List<OfficeXmlNode>> { new() };
            var removed = new List<List<OfficeXmlNode>> { new() };
            OfficeXmlNode lastRemovedHolder = default;
            foreach (OfficeXmlNode paragraph in block) {
                List<OfficeXmlNode> content = paragraph.Children().ToList().Where(child => !child.Is(W, "pPr")).ToList();
                OfficeXmlNode first = content.FirstOrDefault(child => child.Is(W, "ins") || child.Is(W, "del"));
                OfficeXmlNode mark = paragraph.Child(W, "pPr").Child(W, "rPr");
                bool removal = first.Exists ? first.Is(W, "del") : mark.Child(W, "del").Exists;
                foreach (OfficeXmlNode child in content) {
                    if (child.Is(W, "ins") || child.Is(W, "del")) removal = child.Is(W, "del");
                    (removal ? removed : added).Last().Add(child);
                    if (child.Is(W, "del")) lastRemovedHolder = paragraph;
                }
                if (mark.Child(W, "ins").Exists) added.Add(new());
                else if (mark.Child(W, "del").Exists) removed.Add(new());
            }
            if (!added.Any(content => content.Any(child => child.Is(W, "ins"))) || !lastRemovedHolder.Exists) return;

            List<OfficeXmlNode> insertedMarks = block.Where(paragraph => paragraph.Child(W, "pPr").Child(W, "rPr").Child(W, "ins").Exists).ToList();
            List<OfficeXmlNode> ordered = insertedMarks.Concat(block.Where(paragraph => paragraph.Child(W, "pPr").Child(W, "rPr").Child(W, "del").Exists))
                .Concat(new[] { last }).ToList();
            var contents = ordered.Select(_ => new List<OfficeXmlNode>()).ToList();
            for (int index = 0; index < added.Count; index++) contents[index].AddRange(added[index]);
            for (int index = 0; index < removed.Count; index++) contents[added.Count - 1 + index].AddRange(removed[index]);
            bool inOrder = ordered.SequenceEqual(block);
            for (int index = 0; inOrder && index < ordered.Count; index++) {
                inOrder = ordered[index].Children().ToList().Where(child => !child.Is(W, "pPr")).SequenceEqual(contents[index]);
            }
            if (inOrder) return;

            // The last removed paragraph's own properties go with its text to the last mark.
            OfficeXmlNode change = lastRemovedHolder.Child(W, "pPr").Child(W, "pPrChange");
            if (lastRemovedHolder != last && change.Exists && !lastRemovedHolder.Child(W, "pPr").Child(W, "rPr").Child(W, "del").Exists) {
                change.Remove();
                OfficeXmlNode properties = last.Child(W, "pPr");
                if (properties.IsNone) properties = last.InsertOrdered(last.CreateElement(W, "pPr"), WPView.Order);
                properties.RemoveChildren(W, "pPrChange");
                SetPropertyChild(properties, CreatePropertiesChange(properties, "pPrChange", change.Child(W, "pPr"), options), order: null);
            }
            foreach (OfficeXmlNode paragraph in insertedMarks) paragraph.Child(W, "pPr").RemoveChildren(W, "pPrChange");

            foreach (List<OfficeXmlNode> content in contents) {
                foreach (OfficeXmlNode child in content) child.Remove();
            }
            foreach (OfficeXmlNode paragraph in ordered) {
                if (paragraph == last) continue;
                paragraph.Remove();
                last.Parent.InsertBefore(paragraph, last);
            }
            for (int index = 0; index < ordered.Count; index++) {
                foreach (OfficeXmlNode child in contents[index]) ordered[index].Append(child);
            }
        }
    }
}
