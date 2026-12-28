using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Diff;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // Word-level tracked changes inside a matched paragraph: only the words that changed are marked, each keeping the
    // formatting of the run it came from, and formatting-only changes of unchanged words become run property changes.
    public static partial class WordDocumentComparer {
        private static readonly HashSet<string> WordDiffNeutralParagraphChildren = new(StringComparer.Ordinal) {
            "pPr", "bookmarkStart", "bookmarkEnd", "proofErr", "commentRangeStart", "commentRangeEnd", "permStart", "permEnd"
        };

        // Run content that can't be split or moved on its own without changing what it means.
        private static readonly HashSet<string> WordDiffUnsupportedRunChildren = new(StringComparer.Ordinal) {
            "fldChar", "instrText", "delText", "delInstrText", "ruby"
        };

        /// <summary>
        /// Rewrites <paramref name="targetParagraph"/> so accepting every change gives its current content and rejecting
        /// every change gives <paramref name="sourceParagraph"/>'s, marking only the changed words. A field such as a
        /// page number counts as one word. Returns false, leaving the paragraph untouched, when either paragraph holds
        /// content the word diff doesn't split (fields over several paragraphs, hyperlinks, content controls, existing
        /// revisions).
        /// </summary>
        private static bool TryRewriteParagraphWithWordDiff(OfficeXmlNode sourceParagraph, OfficeXmlNode targetParagraph, WordComparisonOptions options) {
            if (!TryReadWordDiffTokens(sourceParagraph, out List<OfficeXmlNode> sourceRuns, out List<WordDiffToken> sourceTokens) ||
                !TryReadWordDiffTokens(targetParagraph, out List<OfficeXmlNode> targetRuns, out List<WordDiffToken> targetTokens)) {
                return false;
            }
            // A whole paragraph of one side keeps its structure.
            if ((sourceTokens.Count == 0 || targetTokens.Count == 0) && sourceTokens.Concat(targetTokens).Any(token => token.Field != null)) return false;

            string[] sourceKeys = sourceTokens.Select(token => token.Key).ToArray();
            string[] targetKeys = targetTokens.Select(token => token.Key).ToArray();
            // A deleted reference whose note the target references elsewhere in the paragraph keeps the target's id for it.
            var pairedNoteIds = new Dictionary<OfficeXmlNode, string>();
            foreach (KeyValuePair<int, int> pair in PairNoteReferenceKeys(sourceKeys, targetKeys)) {
                if (GetNoteId(targetTokens[pair.Value].Element) is long targetId) {
                    pairedNoteIds[sourceTokens[pair.Key].Element] = targetId.ToString(System.Globalization.CultureInfo.InvariantCulture);
                }
            }
            OfficeDiffResult<string> diff = OfficeDiff.Compare(sourceKeys, targetKeys, WordDiffKeyComparer.For(options));

            // Each piece of output is anchored to the target run it replaces; deleted text goes before the next piece of
            // target content, or after the last target run. Like Word, a replacement shows the new words before the old
            // ones, and changes kept apart only by whitespace are shown as one change.
            var pieces = new List<WordDiffPiece>();
            foreach (WordDiffRegion region in GetWordDiffRegions(diff, sourceTokens, targetTokens)) {
                if (region.Equal) {
                    for (int index = 0; index < region.OldLength; index++) {
                        AddPiece(pieces, WordDiffPieceKind.Equal, targetTokens[region.NewStart + index],
                            sourceRun: sourceTokens[region.OldStart + index].Run, targetRun: targetTokens[region.NewStart + index].Run);
                    }
                    continue;
                }
                for (int index = 0; index < region.NewLength; index++) {
                    AddPiece(pieces, WordDiffPieceKind.Inserted, targetTokens[region.NewStart + index], sourceRun: -1, targetRun: targetTokens[region.NewStart + index].Run);
                }
                for (int index = 0; index < region.OldLength; index++) {
                    AddPiece(pieces, WordDiffPieceKind.Deleted, sourceTokens[region.OldStart + index], sourceRun: sourceTokens[region.OldStart + index].Run, targetRun: -1);
                }
            }

            int anchor = targetRuns.Count;
            for (int index = pieces.Count - 1; index >= 0; index--) {
                if (pieces[index].Kind == WordDiffPieceKind.Deleted) pieces[index].Anchor = anchor;
                else anchor = pieces[index].Anchor = pieces[index].TargetRun;
            }

            var revisionDate = options.RevisionDate ?? DateTimeOffset.UtcNow;
            OfficeXmlNode trailingPlace = targetRuns.Count == 0 ? default : targetRuns[targetRuns.Count - 1].NextSibling;
            OfficeXmlNode trailingParent = targetRuns.Count == 0 ? targetParagraph : targetRuns[targetRuns.Count - 1].Parent;
            OfficeXmlNode wrapper = default;
            WordDiffPieceKind wrapperKind = WordDiffPieceKind.Equal;
            int wrapperAnchor = -1;
            foreach (WordDiffPiece piece in pieces) {
                // A deleted picture or reference isn't copied (it names the source part's image, note or comment). An
                // inserted picture or comment reference stays outside the insertion; an inserted note reference is tracked.
                // A deleted reference to a note the target doesn't have is kept, naming a deleted copy of the note.
                bool anchored = IsAnchoredToken(piece.Tokens[0]);
                string? keptNoteId = null;
                if (anchored && piece.Kind == WordDiffPieceKind.Deleted &&
                    !pairedNoteIds.TryGetValue(piece.Tokens[0].Element, out keptNoteId) &&
                    (keptNoteId = RedlineStories.Active?.KeepDeletedNoteReference(piece.Tokens[0].Element, WordPackageView.OwnedPartContaining(sourceParagraph))) == null) {
                    continue;
                }
                anchored = anchored && keptNoteId == null && UntrackedInsertedRunContent.Contains(piece.Tokens[0].Element.LocalName);
                bool replacesRun = piece.Anchor < targetRuns.Count;
                OfficeXmlNode parent = replacesRun ? targetRuns[piece.Anchor].Parent : trailingParent;
                OfficeXmlNode before = replacesRun ? targetRuns[piece.Anchor] : trailingPlace;
                if (piece.Tokens[0].Field is { } field) {
                    if (piece.Kind == WordDiffPieceKind.Equal) {
                        wrapper = default;
                    } else if (wrapper.IsNone || wrapperKind != piece.Kind || wrapperAnchor != piece.Anchor) {
                        StartWrapper(piece, parent, before);
                    }
                    AppendFieldRuns(field, wrapper, targetParagraph, parent, before, piece.Kind);
                    continue;
                }
                OfficeXmlNode run = piece.Kind == WordDiffPieceKind.Deleted
                    ? CreateWordDiffRun(targetParagraph, sourceRuns[piece.SourceRun], piece.Tokens, deleted: true)
                    : CreateWordDiffRun(targetParagraph, targetRuns[piece.TargetRun], piece.Tokens, deleted: false);
                if (keptNoteId != null) run.Child(W, piece.Tokens[0].Element.LocalName).SetAttribute(W, "id", keptNoteId);

                if (piece.Kind == WordDiffPieceKind.Equal || anchored) {
                    wrapper = default;
                    OfficeXmlNode placed = parent.InsertBefore(run, before);
                    if (piece.Kind == WordDiffPieceKind.Equal && options.CompareRunFormatting && options.TrackFormattingFindings) MarkWordDiffFormattingChange(placed, sourceRuns[piece.SourceRun], options);
                    continue;
                }

                if (wrapper.IsNone || wrapperKind != piece.Kind || wrapperAnchor != piece.Anchor) StartWrapper(piece, parent, before);
                InsertRedlineCopy(wrapper, run);
            }

            foreach (OfficeXmlNode run in targetRuns.Concat(targetTokens.Where(token => token.Field != null).SelectMany(token => token.Field!)).Distinct().ToList()) {
                run.RemoveKeepingLeadingMarkup();
            }

            CarryParagraphBookmarks(sourceParagraph, targetParagraph);
            CarryParagraphComments(sourceParagraph, targetParagraph);
            return true;

            void StartWrapper(WordDiffPiece piece, OfficeXmlNode parent, OfficeXmlNode before) {
                wrapper = parent.InsertBefore(targetParagraph.CreateElement(W, piece.Kind == WordDiffPieceKind.Deleted ? "del" : "ins"), before);
                SetRevisionAttributes(wrapper, options.RevisionAuthor, revisionDate);
                wrapperKind = piece.Kind;
                wrapperAnchor = piece.Anchor;
            }
        }

        /// <summary>Copies a field's runs into a revision, or beside the other runs when the field didn't change.</summary>
        private static void AppendFieldRuns(List<OfficeXmlNode> field, OfficeXmlNode wrapper, OfficeXmlNode paragraph, OfficeXmlNode parent, OfficeXmlNode before, WordDiffPieceKind kind) {
            OfficeXmlNode holder = paragraph.CreateElement(W, "p");
            foreach (OfficeXmlNode node in field) holder.Append(ImportWordDiffElement(holder, node));
            if (kind != WordDiffPieceKind.Equal) ExpandSimpleFields(holder);
            foreach (OfficeXmlNode node in holder.Children().ToList()) {
                node.Remove();
                if (kind == WordDiffPieceKind.Equal) {
                    parent.InsertBefore(node, before);
                    continue;
                }
                node.Child(W, "rPr").RemoveChildren(W, "rPrChange");
                OfficeXmlNode run = wrapper.Append(node);
                if (kind != WordDiffPieceKind.Deleted) continue;
                foreach (OfficeXmlNode text in run.Children().ToList()) {
                    if (text.Is(W, "t")) run.InsertBefore(CreateTextElement(run, "delText", text.InnerText), text);
                    else if (text.Is(W, "instrText")) run.InsertBefore(CreateTextElement(run, "delInstrText", text.InnerText), text);
                    else continue;
                    text.Remove();
                }
            }
        }

        /// <summary>
        /// The nodes of the field <paramref name="start"/> opens: one simple field, or the runs from a field's begin mark
        /// to its end mark. None when the field ends elsewhere or holds more than text.
        /// </summary>
        private static List<OfficeXmlNode>? ReadWholeField(OfficeXmlNode start, out string key) {
            var nodes = new List<OfficeXmlNode>();
            key = string.Empty;
            if (start.Is(W, "fldSimple")) {
                if (!start.Children().ToList().All(IsFieldRun) || HasDescendant(start, W, "fldChar")) return null;
                key = FieldKey(start.Attribute(W, "instr") ?? string.Empty, start.InnerText);
                nodes.Add(start);
                return nodes;
            }

            int depth = 0;
            bool instruction = true;
            var text = new System.Text.StringBuilder();
            var result = new System.Text.StringBuilder();
            for (OfficeXmlNode node = start; node.Exists; node = node.NextSibling) {
                if (node.Is(W, "proofErr")) continue;
                if (!IsFieldRun(node)) return null;
                List<OfficeXmlNode> content = node.Children().ToList().Where(child => !child.Is(W, "rPr")).ToList();
                if (nodes.Count == 0 && !IsFieldMark(content.FirstOrDefault(), "begin")) return null;
                nodes.Add(node);
                bool ended = false;
                foreach (OfficeXmlNode child in content) {
                    // Text after the field's end in the same run isn't part of it.
                    if (ended) return null;
                    if (child.Is(W, "instrText") && instruction) text.Append(child.InnerText);
                    if (child.Is(W, "t")) result.Append(child.InnerText);
                    if (IsFieldMark(child, "begin")) depth++;
                    if (IsFieldMark(child, "separate") && depth == 1) instruction = false;
                    if (IsFieldMark(child, "end")) ended = --depth == 0;
                }
                if (!ended) continue;
                key = FieldKey(text.ToString(), result.ToString());
                return nodes;
            }
            return null;

            static bool IsFieldMark(OfficeXmlNode node, string type) => node.Is(W, "fldChar") && node.Attribute(W, "fldCharType") == type;
            // A page number is laid out anew, so only its instruction counts; another field's shown text counts as well.
            static string FieldKey(string instruction, string result) {
                string[] words = instruction.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
                bool pageNumber = words.Length > 0 && words[0].ToUpperInvariant() is "PAGE" or "NUMPAGES" or "SECTIONPAGES" or "SECTION" or "PAGEREF";
                return "field\u001f" + string.Join(" ", words) + (pageNumber ? string.Empty : "\u001f" + result);
            }
            static bool IsFieldRun(OfficeXmlNode node) => node.Is(W, "r") && node.Children().ToList().All(child => child.NamespaceId == W &&
                child.LocalName is "rPr" or "t" or "tab" or "noBreakHyphen" or "fldChar" or "instrText" or "lastRenderedPageBreak");
        }

        /// <summary>
        /// Tracks the change from <paramref name="source"/> to <paramref name="target"/>: changed
        /// words when the word diff can split both, otherwise the whole content of each with its structure.
        /// </summary>
        private static void RewriteChangedParagraph(RedlineParagraphEntry source, RedlineParagraphEntry target, WordComparisonOptions options) {
            if (RestoresTextBoxes(source.Paragraph, target.Paragraph, options)) {
                RewriteParagraphWithTrackedContent(source.Paragraph, target.Paragraph, options, keepPictures: true);
            } else if (!TryRewriteParagraphWithWordDiff(source.Paragraph, target.Paragraph, options)) {
                RewriteParagraphWithTrackedContent(source.Paragraph, target.Paragraph, options);
            }
        }

        // Whether the paragraph lost text boxes the image pass doesn't restore, so its removed content has to keep them.
        private static bool RestoresTextBoxes(OfficeXmlNode source, OfficeXmlNode target, WordComparisonOptions options) =>
            RedlineStories.TracksImages(options) && HasDescendant(source, W, "txbxContent") && !HasImageContent(source) &&
            !HasDescendant(target, W, "txbxContent");

        /// <summary>
        /// Marks every run of an inserted target paragraph as inserted, keeping its formatting, and tracks the paragraph
        /// mark too, so rejecting the change removes the paragraph instead of leaving it empty.
        /// </summary>
        private static void TrackInsertedParagraph(OfficeXmlNode paragraph, string? text, WordComparisonOptions options) {
            TrackInsertedParagraphContent(paragraph, options);
            TrackParagraphMark(TrackedMarkParagraph(paragraph), "ins", options);
        }

        /// <summary>Marks every run of an inserted paragraph as inserted, keeping its formatting; its mark is left as it is.</summary>
        private static void TrackInsertedParagraphContent(OfficeXmlNode paragraph, WordComparisonOptions options) {
            if (!TryRewriteParagraphWithWordDiff(paragraph.CreateElement(W, "p"), paragraph, options)) {
                RewriteParagraphWithTrackedContent(default, paragraph, options);
            }
        }

        /// <summary>
        /// A paragraph holding the runs of a deleted source paragraph as deleted text, with their formatting, and a
        /// deleted paragraph mark, so accepting the change removes the paragraph instead of leaving it empty.
        /// </summary>
        private static OfficeXmlNode CreateDeletedParagraph(OfficeXmlNode context, OfficeXmlNode sourceParagraph, string deletedText, WordComparisonOptions options) {
            OfficeXmlNode paragraph = context.CreateElement(W, "p");
            // The word diff leaves pictures out; a whole deleted paragraph keeps them, as Word's compare does.
            // Only when the caller tracks images: otherwise deleted pictures are left out, as the image pass would leave them.
            bool hasPictures = RedlineStories.TracksImages(options) && HasPictures(sourceParagraph);
            if (sourceParagraph.IsNone || hasPictures || RedlineStories.Active?.Boxes.Restores(sourceParagraph) == true ||
                !TryRewriteParagraphWithWordDiff(sourceParagraph, paragraph, options)) {
                List<OfficeXmlNode> content = sourceParagraph.IsNone
                    ? new List<OfficeXmlNode>()
                    : CreateDeletedContent(sourceParagraph, paragraph, options, options.RevisionDate ?? DateTimeOffset.UtcNow, keepPictures: hasPictures);
                if (content.Count == 0 && deletedText.Length > 0) content.Add(CreateDeletedRun(paragraph, deletedText, options));
                foreach (OfficeXmlNode child in content) paragraph.Append(child);
            }
            TrackParagraphMark(paragraph, "del", options);
            return paragraph;
        }

        /// <summary>True when <paramref name="paragraph"/> holds a picture, chart or embedded object in one of its runs.</summary>
        private static bool HasPictures(OfficeXmlNode paragraph) =>
            paragraph.Exists && paragraph.DescendantElements(excludeUnknownContent: false)
                .Any(element => element.NamespaceId == W && PictureRunContent.Contains(element.LocalName) && element.Parent.Is(W, "r"));

        /// <summary>
        /// Marks an inserted target paragraph as the destination of a move: its runs go in a <c>w:moveTo</c> inside a
        /// named move range, and its mark is tracked as moved.
        /// </summary>
        private static void TrackMovedToParagraph(OfficeXmlNode paragraph, string moveName, WordComparisonOptions options) {
            DateTimeOffset date = options.RevisionDate ?? DateTimeOffset.UtcNow;
            WrapTrackedContent(paragraph, "moveTo", options, date);
            AddMoveRange(paragraph, "moveTo", moveName, options, date);
            TrackParagraphMark(TrackedMarkParagraph(paragraph), "moveTo", options);
        }

        /// <summary>
        /// A paragraph holding a moved source paragraph's content in a <c>w:moveFrom</c> inside a named move range, with
        /// its mark tracked as moved, so accepting the move removes it and rejecting it keeps it.
        /// </summary>
        private static OfficeXmlNode CreateMovedFromParagraph(OfficeXmlNode context, OfficeXmlNode sourceParagraph, string moveName, WordComparisonOptions options) {
            DateTimeOffset date = options.RevisionDate ?? DateTimeOffset.UtcNow;
            OfficeXmlNode paragraph = context.CreateElement(W, "p");
            foreach (OfficeXmlNode child in CreateDeletedContent(sourceParagraph, paragraph, options, date, "moveFrom")) paragraph.Append(child);
            AddMoveRange(paragraph, "moveFrom", moveName, options, date);
            TrackParagraphMark(paragraph, "moveFrom", options);
            return paragraph;
        }

        private static void AddMoveRange(OfficeXmlNode paragraph, string kind, string moveName, WordComparisonOptions options, DateTimeOffset date) {
            OfficeXmlNode start = paragraph.CreateElement(W, kind + "RangeStart");
            SetRevisionAttributes(start, options.RevisionAuthor, date);
            start.SetAttribute(W, "name", moveName);
            OfficeXmlNode end = paragraph.CreateElement(W, kind + "RangeEnd");
            end.SetAttribute(W, "id", start.Attribute(W, "id"));
            OfficeXmlNode first = paragraph.Children().ToList().FirstOrDefault(child => !child.Is(W, "pPr"));
            paragraph.InsertBefore(start, first);
            paragraph.Append(end);
        }

        /// <summary>
        /// The paragraph whose mark records a whole inserted or deleted paragraph. That is its own mark, except for the
        /// last paragraph of a story or cell (one before a table counts as followed), whose mark can't go: Word then tracks the mark of the nearest paragraph
        /// before it that isn't tracked already, so the added or removed paragraph break is the one before it.
        /// </summary>
        private static OfficeXmlNode TrackedMarkParagraph(OfficeXmlNode paragraph) {
            if (paragraph.Parent.IsNone || HasFollowingParagraph(paragraph)) return paragraph;
            for (OfficeXmlNode previous = paragraph.PreviousSibling; previous.Exists; previous = previous.PreviousSibling) {
                if (previous.Is(W, "p")) {
                    OfficeXmlNode mark = previous.Child(W, "pPr").Child(W, "rPr");
                    if (HasParagraphMarkRevision(mark)) continue;
                    // A mark that ends a section stays: resolving the revision there would remove a section break
                    // neither document removed.
                    if (previous.Child(W, "pPr").Child(W, "sectPr").Exists) break;
                    return previous;
                }
                if (!IsParagraphNeighbor(previous)) break;
            }
            return paragraph;
        }

        private static bool HasFollowingParagraph(OfficeXmlNode paragraph) {
            for (OfficeXmlNode next = paragraph.NextSibling; next.Exists; next = next.NextSibling) {
                // A table can follow a tracked mark: accepting or rejecting it removes the paragraph, as Word does.
                if (next.Is(W, "p") || next.Is(W, "tbl")) return true;
                if (!IsParagraphNeighbor(next)) return false;
            }
            return false;
        }

        private static bool IsParagraphNeighbor(OfficeXmlNode node) =>
            node.NamespaceId == W && node.LocalName is "bookmarkStart" or "bookmarkEnd" or "commentRangeStart" or "commentRangeEnd" or
                "permStart" or "permEnd" or "proofErr";

        /// <summary>Moves a deleted paragraph's mark revision to <see cref="TrackedMarkParagraph"/> once the paragraph has its place.</summary>
        private static void PlaceDeletedParagraphMark(OfficeXmlNode paragraph, WordComparisonOptions options) {
            OfficeXmlNode markParagraph = TrackedMarkParagraph(paragraph);
            if (markParagraph == paragraph) return;
            OfficeXmlNode mark = paragraph.Child(W, "pPr").Child(W, "rPr");
            string revisionName = mark.Child(W, "moveFrom").Exists ? "moveFrom" : "del";
            mark.Child(W, revisionName).RemoveKeepingLeadingMarkup();
            TrackParagraphMark(markParagraph, revisionName, options);
        }

        private static bool HasParagraphMarkRevision(OfficeXmlNode markProperties) =>
            markProperties.Child(W, "ins").Exists || markProperties.Child(W, "del").Exists ||
            markProperties.Child(W, "moveFrom").Exists || markProperties.Child(W, "moveTo").Exists;

        private static void TrackParagraphMark(OfficeXmlNode paragraph, string revisionName, WordComparisonOptions options) {
            OfficeXmlNode properties = paragraph.Child(W, "pPr");
            if (properties.IsNone) properties = paragraph.InsertOrdered(paragraph.CreateElement(W, "pPr"), WPView.Order);
            OfficeXmlNode markProperties = properties.Child(W, "rPr");
            if (markProperties.IsNone) markProperties = properties.InsertOrdered(properties.CreateElement(W, "rPr"), WPPrView.Order);
            if (HasParagraphMarkRevision(markProperties)) return;
            OfficeXmlNode revision = markProperties.CreateElement(W, revisionName);
            SetRevisionAttributes(revision, options.RevisionAuthor, options.RevisionDate ?? DateTimeOffset.UtcNow);
            markProperties.InsertBefore(revision, markProperties.FirstChild);
        }

        /// <summary>
        /// How alike two paragraphs' words are: twice the shared words over all words, from 0 to 1. Whitespace is left
        /// out, so two paragraphs don't look alike just for their spaces.
        /// </summary>
        private static double GetWordSimilarity(string? source, string? target) {
            string[] sourceWords = OfficeTextTokenizer.Words(source).Where(token => token.Kind != OfficeTextTokenKind.Whitespace).Select(token => token.Text).ToArray();
            string[] targetWords = OfficeTextTokenizer.Words(target).Where(token => token.Kind != OfficeTextTokenKind.Whitespace).Select(token => token.Text).ToArray();
            if (sourceWords.Length + targetWords.Length == 0) return 0;
            OfficeDiffResult<string> diff = OfficeDiff.Compare(sourceWords, targetWords, StringComparer.Ordinal);
            return 2.0 * diff.EqualCount / (sourceWords.Length + targetWords.Length);
        }

        /// <summary>
        /// The diff as alternating equal and changed regions, a changed region holding the words removed and the words added
        /// at one place. Whitespace alone between two changed regions joins them.
        /// </summary>
        private static List<WordDiffRegion> GetWordDiffRegions(OfficeDiffResult<string> diff, List<WordDiffToken> sourceTokens, List<WordDiffToken> targetTokens) {
            var regions = new List<WordDiffRegion>();
            foreach (OfficeDiffEdit edit in diff.Edits) {
                WordDiffRegion region = edit.Operation switch {
                    OfficeDiffOperation.Delete => new WordDiffRegion(false, edit.OldStart, edit.OldLength, edit.NewStart, 0),
                    OfficeDiffOperation.Insert => new WordDiffRegion(false, edit.OldStart, 0, edit.NewStart, edit.NewLength),
                    _ => new WordDiffRegion(true, edit.OldStart, edit.OldLength, edit.NewStart, edit.OldLength)
                };
                if (region.OldLength == 0 && region.NewLength == 0) continue;
                if (regions.Count > 0 && !region.Equal && !regions[regions.Count - 1].Equal) {
                    regions[regions.Count - 1] = Join(regions[regions.Count - 1], region);
                } else if (regions.Count > 1 && !region.Equal && regions[regions.Count - 1] is { Equal: true } gap &&
                           !regions[regions.Count - 2].Equal && IsWhitespaceOnly(gap)) {
                    regions.RemoveAt(regions.Count - 1);
                    regions[regions.Count - 1] = Join(regions[regions.Count - 1], region);
                } else {
                    regions.Add(region);
                }
            }
            return regions;

            // Two changed regions with what lies between them, which both sides then drop and add again.
            static WordDiffRegion Join(WordDiffRegion first, WordDiffRegion second) =>
                new(false, first.OldStart, second.OldStart + second.OldLength - first.OldStart,
                    first.NewStart, second.NewStart + second.NewLength - first.NewStart);

            bool IsWhitespaceOnly(WordDiffRegion region) {
                for (int index = region.OldStart; index < region.OldStart + region.OldLength; index++) {
                    if (sourceTokens[index].Text is not { } text || !string.IsNullOrWhiteSpace(text)) return false;
                }
                return true;
            }
        }

        private readonly struct WordDiffRegion {
            internal WordDiffRegion(bool equal, int oldStart, int oldLength, int newStart, int newLength) {
                Equal = equal;
                OldStart = oldStart;
                OldLength = oldLength;
                NewStart = newStart;
                NewLength = newLength;
            }

            internal bool Equal { get; }
            internal int OldStart { get; }
            internal int OldLength { get; }
            internal int NewStart { get; }
            internal int NewLength { get; }
        }

        private static void AddPiece(List<WordDiffPiece> pieces, WordDiffPieceKind kind, WordDiffToken token, int sourceRun, int targetRun) {
            WordDiffPiece? last = pieces.Count == 0 ? null : pieces[pieces.Count - 1];
            // Pictures and note or comment references stand alone, so they are never copied along with changed words.
            if (last != null && last.Kind == kind && last.SourceRun == sourceRun && last.TargetRun == targetRun &&
                token.Field == null && last.Tokens[0].Field == null && !IsAnchoredToken(token) && !IsAnchoredToken(last.Tokens[0])) {
                last.Tokens.Add(token);
                return;
            }

            var piece = new WordDiffPiece(kind, sourceRun, targetRun);
            piece.Tokens.Add(token);
            pieces.Add(piece);
        }

        private static bool IsAnchoredToken(WordDiffToken token) =>
            token.Text == null && token.Field == null && AnchoredRunContent.Contains(token.Element.LocalName);

        /// <summary>
        /// Splits a paragraph's runs into words, whitespace, punctuation and single non-text items (tabs, breaks,
        /// pictures), each remembering its run. Paragraphs with other content are not split. A note reference is keyed by
        /// its kind alone: the note's own changes are tracked in the notes part, so a renumbered note or one whose text
        /// changed keeps its reference in place.
        /// </summary>
        /// <summary>
        /// A note reference's key as read: the kind, the note id and the note's text. <see cref="PairNoteReferenceKeys"/>
        /// turns it into the key the diff compares.
        /// </summary>
        private static string NoteReferenceKey(OfficeXmlNode reference) {
            WordPartView? main = WordPackageView.OwnedPartContaining(reference)?.Package.Main;
            if (main == null || GetNoteId(reference) is not long id) return reference.LocalName;
            string idText = id.ToString(System.Globalization.CultureInfo.InvariantCulture);
            bool footnote = reference.LocalName == "footnoteReference";
            OfficeXmlNode root = footnote ? FootnotesRoot(FootnotesPart(main)) : EndnotesRoot(EndnotesPart(main));
            OfficeXmlNode note = default;
            foreach (OfficeXmlNode candidate in root.Children(W, footnote ? "footnote" : "endnote")) {
                if (GetNoteId(candidate) == id) { note = candidate; break; }
            }
            string text = note.Exists ? string.Join("\n", note.DescendantElements(W, "p").Select(GetParagraphText)) : string.Empty;
            return reference.LocalName + NoteKeySeparator + idText + NoteKeySeparator + text;
        }

        /// <summary>
        /// Pairs the note references of two paragraphs before the diff: a source reference goes with the first unpaired
        /// target reference of its kind to the same note, by id and text, then by id (a note whose text changed), then by
        /// text (a renumbered note). Each pair gets one key and every other reference a key of its own, so only a
        /// reference to another note altogether is a replacement, and the keys compare consistently across references.
        /// </summary>
        private static Dictionary<int, int> PairNoteReferenceKeys(string[] source, string[] target) {
            List<int> sourceNotes = Enumerable.Range(0, source.Length).Where(index => TrySplitNoteKey(source[index], out _, out _, out _)).ToList();
            List<int> targetNotes = Enumerable.Range(0, target.Length).Where(index => TrySplitNoteKey(target[index], out _, out _, out _)).ToList();
            var paired = new Dictionary<int, int>();
            if (sourceNotes.Count == 0 && targetNotes.Count == 0) return paired;

            var pairedTargets = new HashSet<int>();
            for (int pass = 0; pass < 3; pass++) {
                foreach (int sourceIndex in sourceNotes) {
                    if (paired.ContainsKey(sourceIndex)) continue;
                    TrySplitNoteKey(source[sourceIndex], out string kind, out string id, out string text);
                    foreach (int targetIndex in targetNotes) {
                        if (pairedTargets.Contains(targetIndex)) continue;
                        TrySplitNoteKey(target[targetIndex], out string targetKind, out string targetId, out string targetText);
                        bool sameId = id == targetId;
                        bool sameText = string.Equals(text, targetText, StringComparison.Ordinal);
                        if (kind != targetKind || !(pass == 0 ? sameId && sameText : pass == 1 ? sameId : sameText)) continue;
                        paired[sourceIndex] = targetIndex;
                        pairedTargets.Add(targetIndex);
                        break;
                    }
                }
            }

            string KindOf(string key) => key.Substring(0, key.IndexOf(NoteKeySeparator, StringComparison.Ordinal));
            int pair = 0;
            foreach (int sourceIndex in sourceNotes) {
                string kind = KindOf(source[sourceIndex]);
                if (paired.TryGetValue(sourceIndex, out int targetIndex)) {
                    string key = kind + NoteKeySeparator + "pair " + pair++;
                    source[sourceIndex] = key;
                    target[targetIndex] = key;
                } else {
                    source[sourceIndex] = kind + NoteKeySeparator + "source " + sourceIndex;
                }
            }
            foreach (int targetIndex in targetNotes) {
                if (!pairedTargets.Contains(targetIndex)) target[targetIndex] = KindOf(target[targetIndex]) + NoteKeySeparator + "target " + targetIndex;
            }
            return paired;
        }

        private static bool TrySplitNoteKey(string key, out string kind, out string id, out string text) {
            kind = id = text = string.Empty;
            int first = key.IndexOf(NoteKeySeparator, StringComparison.Ordinal);
            if (first < 0) return false;
            int second = key.IndexOf(NoteKeySeparator, first + 1, StringComparison.Ordinal);
            if (second < 0) return false;
            kind = key.Substring(0, first);
            id = key.Substring(first + 1, second - first - 1);
            text = key.Substring(second + 1);
            return true;
        }

        /// <summary>
        /// A word split at its underscores, which Word's compare treats as separators: <c>file_137</c> to <c>file_138</c>
        /// changes the number, not the whole word.
        /// </summary>
        private static IEnumerable<string> SplitUnderscores(string word) {
            int start = 0;
            for (int index = 0; index < word.Length; index++) {
                if (word[index] != '_') continue;
                if (index > start) yield return word.Substring(start, index - start);
                yield return "_";
                start = index + 1;
            }
            if (start < word.Length) yield return word.Substring(start);
        }

        private static bool TryReadWordDiffTokens(OfficeXmlNode paragraph, out List<OfficeXmlNode> runs, out List<WordDiffToken> tokens) {
            runs = new List<OfficeXmlNode>();
            tokens = new List<WordDiffToken>();
            OfficeXmlNode fieldEnd = default;
            foreach (OfficeXmlNode child in paragraph.Children()) {
                if (fieldEnd.Exists) {
                    if (child == fieldEnd) fieldEnd = default;
                    continue;
                }
                if (child.NamespaceId == W && WordDiffNeutralParagraphChildren.Contains(child.LocalName)) continue;
                bool simpleField = child.Is(W, "fldSimple");
                if (!child.Is(W, "r") && !simpleField) return false;
                int runIndex = runs.Count;
                runs.Add(child);
                if (simpleField || child.Child(W, "fldChar").Exists) {
                    if (ReadWholeField(child, out string fieldKey) is not { } field) return false;
                    tokens.Add(new WordDiffToken(fieldKey, null, child, runIndex, field));
                    if (field.Count > 1) fieldEnd = field[field.Count - 1];
                    continue;
                }
                foreach (OfficeXmlNode content in child.Children()) {
                    if (content.Is(W, "rPr")) continue;
                    if (content.NamespaceId != W || WordDiffUnsupportedRunChildren.Contains(content.LocalName)) return false;
                    if (content.Is(W, "t")) {
                        foreach (OfficeDiffToken word in OfficeTextTokenizer.Words(content.InnerText)) {
                            foreach (string part in SplitUnderscores(word.Text)) tokens.Add(new WordDiffToken("t\u001f" + part, part, default, runIndex));
                        }
                    } else if (content.LocalName is "footnoteReference" or "endnoteReference") {
                        tokens.Add(new WordDiffToken(NoteReferenceKey(content), null, content, runIndex));
                    } else {
                        tokens.Add(new WordDiffToken(content.LocalName + "\u001f" + GetElementSignature(content), null, content, runIndex));
                    }
                }
            }

            return true;
        }

        /// <summary>A run with the properties and attributes of <paramref name="model"/> holding the tokens, made for the target paragraph.</summary>
        private static OfficeXmlNode CreateWordDiffRun(OfficeXmlNode context, OfficeXmlNode model, List<WordDiffToken> tokens, bool deleted) {
            OfficeXmlNode run = context.CreateElement(W, "r");
            CopyWordDiffAttributes(model, run);
            OfficeXmlNode properties = model.Child(W, "rPr");
            if (!properties.IsNone) {
                OfficeXmlNode copy = run.Append(ImportWordDiffElement(run, properties));
                copy.RemoveChildren(W, "rPrChange");
            }

            var text = new System.Text.StringBuilder();
            foreach (WordDiffToken token in tokens) {
                if (token.Text != null) {
                    text.Append(token.Text);
                    continue;
                }
                FlushText();
                // Keep the paired picture identifiable when its run is split.
                if (!deleted && PictureRunContent.Contains(token.Element.LocalName)) {
                    run.Tree!.MoveWithLeadingMarkup(token.Element.Node, run.Node, OfficeXmlTree.NoNode);
                } else {
                    run.Append(ImportWordDiffElement(run, token.Element));
                }
            }
            FlushText();
            return run;

            void FlushText() {
                if (text.Length == 0) return;
                run.Append(CreateTextElement(run, deleted ? "delText" : "t", text.ToString()));
                text.Clear();
            }
        }

        /// <summary>A detached copy of <paramref name="element"/> in <paramref name="context"/>'s tree, written with that tree's prefixes.</summary>
        private static OfficeXmlNode ImportWordDiffElement(OfficeXmlNode context, OfficeXmlNode element) {
            OfficeXmlTree tree = context.Tree!;
            return new OfficeXmlNode(tree, tree.ImportElement(element.Tree!, element.Node));
        }

        private static void CopyWordDiffAttributes(OfficeXmlNode model, OfficeXmlNode run) {
            foreach (string name in new[] { "rsidR", "rsidRPr", "rsidDel" }) {
                if (model.Attribute(W, name) is { } value) run.SetAttribute(W, name, value);
            }
        }

        /// <summary>Records the source run's properties as the previous ones when unchanged words changed formatting.</summary>
        private static void MarkWordDiffFormattingChange(OfficeXmlNode run, OfficeXmlNode sourceRun, WordComparisonOptions options) {
            OfficeXmlNode properties = run.Child(W, "rPr");
            OfficeXmlNode sourceProperties = sourceRun.Child(W, "rPr");
            RunFormatSignatureRules rules = options.CompareRunStyleIds ? RunFormatSignatureRules.WithStyle : RunFormatSignatureRules.WithoutStyle;
            string targetSignature = properties.IsNone ? string.Empty : GetElementSignature(properties, rules);
            string sourceSignature = sourceProperties.IsNone ? string.Empty : GetElementSignature(sourceProperties, rules);
            if (string.Equals(targetSignature, sourceSignature, StringComparison.Ordinal)) return;

            if (properties.IsNone) {
                properties = run.InsertOrdered(run.CreateElement(W, "rPr"), WRView.Order);
            }
            OfficeXmlNode change = CreatePropertiesChange(properties, "rPrChange", default, options);
            if (!sourceProperties.IsNone) {
                OfficeXmlNode previous = change.Child(W, "rPr");
                foreach (OfficeXmlNode child in sourceProperties.Children().ToList()) {
                    if (child.Is(W, "rPrChange")) continue;
                    previous.Append(ImportWordDiffElement(previous, child));
                }
            }
            SetPropertyChild(properties, change, order: null);
        }

        /// <summary>Token equality under the comparison's case and whitespace options, so the redline marks what the comparison found.</summary>
        private const string NoteKeySeparator = "\u001e";

        private sealed class WordDiffKeyComparer : IEqualityComparer<string> {
            private static readonly WordDiffKeyComparer[] Instances = {
                new(false, false), new(true, false), new(false, true), new(true, true)
            };
            private readonly bool _ignoreCase;
            private readonly bool _ignoreWhitespace;

            private WordDiffKeyComparer(bool ignoreCase, bool ignoreWhitespace) {
                _ignoreCase = ignoreCase;
                _ignoreWhitespace = ignoreWhitespace;
            }

            internal static WordDiffKeyComparer For(WordComparisonOptions options) =>
                Instances[(options.IgnoreCase ? 1 : 0) + (options.IgnoreWhitespace ? 2 : 0)];

            public bool Equals(string? x, string? y) {
                if (string.Equals(x, y, StringComparison.Ordinal)) return true;
                if (x == null || y == null) return false;
                if (_ignoreWhitespace && IsWhitespace(x) && IsWhitespace(y)) return true;
                return _ignoreCase && string.Equals(x, y, StringComparison.OrdinalIgnoreCase);
            }

            public int GetHashCode(string obj) {
                if (_ignoreWhitespace && IsWhitespace(obj)) return 0;
                return _ignoreCase ? StringComparer.OrdinalIgnoreCase.GetHashCode(obj) : StringComparer.Ordinal.GetHashCode(obj);
            }

            private static bool IsWhitespace(string key) {
                if (!key.StartsWith("t\u001f", StringComparison.Ordinal) || key.Length == 2) return false;
                for (int index = 2; index < key.Length; index++) {
                    if (!char.IsWhiteSpace(key[index])) return false;
                }
                return true;
            }
        }

        private enum WordDiffPieceKind {
            Equal,
            Deleted,
            Inserted
        }

        private sealed class WordDiffPiece {
            internal WordDiffPiece(WordDiffPieceKind kind, int sourceRun, int targetRun) {
                Kind = kind;
                SourceRun = sourceRun;
                TargetRun = targetRun;
            }

            internal WordDiffPieceKind Kind { get; }
            internal int SourceRun { get; }
            internal int TargetRun { get; }
            internal int Anchor { get; set; }
            internal List<WordDiffToken> Tokens { get; } = new();
        }

        private readonly struct WordDiffToken {
            internal WordDiffToken(string key, string? text, OfficeXmlNode element, int run, List<OfficeXmlNode>? field = null) {
                Field = field;
                Key = key;
                Text = text;
                Element = element;
                Run = run;
            }

            internal string Key { get; }
            internal string? Text { get; }
            internal OfficeXmlNode Element { get; }
            internal int Run { get; }

            /// <summary>The nodes of a whole field the token stands for.</summary>
            internal List<OfficeXmlNode>? Field { get; }
        }
    }
}
