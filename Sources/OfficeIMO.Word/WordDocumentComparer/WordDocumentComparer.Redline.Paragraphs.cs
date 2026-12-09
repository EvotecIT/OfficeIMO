using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public static partial class WordDocumentComparer {
        private static HashSet<int> ApplyParagraphFindings(
            WordPackageView sourceDocument,
            WordPackageView targetDocument,
            WordComparisonResult result,
            WordComparisonOptions options,
            out IReadOnlyList<RedlineParagraphEntry> sourceParagraphs,
            out IReadOnlyList<RedlineParagraphEntry> targetParagraphs,
            out Dictionary<OfficeXmlNode, OfficeXmlNode> deletedCopies,
            out HashSet<WordComparisonFinding> unrelatedPairs) {
            deletedCopies = new Dictionary<OfficeXmlNode, OfficeXmlNode>();
            sourceParagraphs = GetRedlineParagraphEntries(sourceDocument);
            targetParagraphs = GetRedlineParagraphEntries(targetDocument);
            var rewrittenParagraphs = new HashSet<int>();
            unrelatedPairs = FindUnrelatedParagraphPairs(sourceParagraphs, targetParagraphs, result, options);
            HashSet<WordComparisonFinding> unrelated = unrelatedPairs;
            // Read before any paragraph is rewritten, so where a deleted paragraph goes doesn't depend on the order of the findings.
            DeletedParagraphPlaces? deletedParagraphPlaces = result.Findings.Any(finding =>
                finding.Scope == WordComparisonScope.Paragraph && finding.ChangeKind == WordComparisonChangeKind.Deleted) ||
                unrelated.Count > 0 || sourceParagraphs.Any(IsEmptyBodyParagraph)
                ? new DeletedParagraphPlaces(sourceParagraphs, targetParagraphs, result, unrelated)
                : null;
            PairReplacedParagraphs(sourceParagraphs, targetParagraphs, result, options, deletedParagraphPlaces,
                out Dictionary<int, RedlineParagraphEntry> pairedInsertions, out HashSet<int> pairedDeletions);
            PairMovedParagraphs(sourceParagraphs, targetParagraphs, result, options, deletedParagraphPlaces, pairedInsertions, pairedDeletions,
                out Dictionary<int, string> movedTo, out Dictionary<int, string> movedFrom);

            foreach (WordComparisonFinding finding in result.Findings) {
                if (!ShouldTrackFinding(finding, options) ||
                    finding.Scope != WordComparisonScope.Paragraph ||
                    !IsParagraphTextRedlineFinding(finding) ||
                    !HasTrackedText(finding)) {
                    continue;
                }

                switch (finding.ChangeKind) {
                    case WordComparisonChangeKind.Modified:
                        if (finding.TargetIndex is int modifiedIndex &&
                            modifiedIndex >= 0 &&
                            modifiedIndex < targetParagraphs.Count) {
                            if (IsContentControlParagraph(targetParagraphs[modifiedIndex].Paragraph)) {
                                break;
                            }

                            if (string.Equals(finding.SourceText, finding.TargetText, StringComparison.Ordinal)) {
                                break;
                            }

                            OfficeXmlNode modifiedParagraph = targetParagraphs[modifiedIndex].Paragraph;
                            if (unrelated.Contains(finding) && finding.SourceIndex is int unrelatedSourceIndex) {
                                // Paragraphs that share no words are a new paragraph and a removed one, as in Word's
                                // compare, not one paragraph rewritten word by word.
                                RedlineParagraphEntry unrelatedSource = sourceParagraphs[unrelatedSourceIndex];
                                TrackInsertedParagraph(modifiedParagraph, finding.TargetText, options);
                                OfficeXmlNode removed = InsertDeletedParagraph(targetDocument, targetParagraphs, unrelatedSource,
                                    deletedParagraphPlaces!.Find(unrelatedSource), finding.SourceText!, options);
                                if (!removed.IsNone) deletedCopies[unrelatedSource.Paragraph] = removed;
                            } else if (finding.SourceIndex is int modifiedSourceIndex &&
                                modifiedSourceIndex >= 0 &&
                                modifiedSourceIndex < sourceParagraphs.Count) {
                                RewriteChangedParagraph(sourceParagraphs[modifiedSourceIndex], targetParagraphs[modifiedIndex], options);
                            } else {
                                RewriteParagraphWithTrackedText(modifiedParagraph, finding.SourceText, finding.TargetText, options);
                            }
                            rewrittenParagraphs.Add(modifiedIndex);
                        }

                        break;
                    case WordComparisonChangeKind.Inserted:
                        if (finding.TargetIndex is int insertedIndex &&
                            insertedIndex >= 0 &&
                            insertedIndex < targetParagraphs.Count &&
                            !string.IsNullOrEmpty(finding.TargetText) &&
                            !IsContentControlParagraph(targetParagraphs[insertedIndex].Paragraph)) {
                            OfficeXmlNode insertedParagraph = targetParagraphs[insertedIndex].Paragraph;
                            if (pairedInsertions.TryGetValue(insertedIndex, out RedlineParagraphEntry? replacedParagraph)) {
                                RewriteChangedParagraph(replacedParagraph, targetParagraphs[insertedIndex], options);
                            } else if (movedTo.TryGetValue(insertedIndex, out string? moveName)) {
                                TrackMovedToParagraph(insertedParagraph, moveName, options);
                            } else {
                                TrackInsertedParagraph(insertedParagraph, finding.TargetText, options);
                            }
                            rewrittenParagraphs.Add(insertedIndex);
                        }

                        break;
                    case WordComparisonChangeKind.Deleted:
                        if (finding.SourceIndex is int sourceIndex &&
                            sourceIndex >= 0 &&
                            sourceIndex < sourceParagraphs.Count &&
                            !string.IsNullOrEmpty(finding.SourceText) &&
                            !IsContentControlParagraph(sourceParagraphs[sourceIndex].Paragraph)) {
                            if (pairedDeletions.Contains(sourceIndex)) break;
                            RedlineParagraphEntry sourceEntry = sourceParagraphs[sourceIndex];
                            int targetLocalIndex = deletedParagraphPlaces!.Find(sourceEntry);
                            movedFrom.TryGetValue(sourceIndex, out string? movedFromName);
                            OfficeXmlNode copy = InsertDeletedParagraph(targetDocument, targetParagraphs, sourceEntry, targetLocalIndex, finding.SourceText!, options, movedFromName);
                            if (!copy.IsNone) deletedCopies[sourceEntry.Paragraph] = copy;
                        }

                        break;
                }
            }

            // An empty paragraph has no finding of its own. When nothing in the target stands for it, it goes in as
            // deleted, as Word's compare keeps it: the pages keep their spacing, and a section break it ends stays.
            bool tracksDeletedParagraphs = options.TrackTextFindings && RedlineStories.IncludesScope(options, WordComparisonScope.Paragraph);
            foreach (RedlineParagraphEntry sourceEntry in sourceParagraphs) {
                if (!tracksDeletedParagraphs || deletedParagraphPlaces == null || !IsEmptyBodyParagraph(sourceEntry) ||
                    deletedCopies.ContainsKey(sourceEntry.Paragraph) || deletedParagraphPlaces.Matched(sourceEntry) >= 0) {
                    continue;
                }
                OfficeXmlNode copy = InsertDeletedParagraph(targetDocument, targetParagraphs, sourceEntry, deletedParagraphPlaces.Find(sourceEntry), string.Empty, options);
                if (!copy.IsNone) deletedCopies[sourceEntry.Paragraph] = copy;
            }

            OrderDeletedCopies(sourceParagraphs, deletedCopies);
            ApplyParagraphFormattingFindings(sourceParagraphs, targetParagraphs, result, options,
                new HashSet<(int, int)>(unrelated.Select(finding => (finding.SourceIndex!.Value, finding.TargetIndex!.Value))));
            return rewrittenParagraphs;
        }

        /// <summary>
        /// Puts deleted copies that ended up side by side back in source order. Each went in before the paragraph it
        /// precedes as its finding came up, and findings don't come in source order.
        /// </summary>
        private static void OrderDeletedCopies(IReadOnlyList<RedlineParagraphEntry> sourceParagraphs, Dictionary<OfficeXmlNode, OfficeXmlNode> deletedCopies) {
            if (deletedCopies.Count < 2) return;
            var order = new Dictionary<OfficeXmlNode, int>();
            for (int index = 0; index < sourceParagraphs.Count; index++) {
                if (deletedCopies.TryGetValue(sourceParagraphs[index].Paragraph, out OfficeXmlNode copy) && copy.IsAttached) order[copy] = index;
            }

            var done = new HashSet<OfficeXmlNode>();
            foreach (OfficeXmlNode copy in order.Keys.ToList()) {
                if (done.Contains(copy)) continue;
                OfficeXmlNode first = copy;
                while (first.PreviousSibling is { Exists: true } previous && order.ContainsKey(previous)) first = previous;
                var run = new List<OfficeXmlNode>();
                for (OfficeXmlNode node = first; node.Exists && order.ContainsKey(node); node = node.NextSibling) run.Add(node);
                done.UnionWith(run);
                if (run.Count < 2) continue;
                List<OfficeXmlNode> sorted = run.OrderBy(node => order[node]).ToList();
                if (sorted.SequenceEqual(run)) continue;
                OfficeXmlNode parent = first.Parent;
                OfficeXmlNode after = run[run.Count - 1].NextSibling;
                foreach (OfficeXmlNode node in run) node.Remove();
                foreach (OfficeXmlNode node in sorted) parent.InsertBefore(node, after);
            }
        }

        private static bool IsEmptyBodyParagraph(RedlineParagraphEntry entry) =>
            string.Equals(entry.PartKey, BodyPartKey, StringComparison.Ordinal) && GetParagraphText(entry.Paragraph).Length == 0 &&
            !IsContentControlParagraph(entry.Paragraph) && !HasAncestorW(entry.Paragraph, "txbxContent");

        /// <summary>
        /// The changed paragraphs whose old and new text share no words, so they are shown as a new paragraph and a removed
        /// one. Read before any paragraph is rewritten. The last paragraph of a story or cell stays one edited paragraph: its
        /// mark can't be tracked, so a new paragraph and a removed one there wouldn't give either document back.
        /// </summary>
        private static HashSet<WordComparisonFinding> FindUnrelatedParagraphPairs(
            IReadOnlyList<RedlineParagraphEntry> sourceParagraphs,
            IReadOnlyList<RedlineParagraphEntry> targetParagraphs,
            WordComparisonResult result,
            WordComparisonOptions options) {
            var pairs = new HashSet<WordComparisonFinding>();
            foreach (WordComparisonFinding finding in result.Findings) {
                if (!ShouldTrackFinding(finding, options) || finding.Scope != WordComparisonScope.Paragraph ||
                    finding.ChangeKind != WordComparisonChangeKind.Modified || !IsParagraphTextRedlineFinding(finding) ||
                    finding.SourceIndex is not int sourceIndex || sourceIndex < 0 || sourceIndex >= sourceParagraphs.Count ||
                    finding.TargetIndex is not int targetIndex || targetIndex < 0 || targetIndex >= targetParagraphs.Count ||
                    string.IsNullOrWhiteSpace(finding.SourceText) || string.IsNullOrWhiteSpace(finding.TargetText) ||
                    string.Equals(finding.SourceText, finding.TargetText, StringComparison.Ordinal) ||
                    !string.Equals(sourceParagraphs[sourceIndex].PartKey, targetParagraphs[targetIndex].PartKey, StringComparison.Ordinal) ||
                    IsContentControlParagraph(sourceParagraphs[sourceIndex].Paragraph) ||
                    IsContentControlParagraph(targetParagraphs[targetIndex].Paragraph) ||
                    !HasFollowingParagraph(targetParagraphs[targetIndex].Paragraph) ||
                    GetWordSimilarity(finding.SourceText, finding.TargetText) > 0) {
                    continue;
                }
                pairs.Add(finding);
            }
            return pairs;
        }

        // How alike a deleted and an inserted paragraph must be for the pair to be shown as one edited paragraph.
        private const double ReplacedParagraphSimilarity = 0.5;

        /// <summary>
        /// Pairs deleted source paragraphs with inserted target paragraphs that stand in their place (the inserted
        /// paragraphs right before where the deleted ones go), in order, when their words are alike enough. A pair is
        /// shown as one paragraph with the changed words marked, as Word shows an edited paragraph.
        /// </summary>
        private static void PairReplacedParagraphs(
            IReadOnlyList<RedlineParagraphEntry> sourceParagraphs,
            IReadOnlyList<RedlineParagraphEntry> targetParagraphs,
            WordComparisonResult result,
            WordComparisonOptions options,
            DeletedParagraphPlaces? places,
            out Dictionary<int, RedlineParagraphEntry> pairedInsertions,
            out HashSet<int> pairedDeletions) {
            pairedInsertions = new Dictionary<int, RedlineParagraphEntry>();
            pairedDeletions = new HashSet<int>();
            if (places == null) return;

            var insertions = new Dictionary<int, WordComparisonFinding>();
            var deletionsByGap = new Dictionary<(string PartKey, int Gap), List<(int SourceIndex, WordComparisonFinding Finding)>>();
            var partStarts = new Dictionary<string, int>(StringComparer.Ordinal);
            for (int index = 0; index < targetParagraphs.Count; index++) {
                if (!partStarts.ContainsKey(targetParagraphs[index].PartKey)) partStarts.Add(targetParagraphs[index].PartKey, index);
            }

            foreach (WordComparisonFinding finding in result.Findings) {
                if (!ShouldTrackFinding(finding, options) || finding.Scope != WordComparisonScope.Paragraph ||
                    !IsParagraphTextRedlineFinding(finding) || !HasTrackedText(finding)) {
                    continue;
                }

                if (finding.ChangeKind == WordComparisonChangeKind.Inserted &&
                    finding.TargetIndex is int targetIndex && targetIndex >= 0 && targetIndex < targetParagraphs.Count &&
                    !string.IsNullOrEmpty(finding.TargetText) && !IsContentControlParagraph(targetParagraphs[targetIndex].Paragraph)) {
                    insertions[targetIndex] = finding;
                } else if (finding.ChangeKind == WordComparisonChangeKind.Deleted &&
                           finding.SourceIndex is int sourceIndex && sourceIndex >= 0 && sourceIndex < sourceParagraphs.Count &&
                           !string.IsNullOrEmpty(finding.SourceText) && !IsContentControlParagraph(sourceParagraphs[sourceIndex].Paragraph) &&
                           partStarts.TryGetValue(sourceParagraphs[sourceIndex].PartKey, out int partStart)) {
                    // The gap as a position among all target paragraphs: the deleted paragraph goes before this one.
                    int gap = partStart + places.Find(sourceParagraphs[sourceIndex]);
                    var key = (sourceParagraphs[sourceIndex].PartKey, gap);
                    if (!deletionsByGap.TryGetValue(key, out var deletions)) deletionsByGap.Add(key, deletions = new());
                    deletions.Add((sourceIndex, finding));
                }
            }

            foreach (KeyValuePair<(string PartKey, int Gap), List<(int SourceIndex, WordComparisonFinding Finding)>> gap in deletionsByGap) {
                int first = gap.Key.Gap;
                string partKey = gap.Key.PartKey;
                while (first > 0 && insertions.ContainsKey(first - 1) && !pairedInsertions.ContainsKey(first - 1) &&
                       string.Equals(targetParagraphs[first - 1].PartKey, partKey, StringComparison.Ordinal)) {
                    first--;
                }

                List<(int SourceIndex, WordComparisonFinding Finding)> deletions = gap.Value.OrderBy(deletion => deletion.SourceIndex).ToList();
                for (int offset = 0; offset < deletions.Count && first + offset < gap.Key.Gap; offset++) {
                    int insertedIndex = first + offset;
                    if (GetWordSimilarity(deletions[offset].Finding.SourceText, insertions[insertedIndex].TargetText) < ReplacedParagraphSimilarity) continue;
                    pairedInsertions.Add(insertedIndex, sourceParagraphs[deletions[offset].SourceIndex]);
                    pairedDeletions.Add(deletions[offset].SourceIndex);
                    // An earlier deletion left unpaired goes before this pair, keeping the source order on reject.
                    places.Match(sourceParagraphs[deletions[offset].SourceIndex], targetParagraphs[insertedIndex]);
                }
            }
        }

        /// <summary>
        /// Pairs deleted source paragraphs with inserted target paragraphs of the same text elsewhere in the same story,
        /// in order, so they are written as a tracked move. A paragraph re-inserted right where it was deleted isn't a
        /// move, and neither is one with fewer than <see cref="MovedParagraphMinimumWords"/> words, which could repeat by chance.
        /// </summary>
        private static void PairMovedParagraphs(
            IReadOnlyList<RedlineParagraphEntry> sourceParagraphs,
            IReadOnlyList<RedlineParagraphEntry> targetParagraphs,
            WordComparisonResult result,
            WordComparisonOptions options,
            DeletedParagraphPlaces? places,
            Dictionary<int, RedlineParagraphEntry> pairedInsertions,
            HashSet<int> pairedDeletions,
            out Dictionary<int, string> movedTo,
            out Dictionary<int, string> movedFrom) {
            movedTo = new Dictionary<int, string>();
            movedFrom = new Dictionary<int, string>();
            if (!options.DetectMoves || places == null) return;

            var insertions = new Dictionary<(string PartKey, string Text), Queue<int>>();
            var inserted = new HashSet<int>();
            var deletions = new List<(int SourceIndex, string Text)>();
            foreach (WordComparisonFinding finding in result.Findings) {
                if (!ShouldTrackFinding(finding, options) || finding.Scope != WordComparisonScope.Paragraph ||
                    !IsParagraphTextRedlineFinding(finding) || !HasTrackedText(finding)) {
                    continue;
                }

                if (finding.ChangeKind == WordComparisonChangeKind.Inserted &&
                    finding.TargetIndex is int targetIndex && targetIndex >= 0 && targetIndex < targetParagraphs.Count &&
                    !pairedInsertions.ContainsKey(targetIndex) && !IsContentControlParagraph(targetParagraphs[targetIndex].Paragraph) &&
                    GetMoveText(finding.TargetText, options) is { } targetText) {
                    var key = (targetParagraphs[targetIndex].PartKey, targetText);
                    if (!insertions.TryGetValue(key, out Queue<int>? queue)) insertions.Add(key, queue = new Queue<int>());
                    queue.Enqueue(targetIndex);
                    inserted.Add(targetIndex);
                } else if (finding.ChangeKind == WordComparisonChangeKind.Deleted &&
                           finding.SourceIndex is int sourceIndex && sourceIndex >= 0 && sourceIndex < sourceParagraphs.Count &&
                           !pairedDeletions.Contains(sourceIndex) && !IsContentControlParagraph(sourceParagraphs[sourceIndex].Paragraph) &&
                           GetMoveText(finding.SourceText, options) is { } sourceText) {
                    deletions.Add((sourceIndex, sourceText));
                }
            }

            if (insertions.Count == 0) return;
            var partStarts = new Dictionary<string, int>(StringComparer.Ordinal);
            for (int index = 0; index < targetParagraphs.Count; index++) {
                if (!partStarts.ContainsKey(targetParagraphs[index].PartKey)) partStarts.Add(targetParagraphs[index].PartKey, index);
            }

            foreach ((int sourceIndex, string text) in deletions.OrderBy(deletion => deletion.SourceIndex)) {
                RedlineParagraphEntry source = sourceParagraphs[sourceIndex];
                if (!insertions.TryGetValue((source.PartKey, text), out Queue<int>? queue) || queue.Count == 0 ||
                    !partStarts.TryGetValue(source.PartKey, out int partStart)) {
                    continue;
                }

                // The inserted paragraphs right before the deleted one's place stand where it was: not a move.
                int gap = partStart + places.Find(source);
                int blockStart = gap;
                while (blockStart > partStart && inserted.Contains(blockStart - 1)) blockStart--;
                int targetIndex = queue.Peek();
                if (targetIndex >= blockStart && targetIndex < gap) continue;

                queue.Dequeue();
                string name = "move" + WordHeadersAndFooters.GenerateRevisionId();
                movedTo.Add(targetIndex, name);
                movedFrom.Add(sourceIndex, name);
            }
        }

        private const int MovedParagraphMinimumWords = 2;

        private static string? GetMoveText(string? text, WordComparisonOptions options) {
            string[] words = OfficeIMO.Diff.OfficeTextTokenizer.Words(text)
                .Where(token => token.Kind != OfficeIMO.Diff.OfficeTextTokenKind.Whitespace)
                .Select(token => token.Text)
                .ToArray();
            if (words.Length < MovedParagraphMinimumWords) return null;
            string joined = string.Join(" ", words);
            return options.IgnoreCase ? joined.ToUpperInvariant() : joined;
        }

        private static void ApplyParagraphFormattingFindings(
            IReadOnlyList<RedlineParagraphEntry> sourceParagraphs,
            IReadOnlyList<RedlineParagraphEntry> targetParagraphs,
            WordComparisonResult result,
            WordComparisonOptions options,
            HashSet<(int SourceIndex, int TargetIndex)> unrelatedPairs) {
            foreach (WordComparisonFinding finding in result.Findings) {
                if (!ShouldTrackFinding(finding, options) ||
                    finding.Scope != WordComparisonScope.Paragraph ||
                    !IsParagraphFormattingRedlineFinding(finding) ||
                    finding.ChangeKind != WordComparisonChangeKind.Modified ||
                    finding.TargetIndex is not int targetIndex ||
                    targetIndex < 0 ||
                    targetIndex >= targetParagraphs.Count) {
                    continue;
                }

                int sourceIndex = finding.SourceIndex ?? targetIndex;
                if (sourceIndex < 0 || sourceIndex >= sourceParagraphs.Count || unrelatedPairs.Contains((sourceIndex, targetIndex))) {
                    continue;
                }

                ApplyParagraphFormattingFinding(sourceParagraphs[sourceIndex].Paragraph, targetParagraphs[targetIndex].Paragraph, options);
            }
        }

        private static bool IsParagraphTextRedlineFinding(WordComparisonFinding finding) {
            return string.Equals(finding.Message, "Paragraph text changed.", StringComparison.Ordinal) ||
                   string.Equals(finding.Message, "Paragraph inserted.", StringComparison.Ordinal) ||
                   string.Equals(finding.Message, "Paragraph deleted.", StringComparison.Ordinal);
        }

        private static bool IsParagraphFormattingRedlineFinding(WordComparisonFinding finding) {
            return string.Equals(finding.Message, "Paragraph style id changed.", StringComparison.Ordinal) ||
                   string.Equals(finding.Message, "Paragraph effective formatting changed.", StringComparison.Ordinal);
        }

        private static void ApplyParagraphFormattingFinding(OfficeXmlNode sourceParagraph, OfficeXmlNode targetParagraph, WordComparisonOptions options) {
            OfficeXmlNode properties = targetParagraph.Child(W, "pPr");
            if (properties.IsNone) {
                properties = targetParagraph.InsertOrdered(targetParagraph.CreateElement(W, "pPr"), WPView.Order);
            }

            properties.RemoveChildren(W, "pPrChange");
            SetPropertyChild(properties, CreatePropertiesChange(properties, "pPrChange", sourceParagraph.Child(W, "pPr"), options), order: null);
        }

        private static void ApplyRunFindings(
            IReadOnlyList<RedlineParagraphEntry> sourceParagraphs,
            IReadOnlyList<RedlineParagraphEntry> targetParagraphs,
            WordComparisonResult result,
            WordComparisonOptions options,
            HashSet<int> rewrittenParagraphs) {
            foreach (WordComparisonFinding finding in result.Findings) {
                if (!ShouldTrackFinding(finding, options) ||
                    finding.Scope != WordComparisonScope.Run ||
                    !TryParseParagraphRunLocation(finding.Location, out int paragraphIndex, out int runIndex) ||
                    paragraphIndex < 0 ||
                    paragraphIndex >= targetParagraphs.Count ||
                    rewrittenParagraphs.Contains(paragraphIndex) ||
                    IsContentControlParagraph(targetParagraphs[paragraphIndex].Paragraph)) {
                    continue;
                }

                if (IsFormattingFinding(finding)) {
                    ApplyRunFormattingFinding(sourceParagraphs, targetParagraphs[paragraphIndex].Paragraph, paragraphIndex, runIndex, finding, options);
                    continue;
                }

                // A run's text changed without a paragraph text finding for it: track the paragraph's changed words the
                // same way, against the source paragraph it was matched with.
                OfficeXmlNode targetParagraph = targetParagraphs[paragraphIndex].Paragraph;
                if (TryGetDetailedSourceParagraphIndex(finding, out int sourceParagraphIndex) &&
                    sourceParagraphIndex >= 0 && sourceParagraphIndex < sourceParagraphs.Count) {
                    RewriteChangedParagraph(sourceParagraphs[sourceParagraphIndex], targetParagraphs[paragraphIndex], options);
                    rewrittenParagraphs.Add(paragraphIndex);
                } else {
                    ApplyRunFinding(targetParagraph, runIndex, finding, options);
                }
            }
        }

        private static void ApplyRunFormattingFinding(
            IReadOnlyList<RedlineParagraphEntry> sourceParagraphs,
            OfficeXmlNode targetParagraph,
            int paragraphIndex,
            int runIndex,
            WordComparisonFinding finding,
            WordComparisonOptions options) {
            int sourceParagraphIndex = TryGetDetailedSourceParagraphIndex(finding, out int detailedSourceParagraphIndex)
                ? detailedSourceParagraphIndex
                : FindSourceParagraphIndex(sourceParagraphs, targetParagraph, paragraphIndex);
            if (!string.Equals(finding.Message, "Run formatting changed.", StringComparison.Ordinal) ||
                finding.ChangeKind != WordComparisonChangeKind.Modified ||
                sourceParagraphIndex < 0 ||
                sourceParagraphIndex >= sourceParagraphs.Count) {
                return;
            }

            int sourceRunIndex = finding.SourceIndex ?? runIndex;
            List<OfficeXmlNode> sourceRuns = GetDirectParagraphRuns(sourceParagraphs[sourceParagraphIndex].Paragraph);
            List<OfficeXmlNode> targetRuns = GetDirectParagraphRuns(targetParagraph);
            if (sourceRunIndex < 0 ||
                sourceRunIndex >= sourceRuns.Count ||
                runIndex < 0 ||
                runIndex >= targetRuns.Count) {
                return;
            }

            OfficeXmlNode targetRun = targetRuns[runIndex];
            OfficeXmlNode properties = targetRun.Child(W, "rPr");
            if (properties.IsNone) {
                properties = targetRun.InsertOrdered(targetRun.CreateElement(W, "rPr"), WRView.Order);
            }

            properties.RemoveChildren(W, "rPrChange");
            SetPropertyChild(properties, CreatePropertiesChange(properties, "rPrChange", sourceRuns[sourceRunIndex].Child(W, "rPr"), options), order: null);
        }

        private static bool TryGetDetailedSourceParagraphIndex(WordComparisonFinding finding, out int sourceParagraphIndex) {
            sourceParagraphIndex = -1;
            const string token = "/sourceParagraph[";
            int tokenIndex = finding.DetailedLocation.IndexOf(token, StringComparison.Ordinal);
            if (tokenIndex < 0 || !finding.DetailedLocation.EndsWith("]", StringComparison.Ordinal)) {
                return false;
            }

            int valueStart = tokenIndex + token.Length;
            string value = finding.DetailedLocation.Substring(valueStart, finding.DetailedLocation.Length - valueStart - 1);
            return int.TryParse(value, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out sourceParagraphIndex);
        }

        private static int FindSourceParagraphIndex(IReadOnlyList<RedlineParagraphEntry> sourceParagraphs, OfficeXmlNode targetParagraph, int fallbackIndex) {
            string targetText = GetParagraphText(targetParagraph);
            if (!string.IsNullOrEmpty(targetText)) {
                if (fallbackIndex >= 0 &&
                    fallbackIndex < sourceParagraphs.Count &&
                    string.Equals(GetParagraphText(sourceParagraphs[fallbackIndex].Paragraph), targetText, StringComparison.Ordinal)) {
                    return fallbackIndex;
                }

                for (int index = 0; index < sourceParagraphs.Count; index++) {
                    if (string.Equals(GetParagraphText(sourceParagraphs[index].Paragraph), targetText, StringComparison.Ordinal)) {
                        return index;
                    }
                }
            }

            return fallbackIndex;
        }

        private static List<OfficeXmlNode> GetDirectParagraphRuns(OfficeXmlNode paragraph) {
            return DescendantsW(paragraph, "r")
                .Where(run => AncestorW(run, "p") == paragraph)
                .ToList();
        }

        /// <summary>
        /// A <c>w:rPrChange</c> or <c>w:pPrChange</c> recording <paramref name="sourceProperties"/> as the previous
        /// properties, without their own revision record, made for <paramref name="properties"/> to hold.
        /// </summary>
        private static OfficeXmlNode CreatePropertiesChange(OfficeXmlNode properties, string changeName, OfficeXmlNode sourceProperties, WordComparisonOptions options) {
            OfficeXmlNode change = properties.CreateElement(W, changeName);
            string previousName = changeName == "rPrChange" ? "rPr" : "pPr";
            OfficeXmlNode previousProperties = change.CreateElement(W, previousName);
            if (!sourceProperties.IsNone) {
                OfficeXmlNode clonedProperties = sourceProperties.Clone();
                clonedProperties.RemoveChildren(W, changeName);
                if (changeName == "pPrChange") {
                    // The previous paragraph properties hold no mark formatting or section break: the schema leaves
                    // them out, and the section's header and footer references point into the source package.
                    clonedProperties.RemoveChildren(W, "rPr");
                    clonedProperties.RemoveChildren(W, "sectPr");
                }
                foreach (OfficeXmlNode child in clonedProperties.Children().ToList()) {
                    previousProperties.Append(child.Clone());
                }
            }

            change.Append(previousProperties);
            SetRevisionAttributes(change, options.RevisionAuthor, options.RevisionDate ?? DateTime.Now);
            return change;
        }

        /// <summary>
        /// Puts a property element in place of the existing one with its name, or in schema order when there is none.
        /// A revision record (<c>w:rPrChange</c>, <c>w:pPrChange</c>) comes last in its schema, after extension
        /// properties too, so without an order it is appended.
        /// </summary>
        private static OfficeXmlNode SetPropertyChild(OfficeXmlNode properties, OfficeXmlNode child, OfficeIMO.Core.Internal.OpenXml.OfficeXmlChildOrder? order) {
            OfficeXmlNode existing = properties.Child(child.NamespaceId, child.LocalName);
            if (existing.IsNone) {
                return order == null ? properties.Append(child) : properties.InsertOrdered(child, order);
            }

            OfficeXmlNode inserted = properties.InsertBefore(child, existing);
            existing.Remove();
            return inserted;
        }

        private static List<RedlineParagraphEntry> GetRedlineParagraphEntries(WordPackageView document) {
            var entries = new List<RedlineParagraphEntry>();
            WordPartView? mainPart = document.Main;
            AddRedlineParagraphEntries(entries, BodyPartKey, BodyOf(mainPart), BodyPartOrderBase);

            if (mainPart == null) {
                return entries;
            }

            int headerIndex = 0;
            foreach (KeyValuePair<WordPartView, string> headerPartKey in CreateOrderedHeaderPartKeys(mainPart)) {
                AddRedlineParagraphEntries(entries, headerPartKey.Value, HeaderRoot(headerPartKey.Key), HeaderPartOrderBase + (headerIndex * RelatedPartOrderStride));
                headerIndex++;
            }

            int footerIndex = 0;
            foreach (KeyValuePair<WordPartView, string> footerPartKey in CreateOrderedFooterPartKeys(mainPart)) {
                AddRedlineParagraphEntries(entries, footerPartKey.Value, FooterRoot(footerPartKey.Key), FooterPartOrderBase + (footerIndex * RelatedPartOrderStride));
                footerIndex++;
            }

            List<OfficeXmlNode> footnotes = GetReferencedFootnotes(mainPart);
            for (int footnoteIndex = 0; footnoteIndex < footnotes.Count; footnoteIndex++) {
                string noteId = GetNotePartKeyId(footnotes[footnoteIndex], footnoteIndex);
                AddRedlineParagraphEntries(entries, FootnotePartKeyPrefix + noteId, footnotes[footnoteIndex], FootnotePartOrderBase + (footnoteIndex * RelatedPartOrderStride));
            }

            List<OfficeXmlNode> endnotes = GetReferencedEndnotes(mainPart);
            for (int endnoteIndex = 0; endnoteIndex < endnotes.Count; endnoteIndex++) {
                string noteId = GetNotePartKeyId(endnotes[endnoteIndex], endnoteIndex);
                AddRedlineParagraphEntries(entries, EndnotePartKeyPrefix + noteId, endnotes[endnoteIndex], EndnotePartOrderBase + (endnoteIndex * RelatedPartOrderStride));
            }

            return entries;
        }

        private static void AddRedlineParagraphEntries(List<RedlineParagraphEntry> entries, string partKey, OfficeXmlNode container, int orderBase) {
            if (container.IsNone) {
                return;
            }

            int localIndex = 0;
            foreach (OrderedElement ordered in EnumerateDescendantsWithOrder(container, orderBase)) {
                OfficeXmlNode paragraph = ordered.Element;
                if (!paragraph.Is(W, "p") || HasAncestorW(paragraph, "tc")) {
                    continue;
                }

                if (GetParagraphText(paragraph).Length == 0 && HasImageContent(paragraph)) {
                    continue;
                }

                entries.Add(new RedlineParagraphEntry(partKey, container, paragraph, localIndex));
                localIndex++;
            }
        }

        private static bool IsContentControlParagraph(OfficeXmlNode paragraph) {
            return HasAncestorW(paragraph, "sdt") || HasDescendant(paragraph, W, "sdt");
        }

        /// <summary>
        /// Gives a deleted or moved-from paragraph the source paragraph's properties, so rejecting the change restores its
        /// style and numbering. A section break stays (see <see cref="KeepDeletedSectionBreak"/>), a list the target doesn't
        /// define is copied in (see <see cref="CarryNumbering"/>), and earlier property revisions are left out.
        /// </summary>
        private static void CopyDeletedParagraphProperties(WordPackageView targetDocument, OfficeXmlNode paragraph, OfficeXmlNode sourceParagraph) {
            OfficeXmlNode sourceProperties = sourceParagraph.Child(W, "pPr");
            OfficeXmlNode properties = paragraph.Child(W, "pPr");
            if (sourceProperties.IsNone || properties.IsNone) return;

            OfficeXmlNode copy = paragraph.InsertBefore(ImportWordDiffElement(paragraph, sourceProperties), properties);
            copy.RemoveChildren(W, "pPrChange");
            KeepDeletedSectionBreak(copy, sourceParagraph);
            OfficeXmlNode numbering = copy.Child(W, "numPr");
            if (numbering.Exists && numbering.Child(W, "numId").Attribute(W, "val") is { } numId && !CarryNumbering(targetDocument, numId)) {
                numbering.Remove();
            }

            OfficeXmlNode markProperties = copy.Child(W, "rPr");
            if (markProperties.IsNone) markProperties = copy.InsertOrdered(copy.CreateElement(W, "rPr"), WPPrView.Order);
            foreach (string name in new[] { "ins", "del", "moveFrom", "moveTo", "rPrChange" }) markProperties.RemoveChildren(W, name);
            OfficeXmlNode revision = properties.Child(W, "rPr").Children().ToList().FirstOrDefault(child => child.NamespaceId == W && child.LocalName is "del" or "moveFrom");
            if (revision.Exists) markProperties.Tree!.MoveWithLeadingMarkup(revision.Node, markProperties.Node, markProperties.FirstChild.Node);
            properties.Remove();
        }

        /// <summary>
        /// Keeps the section break of a deleted source paragraph on its deleted copy, as Word's compare does, so the pages
        /// keep the source's sections until the change is accepted. Its header and footer references are left out, so the
        /// section uses the previous section's: Word can't open a document whose deleted section break names a header or
        /// footer holding a field such as a page number.
        /// </summary>
        private static void KeepDeletedSectionBreak(OfficeXmlNode properties, OfficeXmlNode sourceParagraph) {
            OfficeXmlNode section = properties.Child(W, "sectPr");
            if (section.IsNone) return;
            if (!sourceParagraph.Parent.Is(W, "body")) {
                section.Remove();
                return;
            }
            foreach (string name in new[] { "sectPrChange", "headerReference", "footerReference" }) section.RemoveChildren(W, name);
        }

        /// <summary>
        /// Word's compare names the headers and footers on the first section break when the sections before the first
        /// one that names its own are deleted section breaks, so every page shows them. A part with a field stays off a
        /// deleted section break, which Word can't open.
        /// </summary>
        private static void ShowRunningStoriesFromFirstSection(WordPackageView target) {
            if (target.Main is not { } mainPart) return;
            List<OfficeXmlNode> sections = GetSections(mainPart);
            if (sections.Count < 2 || !IsDeletedSectionBreak(sections[0])) return;
            foreach (string referenceName in new[] { "headerReference", "footerReference" }) {
                foreach (string type in new[] { "default", "first", "even" }) {
                    OfficeXmlNode reference = default;
                    for (int index = 0; index < sections.Count && !reference.Exists; index++) {
                        reference = sections[index].Children(W, referenceName).ToList()
                            .FirstOrDefault(candidate => (candidate.Attribute(W, "type") ?? "default") == type);
                        if (!reference.Exists && !IsDeletedSectionBreak(sections[index])) break;
                    }
                    if (!reference.Exists || reference.Parent == sections[0] ||
                        reference.Attribute(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.Relationships, "id") is not { Length: > 0 } id ||
                        mainPart.GetPartById(id) is not { } part || HasField(part.Root)) {
                        continue;
                    }
                    OfficeXmlNode copy = reference.Clone(preserveMarkup: true);
                    OfficeXmlNode before = sections[0].FirstChild;
                    while (before.Exists && (before.Is(W, "headerReference") || before.Is(W, "footerReference"))) before = before.NextSibling;
                    sections[0].InsertBefore(copy, before);
                }
            }
        }

        private static bool IsDeletedSectionBreak(OfficeXmlNode section) =>
            section.Parent.Is(W, "pPr") && section.Parent.Child(W, "rPr").Child(W, "del").Exists;

        private static bool HasField(OfficeXmlNode root) =>
            root.DescendantElements(excludeUnknownContent: false).Any(element => element.NamespaceId == W && element.LocalName is "fldSimple" or "fldChar" or "instrText");

        private static bool TargetDefinesNumbering(WordPackageView targetDocument, string numId) {
            OfficeXmlNode root = targetDocument.Main?.FirstPart(WordPackageView.NumberingRelationshipType)?.RootNamed(W, "numbering") ?? default;
            return root.Exists && root.Children().ToList().Any(child => child.Is(W, "num") && child.Attribute(W, "numId") == numId);
        }

        private static OfficeXmlNode InsertDeletedParagraph(WordPackageView targetDocument, IReadOnlyList<RedlineParagraphEntry> targetParagraphs, RedlineParagraphEntry sourceEntry, int targetLocalIndex, string deletedText, WordComparisonOptions options, string? moveName = null) {
            RedlineParagraphEntry? firstTargetPartEntry = targetParagraphs.FirstOrDefault(entry => string.Equals(entry.PartKey, sourceEntry.PartKey, StringComparison.Ordinal));
            // The paragraph is made before its place is known, as before, so revision ids are handed out in the same order.
            OfficeXmlNode context = firstTargetPartEntry?.Container ?? BodyOf(targetDocument.Main);
            if (context.IsNone) {
                context = targetParagraphs.Count > 0 ? targetParagraphs[0].Container : default;
            }

            if (context.IsNone) {
                return default;
            }

            OfficeXmlNode paragraph = moveName == null
                ? CreateDeletedParagraph(context, sourceEntry.Paragraph, deletedText, options)
                : CreateMovedFromParagraph(context, sourceEntry.Paragraph, moveName, options);
            CopyDeletedParagraphProperties(targetDocument, paragraph, sourceEntry.Paragraph);

            List<RedlineParagraphEntry> targetPartEntries = targetParagraphs
                .Where(entry => string.Equals(entry.PartKey, sourceEntry.PartKey, StringComparison.Ordinal))
                .ToList();

            if (targetLocalIndex >= 0 && targetLocalIndex < targetPartEntries.Count) {
                OfficeXmlNode anchor = targetPartEntries[targetLocalIndex].Paragraph;
                return anchor.Parent.InsertBefore(paragraph, anchor);
            }

            OfficeXmlNode targetContainer = firstTargetPartEntry?.Container ?? GetRedlineContainerByPartKey(targetDocument, sourceEntry.PartKey);
            if (!targetContainer.IsNone) {
                AppendRedlineParagraph(targetContainer, paragraph);
                PlaceDeletedParagraphMark(paragraph, options);
                return paragraph;
            }
            return default;
        }

        private static void AppendRedlineParagraph(OfficeXmlNode container, OfficeXmlNode paragraph) {
            if (container.Is(W, "body")) {
                OfficeXmlNode sectionProperties = container.Children(W, "sectPr").Last();
                if (!sectionProperties.IsNone) {
                    container.InsertBefore(paragraph, sectionProperties);
                    return;
                }
            }

            container.Append(paragraph);
        }

        private static bool TryParseParagraphRunLocation(string location, out int paragraphIndex, out int runIndex) {
            paragraphIndex = -1;
            runIndex = -1;
            const string paragraphPrefix = "paragraph[";
            const string runToken = "]/run[";
            if (!location.StartsWith(paragraphPrefix, StringComparison.Ordinal)) {
                return false;
            }

            int runTokenIndex = location.IndexOf(runToken, StringComparison.Ordinal);
            if (runTokenIndex < 0 || !location.EndsWith("]", StringComparison.Ordinal)) {
                return false;
            }

            string paragraphText = location.Substring(paragraphPrefix.Length, runTokenIndex - paragraphPrefix.Length);
            string runText = location.Substring(runTokenIndex + runToken.Length, location.Length - runTokenIndex - runToken.Length - 1);
            return int.TryParse(paragraphText, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out paragraphIndex) &&
                   int.TryParse(runText, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out runIndex);
        }

        /// <summary>
        /// Finds where a deleted source paragraph goes among the target paragraphs of its part: before the target copy of
        /// the nearest following source paragraph, else after the target copy of the nearest preceding one. Paragraph
        /// text is read once per paragraph, so a document with many deleted paragraphs is placed in linear time per
        /// deletion instead of re-reading every paragraph for each one.
        /// </summary>
        /// <summary>
        /// Where each deleted source paragraph goes among the target paragraphs of its story: before the target paragraph
        /// matched with the next source paragraph that has a match, or after the one matched with the previous. Paragraphs
        /// match when the comparison paired them as changed, or when their text is equal in a diff of the story's texts,
        /// so rejecting every change puts each paragraph back in the source's order.
        /// </summary>
        private sealed class DeletedParagraphPlaces {
            private readonly Dictionary<string, PartPlaces> _parts = new(StringComparer.Ordinal);

            internal DeletedParagraphPlaces(IReadOnlyList<RedlineParagraphEntry> sourceParagraphs, IReadOnlyList<RedlineParagraphEntry> targetParagraphs, WordComparisonResult result,
                ISet<WordComparisonFinding> unrelatedPairs) {
                ILookup<string, RedlineParagraphEntry> targetParts = targetParagraphs.ToLookup(entry => entry.PartKey, StringComparer.Ordinal);
                foreach (IGrouping<string, RedlineParagraphEntry> sourcePart in sourceParagraphs.GroupBy(entry => entry.PartKey, StringComparer.Ordinal)) {
                    _parts.Add(sourcePart.Key, new PartPlaces(
                        sourcePart.Select(entry => GetParagraphText(entry.Paragraph)).ToArray(),
                        targetParts[sourcePart.Key].Select(entry => GetParagraphText(entry.Paragraph)).ToArray()));
                }

                // Every finding of an unrelated pair (its text and its formatting) is left out: the two aren't one paragraph.
                var unrelated = new HashSet<(int?, int?)>(unrelatedPairs.Select(finding => (finding.SourceIndex, finding.TargetIndex)));
                foreach (WordComparisonFinding finding in result.Findings) {
                    if (finding.Scope != WordComparisonScope.Paragraph || finding.ChangeKind != WordComparisonChangeKind.Modified ||
                        unrelated.Contains((finding.SourceIndex, finding.TargetIndex)) ||
                        finding.SourceIndex is not int sourceIndex || sourceIndex < 0 || sourceIndex >= sourceParagraphs.Count ||
                        finding.TargetIndex is not int targetIndex || targetIndex < 0 || targetIndex >= targetParagraphs.Count) {
                        continue;
                    }

                    RedlineParagraphEntry source = sourceParagraphs[sourceIndex];
                    RedlineParagraphEntry target = targetParagraphs[targetIndex];
                    if (string.Equals(source.PartKey, target.PartKey, StringComparison.Ordinal) && _parts.TryGetValue(source.PartKey, out PartPlaces? part)) {
                        part.Match(source.LocalIndex, target.LocalIndex);
                    }
                }
            }

            internal void Match(RedlineParagraphEntry sourceEntry, RedlineParagraphEntry targetEntry) {
                if (string.Equals(sourceEntry.PartKey, targetEntry.PartKey, StringComparison.Ordinal) && _parts.TryGetValue(sourceEntry.PartKey, out PartPlaces? part)) {
                    part.Match(sourceEntry.LocalIndex, targetEntry.LocalIndex);
                }
            }

            internal int Find(RedlineParagraphEntry sourceEntry) =>
                _parts.TryGetValue(sourceEntry.PartKey, out PartPlaces? part) ? part.Find(sourceEntry.LocalIndex) : Math.Max(0, sourceEntry.LocalIndex);

            /// <summary>The local index of the target paragraph the source paragraph was matched with, or -1.</summary>
            internal int Matched(RedlineParagraphEntry sourceEntry) =>
                _parts.TryGetValue(sourceEntry.PartKey, out PartPlaces? part) ? part.Matched(sourceEntry.LocalIndex) : -1;

            private sealed class PartPlaces {
                private readonly int[] _matchedTarget;
                private readonly int _targetCount;

                internal PartPlaces(string[] sourceTexts, string[] targetTexts) {
                    _targetCount = targetTexts.Length;
                    _matchedTarget = Enumerable.Repeat(-1, sourceTexts.Length).ToArray();
                    if (sourceTexts.Length == 0 || targetTexts.Length == 0) return;
                    OfficeIMO.Diff.OfficeDiffResult<string> diff = OfficeIMO.Diff.OfficeDiff.Compare(sourceTexts, targetTexts, StringComparer.Ordinal);
                    foreach (OfficeIMO.Diff.OfficeDiffEdit edit in diff.Edits) {
                        if (edit.Operation != OfficeIMO.Diff.OfficeDiffOperation.Equal) continue;
                        for (int offset = 0; offset < edit.OldLength; offset++) _matchedTarget[edit.OldStart + offset] = edit.NewStart + offset;
                    }
                }

                private bool _ordered;

                /// <summary>
                /// Keeps the longest run of matches whose target order follows the source order, so the pairs from the
                /// comparison and those from the text diff never cross.
                /// </summary>
                private void KeepIncreasingMatches() {
                    var tails = new List<int>();
                    var previous = new int[_matchedTarget.Length];
                    for (int index = 0; index < _matchedTarget.Length; index++) {
                        previous[index] = -1;
                        int target = _matchedTarget[index];
                        if (target < 0) continue;
                        int low = 0, high = tails.Count;
                        while (low < high) {
                            int middle = (low + high) / 2;
                            if (_matchedTarget[tails[middle]] < target) low = middle + 1;
                            else high = middle;
                        }
                        if (low > 0) previous[index] = tails[low - 1];
                        if (low == tails.Count) tails.Add(index);
                        else tails[low] = index;
                    }

                    var kept = new HashSet<int>();
                    for (int index = tails.Count == 0 ? -1 : tails[tails.Count - 1]; index >= 0; index = previous[index]) kept.Add(index);
                    for (int index = 0; index < _matchedTarget.Length; index++) {
                        if (!kept.Contains(index)) _matchedTarget[index] = -1;
                    }
                }

                internal void Match(int sourceIndex, int targetIndex) {
                    if (sourceIndex >= 0 && sourceIndex < _matchedTarget.Length && targetIndex >= 0 && targetIndex < _targetCount) {
                        _matchedTarget[sourceIndex] = targetIndex;
                    }
                }

                internal int Matched(int sourceIndex) {
                    if (sourceIndex < 0 || sourceIndex >= _matchedTarget.Length) return -1;
                    if (!_ordered) {
                        KeepIncreasingMatches();
                        _ordered = true;
                    }
                    return _matchedTarget[sourceIndex];
                }

                internal int Find(int sourceIndex) {
                    if (sourceIndex < 0 || sourceIndex >= _matchedTarget.Length || _targetCount == 0) {
                        return Math.Max(0, Math.Min(sourceIndex, _targetCount));
                    }

                    if (!_ordered) {
                        KeepIncreasingMatches();
                        _ordered = true;
                    }

                    for (int index = sourceIndex + 1; index < _matchedTarget.Length; index++) {
                        if (_matchedTarget[index] >= 0) return _matchedTarget[index];
                    }

                    // Nothing after it was matched: it goes at the end of the story, after any new paragraphs there, as
                    // Word's compare shows new content before what it replaced.
                    return _targetCount;
                }
            }
        }

        private sealed class RedlineParagraphEntry {
            internal RedlineParagraphEntry(string partKey, OfficeXmlNode container, OfficeXmlNode paragraph, int localIndex) {
                PartKey = partKey;
                Container = container;
                Paragraph = paragraph;
                LocalIndex = localIndex;
            }

            internal string PartKey { get; }

            internal OfficeXmlNode Container { get; }

            internal OfficeXmlNode Paragraph { get; }

            internal int LocalIndex { get; }
        }
    }
}
