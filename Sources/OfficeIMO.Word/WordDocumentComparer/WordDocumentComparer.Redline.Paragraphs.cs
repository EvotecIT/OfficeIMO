using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public static partial class WordDocumentComparer {
        private static HashSet<int> ApplyParagraphFindings(
            WordPackageView sourceDocument,
            WordPackageView targetDocument,
            WordComparisonResult result,
            WordComparisonOptions options,
            out IReadOnlyList<RedlineParagraphEntry> sourceParagraphs,
            out IReadOnlyList<RedlineParagraphEntry> targetParagraphs) {
            sourceParagraphs = GetRedlineParagraphEntries(sourceDocument);
            targetParagraphs = GetRedlineParagraphEntries(targetDocument);
            var rewrittenParagraphs = new HashSet<int>();
            // Read before any paragraph is rewritten, so where a deleted paragraph goes doesn't depend on the order of the findings.
            DeletedParagraphPlaces? deletedParagraphPlaces = result.Findings.Any(finding =>
                finding.Scope == WordComparisonScope.Paragraph && finding.ChangeKind == WordComparisonChangeKind.Deleted)
                ? new DeletedParagraphPlaces(sourceParagraphs, targetParagraphs)
                : null;
            PairReplacedParagraphs(sourceParagraphs, targetParagraphs, result, options, deletedParagraphPlaces,
                out Dictionary<int, RedlineParagraphEntry> pairedInsertions, out HashSet<int> pairedDeletions);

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
                            bool wordDiff = finding.SourceIndex is int modifiedSourceIndex &&
                                            modifiedSourceIndex >= 0 &&
                                            modifiedSourceIndex < sourceParagraphs.Count &&
                                            TryRewriteParagraphWithWordDiff(sourceParagraphs[modifiedSourceIndex].Paragraph, modifiedParagraph, options);
                            if (!wordDiff) {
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
                                if (!TryRewriteParagraphWithWordDiff(replacedParagraph.Paragraph, insertedParagraph, options)) {
                                    RewriteParagraphWithTrackedText(insertedParagraph, GetParagraphText(replacedParagraph.Paragraph), finding.TargetText, options);
                                }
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
                            InsertDeletedParagraph(targetDocument, targetParagraphs, sourceEntry, targetLocalIndex, finding.SourceText!, options);
                        }

                        break;
                }
            }

            ApplyParagraphFormattingFindings(sourceParagraphs, targetParagraphs, result, options);
            return rewrittenParagraphs;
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
                }
            }
        }

        private static void ApplyParagraphFormattingFindings(
            IReadOnlyList<RedlineParagraphEntry> sourceParagraphs,
            IReadOnlyList<RedlineParagraphEntry> targetParagraphs,
            WordComparisonResult result,
            WordComparisonOptions options) {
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
                if (sourceIndex < 0 || sourceIndex >= sourceParagraphs.Count) {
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
                } else {
                    ApplyRunFinding(targetParagraphs[paragraphIndex].Paragraph, runIndex, finding, options);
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
                foreach (OfficeXmlNode child in clonedProperties.Children().ToList()) {
                    previousProperties.Append(child.Clone());
                }
            }

            change.Append(previousProperties);
            SetRevisionAttributes(change, options.RevisionAuthor, options.RevisionDate ?? DateTime.Now);
            return change;
        }

        /// <summary>
        /// Puts a property element in place of the existing one with its name, or in schema order, as a typed SDK property
        /// does. A revision record (<c>w:rPrChange</c>, <c>w:pPrChange</c>) comes last in its schema, after extension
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

        private static void InsertDeletedParagraph(WordPackageView targetDocument, IReadOnlyList<RedlineParagraphEntry> targetParagraphs, RedlineParagraphEntry sourceEntry, int targetLocalIndex, string deletedText, WordComparisonOptions options) {
            RedlineParagraphEntry? firstTargetPartEntry = targetParagraphs.FirstOrDefault(entry => string.Equals(entry.PartKey, sourceEntry.PartKey, StringComparison.Ordinal));
            // The paragraph is made before its place is known, as before, so revision ids are handed out in the same order.
            OfficeXmlNode context = firstTargetPartEntry?.Container ?? BodyOf(targetDocument.Main);
            if (context.IsNone) {
                context = targetParagraphs.Count > 0 ? targetParagraphs[0].Container : default;
            }

            if (context.IsNone) {
                return;
            }

            OfficeXmlNode paragraph = CreateDeletedParagraph(context, sourceEntry.Paragraph, deletedText, options);

            List<RedlineParagraphEntry> targetPartEntries = targetParagraphs
                .Where(entry => string.Equals(entry.PartKey, sourceEntry.PartKey, StringComparison.Ordinal))
                .ToList();

            if (targetLocalIndex >= 0 && targetLocalIndex < targetPartEntries.Count) {
                OfficeXmlNode anchor = targetPartEntries[targetLocalIndex].Paragraph;
                anchor.Parent.InsertBefore(paragraph, anchor);
                return;
            }

            OfficeXmlNode targetContainer = firstTargetPartEntry?.Container ?? GetRedlineContainerByPartKey(targetDocument, sourceEntry.PartKey);
            if (!targetContainer.IsNone) {
                AppendRedlineParagraph(targetContainer, paragraph);
                PlaceDeletedParagraphMark(paragraph, options);
            }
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
        private sealed class DeletedParagraphPlaces {
            private readonly Dictionary<string, PartPlaces> _parts = new(StringComparer.Ordinal);

            internal DeletedParagraphPlaces(IReadOnlyList<RedlineParagraphEntry> sourceParagraphs, IReadOnlyList<RedlineParagraphEntry> targetParagraphs) {
                ILookup<string, string> targetTexts = targetParagraphs.ToLookup(entry => entry.PartKey, entry => GetParagraphText(entry.Paragraph), StringComparer.Ordinal);
                foreach (IGrouping<string, RedlineParagraphEntry> sourcePart in sourceParagraphs.GroupBy(entry => entry.PartKey, StringComparer.Ordinal)) {
                    _parts.Add(sourcePart.Key, new PartPlaces(
                        sourcePart.Select(entry => GetParagraphText(entry.Paragraph)).ToArray(),
                        targetTexts[sourcePart.Key].ToArray()));
                }
            }

            internal int Find(RedlineParagraphEntry sourceEntry) =>
                _parts.TryGetValue(sourceEntry.PartKey, out PartPlaces? part) ? part.Find(sourceEntry.LocalIndex) : Math.Max(0, sourceEntry.LocalIndex);

            private sealed class PartPlaces {
                private readonly string[] _sourceTexts;
                private readonly int _targetCount;
                private readonly Dictionary<string, int> _firstTarget = new(StringComparer.Ordinal);
                private readonly Dictionary<string, int> _lastTarget = new(StringComparer.Ordinal);

                internal PartPlaces(string[] sourceTexts, string[] targetTexts) {
                    _sourceTexts = sourceTexts;
                    _targetCount = targetTexts.Length;
                    for (int index = 0; index < targetTexts.Length; index++) {
                        if (!_firstTarget.ContainsKey(targetTexts[index])) _firstTarget.Add(targetTexts[index], index);
                        _lastTarget[targetTexts[index]] = index;
                    }
                }

                internal int Find(int sourceIndex) {
                    if (sourceIndex < 0 || sourceIndex >= _sourceTexts.Length || _targetCount == 0) {
                        return Math.Max(0, Math.Min(sourceIndex, _targetCount));
                    }

                    for (int index = sourceIndex + 1; index < _sourceTexts.Length; index++) {
                        if (_sourceTexts[index].Length != 0 && _firstTarget.TryGetValue(_sourceTexts[index], out int target)) return target;
                    }

                    for (int index = sourceIndex - 1; index >= 0; index--) {
                        if (_sourceTexts[index].Length != 0 && _lastTarget.TryGetValue(_sourceTexts[index], out int target)) return target + 1;
                    }

                    return Math.Max(0, Math.Min(sourceIndex, _targetCount));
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
