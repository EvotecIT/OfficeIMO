using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Diff;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public static partial class WordDocumentComparer {
        /// <summary>
        /// Paragraphs outside any control that the comparison paired with one in a new block control. The control is
        /// inserted with its own text, so the original paragraph is a removed one.
        /// </summary>
        private static HashSet<WordComparisonFinding> FindPairsWithNewControls(WordPackageView target,
            IReadOnlyList<RedlineParagraphEntry> sourceParagraphs, IReadOnlyList<RedlineParagraphEntry> targetParagraphs,
            WordComparisonResult result, WordComparisonOptions options) {
            var pairs = new HashSet<WordComparisonFinding>();
            HashSet<int> inserted = new(result.Findings.Where(finding => finding.Scope == WordComparisonScope.ContentControl &&
                finding.ChangeKind == WordComparisonChangeKind.Inserted && finding.TargetIndex.HasValue && HasTrackedText(finding) &&
                ShouldTrackFinding(finding, options)).Select(finding => finding.TargetIndex!.Value));
            if (inserted.Count == 0) return pairs;
            List<RedlineContentControlEntry> controls = GetRedlineContentControlEntries(target);
            HashSet<OfficeXmlNode> added = new(inserted.Where(index => index < controls.Count).Select(index => controls[index].ContentControl));
            foreach (WordComparisonFinding finding in result.Findings) {
                if (finding.Scope != WordComparisonScope.Paragraph || finding.ChangeKind != WordComparisonChangeKind.Modified ||
                    !ShouldTrackFinding(finding, options) || !IsParagraphTextRedlineFinding(finding) || string.IsNullOrEmpty(finding.SourceText) ||
                    finding.SourceIndex is not int from || from < 0 || from >= sourceParagraphs.Count ||
                    finding.TargetIndex is not int to || to < 0 || to >= targetParagraphs.Count ||
                    IsContentControlParagraph(sourceParagraphs[from].Paragraph) || HasAncestorW(sourceParagraphs[from].Paragraph, "txbxContent")) continue;
                OfficeXmlNode control = AncestorW(targetParagraphs[to].Paragraph, "sdt");
                if (control.Exists && added.Contains(control) && !HasAncestorW(targetParagraphs[to].Paragraph, "txbxContent")) pairs.Add(finding);
            }
            return pairs;
        }

        private static HashSet<int> ApplyParagraphFindings(
            WordPackageView sourceDocument,
            WordPackageView targetDocument,
            WordComparisonResult result,
            WordComparisonOptions options,
            out IReadOnlyList<RedlineParagraphEntry> sourceParagraphs,
            out RedlineParagraphList targetParagraphs,
            out Dictionary<OfficeXmlNode, OfficeXmlNode> deletedCopies,
            out HashSet<WordComparisonFinding> unrelatedPairs) {
            deletedCopies = new Dictionary<OfficeXmlNode, OfficeXmlNode>();
            sourceParagraphs = GetRedlineParagraphEntries(sourceDocument);
            targetParagraphs = GetRedlineParagraphEntries(targetDocument);
            targetParagraphs.KeepEndProperties();
            var rewrittenParagraphs = new HashSet<int>();
            var trackedTextBoxNodes = new HashSet<OfficeXmlNode>();
            var gaps = new ParagraphGapSimilarity(result, sourceDocument, targetDocument, sourceParagraphs, targetParagraphs);
            unrelatedPairs = FindUnrelatedParagraphPairs(sourceParagraphs, targetParagraphs, result, options, gaps);
            HashSet<WordComparisonFinding> unrelated = unrelatedPairs;
            HashSet<WordComparisonFinding> pairedWithNewControls = FindPairsWithNewControls(targetDocument, sourceParagraphs, targetParagraphs, result, options);
            unrelated.UnionWith(pairedWithNewControls);
            // Read before any paragraph is rewritten, so where a deleted paragraph goes doesn't depend on the order of the findings.
            DeletedParagraphPlaces? deletedParagraphPlaces = result.Findings.Any(finding =>
                finding.Scope == WordComparisonScope.Paragraph && finding.ChangeKind == WordComparisonChangeKind.Deleted) ||
                unrelated.Count > 0 || sourceParagraphs.Any(IsEmptyBodyParagraph) || targetParagraphs.Any(IsEmptyBodyParagraph)
                ? new DeletedParagraphPlaces(sourceParagraphs, targetParagraphs, result, unrelated, PairedBodyTables(sourceDocument, targetDocument, result))
                : null;
            // A kept table between the two paragraphs of a pair would leave the removed text on its wrong side.
            HashSet<WordComparisonFinding> acrossTables = deletedParagraphPlaces == null ? new() : FindPairsAcrossTables(sourceParagraphs, targetParagraphs, result, options, deletedParagraphPlaces);
            if (acrossTables.Any(pair => !unrelated.Contains(pair))) {
                unrelated.UnionWith(acrossTables);
                deletedParagraphPlaces = new DeletedParagraphPlaces(sourceParagraphs, targetParagraphs, result, unrelated, PairedBodyTables(sourceDocument, targetDocument, result));
            }
            RedlineParagraphList targetEntries = targetParagraphs;
            IReadOnlyList<RedlineParagraphEntry> sourceEntries = sourceParagraphs;
            RedlineParagraphEntry? bodyEnd = sourceEntries.LastOrDefault(entry => entry.PartKey == BodyPartKey);
            var bodyReplacements = unrelated.Where(pair => sourceEntries[pair.SourceIndex!.Value].PartKey == BodyPartKey).ToList();
            int? firstReplacement = bodyReplacements.Min(pair => pair.SourceIndex);
            RedlineParagraphEntry? targetEnd = targetEntries.LastOrDefault(entry => entry.PartKey == BodyPartKey);
            bool sectionedText = bodyReplacements.Count > 0 && targetEnd != null && IsSectionedText(targetEnd.Paragraph.Parent);
            bool insertedSections = sectionedText && !sourceEntries.Any(entry => entry.PartKey == BodyPartKey &&
                entry.Paragraph.Child(W, "pPr").Child(W, "sectPr").Exists);
            // Keep a replacement together when inserted sections or a final blank separate
            // the two blocks. An equation paragraph also needs its own deleted copy.
            bool replacedTail = bodyEnd != null && targetEnd != null && IsBodySibling(bodyEnd.Paragraph) &&
                !HasFollowingParagraph(bodyEnd.Paragraph) && firstReplacement.HasValue &&
                (bodyEnd.Paragraph.Child(OfficeXmlNamespaces.Math, "oMathPara").Exists ||
                 (bodyReplacements.Any(pair => sourceEntries[pair.SourceIndex!.Value] == bodyEnd &&
                     targetEntries[pair.TargetIndex!.Value] != targetEnd &&
                     (HasTrailingBlank(targetEnd, bodyEnd) || (bodyReplacements.Count > 1 && sectionedText) ||
                      targetEntries[pair.TargetIndex.Value].Paragraph.DescendantElements(W, "br").Any(br => GetBreakType(br) == "page")))));
            // A new list followed by blank paragraphs has a place for the removed
            // text, even when a floating picture follows the last source text.
            replacedTail |= bodyEnd != null && targetEnd != null && IsBodySibling(bodyEnd.Paragraph) &&
                HasTrailingBlank(targetEnd, bodyEnd) &&
                bodyReplacements.Any(pair => targetEntries[pair.TargetIndex!.Value] == targetEnd) &&
                bodyReplacements.Any(pair => targetEntries[pair.TargetIndex!.Value].Paragraph.Child(W, "pPr").Child(W, "numPr").Exists);
            // The final mark can stay on the last removed paragraph when several paragraphs
            // are replaced together. Pairing the last two would split the inserted text.
            replacedTail |= bodyEnd != null && targetEnd != null && bodyReplacements.Any(pair =>
                sourceEntries[pair.SourceIndex!.Value] == bodyEnd && targetEntries[pair.TargetIndex!.Value] == targetEnd &&
                pair.SourceIndex.Value > 0 && pair.TargetIndex.Value > 0 &&
                deletedParagraphPlaces!.Matched(sourceEntries[pair.SourceIndex.Value - 1]) < 0 &&
                !deletedParagraphPlaces.IsMatched(targetEntries[pair.TargetIndex.Value - 1]));
            bool replacedBlock = firstReplacement is > 0 && bodyEnd != null && IsBodySibling(bodyEnd.Paragraph) &&
                IsEmptyBodyParagraph(bodyEnd) && !HasFollowingParagraph(bodyEnd.Paragraph) &&
                sourceEntries[firstReplacement.Value].Paragraph.PreviousSibling.Is(W, "p") &&
                deletedParagraphPlaces!.Matched(sourceEntries[firstReplacement.Value - 1]) < 0;
            // Whether a removed paragraph has its own place. One that would end the story gives its mark to the story's last
            // paragraph; when that paragraph is new as well, rejecting the changes would leave it behind empty.
            bool HasPlaceBefore(RedlineParagraphEntry sourceEntry) {
                if (deletedParagraphPlaces!.FindTable(sourceEntry).Exists) return true;
                IReadOnlyList<RedlineParagraphEntry> part = targetEntries.Story(sourceEntry.PartKey);
                if (deletedParagraphPlaces.Find(sourceEntry) < part.Count) return true;
                OfficeXmlNode last = part.Count == 0 ? default : part[0].Container.LastChild;
                while (last.Exists && !last.Is(W, "p") && !last.Is(W, "tbl")) last = last.PreviousSibling;
                if (!last.Exists || last.Is(W, "tbl")) return true;
                RedlineParagraphEntry? lastEntry = null;
                for (int index = part.Count - 1; index >= 0 && lastEntry == null; index--) {
                    if (part[index].Paragraph == last) lastEntry = part[index];
                }
                if (lastEntry == null || deletedParagraphPlaces.IsMatched(lastEntry)) return true;
                if (bodyEnd == null || !IsBodySibling(bodyEnd.Paragraph) || !IsBodySibling(sourceEntry.Paragraph) || deletedParagraphPlaces.Matched(bodyEnd) >= 0) return false;
                // The removed text's last mark can end the story, so several new paragraphs go ahead of the removed ones.
                // A single new paragraph shares the first removed one, as in Word's compare.
                return replacedBlock || replacedTail || lastEntry.LocalIndex > 0 && !deletedParagraphPlaces.IsMatched(part[lastEntry.LocalIndex - 1]);
            }
            PairReplacedParagraphs(sourceParagraphs, targetParagraphs, result, options, deletedParagraphPlaces, gaps,
                out Dictionary<int, RedlineParagraphEntry> pairedInsertions, out HashSet<int> pairedDeletions);
            PairMovedParagraphs(sourceParagraphs, targetParagraphs, result, options, deletedParagraphPlaces, pairedInsertions, pairedDeletions,
                out Dictionary<int, string> movedTo, out Dictionary<int, string> movedFrom);

            // A removed block control carries its own paragraphs. A paired
            // paragraph outside it still needs its edited runs marked inserted.
            var controlParagraphs = RestoredControlParagraphs(sourceDocument, targetDocument, result, options);
            var rewrittenDrawingHolders = new Dictionary<OfficeXmlNode, OfficeXmlNode>();
            bool replacedDrawingPage = TrackReplacedDrawingPage(sourceDocument, targetDocument, targetEntries, result, options,
                rewrittenParagraphs, deletedCopies, out var sharedOriginal);
            // Resolve the enclosing paragraph before its captions, even if a
            // caption deletion precedes the replacement in the findings.
            var findings = result.Findings.Where(f => f.Scope == WordComparisonScope.Paragraph)
                .OrderBy(f => f.SourceIndex is int index && index >= 0 && index < sourceEntries.Count &&
                    HasAncestorW(sourceEntries[index].Paragraph, "txbxContent"));
            foreach (WordComparisonFinding finding in findings) {
                if (!ShouldTrackFinding(finding, options) ||
                    !IsParagraphTextRedlineFinding(finding) ||
                    (!HasTrackedText(finding) && (!options.TrackTextFindings || !IsInsertedEquation(finding, targetEntries)))) {
                    continue;
                }

                if (replacedDrawingPage && (IsBodyEntry(targetEntries, finding.TargetIndex) ||
                    IsBodyEntry(sourceEntries, finding.SourceIndex))) continue;

                switch (finding.ChangeKind) {
                    case WordComparisonChangeKind.Modified:
                        if (finding.TargetIndex is int modifiedIndex &&
                            modifiedIndex >= 0 &&
                            modifiedIndex < targetParagraphs.Count) {
                            OfficeXmlNode target = targetParagraphs[modifiedIndex].Paragraph;
                            OfficeXmlNode source = finding.SourceIndex is int original && original >= 0 && original < sourceParagraphs.Count
                                ? sourceParagraphs[original].Paragraph : default;
                            if (pairedWithNewControls.Contains(finding)) {
                                RedlineParagraphEntry removedEntry = sourceParagraphs[finding.SourceIndex!.Value];
                                OfficeXmlNode removedCopy = InsertDeletedParagraph(targetDocument, targetParagraphs, removedEntry,
                                    deletedParagraphPlaces!.Find(removedEntry), finding.SourceText!, options,
                                    beforeTable: deletedParagraphPlaces.FindTable(removedEntry));
                                if (!removedCopy.IsNone) deletedCopies[removedEntry.Paragraph] = removedCopy;
                                break;
                            }
                            if (IsContentControlParagraph(target) &&
                                (!IsNewParagraphHoldingControls(target) || source.IsNone || IsContentControlParagraph(source))) {
                                TrackRunsBesideControl(source, target, options);
                                break;
                            }
                            if ((controlParagraphs.TryGetValue(source, out var container) && target.IsInside(container)) ||
                                CopiedWithTextBox(source, deletedCopies, rewrittenDrawingHolders)) {
                                TrackInsertedParagraph(target, finding.TargetText, options);
                                rewrittenParagraphs.Add(modifiedIndex);
                                break;
                            }
                            // Body text that has nothing to do with the box's caption is new, and the box goes back where it stood.
                            bool unrelatedBox = unrelated.Contains(finding) && BlockContainer(target).Is(W, "body") && HasPlaceBefore(sourceParagraphs[finding.SourceIndex!.Value]);
                            if (!unrelatedBox && TrackReplacedTextBox(source, target, options, trackedTextBoxNodes)) {
                                rewrittenParagraphs.Add(modifiedIndex);
                                break;
                            }

                            if (string.Equals(finding.SourceText, finding.TargetText, StringComparison.Ordinal)) {
                                break;
                            }

                            OfficeXmlNode modifiedParagraph = targetParagraphs[modifiedIndex].Paragraph;
                            bool withoutPlace = false;
                            if (unrelated.Contains(finding) && finding.SourceIndex is int splitSourceIndex && !acrossTables.Contains(finding) &&
                                !HasPlaceBefore(sourceParagraphs[splitSourceIndex])) {
                                // With nothing after it to go before, the removed paragraph would end the story and its mark
                                // would fall on a new paragraph, so the pair stays one paragraph, whose text is replaced.
                                unrelated.Remove(finding);
                                withoutPlace = true;
                                // Earlier deletions must precede the restored text. Empty source paragraphs
                                // have no text to order and must not move a deleted table across the new content.
                                if (!string.IsNullOrEmpty(finding.SourceText) && sourceParagraphs[splitSourceIndex].LocalIndex > 0) {
                                    deletedParagraphPlaces!.Match(sourceParagraphs[splitSourceIndex], targetParagraphs[modifiedIndex]);
                                }
                            }
                            if (unrelated.Contains(finding) && finding.SourceIndex is int unrelatedSourceIndex) {
                                // Paragraphs that share no words are a new paragraph and a removed one, as in Word's
                                // compare, not one paragraph rewritten word by word.
                                RedlineParagraphEntry unrelatedSource = sourceParagraphs[unrelatedSourceIndex];
                                // A paired heading already carries the break before the final replacement.
                                if (replacedBlock && pairedInsertions.Any(pair => pair.Value.PartKey == BodyPartKey) &&
                                    targetEnd?.Paragraph == modifiedParagraph && !HasFollowingParagraph(modifiedParagraph)) {
                                    TrackInsertedParagraphContent(modifiedParagraph, options);
                                } else {
                                    TrackInsertedParagraph(modifiedParagraph, finding.TargetText, options);
                                }
                                OfficeXmlNode removed = InsertDeletedParagraph(targetDocument, targetParagraphs, unrelatedSource,
                                    deletedParagraphPlaces!.Find(unrelatedSource), finding.SourceText!, options,
                                    beforeTable: deletedParagraphPlaces.FindTable(unrelatedSource));
                                if (!removed.IsNone) deletedCopies[unrelatedSource.Paragraph] = removed;
                            } else if (finding.SourceIndex is int modifiedSourceIndex &&
                                modifiedSourceIndex >= 0 &&
                                modifiedSourceIndex < sourceParagraphs.Count) {
                                if (withoutPlace) {
                                    RewriteParagraphWithTrackedContent(source, modifiedParagraph, options, keepPictures: RestoresTextBoxes(source, modifiedParagraph, options));
                                } else {
                                    RewriteChangedParagraph(sourceParagraphs[modifiedSourceIndex], targetParagraphs[modifiedIndex], options);
                                }
                                if (HasDescendant(source, W, "txbxContent")) rewrittenDrawingHolders[source] = modifiedParagraph;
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
                            (!string.IsNullOrEmpty(finding.TargetText) || IsInsertedEquation(finding, targetEntries)) &&
                            (!IsContentControlParagraph(targetParagraphs[insertedIndex].Paragraph) || (IsNewParagraphHoldingControls(targetParagraphs[insertedIndex].Paragraph) && !pairedInsertions.ContainsKey(insertedIndex) && !movedTo.ContainsKey(insertedIndex)))) {
                            OfficeXmlNode insertedParagraph = targetParagraphs[insertedIndex].Paragraph;
                            if (pairedInsertions.TryGetValue(insertedIndex, out RedlineParagraphEntry? replacedParagraph)) {
                                RewriteChangedParagraph(replacedParagraph, targetParagraphs[insertedIndex], options);
                                if (HasDescendant(replacedParagraph.Paragraph, W, "txbxContent")) rewrittenDrawingHolders[replacedParagraph.Paragraph] = insertedParagraph;
                                // A pair has no formatting finding of its own: rejecting gives back the removed paragraph's
                                // properties, under the same policy as formatting findings.
                                if (options.TrackFormattingFindings && RedlineStories.IncludesScope(options, WordComparisonScope.Paragraph) &&
                                    !SameParagraphProperties(replacedParagraph.Paragraph, insertedParagraph, options)) {
                                    ApplyParagraphFormattingFinding(replacedParagraph.Paragraph, insertedParagraph, options);
                                }
                            } else if (movedTo.TryGetValue(insertedIndex, out string? moveName)) {
                                TrackMovedToParagraph(insertedParagraph, moveName, options);
                            } else if (KeepsOriginalShape(BodyOf(sourceDocument.Main), insertedParagraph)) {
                                // The paragraph held the shape alone before, so only the text beside the shape is new.
                                RedlineStories.SplitPictureRuns(insertedParagraph);
                                WrapUntrackedRuns(insertedParagraph, "ins", options, options.RevisionDate ?? DateTimeOffset.UtcNow,
                                    run => AncestorW(run, "p") == insertedParagraph && !HoldsDrawing(run));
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
                            !HasAncestorW(sourceParagraphs[sourceIndex].Paragraph, "sdt")) {
                            if (pairedDeletions.Contains(sourceIndex)) break;
                            RedlineParagraphEntry sourceEntry = sourceParagraphs[sourceIndex];
                            if (CopiedWithTextBox(sourceEntry.Paragraph, deletedCopies, rewrittenDrawingHolders)) break;
                            int targetLocalIndex = deletedParagraphPlaces!.Find(sourceEntry);
                            movedFrom.TryGetValue(sourceIndex, out string? movedFromName);
                            OfficeXmlNode copy = InsertDeletedParagraph(targetDocument, targetParagraphs, sourceEntry, targetLocalIndex, finding.SourceText!, options, movedFromName,
                                deletedParagraphPlaces.FindTable(sourceEntry));
                            if (!copy.IsNone) deletedCopies[sourceEntry.Paragraph] = copy;
                        }

                        break;
                }
            }

            // Equal text on different sides of a kept table and unrelated page breaks have no finding either: they are removed on one side and new on the other.
            foreach ((RedlineParagraphEntry before, RedlineParagraphEntry after) in options.TrackTextFindings && RedlineStories.IncludesScope(options, WordComparisonScope.Paragraph) && deletedParagraphPlaces != null
                ? deletedParagraphPlaces.EqualTextApart(sourceParagraphs, targetParagraphs) : new()) {
                // Body entries precede the other stories, so their local index is absolute.
                int place = after.LocalIndex;
                if (deletedCopies.ContainsKey(before.Paragraph) || rewrittenParagraphs.Contains(place)) continue;
                OfficeXmlNode copy = InsertDeletedParagraph(targetDocument, targetParagraphs, before, deletedParagraphPlaces!.Find(before), GetParagraphText(before.Paragraph), options,
                    beforeTable: deletedParagraphPlaces.FindTable(before));
                if (copy.IsNone) continue;
                deletedCopies[before.Paragraph] = copy;
                TrackInsertedParagraph(after.Paragraph, GetParagraphText(after.Paragraph), options);
                rewrittenParagraphs.Add(place);
            }

            // An empty paragraph has no finding of its own. When nothing in the target stands for it, it goes in as
            // deleted, as Word's compare keeps it: the pages keep their spacing, and a section break it ends stays.
            bool tracksDeletedParagraphs = options.TrackTextFindings && RedlineStories.IncludesScope(options, WordComparisonScope.Paragraph);
            foreach (RedlineParagraphEntry sourceEntry in sourceParagraphs) {
                if (!tracksDeletedParagraphs || deletedParagraphPlaces == null || !IsEmptyBodyParagraph(sourceEntry) ||
                    deletedCopies.ContainsKey(sourceEntry.Paragraph)) continue;

                int match = deletedParagraphPlaces.Matched(sourceEntry);
                if (match >= 0) {
                    // Display equations look like empty paragraphs to the text matcher. Keep
                    // the matched mark and track the equation even when it replaces a blank.
                    // Body entries precede the other stories, so their local index is absolute.
                    var paired = targetEntries[match].Paragraph;
                    if (IsSingleDisplay(sourceEntry.Paragraph, out _) && paired.Children().ToList().All(child => child.Is(W, "pPr"))) {
                        RewriteParagraphWithTrackedContent(sourceEntry.Paragraph, paired, options);
                    } else if (IsSingleDisplay(paired, out var editedDisplay) &&
                        (IsSingleDisplay(sourceEntry.Paragraph, out var originalDisplay)
                            ? !AreComparisonTextEqual(originalDisplay.InnerText, editedDisplay.InnerText, options)
                            : sourceEntry.Paragraph.Children().ToList().All(child => child.Is(W, "pPr")))) {
                        RewriteParagraphWithTrackedContent(sourceEntry.Paragraph, paired, options);
                    }
                    continue;
                }
                OfficeXmlNode copy = InsertDeletedParagraph(targetDocument, targetParagraphs, sourceEntry, deletedParagraphPlaces.Find(sourceEntry), string.Empty, options,
                    beforeTable: deletedParagraphPlaces.FindTable(sourceEntry));
                if (!copy.IsNone) deletedCopies[sourceEntry.Paragraph] = copy;
            }

            // Empty holders are restored after the text findings. A drawing
            // brought back here already contains its deleted captions.
            foreach (var entry in sourceEntries) {
                var paragraph = entry.Paragraph;
                if (deletedCopies.TryGetValue(paragraph, out var copy) && CopiedWithTextBox(paragraph, deletedCopies, rewrittenDrawingHolders)) {
                    copy.Remove();
                    deletedCopies.Remove(paragraph);
                }
            }

            // A new empty paragraph takes an inserted mark. Preserve existing section breaks,
            // but track the new ones when the original body had no internal breaks.
            foreach (RedlineParagraphEntry targetEntry in targetParagraphs) {
                if (replacedDrawingPage || !tracksDeletedParagraphs || deletedParagraphPlaces == null || !IsEmptyBodyParagraph(targetEntry) ||
                    deletedParagraphPlaces.IsMatched(targetEntry) ||
                    (!insertedSections && targetEntry.Paragraph.Child(W, "pPr").Child(W, "sectPr").Exists)) {
                    continue;
                }
                // An inserted final equation already borrowed the preceding paragraph mark.
                if (targetEntry.Paragraph.Child(W, "ins").Child(OfficeXmlNamespaces.Math, "oMathPara").Exists) continue;
                OfficeXmlNode markParagraph = TrackedMarkParagraph(targetEntry.Paragraph);
                if (!insertedSections && markParagraph.Child(W, "pPr").Child(W, "sectPr").Exists) continue;
                if (IsSingleDisplay(targetEntry.Paragraph, out _)) TrackInsertedParagraphContent(targetEntry.Paragraph, options);
                TrackParagraphMark(markParagraph, "ins", options);
            }

            bool endsWithControl = bodyEnd != null && IsNewParagraphHoldingControls(bodyEnd.Paragraph);
            OrderDeletedCopies(sourceParagraphs, deletedCopies, replacedBlock || replacedTail || endsWithControl ? bodyEnd : null, options);
            // The deleted block already supplies the last mark. Leaving the placeholder
            // after a table would restore an extra blank on rejection.
            if (replacedTail && targetEnd != null &&
                deletedCopies.Values.Contains(targetEnd.Paragraph.NextSibling) &&
                IsDeletedPlaceholder(targetEnd.Paragraph)) {
                targetEnd.Paragraph.Remove();
            }
            ApplyParagraphFormattingFindings(sourceParagraphs, targetParagraphs, result, options,
                new HashSet<(int, int)>(unrelated.Select(finding => (finding.SourceIndex!.Value, finding.TargetIndex!.Value))), deletedParagraphPlaces);
            TrackPairedMarkFormatting(sourceParagraphs, targetParagraphs, result, options, gaps, pairedInsertions);
            // A formatting finding can pair the shared paragraph with text inside a
            // drawing. Record the properties of the actual paragraph it replaces.
            if (sharedOriginal.Exists && deletedCopies.TryGetValue(sharedOriginal, out var shared)) {
                if (options.TrackFormattingFindings && SameParagraphProperties(sharedOriginal, shared, options)) {
                    shared.Child(W, "pPr").RemoveChildren(W, "pPrChange");
                } else if (options.TrackFormattingFindings) {
                    ApplyParagraphFormattingFinding(sharedOriginal, shared, options);
                    CarryDeletedParagraphNumbering(targetDocument, shared.Child(W, "pPr").Child(W, "pPrChange").Child(W, "pPr"));
                }
                bool trackMark = options.TrackFormattingFindings && options.CompareEffectiveFormatting;
                var editedMark = MarkProperties(shared);
                if (trackMark) {
                    if (SameProperties(MarkProperties(sharedOriginal), editedMark)) {
                        shared.Child(W, "pPr").Child(W, "rPr").RemoveChildren(W, "rPrChange");
                    } else {
                        ApplyParagraphMarkFormattingChange(sharedOriginal, shared, options);
                    }
                }

                // Accepting the deleted marks joins the paragraphs at the last
                // drawing's mark. It must carry the edited formatting on acceptance.
                var finalOriginal = sharedOriginal.Parent.Children(W, "p").ToList().Last();
                if (finalOriginal != sharedOriginal && deletedCopies.TryGetValue(finalOriginal, out var final) &&
                    !SameProperties(MarkProperties(finalOriginal), editedMark)) {
                    var properties = final.Child(W, "pPr");
                    properties.RemoveChildren(W, "rPr");
                    if (editedMark.Exists) properties.InsertOrdered(editedMark, WPPrView.Order);
                    if (trackMark) ApplyParagraphMarkFormattingChange(finalOriginal, final, options);
                }
            }
            return rewrittenParagraphs;
        }

        /// <summary>
        /// Puts deleted copies that ended up side by side back in source order. Each went in before the paragraph it
        /// precedes as its finding came up, and findings don't come in source order.
        /// </summary>
        private static void OrderDeletedCopies(IReadOnlyList<RedlineParagraphEntry> sourceParagraphs, Dictionary<OfficeXmlNode, OfficeXmlNode> deletedCopies, RedlineParagraphEntry? bodyEnd, WordComparisonOptions options) {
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
                // The untracked final mark belongs at the end even if the copies arrived out of order.
                OfficeXmlNode last = sorted[sorted.Count - 1];
                if (bodyEnd != null && sourceParagraphs[order[last]] == bodyEnd && !HasFollowingParagraph(run[run.Count - 1])) {
                    OfficeXmlNode lastMark = last.Child(W, "pPr").Child(W, "rPr").Child(W, "del");
                    OfficeXmlNode unmarked = sorted.FirstOrDefault(node => !HasParagraphMarkRevision(node.Child(W, "pPr").Child(W, "rPr")));
                    if (lastMark.Exists && unmarked.Exists) {
                        lastMark.Remove();
                        TrackParagraphMark(unmarked, "del", options);
                    }
                }
                OfficeXmlNode parent = first.Parent;
                OfficeXmlNode after = run[run.Count - 1].NextSibling;
                foreach (OfficeXmlNode node in run) node.Remove();
                foreach (OfficeXmlNode node in sorted) parent.InsertBefore(node, after);
            }
        }

        /// <summary>
        /// The body tables the comparison paired, outermost ones only: the source tables it didn't find deleted, in order,
        /// with the target tables it didn't find inserted.
        /// </summary>
        private static List<(OfficeXmlNode Source, OfficeXmlNode Target)> PairedBodyTables(WordPackageView source, WordPackageView target, WordComparisonResult result) {
            List<RedlineTableEntry> sourceTables = GetRedlineTableEntries(source);
            List<RedlineTableEntry> targetTables = GetRedlineTableEntries(target);
            var deleted = new HashSet<int>();
            var inserted = new HashSet<int>();
            foreach (WordComparisonFinding finding in result.Findings) {
                if (finding.Scope != WordComparisonScope.Table || !TryParseTableLocation(finding.Location, out int index)) continue;
                if (finding.ChangeKind == WordComparisonChangeKind.Deleted) deleted.Add(index);
                else if (finding.ChangeKind == WordComparisonChangeKind.Inserted) inserted.Add(index);
            }
            List<RedlineTableEntry> kept = sourceTables.Where((_, index) => !deleted.Contains(index)).ToList();
            List<RedlineTableEntry> matched = targetTables.Where((_, index) => !inserted.Contains(index)).ToList();
            var pairs = new List<(OfficeXmlNode, OfficeXmlNode)>();
            if (kept.Count != matched.Count) return pairs;
            for (int index = 0; index < kept.Count; index++) {
                if (string.Equals(kept[index].PartKey, BodyPartKey, StringComparison.Ordinal) && string.Equals(matched[index].PartKey, BodyPartKey, StringComparison.Ordinal) &&
                    IsBodySibling(kept[index].Table) && IsBodySibling(matched[index].Table)) {
                    pairs.Add((kept[index].Table, matched[index].Table));
                }
            }
            return pairs;
        }

        private static bool IsBodyEntry(IReadOnlyList<RedlineParagraphEntry> entries, int? index) =>
            index is int slot && slot >= 0 && slot < entries.Count && entries[slot].PartKey == BodyPartKey;

        // A form can spread its drawings across several paragraphs after a heading.
        // The last inserted paragraph shares its mark with the first removed paragraph.
        // Copying individual text box paragraphs would flatten the page and lose the fallback drawings.
        private static bool TrackReplacedDrawingPage(WordPackageView source, WordPackageView target,
            IReadOnlyList<RedlineParagraphEntry> targets, WordComparisonResult result, WordComparisonOptions options,
            HashSet<int> rewritten, Dictionary<OfficeXmlNode, OfficeXmlNode> deletedCopies, out OfficeXmlNode sharedOriginal) {
            sharedOriginal = default;
            if (!options.TrackTextFindings || !RedlineStories.TracksImages(options) ||
                !RedlineStories.IncludesScope(options, WordComparisonScope.Paragraph)) return false;
            var body = BodyOf(source.Main);
            var originals = body.Children(W, "p").ToList();
            if (originals.Count == 0 || !HasDescendant(originals[originals.Count - 1], W, "txbxContent") ||
                HasDescendant(body, W, "tbl") || HasDescendant(body, W, "sdt") || HasWrappedParagraphs(body)) return false;
            var edited = BodyOf(target.Main);
            var paragraphs = edited.Children(W, "p").ToList();
            if (paragraphs.Count == 0 || HasWrappedParagraphs(edited) ||
                HasDescendant(edited, W, "txbxContent") || HasDescendant(edited, W, "sdt") ||
                !result.Findings.Any(f => f.Scope == WordComparisonScope.Paragraph && IsBodyEntry(targets, f.TargetIndex) &&
                    IsParagraphTextRedlineFinding(f) && HasTrackedText(f))) return false;

            if (originals.Count == 1) {
                if (GetParagraphText(originals[0]).Length != 0 || !HasImageContent(originals[0])) return false;
            } else {
                // A single trailing shape can be part of an ordinary text edit. Only
                // replace the whole form when the drawings occupy a separate block.
                int firstDrawing = originals.FindIndex(HasImageContent);
                if (firstDrawing < 0 || originals.Count - firstDrawing < 2 || HasFollowingParagraph(paragraphs[paragraphs.Count - 1]) ||
                    originals.Any(p => p.Child(W, "pPr").Child(W, "sectPr").Exists)) return false;
                for (int i = firstDrawing; i < originals.Count; i++) {
                    if (!IsDrawingParagraph(originals[i])) return false;
                }
                if (firstDrawing > 0) {
                    var retained = new HashSet<string>(paragraphs.Select(p => NormalizeComparisonText(GetParagraphText(p), options)), StringComparer.Ordinal);
                    for (int i = 0; i < firstDrawing; i++) {
                        string text = GetParagraphText(originals[i]);
                        if (string.IsNullOrWhiteSpace(text) || retained.Contains(NormalizeComparisonText(text, options))) return false;
                        foreach (var run in originals[i].Children()) {
                            if (run.Is(W, "pPr")) continue;
                            if (!run.Is(W, "r") || run.Children().ToList().Any(child => !child.Is(W, "rPr") && !child.Is(W, "t"))) return false;
                        }
                    }
                }
            }

            // A retained picture already has a place in the edited body. Copying its original
            // paragraph as well would restore the picture twice.
            if (HasImageContent(edited)) {
                var removed = new HashSet<int>(result.Findings.Where(f => f.Scope == WordComparisonScope.Image &&
                    f.ChangeKind is WordComparisonChangeKind.Deleted or WordComparisonChangeKind.Modified).Select(GetSourceImageIndex));
                if (GetRedlineImageEntries(source).Any(image => image.PartKey == BodyPartKey && !removed.Contains(image.Index))) return false;
            }

            var last = paragraphs[paragraphs.Count - 1];
            foreach (var paragraph in paragraphs) {
                TrackInsertedParagraphContent(paragraph, options);
                if (paragraph != last) TrackParagraphMark(paragraph, "ins", options);
            }
            for (int i = 0; i < targets.Count; i++) {
                if (targets[i].PartKey == BodyPartKey) rewritten.Add(i);
            }
            // Keep a final section break at the end of the edited body. Rejecting
            // the inserted mark drops the break, leaving the last drawing in place.
            bool finalSection = originals.Count > 1 && last.Child(W, "pPr").Child(W, "sectPr").Exists;
            int sharedIndex = finalSection ? originals.Count - 1 : 0;
            if (finalSection) TrackParagraphMark(last, "ins", options);
            if (originals.Count > 1) sharedOriginal = originals[sharedIndex];
            foreach (var copy in CreateDeletedContent(originals[sharedIndex], last, options, options.RevisionDate ?? DateTimeOffset.UtcNow, keepPictures: true)) {
                last.Append(copy);
            }
            deletedCopies.Add(originals[sharedIndex], last);
            for (int i = 0; i < originals.Count; i++) {
                if (i == sharedIndex) continue;
                var paragraph = CreateDeletedParagraph(last, originals[i], string.Empty, options);
                CopyDeletedParagraphProperties(target, paragraph, originals[i]);
                if (finalSection) {
                    edited.InsertBefore(paragraph, last);
                } else {
                    AppendRedlineParagraph(edited, paragraph);
                    PlaceDeletedParagraphMark(paragraph, options);
                }
                deletedCopies.Add(originals[i], paragraph);
            }
            return true;

            static bool IsDrawingParagraph(OfficeXmlNode paragraph) {
                if (!HasImageContent(paragraph) || !HasDescendant(paragraph, W, "txbxContent")) return false;
                foreach (var run in paragraph.Children()) {
                    if (run.Is(W, "pPr")) continue;
                    if (!run.Is(W, "r")) return false;
                    foreach (var node in run.Children()) {
                        if (node.Is(W, "rPr") || node.Is(W, "drawing") || node.Is(W, "pict") || node.Is(Mc, "AlternateContent") ||
                            node.Is(W, "br") || node.Is(W, "lastRenderedPageBreak") ||
                            (node.Is(W, "t") && string.IsNullOrWhiteSpace(node.InnerText))) continue;
                        return false;
                    }
                }
                return true;
            }

            // This pass replaces only direct body paragraphs. The table pass handles cells.
            static bool HasWrappedParagraphs(OfficeXmlNode container) =>
                container.Children().ToList().Any(child => !child.Is(W, "p") && !child.Is(W, "tbl") && HasDescendant(child, W, "p"));
        }

        // A deleted paragraph can contain both ordinary text and a drawing. Its
        // copy already holds the text box paragraphs, including the fallback.
        private static bool CopiedWithTextBox(OfficeXmlNode paragraph, Dictionary<OfficeXmlNode, OfficeXmlNode> deletedCopies,
            Dictionary<OfficeXmlNode, OfficeXmlNode> rewrittenDrawingHolders) {
            if (!BlockContainer(paragraph).Is(W, "txbxContent")) return false;
            OfficeXmlNode holder = OutsideTextBoxesOf(paragraph, default);
            if (!deletedCopies.TryGetValue(holder, out var copy) && !rewrittenDrawingHolders.TryGetValue(holder, out copy)) return false;
            string caption = string.Concat(DescendantsW(paragraph, "t").Select(text => text.InnerText));
            return caption.Length != 0 && copy.DescendantElements(W, "txbxContent").Any(box =>
                ChildrenW(box, "p").Any(inner => string.Equals(caption,
                    string.Concat(DescendantsW(inner, "delText").Select(text => text.InnerText)), StringComparison.Ordinal)));
        }

        // A one-paragraph text box compared with body text belongs to its drawing run.
        // Tracking the inner paragraph alone would leave the fallback behind or repeat the text.
        private static bool TrackReplacedTextBox(OfficeXmlNode source, OfficeXmlNode target, WordComparisonOptions options,
            HashSet<OfficeXmlNode> trackedNodes) {
            if (source.IsNone || !RedlineStories.TracksImages(options)) return false;
            OfficeXmlNode sourceHolder = OutsideTextBoxesOf(source, default);
            OfficeXmlNode targetHolder = OutsideTextBoxesOf(target, default);
            if ((sourceHolder == source) == (targetHolder == target)) return false;
            OfficeXmlNode box = BlockContainer(sourceHolder != source ? source : target);
            if (!box.Is(W, "txbxContent") || BlocksIn(box, "p").Take(2).Count() != 1 || BlocksIn(box, "tbl").Any()) return false;
            if (sourceHolder != source && BlockContainer(target).Is(W, "body") && GetParagraphText(sourceHolder).Length == 0) {
                TrackInsertedParagraphContent(target, options);
                // A holder listed as its own paragraph is already copied by the paragraph deletion pass.
                // A run can hold several drawings. Copy just this one, including both representations
                // of alternate content, since the edited document can still contain the others.
                OfficeXmlNode drawing = box;
                while (drawing.Parent.Exists && drawing.Parent != sourceHolder && !drawing.Parent.Is(W, "r")) {
                    drawing = drawing.Parent;
                }
                if (HasImageContent(sourceHolder) && trackedNodes.Add(drawing)) {
                    OfficeXmlNode removed = drawing.Parent.Is(W, "r") ? drawing.Parent : drawing;
                    if (removed != drawing && removed.Children().ToList().Any(child => child != drawing && !child.Is(W, "rPr"))) {
                        OfficeXmlNode run = removed.CreateElement(W, "r");
                        OfficeXmlNode properties = removed.Child(W, "rPr");
                        if (properties.Exists) run.Append(properties.Clone(preserveMarkup: true));
                        run.Append(drawing.Clone(preserveMarkup: true));
                        removed = run;
                    }
                    // A retained box may follow the removed group in the same paragraph.
                    var before = sourceHolder.DescendantElements(W, "txbxContent").SkipWhile(item => item != box).Skip(1).Any(item => !item.IsInside(drawing))
                        ? ChildrenW(target, "r").FirstOrDefault(run => HasDescendant(run, W, "txbxContent")) : default;
                    foreach (OfficeXmlNode copy in CreateDeletedCopies(new[] { removed }, sourceHolder, target, options,
                        options.RevisionDate ?? DateTimeOffset.UtcNow, "del", keepPictures: true)) {
                        if (before.Exists) target.InsertBefore(copy, before);
                        else target.Append(copy);
                        RedlineStories.Active?.Boxes.RestoredDrawings.Add(drawing);
                    }
                }
                return true;
            }
            if (targetHolder != target && BlockContainer(source).Is(W, "body") && GetParagraphText(source).Length == 0 &&
                GetParagraphText(targetHolder).Length == 0 && HasImageContent(targetHolder)) {
                // Track only the inserted shape. Other drawings may share its run.
                OfficeXmlNode run = box.AncestorOrSelf(W, "r");
                if (run.IsNone) return false;
                OfficeXmlNode drawing = TopLevelChild(run, box);
                if (trackedNodes.Add(drawing)) {
                    OfficeXmlNode inserted = IsolateDrawingRun(run, drawing);
                    WrapUntrackedRuns(targetHolder, "ins", options, options.RevisionDate ?? DateTimeOffset.UtcNow, candidate => candidate == inserted);
                }
                return true;
            }
            return false;
        }

        private static OfficeXmlNode IsolateDrawingRun(OfficeXmlNode run, OfficeXmlNode drawing) {
            var content = run.Children().ToList().Where(child => !child.Is(W, "rPr")).ToList();
            if (content.Count == 1) return run;
            OfficeXmlNode properties = run.Child(W, "rPr");
            OfficeXmlNode inserted = default;
            foreach (OfficeXmlNode child in content) {
                OfficeXmlNode part = run.Parent.InsertBefore(run.CreateElement(W, "r"), run);
                if (properties.Exists) part.Append(properties.Clone(preserveMarkup: true));
                run.Tree!.MoveWithLeadingMarkup(child.Node, part.Node, OfficeXmlTree.NoNode);
                if (child == drawing) inserted = part;
            }
            run.Remove();
            return inserted;
        }

        // Equations have no plain paragraph text but their runs still belong to the insertion.
        private static bool IsInsertedEquation(WordComparisonFinding finding, IReadOnlyList<RedlineParagraphEntry> targets) =>
            finding.ChangeKind == WordComparisonChangeKind.Inserted && finding.TargetIndex is int index &&
            index >= 0 && index < targets.Count && HasDescendant(targets[index].Paragraph, OfficeXmlNamespaces.Math, "oMath");

        private static bool IsDeletedPlaceholder(OfficeXmlNode paragraph) {
            OfficeXmlNode properties = paragraph.Child(W, "pPr");
            if (!properties.Child(W, "rPr").Child(W, "del").Exists ||
                !properties.Children().ToList().All(child => child.Is(W, "rPr"))) return false;
            foreach (OfficeXmlNode child in paragraph.Children()) {
                if (child.Is(W, "pPr")) continue;
                if (!child.Is(W, "r") || GetRunText(child).Length != 0 ||
                    !child.Children().ToList().All(node => node.Is(W, "t"))) return false;
            }
            return true;
        }

        private static bool HasTrailingBlank(RedlineParagraphEntry end, RedlineParagraphEntry sourceEnd) {
            OfficeXmlNode last = end.Paragraph;
            if (!IsEmptyBodyParagraph(end)) return false;
            if (last.PreviousSibling.Is(W, "tbl")) {
                return sourceEnd.LocalIndex > 0 &&
                    !last.Parent.Children().ToList().Any(p => p.Child(W, "pPr").Child(W, "sectPr").Exists);
            }
            return last.PreviousSibling.Is(W, "p") && !last.PreviousSibling.FirstChild.Exists && !last.FirstChild.Exists;
        }

        private static bool IsSectionedText(OfficeXmlNode body) {
            if (!body.Is(W, "body")) return false;
            bool sections = false;
            foreach (OfficeXmlNode block in body.Children()) {
                if (block.Is(W, "tbl") || block.Is(W, "sdt")) return false;
                if (block.Child(W, "pPr").Child(W, "sectPr").Exists) sections = true;
            }
            return sections;
        }

        private static bool IsSingleDisplay(OfficeXmlNode paragraph, out OfficeXmlNode display) {
            display = paragraph.Child(OfficeXmlNamespaces.Math, "oMathPara");
            if (display.IsNone || !BlockContainer(paragraph).Is(W, "body")) return false;
            foreach (var child in paragraph.Children()) {
                if (child != display && !child.Is(W, "pPr")) return false;
            }
            return true;
        }

        private static bool IsEmptyBodyParagraph(RedlineParagraphEntry entry) =>
            string.Equals(entry.PartKey, BodyPartKey, StringComparison.Ordinal) && GetParagraphText(entry.Paragraph).Length == 0 &&
            !IsContentControlParagraph(entry.Paragraph) && !HasAncestorW(entry.Paragraph, "txbxContent");

        /// <summary>
        /// The changed paragraphs whose old and new text share few words, so they are shown as a new paragraph and a removed
        /// one. Read before any paragraph is rewritten. A paired final paragraph normally stays together because its mark
        /// cannot be tracked. When a whole block is replaced, the last removed paragraph can keep that final mark.
        /// </summary>
        private static HashSet<WordComparisonFinding> FindUnrelatedParagraphPairs(
            IReadOnlyList<RedlineParagraphEntry> sourceParagraphs,
            IReadOnlyList<RedlineParagraphEntry> targetParagraphs,
            WordComparisonResult result,
            WordComparisonOptions options,
            ParagraphGapSimilarity gaps) {
            var pairs = new HashSet<WordComparisonFinding>();
            WordComparisonFinding? lastPair = null;
            foreach (WordComparisonFinding finding in result.Findings) {
                if (!ShouldTrackFinding(finding, options) || finding.Scope != WordComparisonScope.Paragraph ||
                    finding.ChangeKind != WordComparisonChangeKind.Modified || !IsParagraphTextRedlineFinding(finding) ||
                    finding.SourceIndex is not int sourceIndex || sourceIndex < 0 || sourceIndex >= sourceParagraphs.Count ||
                    finding.TargetIndex is not int targetIndex || targetIndex < 0 || targetIndex >= targetParagraphs.Count ||
                    // An empty paragraph that text fills, or text that leaves its paragraph empty, is a new paragraph and a
                    // removed one too, as in Word's compare.
                    (string.IsNullOrWhiteSpace(finding.SourceText) && string.IsNullOrWhiteSpace(finding.TargetText)) ||
                    string.Equals(finding.SourceText, finding.TargetText, StringComparison.Ordinal) ||
                    !string.Equals(sourceParagraphs[sourceIndex].PartKey, targetParagraphs[targetIndex].PartKey, StringComparison.Ordinal) ||
                    IsContentControlParagraph(sourceParagraphs[sourceIndex].Paragraph) ||
                    HasAncestorW(targetParagraphs[targetIndex].Paragraph, "sdt") ||
                    (string.IsNullOrEmpty(finding.SourceText) && IsNewParagraphHoldingControls(targetParagraphs[targetIndex].Paragraph) &&
                     !HasDescendant(sourceParagraphs[sourceIndex].Paragraph, OfficeXmlNamespaces.Math, "oMath")) ||
                    // A picture both paragraphs hold stays where it is, in one edited paragraph: it isn't part of the text
                    // that changed. So does a picture that a paragraph without text gets, or that is all that stays of a
                    // paragraph. A picture that only one of
                    // two paragraphs of text holds comes and goes with its paragraph.
                    (HasPicture(sourceParagraphs[sourceIndex].Paragraph) && HasPicture(targetParagraphs[targetIndex].Paragraph)) ||
                    (HasPicture(sourceParagraphs[sourceIndex].Paragraph) && string.IsNullOrWhiteSpace(finding.TargetText)) ||
                    (HasPicture(targetParagraphs[targetIndex].Paragraph) &&
                     (string.IsNullOrWhiteSpace(finding.SourceText) || string.IsNullOrWhiteSpace(finding.TargetText))) ||
                    gaps.PairsParagraphs(sourceIndex) ||
                    GetWordOnlySimilarity(finding.SourceText, finding.TargetText) >= UnrelatedParagraphSimilarity) {
                    continue;
                }
                if (!HasFollowingParagraph(sourceParagraphs[sourceIndex].Paragraph) &&
                    !HasFollowingParagraph(targetParagraphs[targetIndex].Paragraph)) {
                    if (gaps.EndsReplacedTextBlock(sourceIndex, targetIndex)) lastPair = finding;
                } else {
                    pairs.Add(finding);
                }
            }

            // When the preceding target paragraph is an edit rather than a replacement,
            // it already uses its own mark. Leave the final pair together in that case.
            if (lastPair != null && result.Findings.Any(f => f.Scope == WordComparisonScope.Paragraph &&
                f.TargetIndex == lastPair.TargetIndex - 1 && IsParagraphTextRedlineFinding(f) &&
                (pairs.Contains(f) || f.ChangeKind == WordComparisonChangeKind.Inserted))) {
                pairs.Add(lastPair);
            }
            return pairs;
        }

        /// <summary>The pairs of body paragraphs with text that stand on different sides of a table both documents have.</summary>
        private static HashSet<WordComparisonFinding> FindPairsAcrossTables(IReadOnlyList<RedlineParagraphEntry> source, IReadOnlyList<RedlineParagraphEntry> target,
            WordComparisonResult result, WordComparisonOptions options, DeletedParagraphPlaces places) =>
            new(result.Findings.Where(finding => finding.Scope == WordComparisonScope.Paragraph && finding.ChangeKind == WordComparisonChangeKind.Modified &&
                ShouldTrackFinding(finding, options) && IsParagraphTextRedlineFinding(finding) &&
                IsBodyEntry(source, finding.SourceIndex) && IsBodyEntry(target, finding.TargetIndex) &&
                source[finding.SourceIndex!.Value] is var before && target[finding.TargetIndex!.Value] is var after &&
                IsBodySibling(before.Paragraph) && IsBodySibling(after.Paragraph) &&
                !places.SameTableGap(before, after)));

        /// <summary>
        /// Which changed places pair their paragraphs: a place is the paragraphs between two unchanged ones. When a place
        /// keeps its number of paragraphs and its old and new text, taken together, share enough words, Word's compare
        /// pairs its paragraphs one by one and marks the words that changed, even in a pair whose own words all differ.
        /// </summary>
        private sealed class ParagraphGapSimilarity {
            // From this share of common words (punctuation aside) a place's paragraphs are paired.
            private const double PairedSimilarity = 0.2;

            private readonly IReadOnlyList<(int SourceStart, int SourceEnd, int TargetStart, int TargetEnd)> _gaps;
            private readonly IReadOnlyList<RedlineParagraphEntry> _source;
            private readonly IReadOnlyList<RedlineParagraphEntry> _target;
            private readonly WordListNumberingResolver.StyleCatalog? _sourceLists;
            private readonly WordListNumberingResolver.StyleCatalog? _targetLists;
            private readonly Dictionary<int, int> _gapBySource = new();
            private readonly Dictionary<int, bool> _paired = new();

            internal ParagraphGapSimilarity(WordComparisonResult result, WordPackageView sourceDocument, WordPackageView targetDocument,
                IReadOnlyList<RedlineParagraphEntry> source, IReadOnlyList<RedlineParagraphEntry> target) {
                _gaps = result.ParagraphGaps;
                _source = source;
                _target = target;
                _sourceLists = sourceDocument.Main is { } sourceMain ? new WordListNumberingResolver.StyleCatalog(sourceMain, NumberingRoot(sourceMain)) : null;
                _targetLists = targetDocument.Main is { } targetMain ? new WordListNumberingResolver.StyleCatalog(targetMain, NumberingRoot(targetMain)) : null;
                for (int gap = 0; gap < _gaps.Count; gap++) {
                    for (int index = _gaps[gap].SourceStart; index < _gaps[gap].SourceEnd; index++) _gapBySource[index] = gap;
                }
            }

            // Keep a single edited last paragraph unless the replacement spans several
            // paragraphs on both sides. A section break or table needs its own anchor.
            internal bool EndsReplacedTextBlock(int sourceIndex, int targetIndex) {
                if (!_gapBySource.TryGetValue(sourceIndex, out int gap)) return false;
                var (sourceStart, sourceEnd, targetStart, targetEnd) = _gaps[gap];
                return sourceIndex == sourceEnd - 1 && targetIndex == targetEnd - 1 &&
                    sourceIndex > sourceStart && targetIndex > targetStart &&
                    IsBodySibling(_source[sourceIndex].Paragraph) && IsBodySibling(_target[targetIndex].Paragraph) &&
                    PlainText(_source, sourceStart, sourceEnd, _sourceLists) && PlainText(_target, targetStart, targetEnd, _targetLists) &&
                    CanMoveMark(_source[sourceIndex - 1]) && CanMoveMark(_source[sourceIndex]) &&
                    CanMoveMark(_target[targetIndex - 1]) && CanMoveMark(_target[targetIndex]);

                // Leave blanks, hyperlinks and equations to their own placement rules.
                static bool CanMoveMark(RedlineParagraphEntry entry) =>
                    !string.IsNullOrWhiteSpace(GetParagraphText(entry.Paragraph)) &&
                    !HasDescendant(entry.Paragraph, W, "hyperlink") &&
                    !HasDescendant(entry.Paragraph, OfficeXmlNamespaces.Math, "oMath");
            }

            /// <summary>Whether the place a source paragraph belongs to pairs its paragraphs.</summary>
            internal bool PairsParagraphs(int sourceIndex) {
                if (!_gapBySource.TryGetValue(sourceIndex, out int gap)) return false;
                if (_paired.TryGetValue(gap, out bool paired)) return paired;
                (int sourceStart, int sourceEnd, int targetStart, int targetEnd) = _gaps[gap];
                paired = sourceEnd > sourceStart && sourceEnd - sourceStart == targetEnd - targetStart && sourceEnd <= _source.Count && targetEnd <= _target.Count &&
                    PlainText(_source, sourceStart, sourceEnd, _sourceLists) && PlainText(_target, targetStart, targetEnd, _targetLists) &&
                    GetWordOnlySimilarity(Text(_source, sourceStart, sourceEnd), Text(_target, targetStart, targetEnd)) >= PairedSimilarity;
                _paired.Add(gap, paired);
                return paired;
            }

            /// <summary>
            /// Whether a place's paragraphs are plain text side by side in one story, with no table between them or their
            /// unchanged neighbours (a table in a content control included), and none ends a section, is a list item (directly or through its style) or holds a picture. Pairing writes the removed
            /// paragraph into its partner, and only then gives rejecting all of the removed paragraph back, in its place.
            /// </summary>
            private static bool PlainText(IReadOnlyList<RedlineParagraphEntry> paragraphs, int start, int end, WordListNumberingResolver.StyleCatalog? lists) {
                RedlineParagraphEntry first = paragraphs[start];
                OfficeXmlNode parent = first.Paragraph.Parent;
                for (int index = start; index < end; index++) {
                    RedlineParagraphEntry entry = paragraphs[index];
                    if (!string.Equals(entry.PartKey, first.PartKey, StringComparison.Ordinal) || !entry.Paragraph.Parent.Equals(parent)) return false;
                    OfficeXmlNode properties = entry.Paragraph.Child(W, "pPr");
                    if (properties.Child(W, "sectPr").Exists || properties.Child(W, "numPr").Exists) return false;
                    if (lists != null && WordListNumberingResolver.TryResolve(entry.Paragraph, lists, out _)) return false;
                    if (PictureRunContent.Any(name => entry.Paragraph.Descendants(W, name).Count > 0)) return false;
                }

                OfficeXmlNode from = Neighbour(paragraphs, start - 1, first) ?? first.Paragraph;
                OfficeXmlNode to = Neighbour(paragraphs, end, first) ?? paragraphs[end - 1].Paragraph;
                for (OfficeXmlNode node = from; node.Exists && !node.Equals(to); node = node.NextSibling) {
                    if (node.Is(W, "tbl") || !node.Is(W, "p") && node.Descendants(W, "tbl").Count > 0) return false;
                }
                return true;
            }

            private static OfficeXmlNode? Neighbour(IReadOnlyList<RedlineParagraphEntry> paragraphs, int index, RedlineParagraphEntry first) =>
                index >= 0 && index < paragraphs.Count && string.Equals(paragraphs[index].PartKey, first.PartKey, StringComparison.Ordinal) &&
                paragraphs[index].Paragraph.Parent.Equals(first.Paragraph.Parent)
                    ? paragraphs[index].Paragraph
                    : null;

            private static string Text(IReadOnlyList<RedlineParagraphEntry> paragraphs, int start, int end) {
                var text = new System.Text.StringBuilder();
                for (int index = start; index < end; index++) text.Append(GetParagraphText(paragraphs[index].Paragraph)).Append('\n');
                return text.ToString();
            }
        }

        // Below this share of common words (punctuation aside), an edited paragraph is shown as a new one and a removed one.
        private const double UnrelatedParagraphSimilarity = 0.2;

        private static double GetWordOnlySimilarity(string? source, string? target) {
            string[] sourceWords = OfficeTextTokenizer.Words(source).Where(token => token.Kind == OfficeTextTokenKind.Word).Select(token => token.Text).ToArray();
            string[] targetWords = OfficeTextTokenizer.Words(target).Where(token => token.Kind == OfficeTextTokenKind.Word).Select(token => token.Text).ToArray();
            if (sourceWords.Length + targetWords.Length == 0) return 0;
            return 2.0 * OfficeDiff.Compare(sourceWords, targetWords, StringComparer.Ordinal).EqualCount / (sourceWords.Length + targetWords.Length);
        }

        // A display equation has no ordinary paragraph text. It can end up paired with the
        // final inserted equation, leaving the rest of the deleted section after the story end.
        private static void AlignDeletedEquationBlock(OfficeXmlNode container, IReadOnlyDictionary<OfficeXmlNode, OfficeXmlNode> mergedParagraphs, WordComparisonOptions options) {
            if (!container.Is(W, "body")) return;
            var tail = container.LastChild;
            if (tail.Is(W, "sectPr")) tail = tail.PreviousSibling;
            if (!tail.Is(W, "p") || !Mark(tail, "del").Exists) return;
            var first = tail;
            OfficeXmlNode unmarked = default;
            while (first.Is(W, "p") && first.Child(W, "del").Exists && first.Child(W, "ins").IsNone) {
                if (!OnlyRevisions(first, "del")) return;
                if (!Mark(first, "del").Exists) {
                    var properties = first.Child(W, "pPr").Child(W, "rPr");
                    if (unmarked.Exists || properties.IsNone || HasParagraphMarkRevision(properties)) return;
                    unmarked = first;
                }
                first = first.PreviousSibling;
            }
            if (!unmarked.Exists || !first.Is(W, "p") || !Mark(first, "del").Exists ||
                !Display(first, "del") || !Display(first, "ins") ||
                first.Child(W, "pPr").Child(W, "sectPr").Exists || first.Children().ToList().Count != 3) return;

            // Find the first new example whose caption ends with the old caption's last word.
            // Keep the example together through the blank line following its equation.
            var caption = first.PreviousSibling;
            while (caption.Is(W, "p") && Mark(caption, "ins").Exists) {
                if (!OnlyRevisions(caption, "ins")) return;
                caption = caption.PreviousSibling;
            }
            if (!caption.Is(W, "p")) return;
            string? label = LastWord(caption.Child(W, "del"));
            if (string.IsNullOrEmpty(label)) return;
            var anchor = caption.NextSibling;
            while (anchor != first && LastWord(anchor.Child(W, "ins")) != label) anchor = anchor.NextSibling;
            while (anchor != first && !Display(anchor, "ins")) anchor = anchor.NextSibling;
            if (anchor == first || anchor.NextSibling == first || anchor.NextSibling.Child(W, "ins").Exists) return;
            anchor = anchor.NextSibling.NextSibling;
            if (anchor == first || !anchor.Child(W, "ins").Exists) return;

            // A display that was matched as a blank has only an inserted paragraph mark.
            // Its equation must disappear with the rest of the new section on rejection.
            for (var node = caption.NextSibling; node != first; node = node.NextSibling) {
                if (node.Child(OfficeXmlNamespaces.Math, "oMathPara").Exists) TrackInsertedParagraphContent(node, options);
            }

            // Rejection restores the original equation at the caption. Carry its previous
            // paragraph properties there while keeping both inserted paragraphs formatted as edited.
            var equationProperties = first.Child(W, "pPr");
            var change = equationProperties.Child(W, "pPrChange");
            var previous = change.Exists ? change.Child(W, "pPr") : equationProperties;
            var captionProperties = anchor.Child(W, "pPr");
            captionProperties.RemoveChildren(W, "pPrChange");
            if (!SameProperties(Without(previous, "rPr", "sectPr"), Without(captionProperties, "rPr", "sectPr"))) {
                SetPropertyChild(captionProperties, CreatePropertiesChange(captionProperties, "pPrChange", previous, options), order: null);
            }
            if (change.Exists) change.Remove();

            // The inserted equation keeps the final, untracked
            // paragraph mark, and the deleted block ends with the inserted paragraph break.
            var deletion = first.Child(W, "del");
            deletion.Remove();
            anchor.Append(deletion);
            var insertedMark = Mark(anchor, "ins");
            insertedMark.Remove();
            MoveMark(first, anchor);
            if (mergedParagraphs.TryGetValue(first, out var insertedEquation)) {
                var editedProperties = Without(insertedEquation.Child(W, "pPr"), "pPrChange");
                editedProperties.Child(W, "rPr").RemoveChildren(W, "del");
                equationProperties.Remove();
                first.InsertBefore(editedProperties, first.FirstChild);
            }
            MoveMark(tail, unmarked);
            tail.Child(W, "pPr").Child(W, "rPr").Append(insertedMark);
            var before = anchor.NextSibling;
            while (first.NextSibling.Is(W, "p")) {
                var next = first.NextSibling;
                next.Remove();
                container.InsertBefore(next, before);
            }

            static bool OnlyRevisions(OfficeXmlNode node, string revision) =>
                node.Child(W, "pPr").Child(W, "sectPr").IsNone && node.Children().ToList().All(child =>
                    child.Is(W, "pPr") || child.Is(W, revision) || (revision == "ins" && child.Is(OfficeXmlNamespaces.Math, "oMathPara")));
            static string? LastWord(OfficeXmlNode node) => node.Exists ? OfficeTextTokenizer.Words(node.InnerText)
                .Where(token => token.Kind == OfficeTextTokenKind.Word).Select(token => token.Text).LastOrDefault() : null;
            static bool Display(OfficeXmlNode node, string revision) =>
                node.Child(W, revision).Child(OfficeXmlNamespaces.Math, "oMathPara").Exists;
            static OfficeXmlNode Mark(OfficeXmlNode node, string revision) => node.Child(W, "pPr").Child(W, "rPr").Child(W, revision);
            static void MoveMark(OfficeXmlNode from, OfficeXmlNode to) {
                var mark = Mark(from, "del");
                mark.Remove();
                to.Child(W, "pPr").Child(W, "rPr").Append(mark);
            }
        }

        /// <summary>
        /// Moves the content of a paragraph that holds only inserted text and whose mark is deleted into the start of the
        /// deleted paragraph after it, as Word's compare writes it. Accepting gives the same text, and rejecting gives the
        /// original back without the empty paragraph the deleted mark would otherwise leave.
        /// </summary>
        private static Dictionary<OfficeXmlNode, OfficeXmlNode> MergeInsertedTextIntoFollowingDeletedParagraphs(OfficeXmlNode container, WordComparisonOptions options) {
            // Remember the inserted paragraph so its formatting survives a later split.
            var merged = new Dictionary<OfficeXmlNode, OfficeXmlNode>();
            if (container.IsNone) return merged;
            foreach (OfficeXmlNode paragraph in container.Children(W, "p").ToList()) {
                if (!paragraph.IsAttached || merged.ContainsKey(paragraph) || !HasDeletedMark(paragraph)) continue;
                // Markers that hold no content (bookmarks, comment ranges and references, proofing marks) move with the inserted text.
                List<OfficeXmlNode> content = paragraph.Children().ToList().Where(child => !child.Is(W, "pPr")).ToList();
                if (!content.Any(IsInserted) || !content.All(child => IsInserted(child) || IsEmptyMarker(child))) continue;
                OfficeXmlNode next = paragraph.NextSibling;
                if (!next.Is(W, "p") || !HasDeletedMark(next) || next.Children(W, "ins").ToList().Count > 0) continue;
                if (content.Any(child => child.Is(W, "sdt"))) {
                    // The control keeps the edited paragraph's formatting. Rejection needs
                    // the original properties, including when a change was already tracked.
                    var original = next.Child(W, "pPr");
                    var edited = paragraph.Child(W, "pPr");
                    if (original.Child(W, "sectPr").Exists || edited.Child(W, "sectPr").Exists) continue;
                    var previous = original.Child(W, "pPrChange").Child(W, "pPr");
                    if (previous.IsNone) previous = original;
                    var replacement = Without(edited, "pPrChange");
                    if (!SameProperties(Without(previous, "rPr"), Without(replacement, "rPr"))) {
                        replacement.Append(CreatePropertiesChange(replacement, "pPrChange", previous, options));
                    }
                    original.Remove();
                    next.InsertBefore(replacement, next.FirstChild);
                }
                OfficeXmlNode reference = next.Children().ToList().FirstOrDefault(child => !child.Is(W, "pPr"));
                foreach (OfficeXmlNode child in content) {
                    child.Remove();
                    next.InsertBefore(child, reference);
                }
                paragraph.Remove();
                merged.Add(next, paragraph);
            }
            return merged;

            static bool IsInserted(OfficeXmlNode child) {
                if (child.Is(W, "ins")) return true;
                if (!child.Is(W, "sdt")) return false;
                OfficeXmlNode content = child.Child(W, "sdtContent");
                return content.Child(W, "ins").Exists && content.Children().ToList().All(node => node.Is(W, "ins"));
            }

            static bool HasDeletedMark(OfficeXmlNode paragraph) => paragraph.Child(W, "pPr").Child(W, "rPr").Child(W, "del").Exists;
            static bool IsEmptyMarker(OfficeXmlNode child) =>
                child.NamespaceId == W && child.LocalName is "bookmarkStart" or "bookmarkEnd" or "commentRangeStart" or "commentRangeEnd" or "proofErr" or "permStart" or "permEnd" ||
                IsCommentReferenceRun(child);
        }

        private static bool HasPicture(OfficeXmlNode paragraph) =>
            paragraph.DescendantElements(W, "drawing").Any() || paragraph.DescendantElements(W, "pict").Any() || paragraph.DescendantElements(W, "object").Any();

        // How alike a deleted and an inserted paragraph must be for the pair to be shown as one edited paragraph.
        private const double ReplacedParagraphSimilarity = 0.5;

        private static int? FindSharedHeadingPhrase(WordComparisonFinding heading,
            List<(int SourceIndex, WordComparisonFinding Finding)> deletions) {
            var phrases = new HashSet<(string, string)>(TitlePhrases(heading.TargetText));
            if (phrases.Count == 0) return null;
            int? match = null;
            foreach (var deletion in deletions) {
                if (!TitlePhrases(deletion.Finding.SourceText).Any(phrases.Contains)) continue;
                if (match.HasValue) return null;
                match = deletion.SourceIndex;
            }
            return match;

            static IEnumerable<(string, string)> TitlePhrases(string? text) {
                string? previous = null;
                foreach (var token in OfficeTextTokenizer.Words(text)) {
                    if (token.Kind == OfficeTextTokenKind.Whitespace) continue;
                    string? current = token.Kind == OfficeTextTokenKind.Word && token.Text.Length > 1 &&
                        char.IsUpper(token.Text[0]) ? token.Text : null;
                    if (previous != null && current != null) yield return (previous, current);
                    previous = current;
                }
            }
        }

        // A new heading can combine terms from successive removed paragraphs. Anchor it to the
        // latter paragraph only when both title words occur once and in the same order.
        private static int? FindHeadingSource(WordComparisonFinding heading,
            List<(int SourceIndex, WordComparisonFinding Finding)> deletions) {
            var words = OfficeTextTokenizer.Words(heading.TargetText)
                .Where(token => token.Kind == OfficeTextTokenKind.Word).Select(token => token.Text).ToList();
            var positions = new Dictionary<string, int>(StringComparer.Ordinal);
            foreach (string word in words) {
                if (word.Length > 1 && char.IsUpper(word[0])) positions[word] = -1;
            }
            if (positions.Count < 2) return null;
            foreach (var deletion in deletions) {
                foreach (var token in OfficeTextTokenizer.Words(deletion.Finding.SourceText)) {
                    if (token.Kind == OfficeTextTokenKind.Word && positions.TryGetValue(token.Text, out int index)) {
                        positions[token.Text] = index == -1 ? deletion.SourceIndex : -2;
                    }
                }
            }
            int previous = -1;
            foreach (string word in words) {
                int current = positions.TryGetValue(word, out int index) ? index : -1;
                if (previous >= 0 && current > previous) return current;
                previous = current;
            }
            return null;
        }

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
            ParagraphGapSimilarity gaps,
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
                if (partKey == BodyPartKey && first == gap.Key.Gap && deletions.Count > 1 &&
                    first <= targetParagraphs.Count && first > 0 && targetParagraphs[first - 1].PartKey == partKey) {
                    int start = first;
                    while (start > 0 && targetParagraphs[start - 1].PartKey == partKey && !places.IsMatched(targetParagraphs[start - 1])) start--;
                    if (start < first && start > 0 && insertions.TryGetValue(start, out WordComparisonFinding? heading) &&
                        !HasPicture(targetParagraphs[start].Paragraph) &&
                        !targetParagraphs[start].Paragraph.Child(W, "pPr").Child(W, "sectPr").Exists &&
                        FindHeadingSource(heading, deletions) is int index &&
                        places.SameTableGap(sourceParagraphs[index], targetParagraphs[start]) && !HasPicture(sourceParagraphs[index].Paragraph) &&
                        !sourceParagraphs[index].Paragraph.Child(W, "pPr").Child(W, "sectPr").Exists) {
                        pairedInsertions.Add(start, sourceParagraphs[index]);
                        pairedDeletions.Add(index);
                        places.Match(sourceParagraphs[index], targetParagraphs[start]);
                    }
                }
                // A single replacement heading can retain a phrase from a later deleted
                // paragraph. Only pair it when the same title phrase identifies one source.
                if (partKey == BodyPartKey && first > 0 && first + 1 == gap.Key.Gap && deletions.Count > 1 &&
                    places.IsMatched(targetParagraphs[first - 1]) &&
                    FindSharedHeadingPhrase(insertions[first], deletions) is int source &&
                    places.SameTableGap(sourceParagraphs[source], targetParagraphs[first]) &&
                    !HasPicture(sourceParagraphs[source].Paragraph) && !HasPicture(targetParagraphs[first].Paragraph) &&
                    !sourceParagraphs[source].Paragraph.Child(W, "pPr").Child(W, "sectPr").Exists &&
                    !targetParagraphs[first].Paragraph.Child(W, "pPr").Child(W, "sectPr").Exists) {
                    pairedInsertions.Add(first, sourceParagraphs[source]);
                    pairedDeletions.Add(source);
                    places.Match(sourceParagraphs[source], targetParagraphs[first]);
                    continue;
                }
                for (int offset = 0; offset < deletions.Count && first + offset < gap.Key.Gap; offset++) {
                    int insertedIndex = first + offset;
                    if (!gaps.PairsParagraphs(deletions[offset].SourceIndex) &&
                        GetWordSimilarity(deletions[offset].Finding.SourceText, insertions[insertedIndex].TargetText) < ReplacedParagraphSimilarity) continue;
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
            HashSet<(int SourceIndex, int TargetIndex)> unrelatedPairs,
            DeletedParagraphPlaces? places) {
            var changed = new HashSet<OfficeXmlNode>();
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

                // The change goes on the paragraph the redline pairs the source paragraph with, which can differ from the
                // finding's when the stories' last empty paragraphs were paired.
                RedlineParagraphEntry targetEntry = StoryEndPair(sourceParagraphs[sourceIndex], targetParagraphs, places) ?? targetParagraphs[targetIndex];
                ApplyParagraphFormattingFinding(sourceParagraphs[sourceIndex].Paragraph, targetEntry.Paragraph, options);
                changed.Add(targetEntry.Paragraph);
            }

            // Last empty paragraphs paired without a finding of their own still keep the source's formatting on reject,
            // under the same policy as formatting findings.
            if (places == null || !options.TrackFormattingFindings || !RedlineStories.IncludesScope(options, WordComparisonScope.Paragraph)) return;
            foreach (RedlineParagraphEntry sourceEntry in sourceParagraphs) {
                if (StoryEndPair(sourceEntry, targetParagraphs, places) is not RedlineParagraphEntry targetEntry) continue;
                if (!changed.Contains(targetEntry.Paragraph) && !SameParagraphProperties(sourceEntry.Paragraph, targetEntry.Paragraph, options)) {
                    ApplyParagraphFormattingFinding(sourceEntry.Paragraph, targetEntry.Paragraph, options);
                }
                // The previous paragraph properties can't hold the mark's formatting, so the mark records its own change.
                if (options.CompareEffectiveFormatting && !SameProperties(MarkProperties(sourceEntry.Paragraph), MarkProperties(targetEntry.Paragraph))) {
                    ApplyParagraphMarkFormattingChange(sourceEntry.Paragraph, targetEntry.Paragraph, options);
                }
            }
        }

        /// <summary>
        /// Records a removed paragraph's mark formatting on the mark of the paragraph it was paired with by its place, as
        /// Word's compare does: the pair keeps its target's mark, and rejecting gives the removed mark's formatting back.
        /// </summary>
        private static void TrackPairedMarkFormatting(
            IReadOnlyList<RedlineParagraphEntry> sourceParagraphs,
            IReadOnlyList<RedlineParagraphEntry> targetParagraphs,
            WordComparisonResult result,
            WordComparisonOptions options,
            ParagraphGapSimilarity gaps,
            Dictionary<int, RedlineParagraphEntry> pairedInsertions) {
            if (!options.TrackFormattingFindings || !options.CompareEffectiveFormatting || !RedlineStories.IncludesScope(options, WordComparisonScope.Paragraph)) return;
            var pairs = new List<(OfficeXmlNode Source, OfficeXmlNode Target)>();
            var sourceIndexes = new Dictionary<RedlineParagraphEntry, int>();
            for (int index = 0; index < sourceParagraphs.Count; index++) sourceIndexes[sourceParagraphs[index]] = index;
            foreach (KeyValuePair<int, RedlineParagraphEntry> pair in pairedInsertions) {
                if (sourceIndexes.TryGetValue(pair.Value, out int sourceIndex) && gaps.PairsParagraphs(sourceIndex)) {
                    pairs.Add((pair.Value.Paragraph, targetParagraphs[pair.Key].Paragraph));
                }
            }
            foreach (WordComparisonFinding finding in result.Findings) {
                if (finding.Scope == WordComparisonScope.Paragraph && finding.ChangeKind == WordComparisonChangeKind.Modified && IsParagraphTextRedlineFinding(finding) &&
                    finding.SourceIndex is int sourceIndex && sourceIndex >= 0 && sourceIndex < sourceParagraphs.Count &&
                    finding.TargetIndex is int targetIndex && targetIndex >= 0 && targetIndex < targetParagraphs.Count && gaps.PairsParagraphs(sourceIndex)) {
                    pairs.Add((sourceParagraphs[sourceIndex].Paragraph, targetParagraphs[targetIndex].Paragraph));
                }
            }
            foreach ((OfficeXmlNode source, OfficeXmlNode target) in pairs) {
                if (target.IsAttached && !SameProperties(MarkProperties(source), MarkProperties(target))) {
                    ApplyParagraphMarkFormattingChange(source, target, options);
                }
            }
        }

        /// <summary>The target's last paragraph when the source paragraph is its story's last one and the two were paired.</summary>
        private static RedlineParagraphEntry? StoryEndPair(RedlineParagraphEntry sourceEntry, IReadOnlyList<RedlineParagraphEntry> targetParagraphs,
            DeletedParagraphPlaces? places) {
            if (places == null || !places.PairsStoryEnds(sourceEntry)) return null;
            int matched = places.Matched(sourceEntry);
            return targetParagraphs.FirstOrDefault(entry => string.Equals(entry.PartKey, sourceEntry.PartKey, StringComparison.Ordinal) && entry.LocalIndex == matched);
        }

        /// <summary>
        /// Whether the paragraphs' properties agree in what the comparison looks at: all of them that a <c>w:pPrChange</c>
        /// records with effective formatting compared, only the style with just style ids compared.
        /// </summary>
        private static bool SameParagraphProperties(OfficeXmlNode sourceParagraph, OfficeXmlNode targetParagraph, WordComparisonOptions options) {
            OfficeXmlNode source = sourceParagraph.Child(W, "pPr"), target = targetParagraph.Child(W, "pPr");
            if (options.CompareEffectiveFormatting) {
                return SameProperties(Without(source, "rPr", "sectPr", "pPrChange"), Without(target, "rPr", "sectPr", "pPrChange")) && !NamesAnotherList(source, target);
            }
            return !options.CompareParagraphStyleIds ||
                   string.Equals(source.Child(W, "pStyle").Attribute(W, "val"), target.Child(W, "pStyle").Attribute(W, "val"), StringComparison.Ordinal);
        }

        /// <summary>A paragraph mark's formatting, without its revision marks.</summary>
        private static OfficeXmlNode MarkProperties(OfficeXmlNode paragraph) =>
            Without(paragraph.Child(W, "pPr").Child(W, "rPr"), "ins", "del", "moveFrom", "moveTo", "rPrChange");

        private static OfficeXmlNode Without(OfficeXmlNode properties, params string[] names) {
            if (properties.IsNone) return default;
            OfficeXmlNode copy = properties.Clone();
            foreach (string name in names) copy.RemoveChildren(W, name);
            return copy;
        }

        private static bool SameProperties(OfficeXmlNode source, OfficeXmlNode target) {
            byte[] sourceMarkup = source.FirstChild.Exists ? source.OuterXmlPreservingMarkup() : Array.Empty<byte>();
            byte[] targetMarkup = target.FirstChild.Exists ? target.OuterXmlPreservingMarkup() : Array.Empty<byte>();
            return sourceMarkup.SequenceEqual(targetMarkup);
        }

        /// <summary>
        /// Records the formatting of a paragraph mark that stays, as Word's compare does: it sets the height of an empty
        /// line. A mark that is itself added or removed, or already has its change, is left alone.
        /// </summary>
        private static void TrackKeptMarkFormatting(OfficeXmlNode sourceParagraph, OfficeXmlNode targetParagraph, WordComparisonOptions options) {
            if (!options.TrackFormattingFindings || !options.CompareEffectiveFormatting || !RedlineStories.IncludesScope(options, WordComparisonScope.Paragraph)) return;
            OfficeXmlNode source = sourceParagraph.Child(W, "pPr").Child(W, "rPr"), target = targetParagraph.Child(W, "pPr").Child(W, "rPr");
            if (source.IsNone && target.IsNone || target.Children().ToList().Any(child => child.NamespaceId == W && child.LocalName is "ins" or "del" or "moveFrom" or "moveTo" or "rPrChange")) return;
            if (!SameProperties(MarkProperties(sourceParagraph), MarkProperties(targetParagraph))) ApplyParagraphMarkFormattingChange(sourceParagraph, targetParagraph, options);
        }

        /// <summary>Records the source mark's formatting as the target mark's previous formatting.</summary>
        private static void ApplyParagraphMarkFormattingChange(OfficeXmlNode sourceParagraph, OfficeXmlNode targetParagraph, WordComparisonOptions options) {
            OfficeXmlNode properties = targetParagraph.Child(W, "pPr");
            if (properties.IsNone) properties = targetParagraph.InsertOrdered(targetParagraph.CreateElement(W, "pPr"), WPView.Order);
            OfficeXmlNode markProperties = properties.Child(W, "rPr");
            if (markProperties.IsNone) markProperties = properties.InsertOrdered(properties.CreateElement(W, "rPr"), WPPrView.Order);
            markProperties.RemoveChildren(W, "rPrChange");
            SetPropertyChild(markProperties, CreatePropertiesChange(markProperties, "rPrChange", MarkProperties(sourceParagraph), options), order: null);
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

        private static void CarryDeletedParagraphNumbering(WordPackageView targetDocument, OfficeXmlNode properties) =>
            CarryNumberingReference(NumberingCarriedInto(targetDocument), properties);

        private static void ApplyParagraphFormattingFinding(OfficeXmlNode sourceParagraph, OfficeXmlNode targetParagraph, WordComparisonOptions options) {
            OfficeXmlNode properties = targetParagraph.Child(W, "pPr");
            if (properties.IsNone) {
                properties = targetParagraph.InsertOrdered(targetParagraph.CreateElement(W, "pPr"), WPView.Order);
            }

            properties.RemoveChildren(W, "pPrChange");
            // What a style or the document defaults changed is tracked in the styles.
            if (SameParagraphProperties(sourceParagraph, targetParagraph, options)) return;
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
            // A drawing between two text runs can be paired with the coalesced
            // text. Its run properties are not the previous formatting of the words.
            if (sourceRunIndex > 0 && sourceRunIndex + 1 < sourceRuns.Count &&
                HasPicture(sourceRuns[sourceRunIndex]) && !sourceRuns[sourceRunIndex].Child(W, "t").Exists &&
                sourceRuns[sourceRunIndex - 1].Child(W, "t").Exists && sourceRuns[sourceRunIndex + 1].Child(W, "t").Exists &&
                targetRun.Child(W, "t").Exists && !HasPicture(targetRun) &&
                GetParagraphText(sourceParagraphs[sourceParagraphIndex].Paragraph) == GetParagraphText(targetParagraph)) return;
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

        // Numbered as the comparison read them, without the runs put around bare breaks and tabs since.
        private static List<OfficeXmlNode> GetDirectParagraphRuns(OfficeXmlNode paragraph) {
            return DescendantsW(paragraph, "r")
                .Where(run => AncestorW(run, "p") == paragraph && RedlineStories.Active?.WrappedRuns.Contains(run) != true)
                .ToList();
        }

        /// <summary>
        /// A <c>w:rPrChange</c> or <c>w:pPrChange</c> recording <paramref name="sourceProperties"/> as the previous
        /// properties, without their own revision record, made for <paramref name="properties"/> to hold.
        /// </summary>
        private static OfficeXmlNode CreatePropertiesChange(OfficeXmlNode properties, string changeName, OfficeXmlNode sourceProperties, WordComparisonOptions options) {
            OfficeXmlNode change = properties.CreateElement(W, changeName);
            string previousName = changeName.Substring(0, changeName.Length - "Change".Length);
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
                if (previousProperties.Child(W, "numPr").Exists &&
                    NumberingCarriedInto(WordPackageView.OwnedPartContaining(properties)?.Package) is { } carried) CarryNumberingReference(carried, previousProperties);
            }

            change.Append(previousProperties);
            SetRevisionAttributes(change, options.RevisionAuthor, options.RevisionDate ?? DateTimeOffset.UtcNow);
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

        private static RedlineParagraphList GetRedlineParagraphEntries(WordPackageView document) {
            var entries = new RedlineParagraphList();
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

        /// <summary>
        /// Whether a body paragraph with text holds the one shape that a paragraph without text of the original held, between
        /// the same neighbours. Such an original paragraph takes no part in the text comparison, so its counterpart reads as new.
        /// </summary>
        private static bool KeepsOriginalShape(OfficeXmlNode sourceBody, OfficeXmlNode paragraph) {
            if (!IsBodySibling(paragraph) || GetRedlineShapes(paragraph) is not { Count: 1 } shapes) return false;
            string shape = Describe(shapes[0]);
            List<OfficeXmlNode> originals = Matches(sourceBody);
            return originals.Count == 1 && Matches(paragraph.Parent).Count == 1 && GetParagraphText(originals[0]).Length == 0 &&
                (Text(originals[0].PreviousSibling) == Text(paragraph.PreviousSibling) || Text(originals[0].NextSibling) == Text(paragraph.NextSibling));

            List<OfficeXmlNode> Matches(OfficeXmlNode body) => body.Children(W, "p").ToList()
                .Where(candidate => GetRedlineShapes(candidate) is { Count: 1 } held && Describe(held[0]) == shape).ToList();

            static string Describe(OfficeXmlNode content) => GetShapeSignature(content) + "\n" + string.Concat(ShapeOf(content).DescendantElements(W, "t").Select(text => text.InnerText));

            static string Text(OfficeXmlNode neighbour) => neighbour.Is(W, "p") ? GetParagraphText(neighbour) : string.Empty;
        }

        // A new paragraph holding content controls, outside any control: it is tracked as inserted as a whole, controls included.
        private static bool IsNewParagraphHoldingControls(OfficeXmlNode paragraph) =>
            !HasAncestorW(paragraph, "sdt") && HasDescendant(paragraph, W, "sdt");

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
            CarryDeletedParagraphNumbering(targetDocument, copy);

            OfficeXmlNode markProperties = copy.Child(W, "rPr");
            if (markProperties.IsNone) markProperties = copy.InsertOrdered(copy.CreateElement(W, "rPr"), WPPrView.Order);
            foreach (string name in new[] { "ins", "del", "moveFrom", "moveTo", "rPrChange" }) markProperties.RemoveChildren(W, name);
            OfficeXmlNode revision = properties.Child(W, "rPr").Children().ToList().FirstOrDefault(child => child.NamespaceId == W && child.LocalName is "del" or "moveFrom");
            if (revision.Exists) markProperties.Tree!.MoveWithLeadingMarkup(revision.Node, markProperties.Node, markProperties.FirstChild.Node);
            properties.Remove();
        }

        /// <summary>
        /// Keeps the section break of a deleted source paragraph on its deleted copy, as Word's compare does, so the pages
        /// keep the source's sections until the change is accepted. Its header and footer references point into the source
        /// package and are left out: the section gets copies of the stories it needs once all sections are in place.
        /// </summary>
        private static void KeepDeletedSectionBreak(OfficeXmlNode properties, OfficeXmlNode sourceParagraph) {
            OfficeXmlNode section = properties.Child(W, "sectPr");
            if (section.IsNone) return;
            if (!BlockContainer(sourceParagraph).Is(W, "body")) {
                section.Remove();
                return;
            }
            foreach (string name in new[] { "sectPrChange", "headerReference", "footerReference" }) section.RemoveChildren(W, name);
        }

        private static OfficeXmlNode InsertDeletedParagraph(WordPackageView targetDocument, RedlineParagraphList targetParagraphs, RedlineParagraphEntry sourceEntry, int targetLocalIndex, string deletedText, WordComparisonOptions options, string? moveName = null, OfficeXmlNode beforeTable = default) {
            IReadOnlyList<RedlineParagraphEntry> targetPartEntries = targetParagraphs.Story(sourceEntry.PartKey);
            RedlineParagraphEntry? firstTargetPartEntry = targetPartEntries.Count > 0 ? targetPartEntries[0] : null;
            // A picture-only header or footer has no text entries. Copy relationships into
            // the part that will own the paragraph even when it has no text anchor.
            OfficeXmlNode targetContainer = firstTargetPartEntry?.Container ?? GetRedlineContainerByPartKey(targetDocument, sourceEntry.PartKey);
            OfficeXmlNode context = firstTargetPartEntry?.Container ?? BodyOf(targetDocument.Main);
            if (firstTargetPartEntry == null && targetContainer.Exists &&
                sourceEntry.Paragraph.DescendantElements(excludeUnknownContent: false)
                    .Any(element => element.Attributes().Any(attribute => attribute.NamespaceUri == OfficeRelationshipNamespace))) {
                context = targetContainer;
            }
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

            if (beforeTable.Exists) beforeTable = RestorationAnchor(beforeTable, block: true, sourceEntry.Paragraph);
            if (beforeTable.Exists && beforeTable.IsAttached) return beforeTable.Parent.InsertBefore(paragraph, beforeTable);
            if (targetLocalIndex >= 0 && targetLocalIndex < targetPartEntries.Count) {
                OfficeXmlNode anchor = RestorationAnchor(targetPartEntries[targetLocalIndex].Paragraph, block: true, sourceEntry.Paragraph);
                anchor = OutsideContentControlsOf(anchor, sourceEntry.Paragraph);
                if (anchor.Exists && anchor.IsAttached) return anchor.Parent.InsertBefore(paragraph, anchor);
            }

            if (!targetContainer.IsNone) {
                AppendRedlineParagraph(targetContainer, paragraph);
                PlaceDeletedParagraphMark(paragraph, options);
                return paragraph;
            }
            return default;
        }

        /// <summary>
        /// The block content control <paramref name="anchor"/> opens when <paramref name="sourceParagraph"/> isn't in one:
        /// a paragraph from outside a content control goes in before the control, not into it as its first paragraph.
        /// </summary>
        private static OfficeXmlNode OutsideContentControlsOf(OfficeXmlNode anchor, OfficeXmlNode sourceParagraph) {
            if (HasAncestorW(sourceParagraph, "sdtContent")) return anchor;
            while (anchor.Parent.Is(W, "sdtContent") && anchor.Parent.Parent.Is(W, "sdt") && !HasContentBefore(anchor)) {
                anchor = anchor.Parent.Parent;
            }
            return anchor;
        }

        /// <summary>Whether a sibling before <paramref name="node"/> holds a paragraph or a table, directly or in a wrapper.</summary>
        private static bool HasContentBefore(OfficeXmlNode node) {
            for (OfficeXmlNode sibling = node.PreviousSibling; sibling.Exists; sibling = sibling.PreviousSibling) {
                if (sibling.Is(W, "p") || sibling.Is(W, "tbl")) return true;
                foreach (OfficeXmlNode _ in sibling.DescendantElements(W, "p")) return true;
                foreach (OfficeXmlNode _ in sibling.DescendantElements(W, "tbl")) return true;
            }
            return false;
        }

        /// <summary>
        /// The paragraph that holds <paramref name="anchor"/>'s text boxes when <paramref name="sourceParagraph"/> isn't in
        /// one: content from outside a text box goes in beside the shape, never into it.
        /// </summary>
        private static OfficeXmlNode OutsideTextBoxesOf(OfficeXmlNode anchor, OfficeXmlNode sourceParagraph) {
            if (HasAncestorW(sourceParagraph, "txbxContent")) return anchor;
            for (OfficeXmlNode node = anchor.Parent; node.Exists; node = node.Parent) {
                if (node.Is(W, "txbxContent")) {
                    OfficeXmlNode holder = node.Parent;
                    while (holder.Exists && !holder.Is(W, "p")) holder = holder.Parent;
                    if (holder.Exists) anchor = holder;
                }
            }
            return anchor;
        }

        private static void AppendRedlineParagraph(OfficeXmlNode container, OfficeXmlNode paragraph) {
            if (container.Is(W, "body")) {
                // The body's own section properties end it, so only what follows its last paragraph or table is searched.
                OfficeXmlNode sectionProperties = container.LastChild;
                while (sectionProperties.Exists && !sectionProperties.Is(W, "sectPr")) {
                    sectionProperties = sectionProperties.Is(W, "p") || sectionProperties.Is(W, "tbl") ? default : sectionProperties.PreviousSibling;
                }
                if (sectionProperties.Exists) {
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

            /// <summary>What opens the body before a paragraph: a table (<c>tbl</c>), another paragraph (<c>p</c>) or nothing.</summary>
            private static string? OpeningBefore(OfficeXmlNode paragraph) => IsBodySibling(paragraph) &&
                paragraph.Parent.Children().ToList().FirstOrDefault(node => node.Is(W, "tbl") || node.Is(W, "p") || node.Is(W, "sdt")) is var first &&
                first != paragraph && !first.Is(W, "sdt") ? first.LocalName : null;

            /// <summary>Whether a paragraph shows no text. It can still hold spaces or a page break.</summary>
            private static bool IsBlankText(string text) => string.IsNullOrWhiteSpace(text.Replace("[PageBreak]", string.Empty));

            internal DeletedParagraphPlaces(IReadOnlyList<RedlineParagraphEntry> sourceParagraphs, IReadOnlyList<RedlineParagraphEntry> targetParagraphs, WordComparisonResult result,
                ISet<WordComparisonFinding> unrelatedPairs, IReadOnlyList<(OfficeXmlNode Source, OfficeXmlNode Target)>? pairedBodyTables = null) {
                ILookup<string, RedlineParagraphEntry> targetParts = targetParagraphs.ToLookup(entry => entry.PartKey, StringComparer.Ordinal);
                foreach (IGrouping<string, RedlineParagraphEntry> sourcePart in sourceParagraphs.GroupBy(entry => entry.PartKey, StringComparer.Ordinal)) {
                    List<RedlineParagraphEntry> targetPart = targetParts[sourcePart.Key].ToList();
                    List<TableAnchor> tables = new();
                    if (string.Equals(sourcePart.Key, BodyPartKey, StringComparison.Ordinal) && pairedBodyTables != null) {
                        List<RedlineParagraphEntry> sourcePartList = sourcePart.ToList();
                        Dictionary<OfficeXmlNode, int> sourcePlaces = pairedBodyTables.Count == 0 ? new() : PlacesOf(sourcePartList);
                        Dictionary<OfficeXmlNode, int> targetPlaces = pairedBodyTables.Count == 0 ? new() : PlacesOf(targetPart);
                        foreach ((OfficeXmlNode sourceTable, OfficeXmlNode targetTable) in pairedBodyTables) {
                            tables.Add(new TableAnchor(ParagraphsBefore(sourceTable, sourcePlaces), ParagraphsBefore(targetTable, targetPlaces), targetTable));
                        }
                    }
                    // A blank line after an opening table or picture, which isn't one of these paragraphs, doesn't share the start of
                    // the story with a blank line that opens it or follows something else.
                    string? opening = OpeningBefore(sourcePart.First().Paragraph);
                    bool startsApart = targetPart.Count > 0 && (opening == "tbl" || opening != OpeningBefore(targetPart[0].Paragraph));
                    _parts.Add(sourcePart.Key, new PartPlaces(
                        sourcePart.Select(entry => GetParagraphText(entry.Paragraph)).ToArray(),
                        targetPart.Select(entry => GetParagraphText(entry.Paragraph)).ToArray(),
                        tables, startsApart,
                        // A section break on the source's last paragraph goes in with its deleted copy, so that paragraph
                        // isn't paired with the target's last one.
                        pairsStoryEnds: !sourcePart.Last().Paragraph.Child(W, "pPr").Child(W, "sectPr").Exists,
                        sourcePart.Select(entry => IsPlainBodyText(entry.Paragraph)).ToArray(),
                        targetPart.Select(entry => IsPlainBodyText(entry.Paragraph)).ToArray()));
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

            private static bool IsPlainBodyText(OfficeXmlNode paragraph) => IsBodySibling(paragraph) && HasFollowingParagraph(paragraph) &&
                !paragraph.Child(W, "pPr").Child(W, "sectPr").Exists && !HasPicture(paragraph) && !IsContentControlParagraph(paragraph);

            /// <summary>
            /// The body paragraphs with the same text that stand on different sides of a table both documents have, and page
            /// breaks of their own with nothing else in common around them.
            /// </summary>
            internal List<(RedlineParagraphEntry Source, RedlineParagraphEntry Target)> EqualTextApart(
                IReadOnlyList<RedlineParagraphEntry> source, IReadOnlyList<RedlineParagraphEntry> target) {
                if (!_parts.TryGetValue(BodyPartKey, out PartPlaces? part) || part.EqualApart() is not { Count: > 0 } pairs) return new();
                List<RedlineParagraphEntry> sourceBody = source.Where(entry => entry.PartKey == BodyPartKey).ToList(), targetBody = target.Where(entry => entry.PartKey == BodyPartKey).ToList();
                return pairs.Select(pair => (sourceBody[pair.Source], targetBody[pair.Target])).ToList();
            }

            internal bool SameTableGap(RedlineParagraphEntry source, RedlineParagraphEntry target) =>
                source.PartKey == target.PartKey && _parts.TryGetValue(source.PartKey, out PartPlaces? part) &&
                part.SameTableGap(source.LocalIndex, target.LocalIndex);

            internal OfficeXmlNode BoxAnchor(RedlineParagraphEntry source, OfficeXmlNode holder) =>
                _parts.TryGetValue(source.PartKey, out var part) ? part.BoxAnchor(source.LocalIndex, holder) : holder;

            internal int Find(RedlineParagraphEntry sourceEntry) =>
                _parts.TryGetValue(sourceEntry.PartKey, out PartPlaces? part) ? part.Find(sourceEntry.LocalIndex) : Math.Max(0, sourceEntry.LocalIndex);

            /// <summary>
            /// The table of the target a deleted paragraph goes before, when the source table it preceded was paired with that
            /// table and comes before the next paired paragraph; otherwise none, and the paragraph goes where
            /// <see cref="Find"/> says.
            /// </summary>
            internal OfficeXmlNode FindTable(RedlineParagraphEntry sourceEntry) =>
                _parts.TryGetValue(sourceEntry.PartKey, out PartPlaces? part) ? part.FindTable(sourceEntry.LocalIndex) : default;

            private static Dictionary<OfficeXmlNode, int> PlacesOf(List<RedlineParagraphEntry> paragraphs) {
                var places = new Dictionary<OfficeXmlNode, int>();
                for (int index = 0; index < paragraphs.Count; index++) places[paragraphs[index].Paragraph] = index;
                return places;
            }

            /// <summary>How many of the paragraphs in <paramref name="places"/> come before <paramref name="table"/> in the document.</summary>
            private static int ParagraphsBefore(OfficeXmlNode table, Dictionary<OfficeXmlNode, int> places) {
                for (OfficeXmlNode node = table.NextSibling; node.Exists; node = node.NextSibling) {
                    if (node.Is(W, "p") && places.TryGetValue(node, out int place)) return place;
                    foreach (OfficeXmlNode paragraph in node.DescendantElements(W, "p")) {
                        if (places.TryGetValue(paragraph, out place)) return place;
                    }
                }
                return places.Count;
            }

            /// <summary>A pair of tables: how many paragraphs of each story come before them, and the target's table.</summary>
            private readonly struct TableAnchor {
                internal TableAnchor(int source, int target, OfficeXmlNode table) {
                    Source = source;
                    Target = target;
                    Table = table;
                }

                internal int Source { get; }
                internal int Target { get; }
                internal OfficeXmlNode Table { get; }
            }

            /// <summary>Whether a source paragraph was matched with the target paragraph.</summary>
            internal bool IsMatched(RedlineParagraphEntry targetEntry) =>
                _parts.TryGetValue(targetEntry.PartKey, out PartPlaces? part) && part.IsTargetMatched(targetEntry.LocalIndex);

            /// <summary>The local index of the target paragraph the source paragraph was matched with, or -1.</summary>
            internal int Matched(RedlineParagraphEntry sourceEntry) =>
                _parts.TryGetValue(sourceEntry.PartKey, out PartPlaces? part) ? part.Matched(sourceEntry.LocalIndex) : -1;

            /// <summary>Whether the source paragraph is its story's last empty paragraph, paired with the target's last one.</summary>
            internal bool PairsStoryEnds(RedlineParagraphEntry sourceEntry) =>
                _parts.TryGetValue(sourceEntry.PartKey, out PartPlaces? part) && part.Matched(sourceEntry.LocalIndex) >= 0 &&
                part.PairedStoryEnd == sourceEntry.LocalIndex;

            private sealed class PartPlaces {
                private readonly int[] _matchedTarget;
                private readonly int _targetCount;
                private readonly string[] _sourceTexts;
                private readonly string[] _targetTexts;
                private readonly List<TableAnchor> _tables;
                private readonly bool _startsApart;
                private readonly bool _pairsStoryEnds;
                private readonly bool[] _sourcePlain, _targetPlain;
                private readonly List<(int Source, int Target)> _equalApart = new();

                internal List<(int Source, int Target)> EqualApart() {
                    EnsureOrdered();
                    return _equalApart;
                }

                internal PartPlaces(string[] sourceTexts, string[] targetTexts, List<TableAnchor> tables, bool startsApart, bool pairsStoryEnds, bool[] sourcePlain, bool[] targetPlain) {
                    _sourcePlain = sourcePlain;
                    _targetPlain = targetPlain;
                    _startsApart = startsApart;
                    _tables = tables;
                    _pairsStoryEnds = pairsStoryEnds;
                    _sourceTexts = sourceTexts;
                    _targetTexts = targetTexts;
                    _targetCount = targetTexts.Length;
                    _matchedTarget = Enumerable.Repeat(-1, sourceTexts.Length).ToArray();
                    if (sourceTexts.Length == 0 || targetTexts.Length == 0) return;
                    OfficeIMO.Diff.OfficeDiffResult<string> diff = OfficeIMO.Diff.OfficeDiff.Compare(sourceTexts, targetTexts, StringComparer.Ordinal);
                    foreach (OfficeIMO.Diff.OfficeDiffEdit edit in diff.Edits) {
                        if (edit.Operation != OfficeIMO.Diff.OfficeDiffOperation.Equal) continue;
                        for (int offset = 0; offset < edit.OldLength; offset++) _matchedTarget[edit.OldStart + offset] = edit.NewStart + offset;
                    }
                }

                // Built from the ordered matches on first use and kept up to date by Match: the nearest matched source
                // paragraph after and before each one, and how many source paragraphs each target paragraph is matched with.
                private int[]? _nextMatched, _previousMatched, _targetMatches;

                private void EnsureOrdered() {
                    if (_nextMatched != null) return;
                    KeepIncreasingMatches();
                    int count = _matchedTarget.Length;
                    _targetMatches = new int[_targetCount];
                    _previousMatched = new int[count];
                    _nextMatched = new int[count];
                    for (int index = 0, previous = -1; index < count; index++) {
                        _previousMatched[index] = previous;
                        if (_matchedTarget[index] < 0) continue;
                        previous = index;
                        _targetMatches[_matchedTarget[index]]++;
                    }
                    for (int index = count - 1, next = count; index >= 0; index--) {
                        _nextMatched[index] = next;
                        if (_matchedTarget[index] >= 0) next = index;
                    }
                }

                /// <summary>The source's last paragraph when the story ends were paired after the diff, otherwise -1.</summary>
                internal int PairedStoryEnd { get; private set; } = -1;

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
                    DropUnanchoredEmptyMatches();
                }

                /// <summary>
                /// Unpairs empty paragraphs, also ones with only a page break, that sit inside replaced content. One stays paired
                /// only when the paragraph with text next to it on one side, before or after, is paired too (the start and the end of the
                /// story count as paired). Otherwise the pair would pull the new content to wherever the other document had
                /// a blank line; Word's compare shows such blank lines as removed and added with the content around them. The
                /// story's last paragraph keeps its pair.
                /// </summary>
                private void DropUnanchoredEmptyMatches() {
                    var sourceOfTarget = new int[_targetCount];
                    for (int index = 0; index < sourceOfTarget.Length; index++) sourceOfTarget[index] = -1;
                    for (int index = 0; index < _matchedTarget.Length; index++) {
                        if (_matchedTarget[index] >= 0) sourceOfTarget[_matchedTarget[index]] = index;
                    }
                    var dropped = new List<int>();
                    TextNeighbours? sourceNeighbours = null, targetNeighbours = null;
                    for (int index = 0; index < _matchedTarget.Length; index++) {
                        int target = _matchedTarget[index];
                        if (target < 0) continue;
                        if (_sourceTexts[index].Length > 0) {
                            if (!_sourcePlain[index] || !_targetPlain[target] || !string.Equals(_sourceTexts[index], _targetTexts[target], StringComparison.Ordinal) ||
                                SameTableGap(index, target) && (!IsBlankText(_sourceTexts[index]) || IsAnchored(index, target))) continue;
                            dropped.Add(index);
                            _equalApart.Add((index, target));
                            continue;
                        }
                        // A blank line on opposite sides of a kept table would pull deleted text across it.
                        if (!SameTableGap(index, target)) {
                            dropped.Add(index);
                            continue;
                        }
                        // Otherwise keep the last paragraph paired, since its mark can't be tracked.
                        if (target == _targetCount - 1) continue;
                        if (!IsAnchored(index, target)) dropped.Add(index);
                    }
                    foreach (int index in dropped) {
                        sourceOfTarget[_matchedTarget[index]] = -1;
                        _matchedTarget[index] = -1;
                    }

                    bool IsAnchored(int source, int target) {
                        sourceNeighbours ??= new TextNeighbours(_sourceTexts);
                        targetNeighbours ??= new TextNeighbours(_targetTexts);
                        return Anchored(source, target, -1, sourceNeighbours, targetNeighbours) || Anchored(source, target, 1, sourceNeighbours, targetNeighbours);
                    }

                    // Stories that both end with an empty paragraph keep those two paired, as neither mark can be tracked.
                    // Removed paragraphs before it then go before the target's last paragraph instead of ending the story.
                    int lastSource = _matchedTarget.Length - 1, lastTarget = _targetCount - 1;
                    if (_pairsStoryEnds && lastSource >= 0 && lastTarget >= 0 && _matchedTarget[lastSource] < 0 && _sourceTexts[lastSource].Length == 0 && _targetTexts[lastTarget].Length == 0 &&
                        sourceOfTarget[lastTarget] < 0) {
                        _matchedTarget[lastSource] = lastTarget;
                        PairedStoryEnd = lastSource;
                    }
                }

                /// <summary>
                /// Whether the paired paragraphs have the same neighbour on one side: paired paragraphs with text, the same
                /// pair of tables, or the start or end of the story.
                /// </summary>
                private bool Anchored(int sourceIndex, int targetIndex, int step, TextNeighbours sourceNeighbours, TextNeighbours targetNeighbours) {
                    int sourceText = sourceNeighbours.Nearest(sourceIndex, step), targetText = targetNeighbours.Nearest(targetIndex, step);
                    int sourceTable = NeighbourTable(sourceIndex, sourceText, step, anchor => anchor.Source);
                    int targetTable = NeighbourTable(targetIndex, targetText, step, anchor => anchor.Target);
                    if (sourceTable >= 0 || targetTable >= 0) return sourceTable == targetTable;
                    if (sourceText < 0) return targetText < 0 && (step > 0 || !_startsApart);
                    return targetText >= 0 && _matchedTarget[sourceText] == targetText;
                }

                /// <summary>The paired table between the paragraph and its neighbour with text on one side (nearest one), or -1.</summary>
                private int NeighbourTable(int index, int neighbour, int step, Func<TableAnchor, int> place) {
                    int found = -1;
                    for (int table = 0; table < _tables.Count; table++) {
                        // A table with n paragraphs before it sits between paragraphs n - 1 and n.
                        int at = place(_tables[table]);
                        bool between = step > 0
                            ? at > index && (neighbour < 0 || at <= neighbour)
                            : at <= index && (neighbour < 0 || at > neighbour);
                        if (!between) continue;
                        if (found < 0 || (step > 0 ? at < place(_tables[found]) : at >= place(_tables[found]))) found = table;
                    }
                    return found;
                }

                /// <summary>The nearest paragraph with text before and after each paragraph of a story, or -1.</summary>
                private sealed class TextNeighbours {
                    private readonly int[] _before, _after;

                    internal TextNeighbours(string[] texts) {
                        _before = new int[texts.Length];
                        _after = new int[texts.Length];
                        for (int index = 0, nearest = -1; index < texts.Length; index++) {
                            _before[index] = nearest;
                            if (!IsBlankText(texts[index])) nearest = index;
                        }
                        for (int index = texts.Length - 1, nearest = -1; index >= 0; index--) {
                            _after[index] = nearest;
                            if (!IsBlankText(texts[index])) nearest = index;
                        }
                    }

                    internal int Nearest(int index, int step) => step < 0 ? _before[index] : _after[index];
                }

                internal bool SameTableGap(int sourceIndex, int targetIndex) =>
                    TablesBefore(sourceIndex, table => table.Source) == TablesBefore(targetIndex, table => table.Target);

                // The pairs of tables follow each other in both stories.
                private int TablesBefore(int index, Func<TableAnchor, int> place) {
                    int low = 0, high = _tables.Count;
                    while (low < high) {
                        int middle = (low + high) / 2;
                        if (place(_tables[middle]) <= index) low = middle + 1;
                        else high = middle;
                    }
                    return low;
                }

                // Several consecutive paragraphs may have moved across the same
                // table. Their next match inside the box is not a surviving neighbour.
                internal OfficeXmlNode BoxAnchor(int sourceIndex, OfficeXmlNode holder) {
                    int target = Matched(sourceIndex);
                    OfficeXmlNode anchor = holder;
                    foreach (var table in _tables) {
                        if (sourceIndex < table.Source && target >= table.Target) return table.Table;
                        if (sourceIndex >= table.Source && target < table.Target) anchor = table.Table.NextSibling;
                    }
                    return anchor;
                }

                internal OfficeXmlNode FindTable(int sourceIndex) {
                    if (sourceIndex < 0 || sourceIndex >= _matchedTarget.Length || _tables.Count == 0) return default;
                    EnsureOrdered();
                    int previousSource = _previousMatched![sourceIndex], nextSource = _nextMatched![sourceIndex];
                    int previousTarget = previousSource < 0 ? -1 : _matchedTarget[previousSource];
                    int nextTarget = nextSource < _matchedTarget.Length ? _matchedTarget[nextSource] : _targetCount;
                    // The first paired table after the paragraph, if it comes before the next paired paragraph in both stories.
                    TableAnchor? first = null;
                    foreach (TableAnchor table in _tables) {
                        if (table.Source <= sourceIndex || table.Source > nextSource || table.Target <= previousTarget || table.Target > nextTarget) continue;
                        if (first == null || table.Source < first.Value.Source) first = table;
                    }
                    return first?.Table ?? default;
                }

                /// <summary>Whether a source paragraph is paired with the target paragraph <paramref name="targetIndex"/>.</summary>
                internal bool IsTargetMatched(int targetIndex) {
                    EnsureOrdered();
                    return targetIndex >= 0 && targetIndex < _targetCount && _targetMatches![targetIndex] > 0;
                }

                internal void Match(int sourceIndex, int targetIndex) {
                    if (sourceIndex < 0 || sourceIndex >= _matchedTarget.Length || targetIndex < 0 || targetIndex >= _targetCount) return;
                    int replaced = _matchedTarget[sourceIndex];
                    _matchedTarget[sourceIndex] = targetIndex;
                    if (_nextMatched == null) return;
                    _targetMatches![targetIndex]++;
                    if (replaced >= 0) {
                        _targetMatches[replaced]--;
                        return;
                    }
                    for (int index = sourceIndex - 1; index >= _previousMatched![sourceIndex] && index >= 0; index--) _nextMatched[index] = sourceIndex;
                    for (int index = sourceIndex + 1; index <= _nextMatched[sourceIndex] && index < _matchedTarget.Length; index++) _previousMatched[index] = sourceIndex;
                }

                internal int Matched(int sourceIndex) {
                    if (sourceIndex < 0 || sourceIndex >= _matchedTarget.Length) return -1;
                    EnsureOrdered();
                    return _matchedTarget[sourceIndex];
                }

                internal int Find(int sourceIndex) {
                    if (sourceIndex < 0 || sourceIndex >= _matchedTarget.Length || _targetCount == 0) {
                        return Math.Max(0, Math.Min(sourceIndex, _targetCount));
                    }

                    EnsureOrdered();
                    int next = _nextMatched![sourceIndex];
                    // Nothing after it was matched: it goes at the end of the story, after any new paragraphs there, as
                    // Word's compare shows new content before what it replaced.
                    return next < _matchedTarget.Length ? _matchedTarget[next] : _targetCount;
                }
            }
        }

        /// <summary>The paragraphs of a document's stories in order, with each story's own paragraphs listed once.</summary>
        private sealed class RedlineParagraphList : List<RedlineParagraphEntry> {
            private Dictionary<string, List<RedlineParagraphEntry>>? _stories;

            /// <summary>The formatting of each story's last paragraph, by the story's container, as it was before any change was tracked.</summary>
            internal Dictionary<OfficeXmlNode, OfficeXmlNode> EndProperties { get; } = new();

            /// <summary>Keeps <see cref="EndProperties"/>. A story that doesn't end with a paragraph has none.</summary>
            internal void KeepEndProperties() {
                foreach (OfficeXmlNode container in this.Select(entry => entry.Container).Distinct()) {
                    OfficeXmlNode last = container.LastChild;
                    while (last.Exists && (last.Is(W, "sectPr") || IsParagraphNeighbor(last))) last = last.PreviousSibling;
                    if (last.Is(W, "p")) EndProperties[container] = last.Child(W, "pPr").Exists ? last.Child(W, "pPr").Clone() : default;
                }
            }

            /// <summary>The paragraphs of one story. Call it only when the list is complete.</summary>
            internal IReadOnlyList<RedlineParagraphEntry> Story(string partKey) {
                if (_stories == null) {
                    _stories = new Dictionary<string, List<RedlineParagraphEntry>>(StringComparer.Ordinal);
                    foreach (RedlineParagraphEntry entry in this) {
                        if (!_stories.TryGetValue(entry.PartKey, out List<RedlineParagraphEntry>? story)) _stories.Add(entry.PartKey, story = new());
                        story.Add(entry);
                    }
                }
                return _stories.TryGetValue(partKey, out List<RedlineParagraphEntry>? paragraphs) ? paragraphs : Array.Empty<RedlineParagraphEntry>();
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
