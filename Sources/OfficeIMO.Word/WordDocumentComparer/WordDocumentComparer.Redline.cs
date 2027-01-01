using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public static partial class WordDocumentComparer {
        private static void WriteOutputDocument(WordDocument source, WordDocument target, string outputPath, WordComparisonResult result,
            WordComparisonOptions options) {
            if (options.OutputMode == WordComparisonOutputMode.TrackedChanges &&
                result.Findings.Any(finding => finding.Scope == WordComparisonScope.Shape) &&
                (!TracksShapes(options) || HoldsTextBox(source) || HoldsTextBox(target))) {
                result.AddLimitation(new WordComparisonLimitation(
                    OfficeDiagnosticCodes.RedlineShapeInPlaceTextFallback,
                    "Changes to the outline, size or position of a text box are reported in the comparison result only; the tracked-changes document has revisions for its text.",
                    result.Findings.Any(finding => finding.Scope == WordComparisonScope.Shape && finding.ChangeKind != WordComparisonChangeKind.Inserted),
                    result.Findings.Any(finding => finding.Scope == WordComparisonScope.Shape && finding.ChangeKind != WordComparisonChangeKind.Deleted)));
            }

            static bool HoldsTextBox(WordDocument document) =>
                BodyOf(WordPackageView.For(document).Main) is { Exists: true } body && body.DescendantElements(W, "txbxContent").Any();

            EnsureOutputDirectory(outputPath);
            if (string.IsNullOrWhiteSpace(options.RevisionAuthor)) {
                options = options.WithRevisionAuthor(DefaultRevisionAuthor(target));
            }

            if (options.OutputMode == WordComparisonOutputMode.TrackedChanges) {
                WriteTrackedChangesDocument(source, target, outputPath, result, options);
                return;
            }

            using WordDocument document = WordDocument.Create(outputPath);
            document.AddParagraph("Word Comparison Redline").SetStyle(WordParagraphStyle.Heading1);
            document.AddParagraph(WordComparisonReportWriter.ToTextSummary(result));

            if (options.IncludeSummary) {
                AppendRedlineSummary(document, result);
            }

            if (options.IncludeFindingsTable) {
                AppendRedlineFindingsTable(document, result);
            }

            if (ShouldAppendTrackedRedlineFindings(options)) {
                AppendTrackedRedlineFindings(document, result, options);
            }

            document.Save();
        }

        /// <summary>The author Word's compare labels its changes with: the edited document's last author, else "Comparison".</summary>
        private static string DefaultRevisionAuthor(WordDocument target) {
            string? author = target.Properties.LastModifiedBy;
            return string.IsNullOrWhiteSpace(author) ? "Comparison" : author!.Trim();
        }

        private static void ValidateOutputPath(string? sourcePath, string? targetPath, string outputPath) {
            string outputFullPath = Path.GetFullPath(outputPath);

            if (!string.IsNullOrEmpty(sourcePath) && OfficeIMO.Internal.OfficePathIdentity.AreEquivalent(outputFullPath, sourcePath!)) {
                throw new InvalidOperationException("Comparison output must be written to a different path than the source document.");
            }

            if (!string.IsNullOrEmpty(targetPath) && OfficeIMO.Internal.OfficePathIdentity.AreEquivalent(outputFullPath, targetPath!)) {
                throw new InvalidOperationException("Comparison output must be written to a different path than the target document.");
            }
        }

        /// <summary>
        /// Word can hang or fail to export when a removed table follows a floating shape or an inserted table.
        /// Mark the separator both inserted and deleted so either resolution removes it.
        /// </summary>
        private static void SeparateRemovedTables(OfficeXmlNode container, WordComparisonOptions options) {
            foreach (OfficeXmlNode table in container.DescendantElements(W, "tbl").ToList()) {
                if (!table.Elements(W, "tr").Any(row => row.Child(W, "trPr").Child(W, "del").Exists)) continue;
                OfficeXmlNode previous = table.PreviousSibling;
                while (!previous.IsNone && !previous.Is(W, "p") && !previous.Is(W, "tbl") && !previous.Is(W, "sdt") && !previous.Is(W, "customXml")) {
                    previous = previous.PreviousSibling;
                }
                bool insertedTable = table.Parent.Is(W, "body") && previous.Is(W, "tbl") && previous.Child(W, "tr").Exists &&
                    previous.Elements(W, "tr").All(row => row.Child(W, "trPr").Child(W, "ins").Exists) &&
                    table.Elements(W, "tr").All(row => row.Child(W, "trPr").Child(W, "del").Exists);
                if (!insertedTable && !(previous.Is(W, "p") && AnchorsFloatingShape(previous))) continue;
                OfficeXmlNode separator = table.CreateElement(W, "p");
                table.Parent.InsertBefore(separator, table);
                TrackPassingMark(separator, options);
            }

            // A picture removed together with the table stood right before it in the original too. Text boxes need the separator.
            static bool AnchorsFloatingShape(OfficeXmlNode paragraph) =>
                paragraph.DescendantElements(Wp, "anchor").Any(shape => !shape.AncestorOrSelf(W, "del").Exists || shape.DescendantElements(W, "txbxContent").Any()) ||
                paragraph.DescendantElements(W, "pict").Any(picture => picture.DescendantElements(W, "txbxContent").Any());
        }

        /// <summary>Marks a paragraph's mark as both added and removed, so it goes whether the changes are accepted or rejected.</summary>
        private static void TrackPassingMark(OfficeXmlNode paragraph, WordComparisonOptions options) {
            TrackParagraphMark(paragraph, "ins", options);
            OfficeXmlNode properties = paragraph.Child(W, "pPr").Child(W, "rPr");
            if (properties.Child(W, "del").Exists) return;
            OfficeXmlNode deleted = properties.CreateElement(W, "del");
            SetRevisionAttributes(deleted, options.RevisionAuthor, options.RevisionDate ?? DateTimeOffset.UtcNow);
            properties.Child(W, "ins").InsertAfterSelf(deleted);
        }

        private static void EnsureOutputDirectory(string outputPath) {
            string? directory = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(directory)) {
                Directory.CreateDirectory(directory);
            }
        }

        // Table, row and picture comparisons pair in order after skipping insertions
        // and deletions. Unchanged pairs have no finding of their own.
        private static IEnumerable<MatchedIndexPair> RedlinePairs(WordComparisonResult result, WordComparisonScope scope,
            int sourceCount, int targetCount) =>
            RedlinePairs(result.Placements.Where(item => item.Scope == scope), sourceCount, targetCount);

        private static IEnumerable<MatchedIndexPair> RedlinePairs(IEnumerable<WordComparisonFinding> findings, int sourceCount, int targetCount) {
            var deleted = new HashSet<int>();
            var inserted = new HashSet<int>();
            foreach (var finding in findings) {
                if (finding.ChangeKind == WordComparisonChangeKind.Deleted && finding.SourceIndex is int oldIndex) deleted.Add(oldIndex);
                if (finding.ChangeKind == WordComparisonChangeKind.Inserted && finding.TargetIndex is int newIndex) inserted.Add(newIndex);
            }
            int source = 0, target = 0;
            while (source < sourceCount && target < targetCount) {
                if (deleted.Contains(source)) source++;
                else if (inserted.Contains(target)) target++;
                else yield return new MatchedIndexPair(source++, target++);
            }
        }

        // A deleted copy must survive rejection of the drawing. Block copies
        // can sit beside its holder, inline anchors must be outside it already.
        private static OfficeXmlNode RestorationAnchor(OfficeXmlNode candidate, bool block = false, OfficeXmlNode source = default) {
            // Paragraph deletion runs before added drawings are registered.
            if (block) return OutsideTextBoxesOf(candidate, source);
            if (RedlineStories.Active?.Boxes.Runs is { Count: > 0 } runs && InsertedBoxHolder(candidate, runs).Exists) return default;
            return candidate;
        }

        private static OfficeXmlNode InsertedBoxHolder(OfficeXmlNode node, HashSet<OfficeXmlNode> insertedBoxRuns) {
            for (; node.Exists; node = node.Parent) {
                if (insertedBoxRuns.Contains(node)) return AncestorW(node, "p");
            }
            return default;
        }

        /// <summary>
        /// Breaks, tabs and text some producers write directly in a paragraph. Word reads them as runs, and only a run can be tracked.
        /// </summary>
        private static IEnumerable<OfficeXmlNode> BareRunContent(OfficeXmlNode container) =>
            container.IsNone ? Enumerable.Empty<OfficeXmlNode>() : container.DescendantElements(W, "p")
                .SelectMany(paragraph => paragraph.Children().ToList().Where(child => child.NamespaceId == W && child.LocalName is "br" or "cr" or "tab" or "t" && child.Parent.Is(W, "p")));

        private static void WriteTrackedChangesDocument(WordDocument sourceDocument, WordDocument targetDocument, string outputPath, WordComparisonResult result, WordComparisonOptions options) {
            // A generated TOC refresh would overwrite redline edits to stored entries.
            using WordDocument document = targetDocument.CreateWritableSnapshot(preserveGeneratedToc: false);
            if (document._ownedModel is { } model) {
                WordOwnedEdits.PrepareBodyEdit(model);
                model.MarkChanged();
            }
            WordPackageView source = WordPackageView.For(sourceDocument);
            WordPackageView target = WordPackageView.For(document);
            // Tracked changes can't cover two versions of the same text, so only the one that is read stays, as in Word's compare.
            // The caller's original isn't changed: a copy is, when it holds such text.
            using WordDocument? readSource = GetRedlineImageContainers(source).Any(container => WordAlternateContentResolver.HasSelectableText(container.Container) || BareRunContent(container.Container).Any())
                ? sourceDocument.CreateWritableSnapshot(preserveGeneratedToc: true) : null;
            var wrappedRuns = new HashSet<OfficeXmlNode>();
            if (readSource != null) {
                source = WordPackageView.For(readSource);
                foreach (RedlineImageContainer container in GetRedlineImageContainers(source)) PrepareText(container.Container);
            }
            foreach (RedlineImageContainer container in GetRedlineImageContainers(target)) PrepareText(container.Container);

            void PrepareText(OfficeXmlNode container) {
                WordAlternateContentResolver.FlattenSelectedText(container);
                foreach (OfficeXmlNode content in BareRunContent(container).ToList()) {
                    OfficeXmlNode run = content.Parent.InsertBefore(content.CreateElement(W, "r"), content);
                    content.Remove();
                    run.Append(content);
                    wrappedRuns.Add(run);
                }
            }
            // Read before any rewrite: which stories the comparison paired, and what the target's headers and footers held.
            using RedlineStories stories = RedlineStories.Begin(source, target, result, options);
            stories.WrappedRuns = wrappedRuns;
            List<RedlineTableEntry>? sourceTables = null, targetTables = null;
            stories.PrepareMixedCells(result, ref sourceTables, ref targetTables);
            // Read before any rewrite, so hyperlinks are numbered as the comparison numbered them.
            List<OfficeXmlNode> sourceHyperlinks = GetRedlineHyperlinks(source);
            List<OfficeXmlNode> targetHyperlinks = GetRedlineHyperlinks(target);
            List<OfficeXmlNode> targetHyperlinkRoots = targetHyperlinks.Select(RootElement).ToList();
            HashSet<OfficeXmlNode> targetOwnRemovals = GetRedlineOwnRemovals(target);
            List<OfficeXmlNode> sourceControls = GetRedlineContentControlEntries(source).Select(entry => entry.ContentControl).ToList();
            List<OfficeXmlNode> targetControls = GetRedlineContentControlEntries(target).Select(entry => entry.ContentControl).ToList();
            HashSet<OfficeXmlNode> targetOwnControls = new(targetControls);
            // Controls without text that were filled in: their whole content is new, the controls themselves aren't. Text is what the
            // content control pass writes as the original's.
            HashSet<OfficeXmlNode> filledControls = new(RedlinePairs(result, WordComparisonScope.ContentControl, sourceControls.Count, targetControls.Count)
                .Where(pair => NormalizeFeatureText(InnerText(sourceControls[pair.SourceIndex])).Length == 0 && !HoldsObjects(sourceControls[pair.SourceIndex])).Select(pair => targetControls[pair.TargetIndex]));
            BeginCarryingComments(source, target, document);
            BeginCarryingNumbering(source, target, document);
            HashSet<int> rewrittenParagraphs = ApplyParagraphFindings(
                source,
                target,
                result,
                options,
                out IReadOnlyList<RedlineParagraphEntry> sourceParagraphs,
                out RedlineParagraphList targetParagraphs,
                out Dictionary<OfficeXmlNode, OfficeXmlNode> deletedParagraphCopies,
                out HashSet<WordComparisonFinding> unrelatedParagraphPairs);
            ApplyRunFindings(sourceParagraphs, targetParagraphs, result, options, rewrittenParagraphs);
            var insertedBoxRuns = stories.Boxes.Runs;
            TrackAddedTextBoxes(source, target, options, targetOwnRemovals, insertedBoxRuns);
            var pairedTables = PairedBodyTables(source, target, result);
            foreach (var pair in pairedTables) stories.Boxes.KeptTables[pair.Source] = pair.Target;
            var paragraphPlaces = new DeletedParagraphPlaces(sourceParagraphs, targetParagraphs, result, unrelatedParagraphPairs, pairedTables);
            Dictionary<(string PartKey, int LocalIndex), RedlineParagraphEntry> targetByPlace = targetParagraphs
                .GroupBy(entry => (entry.PartKey, entry.LocalIndex)).ToDictionary(group => group.Key, group => group.First());
            // Equal text on different sides of a kept table is one paragraph unless it went in as removed and added.
            Dictionary<OfficeXmlNode, RedlineParagraphEntry> equalApart = paragraphPlaces.EqualTextApart(sourceParagraphs, targetParagraphs)
                .Where(pair => !deletedParagraphCopies.ContainsKey(pair.Source.Paragraph)).ToDictionary(pair => pair.Source.Paragraph, pair => pair.Target);
            RedlineParagraphEntry? MatchedTarget(RedlineParagraphEntry sourceEntry) =>
                paragraphPlaces.Matched(sourceEntry) is int local && local >= 0 &&
                targetByPlace.TryGetValue((sourceEntry.PartKey, local), out RedlineParagraphEntry? targetEntry) ? targetEntry
                : equalApart.TryGetValue(sourceEntry.Paragraph, out targetEntry) ? targetEntry : null;
            CarryUnchangedParagraphComments(source, target, sourceParagraphs, MatchedTarget);
            Dictionary<OfficeXmlNode, RedlineParagraphEntry> sourceByParagraph = sourceParagraphs
                .GroupBy(entry => entry.Paragraph).ToDictionary(group => group.Key, group => group.First());
            // What a source paragraph became in the redline: its deleted copy or the target paragraph it was matched with.
            OfficeXmlNode TargetForSourceParagraph(OfficeXmlNode sourceParagraph) =>
                deletedParagraphCopies.TryGetValue(sourceParagraph, out OfficeXmlNode copy) ? copy
                : sourceByParagraph.TryGetValue(sourceParagraph, out RedlineParagraphEntry? entry) && MatchedTarget(entry) is { } matched ? matched.Paragraph
                : stories.Boxes.KeptCells.TryGetValue(sourceParagraph, out var cell) ? cell : default;
            var rowControls = new List<(OfficeXmlNode Row, OfficeXmlNode Control, Action Insert)>();
            var moves = new List<(RedlineParagraphEntry Source, OfficeXmlNode Holder)>();
            if (insertedBoxRuns.Count != 0) {
                foreach (var entry in sourceParagraphs) {
                    if (BlockContainer(entry.Paragraph).Is(W, "body") && !deletedParagraphCopies.ContainsKey(entry.Paragraph) &&
                        MatchedTarget(entry) is { } match &&
                        InsertedBoxHolder(AncestorW(match.Paragraph, "txbxContent"), insertedBoxRuns) is { Exists: true } holder) {
                        stories.Boxes.Add(entry.Paragraph, match.Paragraph);
                        moves.Add((entry, holder));
                        if (SingleBlockWrapper(entry.Paragraph) is { Exists: true } wrapper) stories.Boxes.Wrappers.Add(wrapper);
                    }
                }
            }
            // Keep the table indices from before restoration adds nested tables.
            bool ReuseMark(OfficeXmlNode holder) => GetParagraphText(holder).Length == 0 && !deletedParagraphCopies.ContainsValue(holder) &&
                !targetParagraphs.Any(candidate => candidate.Paragraph == holder);
            if (insertedBoxRuns.Count != 0) {
                sourceTables ??= GetRedlineTableEntries(source);
                targetTables ??= GetRedlineTableEntries(target);
                var shared = new HashSet<OfficeXmlNode>();
                foreach (var group in moves.GroupBy(move => move.Holder)) {
                    var paragraph = group.First().Source.Paragraph;
                    if (group.Count() == 1 && paragraphPlaces.BoxAnchor(group.First().Source, group.Key) == group.Key && ReuseMark(group.Key) &&
                        (!paragraph.Child(W, "pPr").Child(W, "sectPr").Exists || !HasFollowingParagraph(group.Key))) shared.Add(paragraph);
                }
                stories.Boxes.Prepare(sourceTables, targetTables, result, options, stories, shared.Contains, TargetForSourceParagraph,
                    source, targetOwnRemovals, deletedParagraphCopies);
            }
            stories.Boxes.IncludeDeletedParagraphs(deletedParagraphCopies.Keys);
            ApplyContentControlFindings(source, target, result, options, targetOwnControls, TargetForSourceParagraph, rowControls);
            moves.RemoveAll(move => stories.IsInDeletedBlockControl(move.Source.Paragraph));
            if (moves.Count != 0) {
                foreach (var group in moves.GroupBy(move => move.Holder)) {
                    var holder = group.Key;
                    // Only a paragraph on the holder's side of every retained table
                    // can share its mark. The others need their own source neighbours.
                    var last = group.Select(move => move.Source).LastOrDefault(entry => paragraphPlaces.BoxAnchor(entry, holder) == holder);
                    bool reuseMark = ReuseMark(holder);
                    var section = last == null ? default : last.Paragraph.Child(W, "pPr").Child(W, "sectPr");
                    bool separateSection = reuseMark && section.Exists && HasFollowingParagraph(holder);
                    // An empty holder replaces the whole group. Its pictures belong to
                    // the edited side, even when a logo kept its original position.
                    if (reuseMark) {
                        WrapUntrackedRuns(holder, "ins", options, options.RevisionDate ?? DateTimeOffset.UtcNow,
                            run => AncestorW(run, "p") == holder && HasPicture(run));
                    }
                    if ((reuseMark && last == null) || separateSection) {
                        TrackParagraphMark(holder, "ins", options);
                    } else if (reuseMark && last != null && section.Exists && !holder.Child(W, "pPr").Child(W, "sectPr").Exists) {
                        // A final mark has no next paragraph to join. Keep the break on
                        // that mark so accepting its deletion removes just the break.
                        TrackParagraphMark(holder, "del", options);
                        var properties = holder.Child(W, "pPr");
                        properties.InsertOrdered(ImportWordDiffElement(holder, section), WPPrView.Order);
                        KeepDeletedSectionBreak(properties, last.Paragraph);
                    }
                    foreach (var (entry, _) in group) {
                        if (reuseMark && !separateSection && entry == last) {
                            RestoreTextBoxAnchor(entry.Paragraph, holder, options);
                            deletedParagraphCopies[entry.Paragraph] = holder;
                        } else {
                            var anchor = paragraphPlaces.BoxAnchor(entry, holder);
                            deletedParagraphCopies[entry.Paragraph] = InsertDeletedParagraph(target, targetParagraphs, entry,
                                paragraphPlaces.Find(entry), GetParagraphText(entry.Paragraph), options,
                                beforeTable: reuseMark || anchor != holder ? anchor : paragraphPlaces.FindTable(entry));
                        }
                        stories.Boxes.TrackMarkers(deletedParagraphCopies[entry.Paragraph], options);
                    }
                }
                OrderDeletedCopies(sourceParagraphs, deletedParagraphCopies, null, options);
                foreach (var wrapper in stories.Boxes.Wrappers) {
                    var paragraph = wrapper.DescendantElements(W, "p").First();
                    if (!deletedParagraphCopies.TryGetValue(paragraph, out var restored)) continue;
                    var copy = restored.Parent.InsertBefore(ImportWordDiffElement(restored, wrapper), restored);
                    var placeholder = copy.DescendantElements(W, "p").First();
                    restored.Tree!.MoveWithLeadingMarkup(restored.Node, placeholder.Parent.Node, placeholder.Node);
                    placeholder.RemoveKeepingLeadingMarkup();
                    TrackDeletedMarkup(copy, options);
                }
            }

            ApplyImageFindings(source, target, result, options, targetOwnRemovals, stories.Boxes, TargetForSourceParagraph, deletedParagraphCopies);

            sourceTables ??= GetRedlineTableEntries(source);
            targetTables ??= GetRedlineTableEntries(target);
            // Read before any row or cell is added.
            var tablePlaces = new TablePlaces(targetTables, result);
            // Cell copies need to know which pictures will disappear with inserted rows.
            // Deleted rows must still wait until cells have used the original target indices.
            var trackedRows = new HashSet<OfficeXmlNode>();
            ApplyTableRowFindings(sourceTables, targetTables, result, options, stories.Boxes, trackedRows, WordComparisonChangeKind.Inserted);
            ApplyTableCellFindings(target, sourceTables, targetTables, result, options, stories.Boxes);
            ApplyTableRowFindings(sourceTables, targetTables, result, options, stories.Boxes, trackedRows, WordComparisonChangeKind.Deleted);
            ApplyTableFindings(sourceTables, targetTables, trackedRows, target, result, options, TargetForSourceParagraph, stories.Boxes);
            foreach (var picture in stories.Boxes.PendingPictures) {
                if (!InRestoredRow(picture.Source) && !stories.KeepsPictureInDeletedBlockControlTable(picture.Source)) picture.Restore();
            }
            bool InRestoredRow(OfficeXmlNode node) {
                for (; node.Exists; node = node.Parent) {
                    if (node.Is(W, "tr") && trackedRows.Contains(node)) return true;
                }
                return false;
            }
            stories.Boxes.TrackStandaloneHolders(BodyOf(source.Main), TargetForSourceParagraph, options);
            foreach (var item in rowControls) {
                if (trackedRows.Contains(item.Row) || stories.RestoredControls.Contains(item.Control)) continue;
                if (stories.TargetCell(item.Control).IsNone) item.Insert();
            }
            // After the table passes, so the tables a removed control brings back don't shift the tables they pair.
            // A removed control brings its own paragraphs back, so the ones they were paired with are new after all.
            var restoredInControls = sourceParagraphs.Where(entry => stories.IsInDeletedBlockControl(entry.Paragraph))
                .Select(MatchedTarget).OfType<RedlineParagraphEntry>().ToList();
            stories.FillDeletedBlockControls();
            TrackLinksOnUnchangedText(sourceHyperlinks, targetHyperlinks, sourceParagraphs, TargetForSourceParagraph, result, options);
            HashSet<WordComparisonFinding> trackedHyperlinks = ApplyHyperlinkFindings(target, sourceHyperlinks, targetHyperlinks, result, options);
            stories.VerifyMixedCells();
            // Before the stories, so a section break that comes back with a removed box gets its headers and footers.
            TrackBodyShapes(source, target, options, targetOwnRemovals, deletedParagraphCopies, TargetForSourceParagraph);
            stories.Write(TargetForSourceParagraph);
            AddStoryTrackedHyperlinks(stories, sourceHyperlinks, targetHyperlinkRoots, result, options, trackedHyperlinks);
            WriteChangedLinksAsFields(target);
            TrackStoryShapes(target, options, targetOwnRemovals, deletedParagraphCopies, TargetForSourceParagraph, stories);
            AddReportOnlyFindingsLimitation(result, trackedHyperlinks, options);
            FinishCarryingComments(target, options);
            RemoveUnpairedCarriedBookmarks(target.Main, options, TargetForSourceParagraph);
            // Note paragraphs aren't paired here, so a note's carried bookmark keeps only what was carried whole.
            if (target.Main != null) {
                foreach (string type in new[] { WordPackageView.FootnotesRelationshipType, WordPackageView.EndnotesRelationshipType }) {
                    RemoveUnpairedCarriedBookmarks(target.Main.FirstPart(type), options, static _ => default);
                }
            }
            var addedBlanks = new HashSet<OfficeXmlNode>(targetParagraphs.Where(entry => IsEmptyBodyParagraph(entry) && !paragraphPlaces.IsMatched(entry)).Select(entry => entry.Paragraph));
            var replacedBlanks = new HashSet<OfficeXmlNode>(restoredInControls.Where(IsEmptyBodyParagraph).Select(entry => entry.Paragraph));
            addedBlanks.UnionWith(replacedBlanks);
            var placedParagraphs = new HashSet<OfficeXmlNode>(sourceParagraphs.Select(entry => TargetForSourceParagraph(entry.Paragraph)).Where(place => place.Exists));
            placedParagraphs.ExceptWith(restoredInControls.Select(entry => entry.Paragraph));
            // Every story the paragraphs were compared in: the body, and headers, footers and notes still in place.
            foreach (OfficeXmlNode container in targetParagraphs.Select(entry => entry.Container).Distinct().Where(container => container.IsAttached).ToList()) {
                var mergedParagraphs = MergeInsertedTextIntoFollowingDeletedParagraphs(container, options);
                AlignDeletedEquationBlock(container, mergedParagraphs, options);
                SeparateRemovedTables(container, options);
                TrackAddedParagraphsBeforeRemovedTables(container, placedParagraphs, options);
                ReleaseLooseMerges(container);
                TrackAddedPictureParagraphs(container, placedParagraphs, options);
                OfficeXmlNode passingEnd = KeepEditedStoryEnd(container, mergedParagraphs, targetParagraphs, options);
                JoinNewTextWithRemovedParagraphs(container, mergedParagraphs, addedBlanks, passingEnd, options);
                TrackAddedParagraphMarks(container, placedParagraphs, replacedBlanks, options);
                string partKey = targetParagraphs.First(entry => entry.Container == container).PartKey;
                TrackAddedStoryEnd(container, sourceParagraphs.LastOrDefault(entry => entry.PartKey == partKey)?.Paragraph ?? default, options);
                OrderReplacedParagraphs(container, options);
                KeepRemovedMarkProperties(container);
                TrackChangedControls(container, targetOwnControls, filledControls, options);
            }
            ReturnBorrowedMarks(sourceParagraphs, placedParagraphs, TargetForSourceParagraph);
            // Once it is settled which marks stay.
            foreach (RedlineParagraphEntry entry in sourceParagraphs) {
                if (TargetForSourceParagraph(entry.Paragraph) is not { Exists: true, IsAttached: true } kept) continue;
                TrackKeptMarkFormatting(entry.Paragraph, kept, options);
                TrackKeptList(entry.Paragraph, kept, options);
            }
            // Rejecting a new paragraph's mark takes its formatting away with it, so there is no earlier formatting to give back.
            // Word reads such a change as formatting of the mark and shows an empty line in the wrong size.
            foreach (RedlineParagraphEntry entry in targetParagraphs) {
                OfficeXmlNode properties = entry.Paragraph.Child(W, "pPr"), mark = properties.Child(W, "rPr");
                if (!mark.Child(W, "ins").Exists) continue;
                foreach (OfficeXmlNode change in new[] { properties.Child(W, "pPrChange"), mark.Child(W, "rPrChange") }) {
                    if (change.Exists && change.Attribute(W, "author") == options.RevisionAuthor) change.Remove();
                }
            }
            foreach (RedlineImageContainer container in GetRedlineImageContainers(target)) FormatTrackedEquationFrames(container.Container);
            TrackTableFormatting(sourceTables, targetTables, result, options, stories.Boxes, tablePlaces);
            var editedStyleIds = new HashSet<string>(target.Main is { } main ? StyleIds(StylesOf(main)) : Array.Empty<string>(), StringComparer.Ordinal);
            CarryStyles(source, target);
            KeepSourceBaseFormatting(source, target, editedStyleIds, options);
            FinishCarryingNumbering(target);
            WordContentParts.Separate(target);

            document.Save(outputPath,
                new WordSaveOptions { SignatureMutationPolicy = OfficeSignatureMutationPolicy.PreserveSignatureMarkup });
        }

        private static bool HasTrackedText(WordComparisonFinding finding) {
            return !string.IsNullOrEmpty(finding.SourceText) || !string.IsNullOrEmpty(finding.TargetText);
        }

        private static OfficeXmlNode InsertRedlineCopy(OfficeXmlNode parent, OfficeXmlNode copy, OfficeXmlNode before = default) {
            if (ReferenceEquals(parent.Tree, copy.Tree)) return parent.InsertBefore(copy, before);

            byte[] markup = copy.OuterXmlPreservingMarkup();
            OfficeXmlTree fragment = OfficeXmlTree.Parse(markup, markup.Length, parent.Tree?.Namespaces ?? new OfficeXmlNamespaces.Table());
            OfficeXmlNode inserted = parent.InsertFragment(fragment, before, before.Exists ? before.PreviousSibling : parent.LastChild);
            WordPackageView.CopyGridNormalizationState(copy, inserted);
            return inserted;
        }

        private static void RewriteParagraphWithTrackedText(OfficeXmlNode paragraph, string? sourceText, string? targetText, WordComparisonOptions options) {
            foreach (OfficeXmlNode child in paragraph.Children().ToList().Where(child => !child.Is(W, "pPr") && !ShouldPreserveParagraphRedlineChild(child)).ToList()) {
                child.RemoveKeepingLeadingMarkup();
            }

            // The new text comes before the text it replaces, as in Word's compare.
            OfficeXmlNode insertionPoint = paragraph.Children().ToList().FirstOrDefault(child => !child.Is(W, "pPr"));
            if (!string.IsNullOrEmpty(targetText)) {
                paragraph.InsertBefore(CreateInsertedRun(paragraph, targetText!, options), insertionPoint);
            }

            if (!string.IsNullOrEmpty(sourceText)) {
                paragraph.InsertBefore(CreateDeletedRun(paragraph, sourceText!, options), insertionPoint);
            }
        }

        private static bool ShouldPreserveParagraphRedlineChild(OfficeXmlNode child) {
            if (HasDescendant(child, W, "t") || HasDescendant(child, W, "delText")) {
                return false;
            }

            if (!child.Is(W, "r")) {
                return true;
            }

            return child.Children().ToList().Any(runChild => !runChild.Is(W, "rPr") && !runChild.Is(W, "t"));
        }

        private static void ApplyRunFinding(OfficeXmlNode paragraph, int runIndex, WordComparisonFinding finding, WordComparisonOptions options) {
            List<OfficeXmlNode> runs = GetDirectParagraphRuns(paragraph);
            if (runs.Count == 0) {
                RewriteParagraphWithTrackedText(paragraph, finding.SourceText, finding.TargetText, options);
                return;
            }

            int boundedRunIndex = Math.Max(0, Math.Min(runIndex, runs.Count - 1));
            OfficeXmlNode targetRun = runs[boundedRunIndex];
            OfficeXmlNode parent = targetRun.Parent.IsNone ? paragraph : targetRun.Parent;
            bool insertTrailingDeletion = finding.ChangeKind == WordComparisonChangeKind.Deleted && runIndex >= runs.Count;

            if (finding.ChangeKind != WordComparisonChangeKind.Deleted && !string.IsNullOrEmpty(finding.TargetText)) {
                parent.InsertBefore(CreateInsertedRun(parent, finding.TargetText!, options), targetRun);
            }

            if (finding.ChangeKind != WordComparisonChangeKind.Inserted && !string.IsNullOrEmpty(finding.SourceText)) {
                OfficeXmlNode deletedRun = CreateDeletedRun(parent, finding.SourceText!, options);
                if (insertTrailingDeletion) {
                    targetRun.InsertAfterSelf(deletedRun);
                } else {
                    parent.InsertBefore(deletedRun, targetRun);
                }
            }

            if (finding.ChangeKind != WordComparisonChangeKind.Deleted) {
                targetRun.Remove();
            }
        }

        private static IEnumerable<WordComparisonFinding> OrderedTableFindings(WordComparisonResult result, WordComparisonScope scope) =>
            result.Findings.Where(item => item.Scope == scope)
                .OrderBy(item => item.ChangeKind == WordComparisonChangeKind.Deleted ? item.SourceIndex ?? int.MaxValue : -1);

        private static void ApplyTableCellFindings(WordPackageView targetDocument, IReadOnlyList<RedlineTableEntry> sourceTables,
            IReadOnlyList<RedlineTableEntry> targetTables, WordComparisonResult result, WordComparisonOptions options, BoxMoves moves) {
            var rewrittenCells = new HashSet<string>(StringComparer.Ordinal);
            var placedCells = new Dictionary<OfficeXmlNode, int>();
            var restoredCells = new HashSet<OfficeXmlNode>();
            // Only the changed cells can bring empty colours into a table that was cleaned once.
            var cleanedTables = new HashSet<int>();
            void RemoveEmptyColors(int table, OfficeXmlNode changed) => RemoveEmptyWordColorAttributes(cleanedTables.Add(table) ? targetTables[table].Table : changed);
            // Resolve target indices before deleted cells shift them.
            foreach (WordComparisonFinding finding in OrderedTableFindings(result, WordComparisonScope.TableCell)) {
                if (!ShouldTrackFinding(finding, options) ||
                    !TryParseTableCellLocation(finding.Location, out int tableIndex, out int rowIndex, out int cellIndex) ||
                    tableIndex < 0 ||
                    tableIndex >= targetTables.Count || moves.BoxedTables.Contains(targetTables[tableIndex].Table) ||
                    rowIndex < 0 ||
                    !HasTrackedText(finding) && !(finding.ChangeKind == WordComparisonChangeKind.Deleted && options.TrackTextFindings) ||
                    // The properties of the cell record how it was merged before.
                    finding.ChangesOnlyCellShape && options.TrackFormattingFindings && options.CompareEffectiveFormatting ||
                    // A formatting change in a cell is reported, not rewritten as deleted and inserted text.
                    finding.Message == TableCellFormattingChangedMessage) {
                    continue;
                }

                switch (finding.ChangeKind) {
                    case WordComparisonChangeKind.Modified:
                    case WordComparisonChangeKind.Inserted:
                        List<OfficeXmlNode> rows = targetTables[tableIndex].Rows;
                        if (rowIndex >= rows.Count) {
                            continue;
                        }

                        OfficeXmlNode row = rows[rowIndex];
                        List<OfficeXmlNode> cells = RowCells(row);
                        string cellKey = CreateTableCellKey(tableIndex, rowIndex, cellIndex);
                        if (rewrittenCells.Contains(cellKey)) {
                            continue;
                        }

                        if (cellIndex >= 0 && cellIndex < cells.Count) {
                            OfficeXmlNode cell = cells[cellIndex];
                            if (moves.PictureCells.Contains(cell)) continue;
                            if (finding.ChangeKind == WordComparisonChangeKind.Inserted && (cell.Child(W, "tbl").Exists || HoldsContentBesideText(cell))) {
                                foreach (var paragraph in CellParagraphs(cell).ToList()) TrackInsertedParagraph(paragraph, GetParagraphText(paragraph), options);
                            } else if (!TryTrackCellWords(targetDocument, sourceTables, tableIndex, cell, finding, result, options)) {
                                RewriteCellWithTrackedText(cells[cellIndex], finding.SourceText, finding.TargetText, options);
                                if (finding.ModifiedCellSourceRow is int sourceRow && finding.SourceIndex is int sourceCell &&
                                    result.ModifiedTableSources.TryGetValue(tableIndex, out int sourceTable) && sourceTable < sourceTables.Count &&
                                    finding.SourceText != null && finding.SourceText.Contains(CellParagraphSeparator) &&
                                    !string.IsNullOrEmpty(finding.TargetText) && !finding.TargetText!.Contains(CellParagraphSeparator)) {
                                    KeepDeletedCellParagraphs(sourceTables[sourceTable], sourceRow, sourceCell,
                                        finding.SourceText, cells[cellIndex], targetDocument, options);
                                }
                            }
                            RemoveEmptyColors(tableIndex, cell);
                            rewrittenCells.Add(cellKey);
                        }

                        break;
                    case WordComparisonChangeKind.Deleted:
                        // An empty cell goes back as well: without it, rejecting leaves the row a cell short.
                        if (finding.SourceText != null) {
                            RedlineTableEntry targetTable = targetTables[tableIndex];
                            RedlineTableEntry? sourceTable = FindSourceTableForCell(sourceTables, targetTable, rowIndex, cellIndex, finding.SourceText);
                            if (sourceTable == null) {
                                break;
                            }

                            List<OfficeXmlNode> sourceRows = sourceTable.Rows;
                            if (rowIndex < 0 || rowIndex >= sourceRows.Count) {
                                break;
                            }

                            List<OfficeXmlNode> targetRows = targetTable.Rows;
                            int targetRowIndex = finding.DeletedCellTargetRow ?? rowIndex;
                            if (targetRowIndex < 0 || targetRowIndex >= targetRows.Count) {
                                break;
                            }

                            OfficeXmlNode targetRow = targetRows[targetRowIndex];
                            List<OfficeXmlNode> targetCells = RowCells(targetRow);
                            // The alignment already accounts for edited neighbours. Only deleted cells
                            // actually inserted into this row shift the original target gap.
                            placedCells.TryGetValue(targetRow, out int placed);
                            int targetCellIndex = finding.DeletedCellTargetIndex + placed;
                            List<OfficeXmlNode> sourceCells = RowCells(sourceRows[rowIndex]);
                            string deletedCellKey = CreateTableCellKey(tableIndex, targetRowIndex, targetCellIndex) + "/deleted/" + rowIndex.ToString(System.Globalization.CultureInfo.InvariantCulture) + "/" + cellIndex.ToString(System.Globalization.CultureInfo.InvariantCulture);
                            // A deletion creates a new cell, so it cannot overwrite a nested table at
                            // this gap. Restore the parent text first so the table pass can find it.
                            if (rewrittenCells.Contains(deletedCellKey)) {
                                break;
                            }

                            OfficeXmlNode sourceCell = cellIndex >= 0 && cellIndex < sourceCells.Count ? sourceCells[cellIndex] : default;
                            restoredCells.Add(InsertDeletedCell(targetRow, targetCells, targetCellIndex, sourceCell, finding.SourceText!, options));
                            RemoveEmptyColors(tableIndex, targetRow);
                            placedCells[targetRow] = placed + 1;
                            rewrittenCells.Add(deletedCellKey);
                        }

                        break;
                }
            }
            ReleaseRestoredMerges(restoredCells, options);
        }

        // A cell reduced to one paragraph keeps its final mark. The preceding marks belong
        // to the removed paragraphs, including their spacing and numbering.
        private static void KeepDeletedCellParagraphs(RedlineTableEntry source,
            int rowIndex, int cellIndex, string sourceText, OfficeXmlNode cell, WordPackageView document, WordComparisonOptions options) {
            var rows = source.Rows;
            if (rowIndex < 0 || rowIndex >= rows.Count) return;
            var cells = RowCells(rows[rowIndex]);
            if (cellIndex < 0 || cellIndex >= cells.Count || GetCellText(cells[cellIndex]) != sourceText) return;
            var original = ChildrenW(cells[cellIndex], "p");
            var edited = ChildrenW(cell, "p");
            if (original.Count < 2 || original.Count != edited.Count) return;
            for (int i = 0; i < original.Count - 1; i++) {
                CopyDeletedParagraphProperties(document, edited[i], original[i]);
            }
        }

        private static RedlineTableEntry? FindSourceTableForCell(
            IReadOnlyList<RedlineTableEntry> sourceTables,
            RedlineTableEntry targetTable,
            int rowIndex,
            int cellIndex,
            string? sourceCellText) {
            RedlineTableEntry? ordinalMatch = sourceTables.FirstOrDefault(table =>
                string.Equals(table.PartKey, targetTable.PartKey, StringComparison.Ordinal) &&
                table.LocalIndex == targetTable.LocalIndex);

            RedlineTableEntry? textMatch = MostSimilarTable(sourceTables
                .Where(table => string.Equals(table.PartKey, targetTable.PartKey, StringComparison.Ordinal))
                .Where(table => {
                    List<OfficeXmlNode> rows = table.Rows;
                    if (rowIndex < 0 || rowIndex >= rows.Count) {
                        return false;
                    }

                    List<OfficeXmlNode> cells = RowCells(rows[rowIndex]);
                    return cellIndex >= 0 &&
                        cellIndex < cells.Count &&
                        string.Equals(GetOpenXmlCellText(cells[cellIndex]), sourceCellText ?? string.Empty, StringComparison.Ordinal);
                })
                .ToList(), targetTable);

            return textMatch ?? ordinalMatch;
        }

        /// <summary>The candidate whose text is most like the target table's, or null. Reads the tables only when there is a choice.</summary>
        private static RedlineTableEntry? MostSimilarTable(List<RedlineTableEntry> candidates, RedlineTableEntry targetTable) =>
            candidates.Count < 2 ? candidates.FirstOrDefault()
                : candidates.OrderByDescending(table => GetRedlineTableSimilarity(table.Table, targetTable.Table)).First();

        // Tabs, note references and symbols, which text alone can't write again.
        private static bool HoldsContentBesideText(params OfficeXmlNode[] cells) =>
            cells.SelectMany(static cell => cell.DescendantElements(W, "r")).Any(static run => run.Children().ToList().Any(child => child.NamespaceId == W &&
                child.LocalName is "tab" or "ptab" or "sym" or "footnoteReference" or "endnoteReference"));

        // Keep paragraphs in place around nested tables and when rejecting
        // a picture move needs the paragraph that originally held it.
        private static bool TrackCellParagraphs(OfficeXmlNode source, OfficeXmlNode target, WordComparisonOptions options) {
            if (RedlineStories.Active?.OwnsCell(target) != true && !source.Child(W, "tbl").Exists && !target.Child(W, "tbl").Exists &&
                (RedlineStories.Active is not { } active || (!HoldsContentBesideText(source, target) || HoldsTextParagraphs(source) && HoldsTextParagraphs(target)) &&
                    (HasDescendant(source, W, "sdt") || !active.NeedsDeletedPicture(source)))) return false;
            EnsureCellHasParagraph(target);
            // Read once: what the changes below add to the target comes from the source.
            bool? besideText = null;
            var originalTables = ChildrenW(source, "tbl");
            var editedTables = ChildrenW(target, "tbl");
            if (originalTables.Count != editedTables.Count) {
                // A removed table is placed later using its source paragraph index.
                TrackGroup(CellParagraphs(source).ToList(), CellParagraphs(target).ToList(), default);
            } else {
                // A retained table separates independent groups of paragraphs.
                // Extra lines after a table must not be restored before it.
                var original = Groups(source);
                var edited = Groups(target);
                for (int i = 0; i < original.Count; i++) {
                    TrackGroup(original[i], edited[i], i < editedTables.Count ? editedTables[i] : default);
                }
            }
            return true;

            static List<List<OfficeXmlNode>> Groups(OfficeXmlNode cell) {
                // Use the same paragraphs and compatibility branch as the cell
                // comparison. Their outer blocks determine which side of a table they occupy.
                var paragraphs = CellParagraphs(cell).ToLookup(p => TopLevelChild(cell, p));
                var groups = new List<List<OfficeXmlNode>> { new() };
                foreach (var child in cell.Children()) {
                    if (child.Is(W, "tbl")) groups.Add(new());
                    groups.Last().AddRange(paragraphs[child]);
                }
                return groups;
            }

            void TrackGroup(List<OfficeXmlNode> original, List<OfficeXmlNode> edited, OfficeXmlNode before) {
                var stories = RedlineStories.Active!;
                // A text box belongs to its drawing, not to the cell's paragraph sequence.
                original.RemoveAll(p => AncestorW(p, "p") is { Exists: true } holder && AncestorW(holder, "tc") == source);
                edited.RemoveAll(p => AncestorW(p, "p") is { Exists: true } holder && AncestorW(holder, "tc") == target);
                int left = 0, right = 0;
                while (left < original.Count || right < edited.Count) {
                    var oldLine = left < original.Count ? original[left] : default;
                    var newLine = right < edited.Count ? edited[right] : default;
                    var oldBlock = oldLine.Exists ? TopLevelChild(source, oldLine) : default;
                    var newBlock = newLine.Exists ? TopLevelChild(target, newLine) : default;
                    string oldKind = Kind(oldBlock), newKind = Kind(newBlock);
                    if (oldLine.Exists && (!newLine.Exists || oldKind != newKind && oldKind.Length != 0)) {
                        var anchor = newBlock.Exists ? newBlock : before;
                        if (oldBlock.Is(W, "sdt") || oldBlock.Is(W, "customXml")) {
                            stories.RestoreCellControl(target, oldBlock, anchor);
                            while (left < original.Count && TopLevelChild(source, original[left]) == oldBlock) left++;
                        } else {
                            stories.RestoreCellParagraph(target, oldLine, anchor);
                            left++;
                        }
                    } else if (!oldLine.Exists || oldKind != newKind) {
                        if (newBlock.Is(W, "sdt") || newBlock.Is(W, "customXml")) {
                            TrackMarkup(newBlock, "customXmlInsRange", options);
                            while (right < edited.Count && TopLevelChild(target, edited[right]) == newBlock) {
                                if (!stories.ControlRevised(edited[right])) TrackInsertedParagraph(edited[right], GetParagraphText(edited[right]), options);
                                right++;
                            }
                        } else {
                            TrackInsertedParagraph(newLine, GetParagraphText(newLine), options);
                            if (newKind == "box") WrapUntrackedRuns(newLine, "ins", options, options.RevisionDate ?? DateTimeOffset.UtcNow,
                                run => AncestorW(run, "p") == newLine);
                            right++;
                        }
                    } else {
                        left++;
                        right++;
                        if (stories.ControlRevised(newLine)) continue;
                        bool keepPictures = stories.NeedsDeletedPicture(oldLine);
                        if (keepPictures || GetParagraphText(oldLine) != GetParagraphText(newLine)) {
                            if (!keepPictures && !HasImageContent(oldLine) && !HasImageContent(newLine) && (besideText ??= HoldsContentBesideText(source, target)) &&
                                TryRewriteParagraphWithWordDiff(oldLine, newLine, options)) continue;
                            RedlineStories.SplitPictureRuns(newLine);
                            RewriteParagraphWithTrackedContent(oldLine, newLine, options, keepPictures);
                        }
                    }
                }

                static string Kind(OfficeXmlNode block) {
                    if (block.Is(W, "sdt") || block.Is(W, "customXml")) return block.LocalName;
                    return block.Is(W, "p") && HasDescendant(block, W, "txbxContent") && GetParagraphText(block).Length == 0 ? "box" : string.Empty;
                }
            }
        }

        private static void ApplyTableRowFindings(IReadOnlyList<RedlineTableEntry> sourceTables,
            IReadOnlyList<RedlineTableEntry> targetTables, WordComparisonResult result, WordComparisonOptions options, BoxMoves moves,
            HashSet<OfficeXmlNode> trackedRows, WordComparisonChangeKind kind) {
            var deletedRows = new Dictionary<int, DeletedRowPlaces>();
            var rewrittenRows = new HashSet<(int Table, int Row, WordComparisonChangeKind Kind)>();

            // Insertions use target indices. Mark them before placing any deleted rows, which shift those indices.
            foreach (WordComparisonFinding finding in OrderedTableFindings(result, WordComparisonScope.TableRow)) {
                if (finding.ChangeKind != kind) continue;
                if (!ShouldTrackFinding(finding, options) || (!options.TrackTextFindings && !HasTrackedText(finding)) ||
                    !TryParseTableRowLocation(finding.Location, out int tableIndex, out int rowIndex) ||
                    tableIndex < 0 || tableIndex >= targetTables.Count || moves.BoxedTables.Contains(targetTables[tableIndex].Table)) {
                    continue;
                }

                var rowKey = (tableIndex, rowIndex, finding.ChangeKind);
                if (rewrittenRows.Contains(rowKey)) {
                    continue;
                }

                switch (finding.ChangeKind) {
                    case WordComparisonChangeKind.Inserted:
                        if (tableIndex < targetTables.Count) {
                            List<OfficeXmlNode> targetRows = targetTables[tableIndex].Rows;
                            if (rowIndex >= 0 && rowIndex < targetRows.Count) {
                                if (CanRebuildDeletedRow(targetRows[rowIndex]) || HasDescendant(targetRows[rowIndex], W, "tbl")) {
                                    trackedRows.Add(targetRows[rowIndex]);
                                    TrackInsertedRows(new[] { targetRows[rowIndex] }, options);
                                } else {
                                    RewriteRowWithTrackedText(targetRows[rowIndex], trackInserted: true, options);
                                    // The row itself is marked inserted too, so rejecting removes it rather than leaving it empty.
                                    MarkRowRevision(targetRows[rowIndex], "ins", options);
                                }
                                rewrittenRows.Add(rowKey);
                            }
                        }

                        break;
                    case WordComparisonChangeKind.Deleted:
                        if (tableIndex < targetTables.Count) {
                            RedlineTableEntry? sourceTable = FindSourceTableForDeletedRow(sourceTables, targetTables[tableIndex], rowIndex, finding.SourceText);
                            if (sourceTable == null) {
                                break;
                            }

                            List<OfficeXmlNode> sourceRows = sourceTable.Rows;
                            if (rowIndex >= 0 && rowIndex < sourceRows.Count) {
                                OfficeXmlNode targetNode = targetTables[tableIndex].Table;
                                if (!deletedRows.TryGetValue(tableIndex, out DeletedRowPlaces? places)) deletedRows.Add(tableIndex, places = new DeletedRowPlaces(targetNode));
                                if (InsertDeletedRow(targetNode, sourceRows[rowIndex], places.Before(finding.DeletedRowTargetIndex ?? rowIndex), options))
                                    trackedRows.Add(sourceRows[rowIndex]);
                                rewrittenRows.Add(rowKey);
                            }
                        }

                        break;
                }
            }
        }

        /// <summary>
        /// Where a table's deleted rows go. Alignment includes filtered insertions, so a deleted row's target index counts the
        /// edited table's rows and only earlier deleted copies shift it.
        /// </summary>
        private sealed class DeletedRowPlaces {
            private readonly OfficeXmlNode _table;
            private readonly List<OfficeXmlNode> _rows;
            private int _placed, _last;

            internal DeletedRowPlaces(OfficeXmlNode table) {
                _table = table;
                _rows = TableRows(table);
            }

            /// <summary>The row the next deleted row goes before, or none for the end of the table.</summary>
            internal OfficeXmlNode Before(int index) {
                List<OfficeXmlNode> rows = _rows;
                int position = index;
                if (index < _last) {
                    // An earlier copy sits further down, so the rows are counted again.
                    rows = TableRows(_table);
                    position += _placed;
                }
                _last = Math.Max(_last, index);
                _placed++;
                return position >= 0 && position < rows.Count ? rows[position] : default;
            }
        }

        private static RedlineTableEntry? FindSourceTableForDeletedRow(
            IReadOnlyList<RedlineTableEntry> sourceTables,
            RedlineTableEntry targetTable,
            int rowIndex,
            string? sourceRowText) {
            RedlineTableEntry? ordinalMatch = sourceTables.FirstOrDefault(table =>
                string.Equals(table.PartKey, targetTable.PartKey, StringComparison.Ordinal) &&
                table.LocalIndex == targetTable.LocalIndex);

            RedlineTableEntry? textMatch = MostSimilarTable(sourceTables
                .Where(table => string.Equals(table.PartKey, targetTable.PartKey, StringComparison.Ordinal))
                .Where(table => {
                    List<OfficeXmlNode> rows = table.Rows;
                    return rowIndex >= 0 &&
                        rowIndex < rows.Count &&
                        string.Equals(GetRowText(rows[rowIndex]), sourceRowText ?? string.Empty, StringComparison.Ordinal);
                })
                .ToList(), targetTable);

            return textMatch ?? ordinalMatch;
        }

        private static double GetRedlineTableSimilarity(OfficeXmlNode sourceTable, OfficeXmlNode targetTable) {
            return GetTextSimilarity(GetOpenXmlTableText(sourceTable), GetOpenXmlTableText(targetTable));
        }

        private static int FindTargetGapByNeighborIdentity<TSource, TTarget>(
            IReadOnlyList<TSource> sourceItems,
            IReadOnlyList<TTarget> targetItems,
            int sourceIndex,
            Func<TSource, string> sourceIdentity,
            Func<TTarget, string> targetIdentity,
            out bool beforeLaterItem) {
            beforeLaterItem = false;
            if (sourceIndex < 0 || sourceIndex >= sourceItems.Count || targetItems.Count == 0) {
                return Math.Max(0, Math.Min(sourceIndex, targetItems.Count));
            }

            for (int index = sourceIndex + 1; index < sourceItems.Count; index++) {
                string identity = sourceIdentity(sourceItems[index]);
                if (string.IsNullOrEmpty(identity)) {
                    continue;
                }

                int targetIndex = FindFirstTargetIdentity(targetItems, targetIdentity, identity);
                if (targetIndex >= 0) {
                    beforeLaterItem = true;
                    return targetIndex;
                }
            }

            for (int index = sourceIndex - 1; index >= 0; index--) {
                string identity = sourceIdentity(sourceItems[index]);
                if (string.IsNullOrEmpty(identity)) {
                    continue;
                }

                int targetIndex = FindLastTargetIdentity(targetItems, targetIdentity, identity);
                if (targetIndex >= 0) {
                    return targetIndex + 1;
                }
            }

            return Math.Max(0, Math.Min(sourceIndex, targetItems.Count));
        }

        private static int FindFirstTargetIdentity<TTarget>(IReadOnlyList<TTarget> targetItems, Func<TTarget, string> targetIdentity, string identity) {
            for (int index = 0; index < targetItems.Count; index++) {
                if (string.Equals(targetIdentity(targetItems[index]), identity, StringComparison.Ordinal)) {
                    return index;
                }
            }

            return -1;
        }

        private static int FindLastTargetIdentity<TTarget>(IReadOnlyList<TTarget> targetItems, Func<TTarget, string> targetIdentity, string identity) {
            for (int index = targetItems.Count - 1; index >= 0; index--) {
                if (string.Equals(targetIdentity(targetItems[index]), identity, StringComparison.Ordinal)) {
                    return index;
                }
            }

            return -1;
        }

        private static string GetOpenXmlTableText(OfficeXmlNode table) {
            return string.Join(TableRowSeparator, TableRows(table).Select(GetOpenXmlRowText).ToArray());
        }

        private static string GetOpenXmlRowText(OfficeXmlNode row) {
            return string.Join(" | ", RowCells(row).Select(GetOpenXmlCellText).ToArray());
        }

        private static List<RedlineTableEntry> GetRedlineTableEntries(WordPackageView document) {
            var entries = new List<RedlineTableEntry>();
            WordPartView? mainPart = document.Main;
            AddRedlineTableEntries(entries, BodyPartKey, BodyOf(mainPart), BodyPartOrderBase);

            if (mainPart == null) {
                return entries;
            }

            int headerIndex = 0;
            foreach (KeyValuePair<WordPartView, string> headerPartKey in CreateOrderedHeaderPartKeys(mainPart)) {
                AddRedlineTableEntries(entries, headerPartKey.Value, HeaderRoot(headerPartKey.Key), HeaderPartOrderBase + (headerIndex * RelatedPartOrderStride));
                headerIndex++;
            }

            int footerIndex = 0;
            foreach (KeyValuePair<WordPartView, string> footerPartKey in CreateOrderedFooterPartKeys(mainPart)) {
                AddRedlineTableEntries(entries, footerPartKey.Value, FooterRoot(footerPartKey.Key), FooterPartOrderBase + (footerIndex * RelatedPartOrderStride));
                footerIndex++;
            }

            List<OfficeXmlNode> footnotes = GetReferencedFootnotes(mainPart);
            for (int footnoteIndex = 0; footnoteIndex < footnotes.Count; footnoteIndex++) {
                string noteId = GetNotePartKeyId(footnotes[footnoteIndex], footnoteIndex);
                AddRedlineTableEntries(entries, FootnotePartKeyPrefix + noteId, footnotes[footnoteIndex], FootnotePartOrderBase + (footnoteIndex * RelatedPartOrderStride));
            }

            List<OfficeXmlNode> endnotes = GetReferencedEndnotes(mainPart);
            for (int endnoteIndex = 0; endnoteIndex < endnotes.Count; endnoteIndex++) {
                string noteId = GetNotePartKeyId(endnotes[endnoteIndex], endnoteIndex);
                AddRedlineTableEntries(entries, EndnotePartKeyPrefix + noteId, endnotes[endnoteIndex], EndnotePartOrderBase + (endnoteIndex * RelatedPartOrderStride));
            }

            return entries;
        }

        private static void AddRedlineTableEntries(List<RedlineTableEntry> entries, string partKey, OfficeXmlNode container, int orderBase) {
            if (container.IsNone) {
                return;
            }

            int localIndex = 0;
            foreach (OrderedElement ordered in EnumerateDescendantsWithOrder(container, orderBase)) {
                if (ordered.Element.Is(W, "tbl")) {
                    entries.Add(new RedlineTableEntry(partKey, container, ordered.Element, localIndex));
                    localIndex++;
                }
            }
        }

        // A cell of text can use the same word comparison as the body. Keep the target's
        // paragraphs and runs instead of replacing all their text and formatting.
        private static bool TryTrackCellWords(WordPackageView document, IReadOnlyList<RedlineTableEntry> sources, int tableIndex, OfficeXmlNode target,
            WordComparisonFinding finding, WordComparisonResult result, WordComparisonOptions options) {
            if (RedlineStories.Active?.SourceCell(target) is { Exists: true } source)
                return TrackCellParagraphs(source, target, options);
            if (finding.ModifiedCellSourceRow is not int rowIndex || finding.SourceIndex is not int cellIndex ||
                !result.ModifiedTableSources.TryGetValue(tableIndex, out int sourceIndex) || sourceIndex < 0 || sourceIndex >= sources.Count) return false;

            var rows = sources[sourceIndex].Rows;
            if (rowIndex < 0 || rowIndex >= rows.Count) return false;
            var cells = RowCells(rows[rowIndex]);
            if (cellIndex < 0 || cellIndex >= cells.Count) return false;
            if (TrackCellParagraphs(cells[cellIndex], target, options)) return true;
            if (RestoreCellControls(cells[cellIndex], target, options)) return true;
            return (finding.SourceText != finding.TargetText || HasDescendant(cells[cellIndex], W, "hyperlink") || HasDescendant(target, W, "hyperlink")) &&
                TryTrackCellParagraphs(cells[cellIndex], target, document, options);
        }

        private static void RewriteCellWithTrackedText(OfficeXmlNode cell, string? sourceText, string? targetText, WordComparisonOptions options, WordPartView? sourceCopyPart = null) {
            OfficeXmlNode properties = cell.Child(W, "tcPr");
            properties = properties.IsNone ? default : properties.Clone(preserveMarkup: true);
            // The cell's pictures and embedded objects stay after the revised text. Their runs keep only the objects:
            // the text beside them is already written as tracked text. One an earlier pass tracked as removed or added,
            // such as a removed picture placed in the cell, keeps that revision.
            List<(OfficeXmlNode Run, OfficeXmlNode Revision)> objectRuns = cell.Descendants(W, "r")
                .Where(static run => run.Child(W, "drawing").Exists || run.Child(W, "pict").Exists || run.Child(W, "object").Exists)
                .Where(run => !AncestorW(run, "r").IsInside(cell))
                .Select(run => (run, TrackedObjectRevision(run, cell))).ToList();
            if (sourceText == null && objectRuns.Count == 0) {
                // An added cell shows its own paragraphs, with their formatting. Its last mark ends the cell, so it isn't tracked.
                foreach (OfficeXmlNode paragraph in CellParagraphs(cell).ToList()) {
                    TrackInsertedParagraphContent(paragraph, options);
                    if (HasFollowingParagraph(paragraph)) TrackParagraphMark(paragraph, "ins", options);
                }
                EnsureCellHasParagraph(cell);
                RemoveEmptyWordColorAttributes(cell);
                return;
            }
            // The target's own comment and bookmark markers stay with the cell: starts at the start of its text, ends after
            // it, or first when nothing came before them in their paragraph. A deleted cell is a source copy, whose markers
            // name the source's comments and bookmarks: its comment markers are kept when the comment is carried into
            // <paramref name="sourceCopyPart"/>, under the comment's new id.
            var markers = new List<(OfficeXmlNode Marker, bool First)>();
            if (targetText != null || sourceCopyPart != null) {
                foreach (OfficeXmlNode paragraph in cell.Descendants(W, "p").ToList()) {
                    bool afterContent = false;
                    foreach (OfficeXmlNode child in paragraph.Children().ToList()) {
                        bool comment = child.NamespaceId == W && child.LocalName is "commentRangeStart" or "commentRangeEnd" || IsCommentReferenceRun(child);
                        bool bookmark = child.NamespaceId == W && child.LocalName is "bookmarkStart" or "bookmarkEnd";
                        if (!comment && !bookmark) {
                            afterContent |= !child.Is(W, "pPr") && HasVisibleContent(child);
                            continue;
                        }
                        OfficeXmlNode copy = child.Clone(preserveMarkup: true);
                        if (targetText == null) {
                            if (!comment || !CarryCommentMarker(copy.Is(W, "r") ? copy.Child(W, "commentReference") : copy, sourceCopyPart)) continue;
                        }
                        markers.Add((copy, !afterContent));
                        afterContent |= copy.Is(W, "r");
                    }
                }
            }
            // When several paragraphs collapse into one, the inline objects belong
            // beside the replacement text. A new paragraph would leave an extra break.
            bool inlineObjects = objectRuns.Count > 0 && sourceText != null &&
                (sourceText.Contains(CellParagraphSeparator) || objectRuns.Any(item => item.Revision.Is(W, "del"))) &&
                !string.IsNullOrEmpty(targetText) && !targetText!.Contains(CellParagraphSeparator) && ChildrenW(cell, "p").Count == 1;
            RemoveAllChildren(cell);
            if (!properties.IsNone) {
                cell.Append(properties);
            }

            AppendCellTrackedParagraphs(cell, sourceText, targetText, options);
            if (objectRuns.Count > 0) {
                OfficeXmlNode objectParagraph = inlineObjects ? cell.Children(W, "p").Last() : cell.CreateElement(W, "p");
                // An inserted or deleted cell takes its objects with it, so they carry the same revision.
                OfficeXmlNode container = objectParagraph;
                if (sourceText == null || targetText == null) {
                    container = objectParagraph.CreateElement(W, sourceText == null ? "ins" : "del");
                    SetRevisionAttributes(container, options.RevisionAuthor, options.RevisionDate ?? DateTimeOffset.UtcNow);
                    objectParagraph.Append(container);
                }
                foreach ((OfficeXmlNode run, OfficeXmlNode revision) in objectRuns) {
                    // Preserve the picture nodes the image comparison paired, including
                    // the deleted alternative. Only the surrounding text is rebuilt.
                    run.Remove();
                    foreach (var child in run.Children().ToList()) {
                        if (!child.Is(W, "rPr") && !(child.NamespaceId == W && PictureRunContent.Contains(child.LocalName))) child.Remove();
                    }
                    if (container != objectParagraph || revision.IsNone) {
                        container.Append(run);
                        continue;
                    }
                    OfficeXmlNode tracked = objectParagraph.CreateElement(W, revision.LocalName);
                    SetRevisionAttributes(tracked, options.RevisionAuthor, options.RevisionDate ?? DateTimeOffset.UtcNow);
                    tracked.Append(run);
                    container.Append(tracked);
                }
                if (!inlineObjects) cell.Append(objectParagraph);
            }
            EnsureCellHasParagraph(cell);
            List<OfficeXmlNode> paragraphs = cell.Children(W, "p").ToList();
            foreach ((OfficeXmlNode marker, bool first) in markers) {
                if (marker.LocalName is "commentRangeStart" or "bookmarkStart" || first && !marker.Is(W, "r")) {
                    OfficeXmlNode paragraph = marker.LocalName is "commentRangeStart" or "bookmarkStart" ? paragraphs[0] : paragraphs[paragraphs.Count - 1];
                    paragraph.InsertBefore(marker, paragraph.Children().ToList().FirstOrDefault(child => !child.Is(W, "pPr")));
                } else {
                    paragraphs[paragraphs.Count - 1].Append(marker);
                }
            }
            RemoveEmptyWordColorAttributes(cell);
        }

        private static bool HoldsObjects(OfficeXmlNode cell) =>
            HasDescendant(cell, W, "drawing") || HasDescendant(cell, W, "pict") || HasDescendant(cell, W, "object");

        // The removal or insertion inside the cell that holds an object run, or none.
        private static OfficeXmlNode TrackedObjectRevision(OfficeXmlNode run, OfficeXmlNode cell) {
            for (OfficeXmlNode ancestor = run.Parent; ancestor.Exists && ancestor != cell; ancestor = ancestor.Parent) {
                if (ancestor.Is(W, "del") || ancestor.Is(W, "ins")) return ancestor;
            }
            return default;
        }

        private static bool RestoreCellControls(OfficeXmlNode source, OfficeXmlNode target, WordComparisonOptions options) {
            if (RedlineStories.Active is not { } stories || source.IsNone || !HasDescendant(source, W, "sdt") ||
                HasDescendant(target, W, "sdt") || source.Children().ToList().Any(child =>
                    child.NamespaceId != W || child.LocalName is not ("tcPr" or "p" or "sdt"))) return false;
            var edited = CellParagraphs(target).ToList();
            foreach (var block in source.Children()) {
                if (block.Is(W, "sdt")) stories.RestoreCellControl(target, block);
                if (!block.Is(W, "p")) continue;
                stories.RestoreCellParagraph(target, block);
            }
            // Move each replacement block once, keeping wrapped paragraphs inside it.
            foreach (var block in edited.Select(p => TopLevelChild(target, p)).Distinct().ToList()) {
                target.Tree!.MoveWithLeadingMarkup(block.Node, target.Node, OfficeXmlTree.NoNode);
            }
            foreach (var paragraph in edited) {
                RedlineStories.SplitPictureRuns(paragraph);
                TrackInsertedParagraph(paragraph, GetParagraphText(paragraph), options);
            }
            return true;
        }

        private static OfficeXmlNode InsertDeletedCell(OfficeXmlNode row, IReadOnlyList<OfficeXmlNode> existingCells, int cellIndex, OfficeXmlNode sourceCell, string sourceText, WordComparisonOptions options) {
            OfficeXmlNode deletedCell = row.CreateElement(W, "tc");
            OfficeXmlNode properties = sourceCell.IsNone ? default : sourceCell.Child(W, "tcPr");
            if (!properties.IsNone) {
                InsertRedlineCopy(deletedCell, properties.Clone(preserveMarkup: true));
            }

            var placed = cellIndex >= 0 && cellIndex < existingCells.Count
                ? existingCells[cellIndex].Parent.InsertBefore(deletedCell, existingCells[cellIndex])
                : row.Append(deletedCell);
            if (!RestoreCellControls(sourceCell, placed, options)) {
                // As in Word's compare, only the text is tracked and accepting leaves an empty cell. With the cell itself marked
                // as removed, Word shows a balloon for it and shrinks every page of the redline to make room.
                RestoreCellText();
                return placed;
            }
            // Removing the control alone would leave an extra empty cell.
            var cellProperties = placed.Child(W, "tcPr");
            if (cellProperties.IsNone) cellProperties = placed.InsertBefore(placed.CreateElement(W, "tcPr"), placed.FirstChild);
            foreach (string name in new[] { "cellIns", "cellDel", "tcPrChange" }) cellProperties.RemoveChildren(W, name);
            var deletion = cellProperties.Append(placed.CreateElement(W, "cellDel"));
            SetRevisionAttributes(deletion, options.RevisionAuthor, options.RevisionDate ?? DateTimeOffset.UtcNow);
            return placed;

            void RestoreCellText() {
                if (RedlineStories.Active is { } stories && sourceCell.Exists && sourceCell.Child(W, "p").Exists && !HoldsObjects(sourceCell) &&
                    sourceCell.Children().ToList().All(child => child.Is(W, "tcPr") || child.Is(W, "p") || IsParagraphNeighbor(child))) {
                    // The removed cell shows the original's paragraphs, with their formatting. Its last mark ends the cell.
                    foreach (OfficeXmlNode paragraph in ChildrenW(sourceCell, "p")) stories.RestoreCellParagraph(placed, paragraph);
                    placed.Children(W, "p").Last().Child(W, "pPr").Child(W, "rPr").RemoveChildren(W, "del");
                } else {
                    AppendCellTrackedParagraphs(placed, sourceText, null, options);
                    EnsureCellHasParagraph(placed);
                }
            }
        }

        /// <summary>
        /// A restored cell the original merged with the one above can stand below a cell that isn't merged, which no table can
        /// show: it becomes a cell of its own.
        /// </summary>
        private static void ReleaseRestoredMerges(HashSet<OfficeXmlNode> restoredCells, WordComparisonOptions options) {
            foreach (OfficeXmlNode table in restoredCells.Select(cell => AncestorW(cell, "tbl")).Distinct().ToList()) {
                var above = new HashSet<int>();
                foreach (OfficeXmlNode row in TableRows(table)) {
                    var merged = new HashSet<int>();
                    int column = GridCount(row.Child(W, "trPr").Child(W, "gridBefore"), 0);
                    foreach (OfficeXmlNode cell in RowCells(row)) {
                        OfficeXmlNode properties = cell.Child(W, "tcPr"), merge = properties.Child(W, "vMerge");
                        if (merge.Exists && WVal(merge) != "restart" && !above.Contains(column) && restoredCells.Contains(cell)) {
                            OfficeXmlNode previous = properties.Clone();
                            merge.Remove();
                            // The cell above gets its merge back when its formatting is rejected, and this one has to follow.
                            if (options.TrackFormattingFindings) {
                                foreach (string name in new[] { "cellIns", "cellDel", "tcPrChange" }) previous.RemoveChildren(W, name);
                                properties.Append(CreatePropertiesChange(properties, "tcPrChange", previous, options));
                            }
                        } else if (merge.Exists) {
                            merged.Add(column);
                        }
                        column += GridCount(properties.Child(W, "gridSpan"), 1);
                    }
                    above = merged;
                }
            }
        }

        private static void RewriteRowWithTrackedText(OfficeXmlNode row, bool trackInserted, WordComparisonOptions options, WordPartView? sourceCopyPart = null) {
            foreach (OfficeXmlNode cell in RowCells(row)) {
                // Drawing coordinates and field instructions are not cell text.
                string cellText = HasDescendant(cell, W, "drawing") || HasDescendant(cell, W, "instrText")
                    ? GetCellText(cell) : GetOpenXmlCellText(cell);
                if (trackInserted) {
                    RewriteCellWithTrackedText(cell, null, cellText, options);
                } else {
                    RewriteCellWithTrackedText(cell, cellText, null, options, sourceCopyPart);
                }
            }
        }

        private static bool InsertDeletedRow(OfficeXmlNode targetTable, OfficeXmlNode sourceRow, OfficeXmlNode before, WordComparisonOptions options) {
            OfficeXmlNode deletedRow = sourceRow.Clone(preserveMarkup: true);
            WordPackageView.CopyGridNormalizationState(sourceRow, deletedRow);
            WordPartView? targetPart = WordPackageView.OwnedPartContaining(targetTable);
            // A plain row is placed with empty cells and filled in the target part, as a deleted table's rows are.
            bool rebuild = targetPart != null && CanRebuildDeletedRow(sourceRow);
            if (rebuild) {
                foreach (OfficeXmlNode cell in RowCells(deletedRow)) {
                    foreach (OfficeXmlNode child in cell.Children().ToList()) {
                        if (!child.Is(W, "tcPr")) child.Remove();
                    }
                }
            } else {
                RewriteRowWithTrackedText(deletedRow, trackInserted: false, options, targetPart);
                MarkRowRevision(deletedRow, "del", options);
            }

            OfficeXmlNode placed = before.Exists
                ? InsertRedlineCopy(before.Parent, deletedRow, before)
                : InsertRedlineCopy(targetTable, deletedRow);
            if (rebuild) RebuildDeletedRows(targetPart!.Package, new[] { placed }, new[] { sourceRow }, options);
            return rebuild;
        }

        private static void AppendCellTrackedParagraphs(OfficeXmlNode cell, string? sourceText, string? targetText, WordComparisonOptions options) {
            string[] sourceParagraphs = SplitCellParagraphText(sourceText);
            string[] targetParagraphs = SplitCellParagraphText(targetText);
            // The first removed paragraph follows the last new one's text, and the last mark is the one both sides keep.
            int shared = Math.Max(targetParagraphs.Length - 1, 0);
            int paragraphCount = sourceParagraphs.Length == 0 ? targetParagraphs.Length : shared + sourceParagraphs.Length;
            for (int index = 0; index < paragraphCount; index++) {
                string? sourceParagraph = index >= shared && index - shared < sourceParagraphs.Length ? sourceParagraphs[index - shared] : null;
                string? targetParagraph = index < targetParagraphs.Length ? targetParagraphs[index] : null;
                OfficeXmlNode paragraph = cell.CreateElement(W, "p");
                if (sourceParagraphs.Length > 0 && targetParagraphs.Length > 0 && index < paragraphCount - 1) {
                    TrackParagraphMark(paragraph, index < shared ? "ins" : "del", options);
                }
                // In a name=value cell the name identifies the setting. Only its value changed.
                if (paragraphCount == 1 && sourceParagraph != null && targetParagraph != null) {
                    int separator = sourceParagraph.IndexOf('=');
                    if (separator > 0 && separator < targetParagraph.Length &&
                        string.CompareOrdinal(sourceParagraph, 0, targetParagraph, 0, separator + 1) == 0 &&
                        sourceParagraph.Take(separator).All(char.IsLetterOrDigit)) {
                        var label = paragraph.Append(paragraph.CreateElement(W, "r"));
                        label.Append(CreateTextElement(label, "t", sourceParagraph.Substring(0, separator + 1)));
                        sourceParagraph = sourceParagraph.Substring(separator + 1);
                        targetParagraph = targetParagraph.Substring(separator + 1);
                    }
                }
                if (!string.IsNullOrEmpty(targetParagraph)) {
                    paragraph.Append(CreateInsertedRun(paragraph, targetParagraph!, options, cellText: true));
                }

                if (!string.IsNullOrEmpty(sourceParagraph)) {
                    paragraph.Append(CreateDeletedRun(paragraph, sourceParagraph!, options, cellText: true));
                }

                cell.Append(paragraph);
            }
        }

        private static string[] SplitCellParagraphText(string? text) {
            if (string.IsNullOrEmpty(text)) {
                return Array.Empty<string>();
            }

            return text!.Split(new[] { CellParagraphSeparator }, StringSplitOptions.None);
        }

        private static string GetOpenXmlCellText(OfficeXmlNode cell) {
            return string.Join(
                CellParagraphSeparator,
                CellParagraphs(cell)
                    .Select(InnerText)
                    .ToArray());
        }

        private static void EnsureCellHasParagraph(OfficeXmlNode cell) {
            if (cell.Child(W, "p").IsNone) {
                cell.Append(cell.CreateElement(W, "p"));
            }
        }

        private static void RemoveAllChildren(OfficeXmlNode element) {
            foreach (OfficeXmlNode child in element.Children().ToList()) {
                child.Remove();
            }
        }

        private static bool TryParseTableCellLocation(string location, out int tableIndex, out int rowIndex, out int cellIndex) {
            tableIndex = -1;
            rowIndex = -1;
            cellIndex = -1;
            const string tablePrefix = "table[";
            const string rowToken = "]/row[";
            const string cellToken = "]/cell[";
            if (!location.StartsWith(tablePrefix, StringComparison.Ordinal)) {
                return false;
            }

            int rowTokenIndex = location.IndexOf(rowToken, StringComparison.Ordinal);
            int cellTokenIndex = location.IndexOf(cellToken, StringComparison.Ordinal);
            if (rowTokenIndex < 0 || cellTokenIndex < 0 || cellTokenIndex <= rowTokenIndex || !location.EndsWith("]", StringComparison.Ordinal)) {
                return false;
            }

            string tableText = location.Substring(tablePrefix.Length, rowTokenIndex - tablePrefix.Length);
            string rowText = location.Substring(rowTokenIndex + rowToken.Length, cellTokenIndex - rowTokenIndex - rowToken.Length);
            string cellText = location.Substring(cellTokenIndex + cellToken.Length, location.Length - cellTokenIndex - cellToken.Length - 1);
            return int.TryParse(tableText, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out tableIndex) &&
                   int.TryParse(rowText, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out rowIndex) &&
                   int.TryParse(cellText, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out cellIndex);
        }

        private static bool TryParseTableRowLocation(string location, out int tableIndex, out int rowIndex) {
            tableIndex = -1;
            rowIndex = -1;
            const string tablePrefix = "table[";
            const string rowToken = "]/row[";
            if (!location.StartsWith(tablePrefix, StringComparison.Ordinal)) {
                return false;
            }

            int rowTokenIndex = location.IndexOf(rowToken, StringComparison.Ordinal);
            if (rowTokenIndex < 0 || !location.EndsWith("]", StringComparison.Ordinal)) {
                return false;
            }

            string tableText = location.Substring(tablePrefix.Length, rowTokenIndex - tablePrefix.Length);
            string rowText = location.Substring(rowTokenIndex + rowToken.Length, location.Length - rowTokenIndex - rowToken.Length - 1);
            return int.TryParse(tableText, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out tableIndex) &&
                   int.TryParse(rowText, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out rowIndex);
        }

        private static string CreateTableCellKey(int tableIndex, int rowIndex, int cellIndex) {
            return tableIndex.ToString(System.Globalization.CultureInfo.InvariantCulture) + "/" +
                   rowIndex.ToString(System.Globalization.CultureInfo.InvariantCulture) + "/" +
                   cellIndex.ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        private sealed class RedlineTableEntry {
            internal RedlineTableEntry(string partKey, OfficeXmlNode container, OfficeXmlNode table, int localIndex) {
                PartKey = partKey;
                Container = container;
                Table = table;
                LocalIndex = localIndex;
            }

            internal string PartKey { get; }

            internal OfficeXmlNode Container { get; }

            internal OfficeXmlNode Table { get; }

            internal int LocalIndex { get; }

            private List<OfficeXmlNode>? _rows;

            /// <summary>The table's rows when first read. Read an edited table's rows here only until rows are added to it.</summary>
            internal List<OfficeXmlNode> Rows => _rows ??= TableRows(Table);
        }

        /// <summary>A <c>w:ins</c> holding a run with the text, made for <paramref name="context"/> to hold.</summary>
        private static OfficeXmlNode CreateInsertedRun(OfficeXmlNode context, string text, WordComparisonOptions options, bool cellText = false) {
            OfficeXmlNode inserted = context.CreateElement(W, "ins");
            OfficeXmlNode run = inserted.CreateElement(W, "r");
            run.SetAttribute(W, "rsidR", WordHeadersAndFooters.GenerateRsid());
            AppendRevisionText(run, "t", text, cellText);
            SetRevisionAttributes(inserted, options.RevisionAuthor, options.RevisionDate ?? DateTimeOffset.UtcNow);
            inserted.Append(run);
            return inserted;
        }

        /// <summary>A <c>w:del</c> holding a run with the deleted text, made for <paramref name="context"/> to hold.</summary>
        private static OfficeXmlNode CreateDeletedRun(OfficeXmlNode context, string text, WordComparisonOptions options, bool cellText = false) {
            OfficeXmlNode deleted = context.CreateElement(W, "del");
            OfficeXmlNode run = deleted.CreateElement(W, "r");
            run.SetAttribute(W, "rsidDel", WordHeadersAndFooters.GenerateRsid());
            AppendRevisionText(run, "delText", text, cellText);
            SetRevisionAttributes(deleted, options.RevisionAuthor, options.RevisionDate ?? DateTimeOffset.UtcNow);
            deleted.Append(run);
            return deleted;
        }

        private static void AppendRevisionText(OfficeXmlNode run, string name, string text, bool cellText) {
            // The snapshot represents tabs, and in a cell explicit line breaks, with their characters.
            int start = 0;
            for (int i = 0; i < text.Length; i++) {
                bool tab = text[i] == '\t';
                if (!tab && (!cellText || text[i] != '\n')) continue;
                if (i > start) run.Append(CreateTextElement(run, name, text.Substring(start, i - start)));
                run.Append(run.CreateElement(W, tab ? "tab" : "br"));
                start = i + 1;
            }
            if (start < text.Length || start == 0) run.Append(CreateTextElement(run, name, text.Substring(start)));
        }

        private static OfficeXmlNode CreateTextElement(OfficeXmlNode run, string localName, string text) {
            OfficeXmlNode element = run.CreateElement(W, localName);
            element.SetAttribute(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.Xml, "space", "preserve");
            element.SetInnerText(text);
            return element;
        }

        /// <summary>Sets the author, date and a new revision id of a tracked change, as its typed members did.</summary>
        private static void SetRevisionAttributes(OfficeXmlNode revision, string? author, DateTimeOffset date) {
            if (author != null) {
                revision.SetAttribute(W, "author", author);
            }

            revision.SetAttribute(W, "date", OfficeIMO.Core.Internal.OfficeTimestamp.Format(date));
            revision.SetAttribute(W, "id", WordHeadersAndFooters.GenerateRevisionId());
        }

        private static void AppendRedlineSummary(WordDocument document, WordComparisonResult result) {
            document.AddParagraph("Summary").SetStyle(WordParagraphStyle.Heading2);
            WordTable table = document.AddTable(4, 2);
            IReadOnlyList<WordTableRow> rows = table.Rows;
            SetRowText(rows[0], "Metric", "Value");
            SetRowText(rows[1], "Source", result.SourcePath);
            SetRowText(rows[2], "Target", result.TargetPath);
            SetRowText(rows[3], "Findings", result.Findings.Count.ToString(System.Globalization.CultureInfo.InvariantCulture));
        }

        private static void AppendRedlineFindingsTable(WordDocument document, WordComparisonResult result) {
            document.AddParagraph("Findings").SetStyle(WordParagraphStyle.Heading2);
            WordTable table = document.AddTable(result.Findings.Count + 1, 6);
            // The row list is read once: each read of WordTable.Rows walks the whole table.
            IReadOnlyList<WordTableRow> rows = table.Rows;
            SetRowText(rows[0], "#", "Scope", "Change", "Location", "Source", "Target");

            for (int i = 0; i < result.Findings.Count; i++) {
                WordComparisonFinding finding = result.Findings[i];
                SetRowText(rows[i + 1],
                    i.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    finding.Scope.ToString(),
                    finding.ChangeKind.ToString(),
                    finding.Location,
                    finding.SourceText ?? string.Empty,
                    finding.TargetText ?? string.Empty);
            }
        }

        private static void AppendTrackedRedlineFindings(WordDocument document, WordComparisonResult result, WordComparisonOptions options) {
            document.AddParagraph("Tracked Changes").SetStyle(WordParagraphStyle.Heading2);
            if (result.Findings.Count == 0) {
                document.AddParagraph("No tracked changes were generated because no structural differences were detected.");
                return;
            }

            bool wroteAnyRevision = false;
            foreach (WordComparisonFinding finding in result.Findings) {
                document.AddParagraph(finding.Location + " - " + finding.Scope + " " + finding.ChangeKind);
                WordParagraph paragraph = document.AddParagraph();
                bool wroteRevision = false;

                if (ShouldTrackFinding(finding, options) && ShouldEmitDeletedText(finding)) {
                    paragraph.AddDeletedText(finding.SourceText!, options.RevisionAuthor!, options.RevisionDate);
                    wroteRevision = true;
                }

                if (ShouldTrackFinding(finding, options) && ShouldEmitInsertedText(finding)) {
                    paragraph.AddInsertedText(finding.TargetText!, options.RevisionAuthor!, options.RevisionDate);
                    wroteRevision = true;
                }

                if (!wroteRevision) {
                    paragraph.SetText(finding.Message);
                } else {
                    wroteAnyRevision = true;
                }
            }

            if (!wroteAnyRevision) {
                document.AddParagraph("No tracked changes were generated because the selected redline policy kept all findings report-only.");
            }
        }

        private static bool ShouldAppendTrackedRedlineFindings(WordComparisonOptions options) {
            return options.TrackTextFindings ||
                   options.TrackFeatureFindings ||
                   options.TrackReviewFindings ||
                   options.TrackFormattingFindings;
        }

        private static bool ShouldTrackFinding(WordComparisonFinding finding, WordComparisonOptions options) {
            if (!options.TrackFeatureFindings && IsFeatureFinding(finding)) {
                return false;
            }

            if (!options.TrackReviewFindings && IsReviewFinding(finding)) {
                return false;
            }

            if (!options.TrackFormattingFindings && IsFormattingFinding(finding)) {
                return false;
            }

            if (!options.TrackTextFindings && IsTextFinding(finding)) {
                return false;
            }

            return true;
        }

        private static bool IsFeatureFinding(WordComparisonFinding finding) {
            return finding.Scope is WordComparisonScope.Field
                or WordComparisonScope.ContentControl
                or WordComparisonScope.Bookmark
                or WordComparisonScope.Hyperlink
                or WordComparisonScope.List
                or WordComparisonScope.Image
                or WordComparisonScope.Shape;
        }

        private static bool IsReviewFinding(WordComparisonFinding finding) {
            return finding.Scope is WordComparisonScope.Comment or WordComparisonScope.Revision;
        }

        private static bool IsFormattingFinding(WordComparisonFinding finding) {
            if (finding.Message.IndexOf("formatting", StringComparison.OrdinalIgnoreCase) >= 0) {
                return true;
            }

            string sourceText = finding.SourceText ?? string.Empty;
            string targetText = finding.TargetText ?? string.Empty;
            return ContainsReviewFormattingKind(sourceText) || ContainsReviewFormattingKind(targetText);
        }

        private static bool IsTextFinding(WordComparisonFinding finding) {
            return HasTrackedText(finding)
                && !IsFeatureFinding(finding)
                && !IsReviewFinding(finding)
                && !IsFormattingFinding(finding);
        }

        private static bool ContainsReviewFormattingKind(string value) {
            return value.IndexOf("Formatting", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static bool ShouldEmitDeletedText(WordComparisonFinding finding) {
            return finding.ChangeKind != WordComparisonChangeKind.Inserted && !string.IsNullOrEmpty(finding.SourceText);
        }

        private static bool ShouldEmitInsertedText(WordComparisonFinding finding) {
            return finding.ChangeKind != WordComparisonChangeKind.Deleted && !string.IsNullOrEmpty(finding.TargetText);
        }

        private static void SetRowText(WordTableRow row, params string[] texts) {
            IReadOnlyList<WordTableCell> cells = row.Cells;
            for (int column = 0; column < texts.Length; column++) {
                cells[column].Paragraphs[0].SetText(texts[column]);
            }
        }
    }
}
