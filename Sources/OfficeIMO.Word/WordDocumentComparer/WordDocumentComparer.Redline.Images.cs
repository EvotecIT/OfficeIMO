using System.Runtime.CompilerServices;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public static partial class WordDocumentComparer {
        private const string OfficeRelationshipNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        /// <summary>
        /// Tracks image findings. <paramref name="targetOwnRemovals"/> holds the target's own <c>w:moveFrom</c> and
        /// <c>w:del</c> elements, read before paragraphs were rewritten: pictures in moved-from or deleted copies added
        /// since then aren't part of the target the comparison numbered, so they're left out of its image indices.
        /// Pictures carried by whole source paragraphs are restored with their owning block.
        /// </summary>
        private static void ApplyImageFindings(WordPackageView sourceDocument, WordPackageView targetDocument, WordComparisonResult result, WordComparisonOptions options, HashSet<OfficeXmlNode> targetOwnRemovals, BoxMoves moves, Func<OfficeXmlNode, OfficeXmlNode> targetForSourceParagraph,
            Dictionary<OfficeXmlNode, OfficeXmlNode> deletedParagraphCopies) {
            List<RedlineImageContainer> targetContainers = GetRedlineImageContainers(targetDocument);
            List<RedlineImageEntry> sourceImages = GetRedlineImageEntries(sourceDocument);
            List<RedlineImageEntry> targetImages = GetRedlineImageEntries(targetDocument, targetOwnRemovals);
            var rewrittenTargetImages = new HashSet<int>();
            var insertedSourceImages = new HashSet<int>();
            var insertedBeforeImageAnchors = new Dictionary<OfficeXmlNode, OfficeXmlNode>();
            var insertedAfterImageAnchors = new Dictionary<OfficeXmlNode, OfficeXmlNode>();

            // A grouped picture carries its own captions. It goes where its paragraph stood; when that place
            // is gone, the first deleted caption is its anchor, outside any newly inserted rows.
            bool RestoreCaptionedPicture(RedlineImageEntry image) {
                var captions = image.ImageElement.DescendantElements(W, "txbxContent").SelectMany(box => BlocksIn(box, "p"))
                    .Where(deletedParagraphCopies.ContainsKey).ToList();
                if (captions.Count == 0) return false;
                var copies = captions.Select(caption => deletedParagraphCopies[caption]).ToList();
                if (copies.Any(copy => !copy.IsAttached || HasAncestorW(copy, "txbxContent") || HasPictures(copy) || HasDescendant(copy, W, "ins"))) return false;
                var anchor = copies[0];
                var container = GetTargetImageContainer(image, targetContainers);
                var run = CloneImageRunForPart(anchor, image, container.Part, targetDocument);
                if (run.IsNone) return false;
                var deleted = WrapRunAsDeleted(anchor, run, options);
                var paragraph = AncestorW(image.Run, "p");
                if (StandsBeforeATable(paragraph, targetForSourceParagraph)) moves.PendingPictures.Add((paragraph, Place));
                else Place();
                return true;

                void Place() {
                    if (!targetForSourceParagraph(paragraph).Exists &&
                        TryInsertInOwnDeletedParagraph(targetDocument, image, deleted, targetForSourceParagraph, deletedParagraphCopies, options)) {
                        foreach (var copy in copies) RemoveBoxCopy(copy);
                    } else {
                        foreach (var child in anchor.Children().ToList()) {
                            if (!child.Is(W, "pPr")) child.Remove();
                        }
                        anchor.Append(deleted);
                        foreach (var copy in copies.Skip(1)) copy.Remove();
                    }
                    foreach (var caption in captions) deletedParagraphCopies.Remove(caption);
                }
            }

            // Paragraphs added or removed above a picture change where it stands in the document, not the picture.
            bool StaysInItsParagraph(RedlineImageEntry original, RedlineImageEntry edited) {
                OfficeXmlNode source = AncestorW(original.Run, "p"), target = AncestorW(edited.Run, "p");
                return source.Exists && target.Exists && original.PartKey == edited.PartKey && Became(source, target) &&
                    !IsInTrackedRun(edited.Run) && !target.Child(W, "pPr").Child(W, "rPr").Child(W, "ins").Exists &&
                    GetParagraphText(source) == GetParagraphText(target) &&
                    GetImageOrdinalWithinBlock(source, original.ImageElement) == GetImageOrdinalWithinBlock(target, edited.ImageElement) &&
                    GetImageInlineOffsetWithinBlock(source, original.ImageElement) == GetImageInlineOffsetWithinBlock(target, edited.ImageElement) &&
                    GetRedlineImageIdentity(original) == GetRedlineImageIdentity(edited);
            }

            // A paragraph without text isn't matched itself: the one before or after it tells.
            bool Became(OfficeXmlNode before, OfficeXmlNode after) {
                OfficeXmlNode matched = targetForSourceParagraph(before);
                if (matched.Exists) return matched == after;
                return Matches(before.PreviousSibling, after.PreviousSibling) || Matches(before.NextSibling, after.NextSibling);

                bool Matches(OfficeXmlNode earlier, OfficeXmlNode later) =>
                    earlier.Is(W, "p") && later.Is(W, "p") && targetForSourceParagraph(earlier) == later;
            }

            // A new paragraph, or one that stands for another of the original's, brings its picture with it. The one it was paired
            // with goes back where the original had it.
            bool ReplaceInOwnParagraph(RedlineImageEntry original, RedlineImageEntry edited) {
                OfficeXmlNode source = AncestorW(original.Run, "p"), target = AncestorW(edited.Run, "p");
                if (original.PartKey != edited.PartKey || !IsBodySibling(source) || !target.Exists || IsInTrackedRun(edited.Run) ||
                    targetForSourceParagraph(source) == target ||
                    !target.Child(W, "pPr").Child(W, "rPr").Child(W, "ins").Exists && Became(source, target)) return false;
                RedlineImageContainer container = GetTargetImageContainer(original, targetContainers);
                OfficeXmlNode run = CloneImageRunForPart(target, original, container.Part, targetDocument);
                if (run.IsNone) return false;
                OfficeXmlNode deleted = WrapRunAsDeleted(target, run, options);
                if (deletedParagraphCopies.TryGetValue(source, out OfficeXmlNode copy) && copy.IsAttached && RedlineImageEntry.SurvivesRejection(copy) && !HasPictures(copy)) {
                    if (HasTextBeforeImage(original)) copy.Append(deleted);
                    else copy.InsertBefore(deleted, copy.Children().ToList().FirstOrDefault(child => !child.Is(W, "pPr")));
                } else if (StandsBeforeATable(source, targetForSourceParagraph)) {
                    moves.PendingPictures.Add((source, () => {
                        if (!TryInsertInOwnDeletedParagraph(targetDocument, original, deleted, targetForSourceParagraph, deletedParagraphCopies, options)) {
                            TryInsertDeletedImageAtSourceParagraphGap(original, container, deleted, insertedBeforeImageAnchors, options);
                        }
                    }));
                } else if (!TryInsertInOwnDeletedParagraph(targetDocument, original, deleted, targetForSourceParagraph, deletedParagraphCopies, options) &&
                    !TryInsertInOwnTextParagraph(original, targetImages, container, deleted, targetForSourceParagraph, insertedBeforeImageAnchors, options) &&
                    !TryInsertDeletedImageAtSourceParagraphGap(original, container, deleted, insertedBeforeImageAnchors, options)) {
                    return false;
                }
                WrapImageRunAsInserted(edited, options);
                edited.SourceCopy = run;
                return true;
            }

            // The shape already supplies the insertion. Keep the old image outside
            // it, otherwise rejecting the drawing also removes the deleted run.
            if (moves.Runs.Count != 0) {
                foreach (var pair in RedlinePairs(result, WordComparisonScope.Image, sourceImages.Count, targetImages.Count)) {
                    var original = sourceImages[pair.SourceIndex];
                    var edited = targetImages[pair.TargetIndex];
                    var holder = InsertedBoxHolder(edited.Run, moves.Runs);
                    if (!holder.Exists || moves.Restores(original.ImageElement)) continue;
                    var source = AncestorW(original.Run, "p");
                    var paragraph = targetForSourceParagraph(source);
                    bool retained = paragraph.Exists && paragraph.IsAttached && (moves.KeptCells.ContainsKey(source) ||
                        BlockContainer(paragraph).Is(W, "body") && GetParagraphText(source).Length != 0 &&
                        GetParagraphText(source) == GetParagraphText(paragraph));
                    void Restore(OfficeXmlNode destination) {
                        var copy = CloneImageRunForPart(destination, original, edited.Part, targetDocument);
                        if (!copy.Exists) {
                            // If an ancillary source relationship is unavailable,
                            // the same picture in this part already has usable ids.
                            if (GetRedlineImageIdentity(original) != GetRedlineImageIdentity(edited)) return;
                            copy = CloneImageOnlyRun(destination, edited);
                            WordDrawingIdAllocator.Reassign(targetDocument.Document!, copy);
                            RefreshClonedVmlIds(targetDocument, copy);
                        }
                        var deletion = WrapRunAsDeleted(destination, copy, options);
                        var before = retained ? RetainedPictureAnchor(original, source, destination) : default;
                        edited.Restored = before.Exists ? destination.InsertBefore(deletion, before) : destination.Append(deletion);
                    }
                    if (HasAncestorW(source, "tc")) {
                        // A cell rewrite can replace the paragraph. A whole row
                        // deletion can also have brought the picture back already.
                        moves.StandaloneHolders.Add(holder);
                        moves.PendingPictures.Add((source, () => {
                            if (retained && paragraph.IsAttached && RestorationAnchor(paragraph).Exists) {
                                Restore(paragraph);
                                return;
                            }
                            var container = moves.NearestContainer(source, BodyOf(targetDocument.Main));
                            if (container.Is(W, "tc")) {
                                Restore(BlocksIn(container, "p").FirstOrDefault() is { Exists: true } p
                                    ? p : container.Append(container.CreateElement(W, "p")));
                            } else {
                                var anchor = container.Is(W, "tbl") ? container : holder;
                                var line = anchor.InsertAfterSelf(anchor.CreateElement(W, "p"));
                                TrackParagraphMark(line, "del", options);
                                Restore(line);
                            }
                        }));
                    } else {
                        if (retained) moves.StandaloneHolders.Add(holder);
                        Restore(retained ? paragraph : holder);
                    }
                    rewrittenTargetImages.Add(pair.TargetIndex);
                    insertedSourceImages.Add(pair.SourceIndex);
                }
            }

            List<WordComparisonFinding> imageFindings = result.Findings
                .Where(finding => ShouldTrackFinding(finding, options) && finding.Scope == WordComparisonScope.Image)
                .ToList();

            foreach (WordComparisonFinding finding in imageFindings.Where(finding => finding.ChangeKind != WordComparisonChangeKind.Deleted)) {
                if (!ShouldTrackFinding(finding, options) ||
                    finding.Scope != WordComparisonScope.Image) {
                    continue;
                }

                switch (finding.ChangeKind) {
                    case WordComparisonChangeKind.Inserted:
                        int insertedTargetIndex = GetTargetImageIndex(finding);
                        if (insertedTargetIndex >= 0 &&
                            insertedTargetIndex < targetImages.Count &&
                            !rewrittenTargetImages.Contains(insertedTargetIndex) &&
                            WrapImageRunAsInserted(targetImages[insertedTargetIndex], options)) {
                            rewrittenTargetImages.Add(insertedTargetIndex);
                        }

                        break;
                    case WordComparisonChangeKind.Modified:
                        int modifiedSourceIndex = GetSourceImageIndex(finding);
                        int modifiedTargetIndex = GetTargetImageIndex(finding);
                        if (modifiedSourceIndex >= 0 && modifiedSourceIndex < sourceImages.Count &&
                            modifiedTargetIndex >= 0 && modifiedTargetIndex < targetImages.Count &&
                            !rewrittenTargetImages.Contains(modifiedTargetIndex) &&
                            StaysInItsParagraph(sourceImages[modifiedSourceIndex], targetImages[modifiedTargetIndex])) {
                            rewrittenTargetImages.Add(modifiedTargetIndex);
                            insertedSourceImages.Add(modifiedSourceIndex);
                            break;
                        }
                        // The old picture is already in the redline when its paragraph went in whole as a deleted copy:
                        // the new one is only inserted.
                        // The same holds for a picture in a table of a removed content control, which comes back in its cell.
                        if (modifiedSourceIndex >= 0 && modifiedSourceIndex < sourceImages.Count &&
                            (moves.Restores(sourceImages[modifiedSourceIndex].ImageElement) ||
                             RedlineStories.Active?.KeepsPictureInDeletedBlockControlTable(sourceImages[modifiedSourceIndex].Run) == true ||
                             RestoreCaptionedPicture(sourceImages[modifiedSourceIndex]))) {
                            if (modifiedTargetIndex >= 0 && modifiedTargetIndex < targetImages.Count && !rewrittenTargetImages.Contains(modifiedTargetIndex) &&
                                WrapImageRunAsInserted(targetImages[modifiedTargetIndex], options)) {
                                rewrittenTargetImages.Add(modifiedTargetIndex);
                            }
                            insertedSourceImages.Add(modifiedSourceIndex);
                            break;
                        }
                        if (modifiedSourceIndex >= 0 &&
                            modifiedSourceIndex < sourceImages.Count &&
                            modifiedTargetIndex >= 0 &&
                            modifiedTargetIndex < targetImages.Count &&
                            !rewrittenTargetImages.Contains(modifiedTargetIndex) &&
                            (ReplaceInOwnParagraph(sourceImages[modifiedSourceIndex], targetImages[modifiedTargetIndex]) ||
                             WrapImageRunAsChanged(sourceImages[modifiedSourceIndex], targetImages[modifiedTargetIndex], targetDocument, options))) {
                            rewrittenTargetImages.Add(modifiedTargetIndex);
                            insertedSourceImages.Add(modifiedSourceIndex);
                        }

                        break;
                }
            }

            // The paragraph or row that holds the other copy can itself be
            // inserted. Decide which pictures survive once all revisions are in.
            if (RedlineStories.Active is { } activeStories && RedlineStories.TracksImages(options)) {
                foreach (var pair in RedlinePairs(result, WordComparisonScope.Image, sourceImages.Count, targetImages.Count)) {
                    var original = sourceImages[pair.SourceIndex];
                    var edited = targetImages[pair.TargetIndex];
                    // The picture came back with its old paragraph, so the one in the new paragraph is new with it.
                    if (moves.Restores(original.ImageElement) && !rewrittenTargetImages.Contains(pair.TargetIndex) && !IsInTrackedRun(edited.Run) &&
                        AncestorW(edited.Run, "p").Child(W, "pPr").Child(W, "rPr").Child(W, "ins").Exists && WrapImageRunAsInserted(edited, options)) {
                        rewrittenTargetImages.Add(pair.TargetIndex);
                    }
                    if (moves.Restores(original.ImageElement) || InsertedBoxHolder(edited.Run, moves.Runs).Exists) continue;
                    activeStories.PairPicture(original, edited);
                }
            }

            // Of two equal pictures the one that stayed can be paired with the other, whose paragraph is gone. That other one is
            // the removed picture, and it is already in the redline when its paragraph's deleted copy has it.
            Dictionary<int, int>? partners = null;
            int RemovedTwin(int deletedIndex) {
                RedlineImageEntry deleted = sourceImages[deletedIndex];
                int kept = targetImages.FindIndex(image => !IsInTrackedRun(image.Run) && RedlineImageEntry.SurvivesRejection(image.Run) && StaysInItsParagraph(deleted, image));
                if (kept < 0) return deletedIndex;
                partners ??= RedlinePairs(result, WordComparisonScope.Image, sourceImages.Count, targetImages.Count).ToDictionary(pair => pair.TargetIndex, pair => pair.SourceIndex);
                if (!partners.TryGetValue(kept, out int partner) || partner == deletedIndex || insertedSourceImages.Contains(partner) ||
                    !IsBodySibling(AncestorW(sourceImages[partner].Run, "p"))) return deletedIndex;
                partners[kept] = deletedIndex;
                return partner;
            }

            foreach (WordComparisonFinding finding in imageFindings
                .Where(finding => finding.ChangeKind == WordComparisonChangeKind.Deleted)
                .OrderBy(finding => GetSourceImageIndex(finding))) {
                int deletedSourceIndex = GetSourceImageIndex(finding);
                if (deletedSourceIndex < 0 || deletedSourceIndex >= sourceImages.Count || insertedSourceImages.Contains(deletedSourceIndex)) continue;
                int twin = RemovedTwin(deletedSourceIndex);
                if (twin != deletedSourceIndex) {
                    insertedSourceImages.Add(deletedSourceIndex);
                    deletedSourceIndex = twin;
                    if (deletedParagraphCopies.TryGetValue(AncestorW(sourceImages[twin].Run, "p"), out OfficeXmlNode twinCopy) && twinCopy.IsAttached && HasPictures(twinCopy)) {
                        insertedSourceImages.Add(twin);
                        continue;
                    }
                }
                RedlineImageEntry deletedImage = sourceImages[deletedSourceIndex];
                // A picture whose paragraph went in whole as a deleted copy is already in the redline.
                if (moves.Restores(deletedImage.ImageElement)) continue;
                if (RedlineStories.Active?.KeepsPictureInDeletedBlockControlTable(deletedImage.Run) == true) continue;
                bool InsertDeleted() {
                    // A drawing can contain a text box with its own image. The
                    // outer deletion already includes the image and its link.
                    if (HasAncestorW(deletedImage.Run, "txbxContent") &&
                        insertedSourceImages.Any(i => deletedImage.ImageElement.IsInside(sourceImages[i].ImageElement) &&
                            RedlineStories.Active?.LostPictureCopy(sourceImages[i].ImageElement) != true)) return true;
                    if (!RestoreCaptionedPicture(deletedImage) && !InsertDeletedImageRun(sourceImages, deletedImage, targetContainers,
                        targetImages, targetDocument, options, insertedBeforeImageAnchors, insertedAfterImageAnchors,
                        targetForSourceParagraph, deletedParagraphCopies)) return false;
                    insertedSourceImages.Add(deletedSourceIndex);
                    return true;
                }
                // A table, cell control or removed story can bring this very
                // picture back. Wait for the structural copy before placing it.
                if (RedlineStories.Active is { } stories &&
                    (stories.WritesSourceStory(deletedImage.PartKey) || HasAncestorW(deletedImage.Run, "tc"))) {
                    stories.DeferDeletedImage(deletedImage.ImageElement, () => InsertDeleted());
                } else {
                    InsertDeleted();
                }
            }
        }

        // The text of these paired paragraphs is unchanged. Use the text
        // preceding the source drawing to find its position among the edited runs.
        private static OfficeXmlNode RetainedPictureAnchor(RedlineImageEntry picture, OfficeXmlNode source, OfficeXmlNode target) {
            // Both maps include tabs and breaks and use the same whitespace
            // rules as SplitAt. A drawing can also sit inside AlternateContent.
            var drawing = WordTextMap.Build(source).Atoms.FirstOrDefault(atom =>
                atom.Element == picture.ImageElement || picture.ImageElement.IsInside(atom.Element));
            if (drawing == null) return default;
            var next = WordTextMap.Build(target).AtomAt(drawing.Start);
            if (next == null) return default;
            if (next.Hazard == WordTextHazard.None && next.Run.Parent == target) {
                WordRange.SplitAt(target, drawing.Start);
                return WordTextMap.Build(target).AtomAt(drawing.Start)?.Run ?? default;
            }
            return TopLevelChild(target, next.InlineNode);
        }

        private static void TrackDeletedControlMarkup(OfficeXmlNode outer, WordComparisonOptions options) {
            foreach (var control in outer.DescendantElements(W, "sdt").Prepend(outer).ToList()) {
                TrackDeletedMarkup(control, options);
            }
        }

        private static void TrackDeletedMarkup(OfficeXmlNode control, WordComparisonOptions options) {
            TrackMarkup(control, "customXmlDelRange", options);
        }

        /// <summary>
        /// Tracks the edited document's controls whose whole content is new, and the original's whose whole content is removed.
        /// Without it, rejecting or accepting takes the content out and leaves an empty control, which Word fills with its
        /// prompt text.
        /// </summary>
        private static void TrackChangedControls(OfficeXmlNode container, HashSet<OfficeXmlNode> targetOwnControls,
            HashSet<OfficeXmlNode> filledControls, WordComparisonOptions options) {
            foreach (OfficeXmlNode control in container.DescendantElements(W, "sdt").ToList()) {
                // A control around rows or cells goes with its rows.
                if (control.Parent.Is(W, "tbl") || control.Parent.Is(W, "tr") ||
                    control.PreviousSibling.Is(W, "customXmlInsRangeStart") || control.PreviousSibling.Is(W, "customXmlDelRangeStart")) continue;
                List<OfficeXmlNode> runs = control.DescendantElements(W, "r").ToList();
                if (targetOwnControls.Contains(control)) {
                    if (!filledControls.Contains(control) && runs.Count != 0 && runs.All(run => HasAncestorW(run, "ins") && !HasAncestorW(run, "del"))) TrackMarkup(control, "customXmlInsRange", options);
                    continue;
                }
                List<OfficeXmlNode> marks = control.DescendantElements(W, "p").ToList();
                if (runs.Count + marks.Count != 0 && runs.All(run => HasAncestorW(run, "del")) &&
                    marks.All(paragraph => paragraph.Child(W, "pPr").Child(W, "rPr").Child(W, "del").Exists)) TrackDeletedMarkup(control, options);
            }
        }

        private static void TrackMarkup(OfficeXmlNode control, string range, WordComparisonOptions options) {
            var start = control.Parent.InsertBefore(control.CreateElement(W, range + "Start"), control);
            SetRevisionAttributes(start, options.RevisionAuthor, options.RevisionDate ?? DateTimeOffset.UtcNow);
            control.InsertAfterSelf(control.CreateElement(W, range + "End")).SetAttribute(W, "id", start.Attribute(W, "id")!);
        }

        private static void RestoreTextBoxAnchor(OfficeXmlNode source, OfficeXmlNode holder, WordComparisonOptions options) {
            var content = CreateDeletedContent(source, holder, options, options.RevisionDate ?? DateTimeOffset.UtcNow, keepPictures: HasPictures(source));
            // A leading bookmark spans both alternatives. Starting it after the inserted
            // drawing would leave an empty range when the deleted text goes away.
            var shape = holder.Children(W, "ins").ToList().FirstOrDefault(run => HasDescendant(run, W, "txbxContent"));
            foreach (var child in content) {
                if (shape.Exists && child.Is(W, "bookmarkStart")) {
                    holder.InsertBefore(child, shape);
                } else if (child.Is(W, "sdt")) {
                    // The run revisions remove the control's value. Track its
                    // markup too, so acceptance leaves no empty control.
                    TrackDeletedControlMarkup(holder.Append(child), options);
                    shape = default;
                } else {
                    holder.Append(child);
                    if (child.Is(W, "del")) shape = default;
                }
            }
            if (!options.TrackFormattingFindings) return;
            if (!SameParagraphProperties(source, holder, options)) ApplyParagraphFormattingFinding(source, holder, options);
            if (options.CompareEffectiveFormatting && !SameProperties(MarkProperties(source), MarkProperties(holder))) {
                ApplyParagraphMarkFormattingChange(source, holder, options);
            }
        }

        // A text box can contain no image relationship. Tracking just the paragraphs
        // inside its drawing leaves the shape and the fallback text on rejection.
        private static void TrackAddedTextBoxes(WordPackageView source, WordPackageView target, WordComparisonOptions options,
            HashSet<OfficeXmlNode> targetOwnRemovals, HashSet<OfficeXmlNode> insertedBoxRuns) {
            if (!RedlineStories.TracksImages(options) || !options.TrackTextFindings ||
                !RedlineStories.IncludesScope(options, WordComparisonScope.Paragraph)) return;
            OfficeXmlNode body = BodyOf(target.Main);
            OfficeXmlNode original = BodyOf(source.Main);
            if (!body.DescendantElements(W, "txbxContent").Any() || original.DescendantElements(W, "txbxContent").Any()) return;
            bool tableOnly = BlocksIn(original, "tbl").Any() && !BlocksIn(original, "p").Any();

            foreach (OfficeXmlNode paragraph in BlocksIn(body, "p").ToList()) {
                foreach (OfficeXmlNode run in paragraph.Children(W, "r").ToList()) {
                    foreach (OfficeXmlNode alternate in run.Children().ToList()) {
                        if (!alternate.Is(Mc, "AlternateContent") && !alternate.Is(W, "drawing") && !alternate.Is(W, "pict")) continue;
                        // The word diff may already have revised text inside the new
                        // shape. Only pre-existing deletions belong to the edited input.
                        if (!alternate.DescendantElements(W, "txbxContent").Any() ||
                            alternate.DescendantElements(W, "del").Any(targetOwnRemovals.Contains) ||
                            alternate.DescendantElements(W, "moveFrom").Any()) continue;
                        OfficeXmlNode inserted = IsolateDrawingRun(alternate.Parent, alternate);
                        insertedBoxRuns.Add(inserted);
                        WrapUntrackedRuns(paragraph, "ins", options, options.RevisionDate ?? DateTimeOffset.UtcNow, candidate => candidate == inserted);
                        // No paragraph in a table-only body can retain the shape's mark.
                        if (tableOnly && !paragraph.Child(W, "pPr").Child(W, "sectPr").Exists) TrackParagraphMark(paragraph, "ins", options);
                    }
                }
            }
        }

        private static List<RedlineImageEntry> GetRedlineImageEntries(WordPackageView document, HashSet<OfficeXmlNode>? ownRemovals = null) {
            var entries = new List<RedlineImageEntry>();
            foreach (RedlineImageContainer container in GetRedlineImageContainers(document)) {
                AddRedlineImageEntries(entries, container, ownRemovals);
            }

            return entries;
        }

        private static List<RedlineImageContainer> GetRedlineImageContainers(WordPackageView document) {
            WordPartView? mainPart = document.Main;
            var containers = new List<RedlineImageContainer>();
            OfficeXmlNode body = BodyOf(mainPart);
            if (!body.IsNone) {
                containers.Add(new RedlineImageContainer(containers.Count, BodyPartKey, mainPart!, body, BodyPartOrderBase));
            }

            if (mainPart == null) {
                return containers;
            }

            int headerIndex = 0;
            foreach (KeyValuePair<WordPartView, string> headerPartKey in CreateOrderedHeaderPartKeys(mainPart)) {
                OfficeXmlNode header = HeaderRoot(headerPartKey.Key);
                if (!header.IsNone) {
                    containers.Add(new RedlineImageContainer(containers.Count, headerPartKey.Value, headerPartKey.Key, header, HeaderPartOrderBase + (headerIndex * RelatedPartOrderStride)));
                }

                headerIndex++;
            }

            int footerIndex = 0;
            foreach (KeyValuePair<WordPartView, string> footerPartKey in CreateOrderedFooterPartKeys(mainPart)) {
                OfficeXmlNode footer = FooterRoot(footerPartKey.Key);
                if (!footer.IsNone) {
                    containers.Add(new RedlineImageContainer(containers.Count, footerPartKey.Value, footerPartKey.Key, footer, FooterPartOrderBase + (footerIndex * RelatedPartOrderStride)));
                }

                footerIndex++;
            }

            List<OfficeXmlNode> footnotes = GetReferencedFootnotes(mainPart);
            WordPartView? footnotesPart = FootnotesPart(mainPart);
            for (int footnoteIndex = 0; footnoteIndex < footnotes.Count; footnoteIndex++) {
                if (footnotesPart != null) {
                    string noteId = GetNotePartKeyId(footnotes[footnoteIndex], footnoteIndex);
                    containers.Add(new RedlineImageContainer(containers.Count, FootnotePartKeyPrefix + noteId, footnotesPart, footnotes[footnoteIndex], FootnotePartOrderBase + (footnoteIndex * RelatedPartOrderStride)));
                }
            }

            List<OfficeXmlNode> endnotes = GetReferencedEndnotes(mainPart);
            WordPartView? endnotesPart = EndnotesPart(mainPart);
            for (int endnoteIndex = 0; endnoteIndex < endnotes.Count; endnoteIndex++) {
                if (endnotesPart != null) {
                    string noteId = GetNotePartKeyId(endnotes[endnoteIndex], endnoteIndex);
                    containers.Add(new RedlineImageContainer(containers.Count, EndnotePartKeyPrefix + noteId, endnotesPart, endnotes[endnoteIndex], EndnotePartOrderBase + (endnoteIndex * RelatedPartOrderStride)));
                }
            }

            return containers;
        }

        /// <summary>The target's <c>w:moveFrom</c> and <c>w:del</c> elements, so later moved-from and deleted copies can be told apart from them.</summary>
        private static HashSet<OfficeXmlNode> GetRedlineOwnRemovals(WordPackageView document) {
            var removals = new HashSet<OfficeXmlNode>();
            foreach (RedlineImageContainer container in GetRedlineImageContainers(document)) {
                foreach (OfficeXmlNode moveFrom in container.Container.Descendants(W, "moveFrom")) removals.Add(moveFrom);
                foreach (OfficeXmlNode deleted in container.Container.Descendants(W, "del")) removals.Add(deleted);
            }
            return removals;
        }

        private static void AddRedlineImageEntries(List<RedlineImageEntry> entries, RedlineImageContainer container, HashSet<OfficeXmlNode>? ownRemovals) {
            int containerImageIndex = 0;
            foreach (OrderedElement ordered in EnumerateDescendantsWithOrder(container.Container, container.OrderBase)) {
                if (!IsRedlineImageElement(ordered.Element)) {
                    continue;
                }

                OfficeXmlNode run = AncestorW(ordered.Element, "r");
                if (run.IsNone) {
                    continue;
                }

                if (ownRemovals != null &&
                    ((AncestorW(ordered.Element, "moveFrom") is { IsNone: false } moveFrom && !ownRemovals.Contains(moveFrom)) ||
                     (AncestorW(ordered.Element, "del") is { IsNone: false } deleted && !ownRemovals.Contains(deleted)))) {
                    continue;
                }

                OfficeXmlNode imageElement = GetImageRedlineElement(ordered.Element);
                entries.Add(new RedlineImageEntry(entries.Count, container.Index, container.PartKey, containerImageIndex, container.Part, container.Container, run, imageElement));
                containerImageIndex++;
            }
        }

        private static OfficeXmlNode GetImageRedlineElement(OfficeXmlNode element) {
            if (element.Is(Vml, "imagedata")) {
                OfficeXmlNode picture = AncestorW(element, "pict");
                if (picture.Exists) return picture;
                // A picture outside w:pict, such as an embedded object's, goes with the run content that holds it: a run
                // can't hold v:imagedata on its own.
                OfficeXmlNode holder = element;
                while (holder.Parent.Exists && !holder.Parent.Is(W, "r")) holder = holder.Parent;
                return holder.Parent.Exists ? holder : element;
            }

            return element;
        }

        private static bool IsRedlineImageElement(OfficeXmlNode element) {
            return element.Is(Vml, "imagedata") ||
                element.Is(W, "drawing") && HasDescendant(element, Dml, "blip");
        }

        private static bool IsInTrackedRun(OfficeXmlNode run) => HasAncestorW(run, "ins") || HasAncestorW(run, "del");

        private static bool WrapImageRunAsInserted(RedlineImageEntry entry, WordComparisonOptions options) {
            OfficeXmlNode imageRun = entry.Run;
            OfficeXmlNode parent = imageRun.Parent;
            if (parent.IsNone || IsInTrackedRun(imageRun)) {
                return false;
            }

            OfficeXmlNode inserted = parent.CreateElement(W, "ins");
            SetRevisionAttributes(inserted, options.RevisionAuthor, options.RevisionDate ?? DateTimeOffset.UtcNow);
            OfficeXmlNode insertedRun = CloneImageOnlyRun(inserted, entry);
            inserted.Append(insertedRun);
            SplitRunBefore(imageRun, entry.ImageElement);
            parent.InsertBefore(inserted, imageRun);
            RemoveImageElementFromRun(entry);
            return true;
        }

        /// <summary>Gives the content before a picture a run of its own, so what is written before the picture's run keeps its order.</summary>
        private static void SplitRunBefore(OfficeXmlNode run, OfficeXmlNode picture) {
            OfficeXmlNode held = picture;
            while (held.Exists && held.Parent != run) held = held.Parent;
            List<OfficeXmlNode> earlier = run.Children().ToList().TakeWhile(child => child != held).Where(child => !child.Is(W, "rPr")).ToList();
            if (held.IsNone || earlier.Count == 0) return;
            OfficeXmlNode first = run.Parent.InsertBefore(run.CreateElement(W, "r"), run), properties = run.Child(W, "rPr");
            if (properties.Exists) first.Append(properties.Clone(preserveMarkup: true));
            foreach (OfficeXmlNode child in earlier) run.Tree!.MoveWithLeadingMarkup(child.Node, first.Node, OfficeXmlTree.NoNode);
        }

        private static bool WrapImageRunAsChanged(RedlineImageEntry sourceEntry, RedlineImageEntry targetEntry, WordPackageView targetDocument, WordComparisonOptions options) {
            OfficeXmlNode targetRun = targetEntry.Run;
            OfficeXmlNode parent = targetRun.Parent;
            if (parent.IsNone || IsInTrackedRun(targetRun)) {
                return false;
            }

            OfficeXmlNode deletedRun = CloneImageRunForPart(parent, sourceEntry, targetEntry.Part, targetDocument);
            if (deletedRun.IsNone) {
                return false;
            }

            SplitRunBefore(targetRun, targetEntry.ImageElement);
            // Like Word's compare, the new picture comes before the one it replaces.
            parent.InsertBefore(WrapRunAsInserted(parent, CloneImageOnlyRun(parent, targetEntry), options), targetRun);
            parent.InsertBefore(WrapRunAsDeleted(parent, deletedRun, options), targetRun);
            targetEntry.SourceCopy = deletedRun;
            RemoveImageElementFromRun(targetEntry);
            return true;
        }

        private static bool InsertDeletedImageRun(
            IReadOnlyList<RedlineImageEntry> sourceImages,
            RedlineImageEntry sourceEntry,
            IReadOnlyList<RedlineImageContainer> targetContainers,
            IReadOnlyList<RedlineImageEntry> targetImages,
            WordPackageView targetDocument,
            WordComparisonOptions options,
            Dictionary<OfficeXmlNode, OfficeXmlNode> insertedBeforeImageAnchors,
            Dictionary<OfficeXmlNode, OfficeXmlNode> insertedAfterImageAnchors,
            Func<OfficeXmlNode, OfficeXmlNode> targetForSourceParagraph,
            Dictionary<OfficeXmlNode, OfficeXmlNode> deletedParagraphCopies) {
            RedlineImageContainer targetContainer = GetTargetImageContainer(sourceEntry, targetContainers);
            // Runs and their revision wrappers are made as a paragraph holds them, whatever the container is.
            OfficeXmlNode context = targetContainer.Container.CreateElement(W, "p");
            OfficeXmlNode deletedRun = CloneImageRunForPart(context, sourceEntry, targetContainer.Part, targetDocument);
            if (deletedRun.IsNone) {
                return false;
            }

            OfficeXmlNode deleted = WrapRunAsDeleted(context, deletedRun, options);
            List<RedlineImageEntry> sourcePartImages = sourceImages
                .Where(image => string.Equals(image.PartKey, sourceEntry.PartKey, StringComparison.Ordinal))
                .ToList();
            List<RedlineImageEntry> targetPartImages = targetImages
                .Where(image => string.Equals(image.PartKey, targetContainer.PartKey, StringComparison.Ordinal))
                .ToList();
            if (RedlineStories.Active is { } stories && StandsBeforeATable(AncestorW(sourceEntry.Run, "p"), targetForSourceParagraph)) {
                stories.Boxes.PendingPictures.Add((AncestorW(sourceEntry.Run, "p"), () => {
                    if (!TryInsertInOwnDeletedParagraph(targetDocument, sourceEntry, deleted, targetForSourceParagraph, deletedParagraphCopies, options)) InsertAtGap();
                }));
                return true;
            }
            if (TryInsertInOwnDeletedParagraph(targetDocument, sourceEntry, deleted, targetForSourceParagraph, deletedParagraphCopies, options) ||
                TryInsertInOwnTextParagraph(sourceEntry, targetPartImages, targetContainer, deleted, targetForSourceParagraph, insertedBeforeImageAnchors, options)) return true;
            return InsertAtGap();

            bool InsertAtGap() {
                int targetImageIndex = FindTargetGapByNeighborIdentity(
                    sourcePartImages,
                    targetPartImages,
                    sourceEntry.ContainerImageIndex,
                    GetRedlineImageIdentity,
                    GetRedlineImageIdentity, out _);
                // Preserve target indices for matching, but use the outside copy
                // of a moved picture to keep its deleted neighbours in source order.
                OfficeXmlNode Anchor(int index) {
                    if (index < 0 || index >= targetPartImages.Count) return default;
                    var image = targetPartImages[index];
                    return RestorationAnchor(image.Restored.Exists ? image.Restored : image.Run);
                }
                var next = Anchor(targetImageIndex);
                if (RedlineImageEntry.SurvivesRejection(next)) {
                    InsertBeforeImageAnchor(next, deleted, insertedBeforeImageAnchors);
                    return true;
                }

                var previous = Anchor(targetImageIndex - 1);
                if (RedlineImageEntry.SurvivesRejection(previous)) {
                    InsertAfterImageAnchor(previous, deleted, insertedAfterImageAnchors);
                    return true;
                }

                if (TryInsertDeletedImageAtSourceParagraphGap(sourceEntry, targetContainer, deleted, insertedBeforeImageAnchors, options)) {
                    return true;
                }

                OfficeXmlNode paragraph = targetContainer.Container.CreateElement(W, "p");
                paragraph.Append(deleted);
                AppendImageFallbackParagraph(targetContainer.Container, paragraph);
                return true;
            }
        }

        // A picture alone in its paragraph before a table: when the table was removed too, both go to the same place, which is
        // known once the tables are in.
        private static bool StandsBeforeATable(OfficeXmlNode source, Func<OfficeXmlNode, OfficeXmlNode> targetForSourceParagraph) =>
            source.Exists && (source.NextSibling.Is(W, "tbl") || source.PreviousSibling.Is(W, "tbl")) && IsBodySibling(source) && GetParagraphText(source).Length == 0 &&
            !(targetForSourceParagraph(source) is { Exists: true, IsAttached: true });

        /// <summary>
        /// Puts a removed picture back with the text it stood beside, when the redline has that paragraph. Another picture's
        /// place says less: the same picture can come back elsewhere in the document.
        /// </summary>
        private static bool TryInsertInOwnTextParagraph(RedlineImageEntry sourceEntry, IReadOnlyList<RedlineImageEntry> targetImages,
            RedlineImageContainer targetContainer, OfficeXmlNode deleted, Func<OfficeXmlNode, OfficeXmlNode> targetForSourceParagraph,
            Dictionary<OfficeXmlNode, OfficeXmlNode> insertedBeforeImageAnchors, WordComparisonOptions options) {
            OfficeXmlNode source = AncestorW(sourceEntry.Run, "p");
            if (!IsBodySibling(source) || GetParagraphText(source).Length == 0) return false;
            OfficeXmlNode paragraph = targetForSourceParagraph(source);
            if (paragraph.IsNone || !paragraph.IsAttached || !IsBodySibling(paragraph) || !RedlineImageEntry.SurvivesRejection(paragraph) ||
                paragraph.Child(W, "pPr").Child(W, "rPr").Child(W, "ins").Exists ||
                targetImages.Any(image => image.Run.IsAttached && image.Run.IsInside(paragraph) && RedlineImageEntry.SurvivesRejection(image.Run))) return false;
            // The last paragraph of both documents is one paragraph, with an order of its own for new and removed text.
            if (!HasFollowingParagraph(source) && !HasFollowingParagraph(paragraph)) {
                return TryInsertDeletedImageAtSourceParagraphGap(sourceEntry, targetContainer, deleted, insertedBeforeImageAnchors, options);
            }
            // Between the same original letters it stood between, or the closest place between two runs.
            int before = 0;
            foreach (OfficeXmlNode part in source.DescendantElements().ToList()) {
                if (part == sourceEntry.ImageElement) break;
                before += OwnTextLength(part, source);
            }
            OfficeXmlNode text = default;
            int passed = 0;
            foreach (OfficeXmlNode child in paragraph.Children().ToList()) {
                if (child.Is(W, "pPr") || !RedlineImageEntry.SurvivesRejection(child)) continue;
                int length = child.DescendantElements().ToList().Where(RedlineImageEntry.SurvivesRejection).Sum(part => OwnTextLength(part, paragraph));
                if (length == 0) continue;
                if (child.Is(W, "del") && passed < before && passed + length > before) {
                    // One removal can hold the text on both sides: the picture goes between its runs.
                    foreach (OfficeXmlNode run in child.Children(W, "r").ToList()) {
                        int runLength = run.Children().ToList().Sum(part => OwnTextLength(part, paragraph));
                        if (passed + runLength / 2 >= before) {
                            foreach (OfficeXmlNode picture in deleted.Children(W, "r").ToList()) child.Tree!.MoveWithLeadingMarkup(picture.Node, child.Node, run.Node);
                            return true;
                        }
                        passed += runLength;
                    }
                    continue;
                }
                if (passed + length / 2 >= before) {
                    text = child;
                    break;
                }
                passed += length;
            }
            if (text.Exists) paragraph.InsertBefore(deleted, text);
            else paragraph.Append(deleted);
            return true;

            static int OwnTextLength(OfficeXmlNode part, OfficeXmlNode paragraph) =>
                (part.Is(W, "t") || part.Is(W, "delText")) && AncestorW(part, "p") == paragraph ? part.InnerText.Length
                : part.Is(W, "tab") && part.Parent.Is(W, "r") && AncestorW(part, "p") == paragraph || part.Is(W, "br") && AncestorW(part, "p") == paragraph ? 1 : 0;
        }

        // Whether the edited paragraph has text and none of its words were in the original paragraph. Both paragraphs are read
        // the same way: tabs and breaks separate words, and deleted text the edited paragraph may already hold is left out.
        private static bool ReplacesParagraphText(OfficeXmlNode sourceParagraph, OfficeXmlNode targetParagraph) {
            string[] targetWords = AcceptedWords(targetParagraph);
            if (targetWords.Length == 0) {
                return false;
            }

            var sourceWords = new HashSet<string>(AcceptedWords(sourceParagraph), StringComparer.Ordinal);
            return !targetWords.Any(sourceWords.Contains);

            static string[] AcceptedWords(OfficeXmlNode paragraph) => string.Concat(paragraph.DescendantElements().ToList()
                    .Where(element => (element.Is(W, "t") || element.Is(W, "tab") || element.Is(W, "br") || element.Is(W, "cr")) &&
                        !element.AncestorOrSelf(W, "del").Exists && !element.AncestorOrSelf(W, "moveFrom").Exists)
                    .Select(element => element.Is(W, "t") ? element.InnerText : " "))
                .Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        }

        // Whether the paragraph has content before the picture (text, tabs, breaks, symbols): in earlier runs, or earlier in
        // the picture's own run.
        private static bool HasTextBeforeImage(RedlineImageEntry entry) {
            OfficeXmlNode paragraph = AncestorW(entry.Run, "p");
            foreach (OfficeXmlNode run in paragraph.DescendantElements(W, "r")) {
                if (run == entry.Run) break;
                if (run.Children().ToList().Any(IsRunContent)) return true;
            }

            OfficeXmlNode imageChild = entry.ImageElement;
            while (imageChild.Exists && imageChild.Parent != entry.Run) imageChild = imageChild.Parent;
            foreach (OfficeXmlNode child in entry.Run.Children().ToList()) {
                if (child == imageChild) break;
                if (IsRunContent(child)) return true;
            }

            return false;

            static bool IsRunContent(OfficeXmlNode child) =>
                child.Is(W, "t") ? child.InnerText.Length > 0
                : child.NamespaceId == W && child.LocalName is "tab" or "ptab" or "br" or "cr" or "sym" or "noBreakHyphen" or "softHyphen";
        }

        /// <summary>
        /// Puts a removed picture that had a paragraph to itself in that paragraph: the one that stands for it when no
        /// original text is in it, or a deleted one before the next original paragraph the redline has, or at the end, as Word's compare does.
        /// </summary>
        private static bool TryInsertInOwnDeletedParagraph(WordPackageView targetDocument, RedlineImageEntry sourceEntry, OfficeXmlNode deleted,
            Func<OfficeXmlNode, OfficeXmlNode> targetForSourceParagraph, Dictionary<OfficeXmlNode, OfficeXmlNode> deletedParagraphCopies, WordComparisonOptions options) {
            OfficeXmlNode source = AncestorW(sourceEntry.Run, "p");
            if (!IsBodySibling(source) || GetParagraphText(source).Length != 0 ||
                !options.TrackTextFindings || !RedlineStories.IncludesScope(options, WordComparisonScope.Paragraph)) return false;

            OfficeXmlNode paragraph = targetForSourceParagraph(source);
            if (paragraph.Exists && paragraph.IsAttached) {
                if (!IsBodySibling(paragraph) || paragraph.Child(W, "pPr").Child(W, "rPr").Child(W, "ins").Exists || HasOriginalText(paragraph)) return false;
                paragraph.Append(deleted);
                return true;
            }

            if (!HasFollowingParagraph(source)) {
                // Text in a content control or other wrapper can still follow.
                for (OfficeXmlNode following = source.NextSibling; following.Exists; following = following.NextSibling) {
                    if (HasDescendant(following, W, "p")) return false;
                }
                // The picture ends the original, so its paragraph takes the story's last mark.
                OfficeXmlNode last = BodyOf(targetDocument.Main).LastChild;
                if (last.Is(W, "sectPr")) last = last.PreviousSibling;
                if (!last.Is(W, "p") || last.Child(W, "pPr").Child(W, "sectPr").Exists || HasParagraphMarkRevision(last.Child(W, "pPr").Child(W, "rPr"))) return false;
                OfficeXmlNode ending = last.InsertAfterSelf(last.CreateElement(W, "p"));
                TrackParagraphMark(ending, "del", options);
                CopyDeletedParagraphProperties(targetDocument, ending, source);
                ending.Child(W, "pPr").Child(W, "rPr").RemoveChildren(W, "del");
                ending.Append(deleted);
                TrackParagraphMark(last, "del", options);
                deletedParagraphCopies[source] = ending;
                return true;
            }

            OfficeXmlNode before = default;
            OfficeXmlNode next = source.NextSibling;
            for (; next.Is(W, "p") && !before.Exists; next = next.NextSibling) {
                OfficeXmlNode place = targetForSourceParagraph(next);
                if (place.Exists && place.IsAttached && IsBodySibling(place) && !place.Child(W, "pPr").Child(W, "rPr").Child(W, "ins").Exists) before = place;
            }
            if (!before.Exists && next.Exists && RedlineStories.Active?.Boxes is { } boxes &&
                (boxes.RemovedTables.TryGetValue(next, out OfficeXmlNode table) || boxes.KeptTables.TryGetValue(next, out table)) &&
                table.IsAttached && IsBodySibling(table)) before = table;
            if (!before.Exists) before = AfterPreviousBlock();
            if (!before.Exists) return false;
            // The edited document's last blank paragraph lost its mark to the removed text after it: the picture goes there.
            OfficeXmlNode blank = before.PreviousSibling;
            if (blank.Is(W, "p") && blank.Children().ToList().All(child => child.Is(W, "pPr")) && !blank.Child(W, "pPr").Child(W, "sectPr").Exists &&
                blank.Child(W, "pPr").Child(W, "rPr").Child(W, "del").Exists && !deletedParagraphCopies.ContainsValue(blank)) {
                CopyDeletedParagraphProperties(targetDocument, blank, source);
                blank.Append(deleted);
                deletedParagraphCopies[source] = blank;
                return true;
            }
            OfficeXmlNode copy = before.Parent.InsertBefore(before.CreateElement(W, "p"), before);
            TrackParagraphMark(copy, "del", options);
            CopyDeletedParagraphProperties(targetDocument, copy, source);
            copy.Append(deleted);
            deletedParagraphCopies[source] = copy;
            return true;

            // Nothing the redline has follows the picture closely: it goes after what stood before it, below the new text there.
            OfficeXmlNode AfterPreviousBlock() {
                OfficeXmlNode after = default;
                for (OfficeXmlNode previous = source.PreviousSibling; !after.Exists && (previous.Is(W, "p") || previous.Is(W, "tbl")); previous = previous.PreviousSibling) {
                    OfficeXmlNode place = default;
                    if (previous.Is(W, "p")) place = targetForSourceParagraph(previous);
                    else RedlineStories.Active?.Boxes.RemovedTables.TryGetValue(previous, out place);
                    if (place.Exists && place.IsAttached && IsBodySibling(place) && !place.Child(W, "pPr").Child(W, "rPr").Child(W, "ins").Exists) after = place;
                    else if (previous.Is(W, "tbl")) return default;
                }
                if (after.IsNone) return default;
                OfficeXmlNode below = after.NextSibling;
                while (below.Is(W, "p") && below.Child(W, "pPr").Child(W, "rPr").Child(W, "ins").Exists && !below.Child(W, "pPr").Child(W, "sectPr").Exists) below = below.NextSibling;
                return below.Is(W, "p") ? below : default;
            }

            static bool HasOriginalText(OfficeXmlNode paragraph) => paragraph.DescendantElements(W, "r").Any(run =>
                RedlineImageEntry.SurvivesRejection(run) && run.Children().ToList().Any(child => child.Is(W, "t") || child.Is(W, "delText")));
        }

        private static bool TryInsertDeletedImageAtSourceParagraphGap(RedlineImageEntry sourceEntry, RedlineImageContainer targetContainer, OfficeXmlNode deleted,
            Dictionary<OfficeXmlNode, OfficeXmlNode> insertedBeforeImageAnchors, WordComparisonOptions options) {
            OfficeXmlNode sourceParagraph = AncestorW(sourceEntry.Run, "p");
            if (sourceParagraph.IsNone) {
                return false;
            }

            List<OfficeXmlNode> sourceParagraphs = DescendantsW(sourceEntry.Container, "p");
            List<OfficeXmlNode> targetParagraphs = DescendantsW(targetContainer.Container, "p");
            int sourceParagraphIndex = sourceParagraphs.FindIndex(paragraph => paragraph == sourceParagraph);
            if (sourceParagraphIndex < 0 || targetParagraphs.Count == 0) {
                return false;
            }

            // The last paragraphs of the two stories are one paragraph, as in Word's compare: its mark can't be tracked. A
            // picture of the source's last paragraph goes into the target's, before its text when it came before any text. When
            // the two paragraphs share no words, the edit replaces the whole paragraph and the new text comes first: a picture
            // that led the original text goes after the new text and before the removed text, so rejecting keeps its order.
            if (sourceParagraphIndex == sourceParagraphs.Count - 1 && sourceParagraph.Parent == sourceEntry.Container &&
                targetParagraphs[targetParagraphs.Count - 1] is { } lastParagraph && lastParagraph.Parent == targetContainer.Container) {
                // Pictures that led the paragraph keep their order: each goes after the one placed before it.
                OfficeXmlNode firstContent = lastParagraph.Children().ToList().FirstOrDefault(child => !child.Is(W, "pPr"));
                bool replaced = ReplacesParagraphText(sourceParagraph, lastParagraph);
                if (HasTextBeforeImage(sourceEntry)) {
                    lastParagraph.Append(deleted);
                } else if (replaced && insertedBeforeImageAnchors.TryGetValue(lastParagraph, out OfficeXmlNode placedBefore) && placedBefore.IsAttached) {
                    insertedBeforeImageAnchors[lastParagraph] = placedBefore.InsertAfterSelf(deleted);
                } else if (replaced) {
                    // The removed text may sit in a wrapper such as a hyperlink: the picture goes before that wrapper.
                    OfficeXmlNode removedText = lastParagraph.Children().ToList().FirstOrDefault(child => child.Is(W, "del") || child.DescendantElements(W, "del").Any());
                    insertedBeforeImageAnchors[lastParagraph] = removedText.IsNone ? lastParagraph.Append(deleted) : lastParagraph.InsertBefore(deleted, removedText);
                } else if (insertedBeforeImageAnchors.TryGetValue(lastParagraph, out OfficeXmlNode previous) && previous.IsAttached) {
                    insertedBeforeImageAnchors[lastParagraph] = previous.InsertAfterSelf(deleted);
                } else {
                    insertedBeforeImageAnchors[lastParagraph] = lastParagraph.InsertBefore(deleted, firstContent);
                }
                return true;
            }

            // A leading picture on its own line and the blank paragraph after it
            // need separate marks when the whole opening is replaced.
            if (sourceParagraphIndex == 0 && IsBodySibling(sourceParagraph) &&
                targetParagraphs[0].Child(W, "pPr").Child(W, "rPr").Child(W, "ins").Exists &&
                sourceParagraph.NextSibling.Is(W, "p") && GetParagraphText(sourceParagraph.NextSibling).Length == 0 &&
                GetParagraphText(sourceParagraph).Length == 0 && sourceParagraph.Descendants(W, "drawing").Count == 1) {
                OfficeXmlNode firstRemoved = targetParagraphs.FirstOrDefault(p =>
                    !p.Child(W, "pPr").Child(W, "rPr").Child(W, "ins").Exists);
                if (firstRemoved.Exists && IsBodySibling(firstRemoved) && firstRemoved.Child(W, "ins").Exists &&
                    firstRemoved.Child(W, "del").IsNone &&
                    firstRemoved.Child(W, "pPr").Child(W, "rPr").Child(W, "del").Exists) {
                    OfficeXmlNode copy = firstRemoved.Parent.InsertBefore(firstRemoved.CreateElement(W, "p"), firstRemoved);
                    copy.Append(deleted);
                    TrackParagraphMark(copy, "del", options);
                    return true;
                }
            }

            int targetParagraphIndex = FindTargetGapByNeighborIdentity(
                sourceParagraphs,
                targetParagraphs,
                sourceParagraphIndex,
                paragraph => GetParagraphText(paragraph),
                paragraph => GetParagraphText(paragraph), out bool beforeLaterParagraph);
            targetParagraphIndex = Math.Max(0, Math.Min(targetParagraphIndex, targetParagraphs.Count - 1));
            // The nearest paragraph that can hold a picture: a combo box, drop-down list, plain text, date or check box
            // control takes text only, and Word won't open a document with a picture in one.
            for (int distance = 0; distance < targetParagraphs.Count; distance++) {
                foreach (int index in new[] { targetParagraphIndex + distance, targetParagraphIndex - distance }) {
                    // Word also rejects a drawing nested in a text box.
                    if (index < 0 || index >= targetParagraphs.Count || RestorationAnchor(targetParagraphs[index], block: true) != targetParagraphs[index] ||
                        !RedlineImageEntry.SurvivesRejection(targetParagraphs[index]) || IsInTextOnlyContentControl(targetParagraphs[index])) continue;
                    OfficeXmlNode paragraph = targetParagraphs[index];
                    bool followsBox = index > 0 && HasAncestorW(targetParagraphs[index - 1], "txbxContent");
                    if (!followsBox) {
                        insertedBeforeImageAnchors[paragraph] = paragraph.Append(deleted);
                        return true;
                    }

                    // A picture can follow its own text, but must precede an unrelated
                    // paragraph after the box. Both placements advance the same cursor.
                    // A gap after a previous match can still contain the edited caption.
                    bool sameParagraph = !beforeLaterParagraph ||
                        string.Equals(GetParagraphText(sourceParagraph), GetParagraphText(paragraph), StringComparison.Ordinal);
                    if (HasTextBeforeImage(sourceEntry) && sameParagraph) {
                        insertedBeforeImageAnchors[paragraph] = paragraph.Append(deleted);
                    } else if (insertedBeforeImageAnchors.TryGetValue(paragraph, out OfficeXmlNode prior) && prior.IsAttached) {
                        insertedBeforeImageAnchors[paragraph] = prior.InsertAfterSelf(deleted);
                    } else {
                        var content = paragraph.Children().ToList().FirstOrDefault(child => !child.Is(W, "pPr"));
                        insertedBeforeImageAnchors[paragraph] = paragraph.InsertBefore(deleted, content);
                    }
                    return true;
                }
            }

            return false;
        }

        private static bool IsInTextOnlyContentControl(OfficeXmlNode node) {
            for (OfficeXmlNode control = AncestorW(node, "sdt"); control.Exists; control = AncestorW(control, "sdt")) {
                foreach (OfficeXmlNode property in control.Child(W, "sdtPr").Children().ToList()) {
                    if (property.LocalName is "comboBox" or "dropDownList" or "text" or "date" or "checkbox") return true;
                }
            }

            return false;
        }

        private static void AppendImageFallbackParagraph(OfficeXmlNode container, OfficeXmlNode paragraph) {
            if (container.Is(W, "body")) {
                OfficeXmlNode sectionProperties = container.Children(W, "sectPr").Last();
                if (!sectionProperties.IsNone) {
                    container.InsertBefore(paragraph, sectionProperties);
                    return;
                }
            }

            container.Append(paragraph);
        }

        private static RedlineImageContainer GetTargetImageContainer(RedlineImageEntry sourceEntry, IReadOnlyList<RedlineImageContainer> targetContainers) {
            RedlineImageContainer? matchingContainer = targetContainers.FirstOrDefault(container => string.Equals(container.PartKey, sourceEntry.PartKey, StringComparison.Ordinal));
            if (matchingContainer != null) {
                return matchingContainer;
            }

            if (targetContainers.Count > 0) {
                return targetContainers[0];
            }

            throw new InvalidOperationException("Target document has no part that can receive a deleted image redline.");
        }

        private static void InsertBeforeImageAnchor(OfficeXmlNode anchorRun, OfficeXmlNode deleted, Dictionary<OfficeXmlNode, OfficeXmlNode> insertedBeforeImageAnchors) {
            if (insertedBeforeImageAnchors.TryGetValue(anchorRun, out OfficeXmlNode previousInserted)) {
                deleted = previousInserted.InsertAfterSelf(deleted);
            } else {
                deleted = anchorRun.Parent.InsertBefore(deleted, anchorRun);
            }

            insertedBeforeImageAnchors[anchorRun] = deleted;
        }

        private static void InsertAfterImageAnchor(OfficeXmlNode anchorRun, OfficeXmlNode deleted, Dictionary<OfficeXmlNode, OfficeXmlNode> insertedAfterImageAnchors) {
            if (insertedAfterImageAnchors.TryGetValue(anchorRun, out OfficeXmlNode previousInserted)) {
                deleted = previousInserted.InsertAfterSelf(deleted);
            } else {
                deleted = anchorRun.InsertAfterSelf(deleted);
            }

            insertedAfterImageAnchors[anchorRun] = deleted;
        }

        /// <summary>A copy of the source image run whose relationships target copies in <paramref name="targetPart"/>, or none when one can't be copied.</summary>
        private static OfficeXmlNode CloneImageRunForPart(OfficeXmlNode context, RedlineImageEntry sourceEntry, WordPartView targetPart, WordPackageView targetDocument) {
            OfficeXmlNode clonedRun = CloneImageOnlyRun(context, sourceEntry);
            foreach (OfficeXmlNode blip in DescendantsOf(clonedRun, Dml, "blip")) {
                if (blip.Attribute(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.Relationships, "embed") is string embeddedRelationshipId) {
                    string? copiedRelationshipId = CopyEmbeddedImageRelationship(sourceEntry.Part, targetPart, embeddedRelationshipId);
                    if (copiedRelationshipId == null) {
                        return default;
                    }

                    blip.SetAttribute(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.Relationships, "embed", copiedRelationshipId);
                }

                if (blip.Attribute(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.Relationships, "link") is string externalRelationshipId) {
                    string? copiedRelationshipId = CopyExternalImageRelationship(sourceEntry.Part, targetPart, externalRelationshipId);
                    if (copiedRelationshipId == null) {
                        return default;
                    }

                    blip.SetAttribute(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.Relationships, "link", copiedRelationshipId);
                }
            }

            foreach (OfficeXmlNode imageData in DescendantsOf(clonedRun, Vml, "imagedata")) {
                if (imageData.Attribute(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.Relationships, "id") is not string relationshipId) {
                    continue;
                }

                string? copiedRelationshipId = sourceEntry.Part.HasExternalRelationship(relationshipId)
                    ? CopyExternalImageRelationship(sourceEntry.Part, targetPart, relationshipId)
                    : CopyEmbeddedImageRelationship(sourceEntry.Part, targetPart, relationshipId);
                if (copiedRelationshipId == null) {
                    return default;
                }

                imageData.SetAttribute(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.Relationships, "id", copiedRelationshipId);
            }

            if (!CopyAdditionalRunRelationships(sourceEntry.Part, targetPart, clonedRun)) {
                return default;
            }

            WordDrawingIdAllocator.Reassign(targetDocument.Document!, clonedRun);
            RefreshClonedVmlIds(targetDocument, clonedRun);
            return clonedRun;
        }

        private static OfficeXmlNode CloneImageOnlyRun(OfficeXmlNode context, RedlineImageEntry entry) {
            OfficeXmlNode clonedRun = context.CreateElement(W, "r");
            OfficeXmlNode properties = entry.Run.Child(W, "rPr");
            if (!properties.IsNone) {
                InsertRedlineCopy(clonedRun, properties.Clone(preserveMarkup: true));
            }

            InsertRedlineCopy(clonedRun, entry.ImageElement.Clone(preserveMarkup: true));
            return clonedRun;
        }

        private static void RemoveImageElementFromRun(RedlineImageEntry entry) {
            entry.ImageElement.Remove();
            if (!entry.Run.Children().ToList().Any(child => !child.Is(W, "rPr"))) {
                entry.Run.Remove();
            }
        }

        private static string GetRedlineImageIdentity(RedlineImageEntry entry) {
            // The entry's own picture: its run can hold several.
            OfficeXmlNode drawing = entry.ImageElement.Is(W, "drawing") ? entry.ImageElement : FirstDescendant(entry.ImageElement, W, "drawing");
            if (!drawing.IsNone) {
                OfficeXmlNode blip = FirstDescendant(drawing, Dml, "blip");
                if (blip.Attribute(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.Relationships, "embed") is string embeddedRelationshipId) {
                    return entry.PartKey + "|embedded|" + GetImageFingerprintText(entry.Part, embeddedRelationshipId) + "|" + GetDrawingVisualSignature(entry.Part, drawing);
                }

                if (blip.Attribute(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.Relationships, "link") is string externalRelationshipId) {
                    return entry.PartKey + "|external|" + GetRelationshipTarget(entry.Part, externalRelationshipId) + "|" + GetDrawingVisualSignature(entry.Part, drawing);
                }
            }

            OfficeXmlNode imageData = entry.ImageElement.Is(Vml, "imagedata") ? entry.ImageElement : FirstDescendant(entry.ImageElement, Vml, "imagedata");
            if (imageData.Attribute(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.Relationships, "id") is string relationshipId) {
                string relationshipIdentity = entry.Part.HasExternalRelationship(relationshipId)
                    ? "external|" + GetRelationshipTarget(entry.Part, relationshipId)
                    : "embedded|" + GetImageFingerprintText(entry.Part, relationshipId);
                return entry.PartKey + "|" + relationshipIdentity + "|" + GetVmlVisualSignature(entry.Part, imageData);
            }

            return entry.PartKey + "|run|" + GetElementSignature(entry.Run);
        }

        private static string GetImageFingerprintText(WordPartView part, string relationshipId) {
            WordPartView? imagePart = part.GetPartById(relationshipId);
            if (imagePart != null && IsImagePartRelationship(part, relationshipId)) {
                ImageFingerprint fingerprint = CreateImageFingerprint(imagePart);
                return fingerprint.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) + ":" + fingerprint.Sha256;
            }

            return relationshipId;
        }

        private static bool CopyAdditionalRunRelationships(WordPartView sourcePart, WordPartView targetPart, OfficeXmlNode clonedRun) {
            foreach (OfficeXmlNode element in Descendants(clonedRun)) {
                foreach (WordXmlAttribute attribute in WordXmlNodes.Attributes(element)) {
                    if (!string.Equals(attribute.NamespaceUri, OfficeRelationshipNamespace, StringComparison.Ordinal) ||
                        string.IsNullOrWhiteSpace(attribute.Value) ||
                        IsHandledImageRelationshipAttribute(element, attribute)) {
                        continue;
                    }

                    string? copiedRelationshipId = CopyRelationship(sourcePart, targetPart, attribute.Value);
                    if (copiedRelationshipId == null) {
                        return false;
                    }

                    WordXmlNodes.SetAttribute(element, attribute.Prefix, attribute.NamespaceUri, attribute.LocalName, copiedRelationshipId);
                }
            }

            return true;
        }

        /// <summary>
        /// A relationship attribute the image copy above already remapped. An image inside an extension list is not one:
        /// the image copy skips extension content when it looks for images.
        /// </summary>
        private static bool IsHandledImageRelationshipAttribute(OfficeXmlNode element, WordXmlAttribute attribute) {
            bool handled = element.Is(Dml, "blip") &&
                           (string.Equals(attribute.LocalName, "embed", StringComparison.Ordinal) ||
                            string.Equals(attribute.LocalName, "link", StringComparison.Ordinal)) ||
                           element.Is(Vml, "imagedata") &&
                           string.Equals(attribute.LocalName, "id", StringComparison.Ordinal);
            return handled && !IsInsideExtensionList(element);
        }

        private static string? CopyRelationship(WordPartView sourcePart, WordPartView targetPart, string relationshipId) {
            if (sourcePart.HyperlinkTarget(relationshipId, out bool isExternal) != null) {
                return targetPart.AddHyperlinkRelationship(sourcePart.RawTarget(relationshipId) ?? string.Empty, isExternal);
            }

            if (sourcePart.TryGetExternalRelationship(relationshipId, out string relationshipType, out _)) {
                return targetPart.AddExternalRelationship(relationshipType, sourcePart.RawTarget(relationshipId) ?? string.Empty);
            }

            if (sourcePart.GetPartById(relationshipId) == null) return null;
            // A chart, diagram or embedded object is copied with the parts it refers to.
            return IsImagePartRelationship(sourcePart, relationshipId)
                ? CopyEmbeddedImageRelationship(sourcePart, targetPart, relationshipId)
                : CopySourcePart(sourcePart, targetPart, relationshipId);
        }

        // One copier per redline, so a part several references name is copied once.
        private static readonly ConditionalWeakTable<OfficeXmlTree, WordPackagePartCopier> SourcePartCopiers = new();

        /// <summary>
        /// Copies the part <paramref name="relationshipId"/> of <paramref name="sourcePart"/> names, with the parts it
        /// refers to, into the redline and returns <paramref name="targetPart"/>'s relationship id for it, or null when
        /// the id doesn't name a part of the source.
        /// </summary>
        private static string? CopySourcePart(WordPartView sourcePart, WordPartView targetPart, string relationshipId) {
            if (sourcePart.PartRelationshipType(relationshipId) is not { Length: > 0 } relationshipType ||
                sourcePart.GetPartById(relationshipId) is not { } part ||
                targetPart.Package.Main?.Root.Tree is not { } tree) {
                return null;
            }

            if (!SourcePartCopiers.TryGetValue(tree, out WordPackagePartCopier? copier)) {
                copier = new WordPackagePartCopier(sourcePart.Package.OwnedPackage, targetPart.Package.OwnedPackage);
                SourcePartCopiers.Add(tree, copier);
            }
            string copied = copier.Copy(part.PartName);
            copier.CopyDiagramDrawing(relationshipType, copied, sourcePart.PartName, targetPart.PartName);
            return targetPart.AddPartRelationship(relationshipType, copied);
        }

        private static string? CopyEmbeddedImageRelationship(WordPartView sourcePart, WordPartView targetPart, string relationshipId) {
            WordPartView? sourceImagePart = sourcePart.GetPartById(relationshipId);
            if (sourceImagePart == null || !IsImagePartRelationship(sourcePart, relationshipId)) {
                return null;
            }

            using Stream content = sourceImagePart.OpenRead();
            return targetPart.AddImagePart(sourceImagePart.ContentType ?? string.Empty, content);
        }

        private static string? CopyExternalImageRelationship(WordPartView sourcePart, WordPartView targetPart, string relationshipId) {
            if (!sourcePart.TryGetExternalRelationship(relationshipId, out string relationshipType, out _)) {
                return null;
            }

            return targetPart.AddExternalRelationship(relationshipType, sourcePart.RawTarget(relationshipId) ?? string.Empty);
        }

        private static void RefreshClonedVmlIds(WordPackageView targetDocument, OfficeXmlNode clonedRun) {
            HashSet<string> usedIds = GetVmlShapeIds(targetDocument);
            int nextId = usedIds.Count + 1;
            var renamed = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode shape in DescendantsOf(clonedRun, Vml, "shape")) {
                string candidate;
                do {
                    candidate = "OfficeIMOImageRedline" + nextId.ToString(System.Globalization.CultureInfo.InvariantCulture);
                    nextId++;
                } while (usedIds.Contains(candidate));

                if (shape.Attribute("id") is { Length: > 0 } oldId && !renamed.ContainsKey(oldId)) renamed[oldId] = candidate;
                shape.SetAttribute("id", candidate);
                usedIds.Add(candidate);
            }

            // An embedded object names its placeholder shape by id, so it follows the new one. Each reference is read
            // once, before any is changed, so a new id that equals another shape's old one isn't renamed again.
            foreach (OfficeXmlNode ole in DescendantsOf(clonedRun, OfficeXmlNamespaces.VmlOffice, "OLEObject")) {
                if (ole.Attribute("ShapeID") is { Length: > 0 } shapeId && renamed.TryGetValue(shapeId, out string? newId)) ole.SetAttribute("ShapeID", newId);
            }
        }

        private static HashSet<string> GetVmlShapeIds(WordPackageView document) {
            var ids = new HashSet<string>(StringComparer.Ordinal);
            WordPartView? mainPart = document.Main;
            AddVmlShapeIds(ids, DocumentRoot(mainPart));

            if (mainPart != null) {
                foreach (WordPartView headerPart in HeaderParts(mainPart)) {
                    AddVmlShapeIds(ids, HeaderRoot(headerPart));
                }

                foreach (WordPartView footerPart in FooterParts(mainPart)) {
                    AddVmlShapeIds(ids, FooterRoot(footerPart));
                }

                AddVmlShapeIds(ids, FootnotesRoot(FootnotesPart(mainPart)));
                AddVmlShapeIds(ids, EndnotesRoot(EndnotesPart(mainPart)));
                AddVmlShapeIds(ids, mainPart.FirstPart(WordPackageView.CommentsRelationshipType)?.RootNamed(W, "comments") ?? default);
            }

            return ids;
        }

        private static void AddVmlShapeIds(HashSet<string> ids, OfficeXmlNode root) {
            if (root.IsNone) {
                return;
            }

            foreach (OfficeXmlNode shape in DescendantsOf(root, Vml, "shape")) {
                string? shapeId = shape.Attribute("id");
                if (!string.IsNullOrEmpty(shapeId)) {
                    ids.Add(shapeId!);
                }
            }
        }

        private static OfficeXmlNode WrapRunAsInserted(OfficeXmlNode context, OfficeXmlNode run, WordComparisonOptions options) {
            OfficeXmlNode inserted = context.CreateElement(W, "ins");
            SetRevisionAttributes(inserted, options.RevisionAuthor, options.RevisionDate ?? DateTimeOffset.UtcNow);
            inserted.Append(run);
            return inserted;
        }

        private static OfficeXmlNode WrapRunAsDeleted(OfficeXmlNode context, OfficeXmlNode run, WordComparisonOptions options) {
            OfficeXmlNode deleted = context.CreateElement(W, "del");
            SetRevisionAttributes(deleted, options.RevisionAuthor, options.RevisionDate ?? DateTimeOffset.UtcNow);
            deleted.Append(run);
            return deleted;
        }

        private static int GetSourceImageIndex(WordComparisonFinding finding) {
            return finding.SourceIndex ?? -1;
        }

        private static int GetTargetImageIndex(WordComparisonFinding finding) {
            int targetIndex = finding.TargetIndex ?? -1;
            if (targetIndex < 0) {
                TryParseIndexedLocation(finding.Location, "image", out targetIndex);
            }

            return targetIndex;
        }

        private sealed class RedlineImageContainer {
            internal RedlineImageContainer(int index, string partKey, WordPartView part, OfficeXmlNode container, int orderBase) {
                Index = index;
                PartKey = partKey;
                Part = part;
                Container = container;
                OrderBase = orderBase;
            }

            internal int Index { get; }

            internal string PartKey { get; }

            internal WordPartView Part { get; }

            internal OfficeXmlNode Container { get; }

            internal int OrderBase { get; }
        }

        private sealed class RedlineImageEntry {
            internal RedlineImageEntry(int index, int containerIndex, string partKey, int containerImageIndex, WordPartView part, OfficeXmlNode container, OfficeXmlNode run, OfficeXmlNode imageElement) {
                Index = index;
                ContainerIndex = containerIndex;
                PartKey = partKey;
                ContainerImageIndex = containerImageIndex;
                Part = part;
                Container = container;
                _run = run;
                ImageElement = imageElement;
            }

            internal int Index { get; }

            internal int ContainerIndex { get; }

            internal string PartKey { get; }

            internal int ContainerImageIndex { get; }

            internal WordPartView Part { get; }

            internal OfficeXmlNode Container { get; }

            private readonly OfficeXmlNode _run;

            /// <summary>The run that holds the picture now: tracking a picture splits a run it shares with others.</summary>
            internal OfficeXmlNode Run => ImageElement.IsAttached && AncestorW(ImageElement, "r") is { Exists: true } run ? run : _run;

            internal OfficeXmlNode ImageElement { get; }

            internal OfficeXmlNode Restored { get; set; }
            internal OfficeXmlNode SourceCopy { get; set; }

            internal OfficeXmlNode RejectedPicture => SourceCopy.Exists ? SourceCopy : ImageElement;

            internal bool KeepsSourcePicture() => SurvivesRejection(RejectedPicture);

            internal static bool SurvivesRejection(OfficeXmlNode picture) {
                if (!picture.IsAttached) return false;
                for (var node = picture; node.Exists; node = node.Parent) {
                    if (node.Is(W, "ins") || node.Is(W, "moveTo") ||
                        node.Is(W, "tr") && node.Child(W, "trPr").Child(W, "ins").Exists ||
                        node.Is(W, "tc") && node.Child(W, "tcPr").Child(W, "cellIns").Exists) return false;
                }
                return true;
            }
        }
    }
}
