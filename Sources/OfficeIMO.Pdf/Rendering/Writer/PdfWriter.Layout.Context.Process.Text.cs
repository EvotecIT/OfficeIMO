using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private void RenderRichParagraphFlowBlock(RichParagraphBlock rpb, IPdfBlock? nextBlock, System.Collections.Generic.IList<IPdfBlock> blockList, int blockIndex) {
            double frameStart = GetCurrentFramePageStartY();
            PdfParagraphStyle? paragraphStyle = EffectiveParagraphStyle(rpb);
            double size = paragraphStyle?.FontSize?.ToPoints() ?? currentOpts.DefaultFontSize.ToPoints();
            double leading = GetParagraphLeading(paragraphStyle, size);
            double spacingBefore = GetParagraphSpacingBefore(paragraphStyle);
            double spacingAfter = GetParagraphSpacingAfter(paragraphStyle, leading);
            var textFrame = GetParagraphTextFrame(paragraphStyle, currentOpts.MarginLeft.ToPoints(), width);
            double wrappedWidth = textFrame.Width;
            RunningFrameAdmissionAttempt? runningAdmission = null;
            // Balanced columns lay out the rest of a paragraph as a paragraph of its own.
            ParagraphPictures? pictures = paragraphStyle?.AnchoredCanvas is { } drawings && activeColumnFlow?.Options.BalanceLastPage != true &&
                drawings.Items.Any(item => item is PdfCanvasAnchoredImageItem { AnchorCharacter: > 0 }) ? new ParagraphPictures(drawings) : null;
            PdfCanvasBlock? paragraphDrawings = paragraphStyle?.AnchoredCanvas;
            void PlaceParagraphPictures() {
                if (pictures == null) return;
                int? characters = CountCharactersOnPage(rpb, paragraphStyle!, pictures.All.ToArray(), currentOpts.MarginLeft.ToPoints(), width, size,
                    y - ResolveTopLevelSpacingBefore(spacingBefore));
                bool divided = pictures.Later.Length > 0;
                PdfCanvasBlock? here = pictures.Place(pictures.All.ToArray(), item => item.AnchorCharacter > characters, start: true);
                if (!divided && pictures.Later.Length == 0) return;
                ReleasePictures(pictures.Later);
                paragraphStyle = paragraphStyle!.Clone();
                paragraphStyle.AnchoredCanvas = here;
                rpb = new RichParagraphBlock(rpb.Runs, rpb, paragraphStyle);
            }
            PlaceParagraphPictures();
            bool pictureWrapping = HasParagraphPictures(paragraphStyle) || HasTextExclusions;
            // Beside a floating table, a line that would pass the page bottom starts the next page.
            HashSet<int>? exclusionPageStarts = null;
            HashSet<int>? TrackExclusionPageStarts() => exclusionPageStarts = HasFloatingTables ? new HashSet<int>() : null;
            (List<List<RichSeg>> Lines, List<double> LineHeights) WrapUnobstructedParagraph() =>
                WrapRichRunsCoreWithFirstLineOrigin(rpb.Runs, textFrame.Width, size, ChooseNormal(currentOpts.DefaultFont), leading,
                    textFrame.FirstLineWidth, textFrame.Width - textFrame.FirstLineWidth, GetParagraphTabStopWidth(paragraphStyle), currentOpts,
                    GetParagraphTabStops(paragraphStyle, width), lineSpacing: paragraphStyle?.LayoutLineSpacing, textWhitespaceMode: paragraphStyle?.TextWhitespaceMode,
                    wordJustificationMode: paragraphStyle?.WordCompressionMode(rpb.Alignment),
                    cancellationToken: cancellationToken);
            // Keep, widow and frame admission must see the same physical rows that will paint.
            var (lines, lineHeights) = pictureWrapping
                ? WrapPictureParagraph(rpb, currentOpts.MarginLeft.ToPoints(), width, size,
                    y - ResolveTopLevelSpacingBefore(spacingBefore), TrackExclusionPageStarts())
                : WrapUnobstructedParagraph();
            ContainerClosingSpace closingSpace = GetClosingContainerSpace();
            PdfKeepTogetherOverflowBehavior overflow = ResolveParagraphConstraintOverflow(paragraphStyle, lines, lineHeights, leading, closingSpace);
            if (HasFloatingTables && overflow != PdfKeepTogetherOverflowBehavior.Reject) {
                var unobstructed = WrapUnobstructedParagraph();
                overflow = ResolveParagraphConstraintOverflow(paragraphStyle, unobstructed.Lines, unobstructed.LineHeights, leading, closingSpace);
            }
            bool splittingConstrainedParagraph = overflow != PdfKeepTogetherOverflowBehavior.Reject;
            bool FitsWithoutFloatingTable() {
                if (!HasFloatingTables) return false;
                var unobstructed = WrapUnobstructedParagraph();
                return MeasureTextBlockAdmissionHeight(unobstructed.Lines, unobstructed.LineHeights, leading, spacingAfter)
                    <= GetMaximumBlockContinuationHeight() + 0.001;
            }
            bool SkipColumnsForParagraphOverflow() => splittingConstrainedParagraph &&
                paragraphStyle?.KeepTogetherOverflow == PdfKeepTogetherOverflowBehavior.SplitAcrossPages;
            // Every column shares this partial physical frame. Ordinary used
            // columns still advance in reading order when just their tail fills.
            bool AdvancePastPartialColumn(double height) => activeColumnFlow is { } column && IsPartialPhysicalColumnFrame() &&
                height > column.Top - column.ParentOptions.MarginBottom.ToPoints() + .001D &&
                (CanOverflowImportedExactLine(paragraphStyle) || lines.Any(HasImportedOverflowPicture));
            if (activeColumnFlow is { Options.BalanceParagraphLines: false, Options.BalanceLastPage: true } &&
                lineHeights.Sum() <= GetMaximumBlockContinuationHeight() + 0.001D) {
                paragraphStyle = paragraphStyle?.Clone() ?? new PdfParagraphStyle();
                paragraphStyle.KeepTogether = true;
            }
            void NewParagraphStartFrame(bool forcePhysicalPage = false, bool preserveEmptyPage = false) {
                NewBlockFrame(forcePhysicalPage: forcePhysicalPage || SkipColumnsForParagraphOverflow(), preserveEmptyPage: preserveEmptyPage);
                frameStart = GetCurrentFramePageStartY();
                textFrame = GetParagraphTextFrame(paragraphStyle, currentOpts.MarginLeft.ToPoints(), width);
                bool hadExclusions = pictureWrapping;
                PlaceParagraphPictures();
                pictureWrapping = HasParagraphPictures(paragraphStyle) || HasTextExclusions;
                if (pictureWrapping) {
                    // A page move changes paragraph anchors even when the frame width is unchanged.
                    (lines, lineHeights) = WrapPictureParagraph(rpb, currentOpts.MarginLeft.ToPoints(), width, size,
                        y - ResolveTopLevelSpacingBefore(spacingBefore), TrackExclusionPageStarts());
                    wrappedWidth = textFrame.Width;
                } else if (hadExclusions || Math.Abs(wrappedWidth - textFrame.Width) > .001D) {
                    (lines, lineHeights) = WrapUnobstructedParagraph();
                    exclusionPageStarts = null;
                    wrappedWidth = textFrame.Width;
                }
            }
            bool IsKeptInCurrentFrame() {
                if (paragraphStyle?.KeepTogether != true) return false;
                if (lines.Count == 1 && (CanOverflowImportedExactLine(paragraphStyle) ||
                    CanOverflowImportedPictureLine(lines[0]))) return false;
                if (paragraphStyle.KeepTogetherOverflow != PdfKeepTogetherOverflowBehavior.Reject &&
                    MeasureTextBlockAdmissionHeight(lines, lineHeights, leading, spacingAfter) > GetMaximumBlockContinuationHeight() + .001D &&
                    !FitsWithoutFloatingTable()) {
                    splittingConstrainedParagraph = true;
                    return false;
                }
                return !(activeColumnFlow is { Options.BalanceKeptParagraphLines: true } && IsBalancedColumnFrame() &&
                    lineHeights.Sum() > GetCurrentFramePageStartY() - FootnoteBodyBottom + .001D);
            }
            bool picturePastTextArea = HasPicturePastTextArea(paragraphStyle?.AnchoredCanvas);
            if (picturePastTextArea && y < frameStart - .001D) {
                NewParagraphStartFrame(forcePhysicalPage: !FitsPictureColumn(paragraphStyle?.AnchoredCanvas), preserveEmptyPage: true);
                picturePastTextArea = HasPicturePastTextArea(paragraphStyle?.AnchoredCanvas);
            }
            if (picturePastTextArea && lines.Count > 0 && ((RichLine)lines[0]).FragmentTopGap > 0D) {
                // No line has room below the picture, so the line that holds its anchor is laid over it.
                (lines, lineHeights) = WithoutPictures(paragraphStyle!.AnchoredCanvas!, () =>
                    WrapPictureParagraph(rpb, currentOpts.MarginLeft.ToPoints(), width, size,
                        y - ResolveTopLevelSpacingBefore(spacingBefore), TrackExclusionPageStarts()));
            }
            bool splitsKeepChain = SplitsKeepChain(paragraphStyle) && !pictureWrapping && ReservesWholeKeepGroup();
            // Of the paragraphs of a group only the first one moves it, unless its own lines already reach the next frame.
            bool HoldsKeepChain() {
                if (!splitsKeepChain || paragraphStyle!.KeepTogether) return false;
                double room = y - ResolveTopLevelSpacingBefore(spacingBefore) - FootnoteBodyBottom;
                int fitting = new KeepChainParagraph(lineHeights, GetLineFitHeights(lines, lineHeights), 0D, 0D).CountLines(room);
                return fitting < lines.Count || paragraphStyle.KeepWithNextSplit == PdfKeepWithNextSplit.LastLines && CanDivideAfter(paragraphStyle, lines.Count, fitting);
            }
            if (paragraphStyle?.KeepWithNext == true && nextBlock != null && lines.Count > 0 &&
                (ReservesWholeKeepGroup() || IsKeptInCurrentFrame()) &&
                !(splitsKeepChain && FollowsInKeepChain(blockList, blockIndex)) && !HoldsKeepChain()) {
                double paragraphHeight = ResolveTopLevelSpacingBefore(spacingBefore) + lineHeights.Sum() + spacingAfter;
                double nextHeight = MeasureCurrentFrameKeepNextHeight(blockList, blockIndex + 1, currentOpts.MarginLeft.ToPoints(), width, size, paragraphHeight);
                double keepHeight = paragraphHeight + nextHeight;
                while ((ReservesWholeKeepGroup() || IsKeptInCurrentFrame()) && nextHeight > 0.001 &&
                    keepHeight <= GetMaximumBlockContinuationHeight() + 0.001 && ShouldAdvanceForBlockHeight(keepHeight)) {
                    NewParagraphStartFrame();
                    paragraphHeight = lineHeights.Sum() + spacingAfter;
                    nextHeight = MeasureCurrentFrameKeepNextHeight(blockList, blockIndex + 1, currentOpts.MarginLeft.ToPoints(), width, size, paragraphHeight);
                    keepHeight = paragraphHeight + nextHeight;
                }
            }

            if (IsKeptInCurrentFrame()) {
                while (true) {
                    if (!IsKeptInCurrentFrame()) break;
                    List<double>? exclusionGaps = pictureWrapping ? lines.Select(line => ((RichLine)line).FragmentTopGap).ToList() : null;
                    double paragraphContentHeight = MeasureTextBlockAdmissionHeight(lines, lineHeights, leading, spacingAfter, exclusionGaps);
                    double maximumHeight = GetMaximumBlockContinuationHeight();
                    if (paragraphContentHeight - (exclusionGaps?.Sum() ?? 0D) > maximumHeight + 0.001) {
                        // A table on this page can add lines as well as clearance. Only reject a paragraph that
                        // is still too tall at the full width of the continuation frame.
                        if (FitsWithoutFloatingTable()) {
                            NewParagraphStartFrame(forcePhysicalPage: true);
                            continue;
                        }
                        if (TryAdvanceForRunningContent(ref runningAdmission, paragraphContentHeight,
                            preserve => NewParagraphStartFrame(preserveEmptyPage: preserve))) continue;
                        throw new ArgumentException("Paragraph height exceeds the available page content height.");
                    }
                    double paragraphHeight = ResolveTopLevelSpacingBefore(spacingBefore) + paragraphContentHeight;
                    if (!ShouldAdvanceForBlockHeight(paragraphHeight)) break;
                    NewParagraphStartFrame();
                }
            }
            if (splittingConstrainedParagraph && (y < frameStart - .001D || IsPartialPhysicalColumnFrame()))
                NewParagraphStartFrame(forcePhysicalPage: IsPartialPhysicalColumnFrame());

            textFrame = GetParagraphTextFrame(paragraphStyle, currentOpts.MarginLeft.ToPoints(), width);
            if (!pictureWrapping && activeColumnFlow != null && Math.Abs(wrappedWidth - textFrame.Width) > 0.001D) {
                (lines, lineHeights) = WrapUnobstructedParagraph();
                wrappedWidth = textFrame.Width;
                frameStart = GetCurrentFramePageStartY();
            }
            List<double>? floatingLineGaps = null;
            HashSet<int>? floatingPageStarts = null;
            if (pictureWrapping) {
                floatingLineGaps = lines.Select(line => ((RichLine)line).FragmentTopGap).ToList();
                if (exclusionPageStarts != null) {
                    floatingPageStarts = new HashSet<int>(exclusionPageStarts);
                    // A kept paragraph, or one that keeps with the next block, moves to the next
                    // page when a floating table pushes part of it there.
                    double spacing = y < frameStart - 0.001 ? spacingBefore : 0D;
                    double actualHeight = spacing + lineHeights.Sum();
                    double nextHeight = paragraphStyle?.KeepWithNext == true && nextBlock != null
                        ? MeasureKeepWithNextChainHeight(blockList, blockIndex + 1, currentOpts.MarginLeft.ToPoints(), width, size,
                            actualHeight + spacingAfter, measureExistingFloatingTables: true) : 0;
                    bool simulatedPageBreak = floatingPageStarts.Count > 0;
                    double fitHeight = spacing + MeasureTextBlockAdmissionHeight(lines, lineHeights, leading, spacingAfter, floatingLineGaps);
                    bool mustMove = IsKeptInCurrentFrame() && (simulatedPageBreak || fitHeight > y - FootnoteBodyBottom + 0.001);
                    if (!mustMove && nextHeight > 0 && (simulatedPageBreak || actualHeight + spacingAfter + nextHeight > y - FootnoteBodyBottom + 0.001)) {
                        var continuation = MeasureKeepWithNextGroup(blockList, blockIndex + 1, currentOpts.MarginLeft.ToPoints(),
                            width, size, precedingHeight: 0, measureExistingFloatingTables: false, continuationLead: rpb);
                        mustMove = continuation.ContinuationCapacity is double capacity
                            ? continuation.Height <= capacity + 0.001
                            : WrapUnobstructedParagraph().LineHeights.Sum() + spacingAfter + nextHeight <= frameStart - FootnoteBodyBottom + 0.001;
                    }
                    if (mustMove) {
                        NewParagraphStartFrame(forcePhysicalPage: true);
                        floatingLineGaps = pictureWrapping ? lines.Select(line => ((RichLine)line).FragmentTopGap).ToList() : null;
                        floatingPageStarts = exclusionPageStarts == null ? null : new HashSet<int>(exclusionPageStarts);
                    }
                }
            }

            int lineIndex = 0;
            // Levels per line for the whole paragraph, so later page fragments and rewrapped remainders
            // keep the direction resolved from the paragraph's first strong character.
            BidiParagraphLine?[]? paragraphBidiLevels = null;
            List<List<RichSeg>>? paragraphBidiLines = null;
            bool bidiContinuesParagraph = false;
            // Any other rewrap starts again from the paragraph's first line, so its levels resolve afresh.
            BidiParagraphLine?[] CurrentParagraphBidiLevels() {
                if (paragraphBidiLevels == null || !ReferenceEquals(paragraphBidiLines, lines) || paragraphBidiLevels.Length != lines.Count) {
                    paragraphBidiLevels = ResolveRichParagraphBidiLevels(lines, rpb.ExplicitBidiLevel);
                    paragraphBidiLines = lines;
                    bidiContinuesParagraph = false;
                }
                return paragraphBidiLevels;
            }
            (int? Level, bool Continues) CarryParagraphBidiLevel() {
                if (lineIndex >= lines.Count) return (null, false);
                CurrentParagraphBidiLevels();
                bool continues = lineIndex > 0 ? !lines[lineIndex - 1].Any(segment => segment.EndsWithHardBreak) : bidiContinuesParagraph;
                return (paragraphBidiLevels![lineIndex]?.Level, continues);
            }
            void ResetParagraphBidiLevels((int? Level, bool Continues) carried) {
                paragraphBidiLevels = ResolveContinuedRichParagraphBidiLevels(lines, carried.Level, carried.Continues, rpb.ExplicitBidiLevel);
                paragraphBidiLines = lines;
                bidiContinuesParagraph = carried.Continues;
            }
            bool firstSegment = true;
            bool firstLogicalLine = true;
            int paintedCanvasCharacters = 0;
            RichFontUse? fontUse = null;
            textFrame = GetParagraphTextFrame(paragraphStyle, currentOpts.MarginLeft.ToPoints(), width);
            void NewParagraphPage(bool preserveEmptyPage = false) {
                double firstBodyHeight = GetTextLineFitHeight(lines[lineIndex], lineHeights[lineIndex], lineIndex == lines.Count - 1, floatingLineGaps?[lineIndex] ?? 0D);
                if (lineIndex == lines.Count - 1) firstBodyHeight += GetClosingTextPadding(spacingAfter);
                firstBodyHeight += GetRunningBodyContinuationReservation();
                bool forcePhysicalPage = SkipColumnsForParagraphOverflow() || AdvancePastPartialColumn(firstBodyHeight);
                if (CanQueueColumnBalanceRemainder(blockList, forcePhysicalPage)) {
                    PdfParagraphStyle continuationStyle = paragraphStyle?.Clone() ?? new PdfParagraphStyle();
                    if (!firstLogicalLine) { continuationStyle.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D); continuationStyle.FirstLineIndent = global::OfficeIMO.OfficeLength.Points(0D); }
                    var remainingRuns = firstLogicalLine ? rpb.Runs : BuildTextRunsFromWrappedLines(lines, lineIndex, lines.Count - lineIndex);
                    QueueColumnBalanceRemainder(new RichParagraphBlock(remainingRuns, rpb, continuationStyle), blockList, blockIndex,
                        forcePhysicalPage);
                }
                NewPage(preserveEmptyPage: preserveEmptyPage, forcePhysicalPage: forcePhysicalPage, firstBodyHeight: firstBodyHeight,
                    firstBodyAllowsFooterOverlap: paragraphStyle?.AllowFirstLineOverlapWithRunningFooter == true && activeColumnFlow == null,
                    firstBodyAllowsExactOverflow: CanOverflowImportedExactLine(paragraphStyle) ||
                        CanOverflowImportedPictureLine(lines[lineIndex]));
                WrapForCurrentFrame();
            }
            PdfCanvasBlock? PlaceContinuedPictures() {
                // A page that is laid out again, or left without a line, still has its pictures to place.
                if (pictures?.Open is not { Length: > 0 } open) return null;
                int? characters;
                // Lines without anything beside them stay as they are on a page with nothing but these pictures.
                if (!pictureWrapping && Math.Abs(wrappedWidth - textFrame.Width) <= .001D && !WithoutPictures(new PdfCanvasBlock(open), () => HasTextExclusions))
                    characters = CountCharactersOnPage(lines, lineHeights, lineIndex, paragraphStyle!, y);
                else {
                    PdfParagraphStyle continuation = paragraphStyle!.Clone();
                    continuation.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D);
                    continuation.FirstLineIndent = global::OfficeIMO.OfficeLength.Points(0D);
                    characters = CountCharactersOnPage(new RichParagraphBlock(BuildTextRunsFromWrappedLines(lines, lineIndex, lines.Count - lineIndex), rpb, continuation),
                        continuation, open, currentOpts.MarginLeft.ToPoints(), width, size, y);
                }
                PdfCanvasBlock? here = pictures.Place(open, item => item.AnchorCharacter > paintedCanvasCharacters + characters, start: false);
                ReleasePictures(pictures.Later);
                return here;
            }
            void WrapForCurrentFrame() {
                frameStart = GetCurrentFramePageStartY();
                textFrame = GetParagraphTextFrame(paragraphStyle, currentOpts.MarginLeft.ToPoints(), width);
                bool hadExclusions = pictureWrapping;
                if (firstLogicalLine) PlaceParagraphPictures();
                PdfCanvasBlock? continued = firstLogicalLine ? null : PlaceContinuedPictures();
                pictureWrapping = HasTextExclusions || firstLogicalLine && HasParagraphPictures(paragraphStyle) || continued != null;
                if (pictureWrapping) {
                    IReadOnlyList<PdfTextRun> remaining = firstLogicalLine ? rpb.Runs :
                        BuildTextRunsFromWrappedLines(lines, lineIndex, lines.Count - lineIndex);
                    PdfParagraphStyle? continuation = paragraphStyle?.Clone();
                    if (!firstLogicalLine) {
                        continuation ??= new PdfParagraphStyle();
                        continuation.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D);
                        continuation.FirstLineIndent = global::OfficeIMO.OfficeLength.Points(0D);
                        continuation.AnchoredCanvas = continued;
                    }
                    var remainder = new RichParagraphBlock(remaining, rpb, continuation);
                    var wrapped = WrapPictureParagraph(remainder, currentOpts.MarginLeft.ToPoints(), width, size, y, TrackExclusionPageStarts());
                    var carriedBidi = CarryParagraphBidiLevel();
                    lines = wrapped.Lines;
                    lineHeights = wrapped.LineHeights;
                    floatingLineGaps = lines.Select(line => ((RichLine)line).FragmentTopGap).ToList();
                    floatingPageStarts = exclusionPageStarts == null ? null : new HashSet<int>(exclusionPageStarts);
                    lineIndex = 0;
                    ResetParagraphBidiLevels(carriedBidi);
                    wrappedWidth = textFrame.Width;
                    return;
                }
                if (hadExclusions || activeColumnFlow != null && Math.Abs(wrappedWidth - textFrame.Width) > 0.001D) {
                    IReadOnlyList<PdfTextRun> remainingRuns = firstLogicalLine ? rpb.Runs :
                        BuildTextRunsFromWrappedLines(lines, lineIndex, lines.Count - lineIndex);
                    var wrapped = WrapRichRunsCoreWithFirstLineOrigin(remainingRuns, textFrame.Width, size, ChooseNormal(currentOpts.DefaultFont), leading,
                        firstLogicalLine ? textFrame.FirstLineWidth : textFrame.Width,
                        firstLogicalLine ? textFrame.Width - textFrame.FirstLineWidth : 0D, GetParagraphTabStopWidth(paragraphStyle), currentOpts,
                        GetParagraphTabStops(paragraphStyle, width), lineSpacing: paragraphStyle?.LayoutLineSpacing, textWhitespaceMode: paragraphStyle?.TextWhitespaceMode, wordJustificationMode: paragraphStyle?.WordCompressionMode(rpb.Alignment), cancellationToken: cancellationToken);
                    var carriedBidi = CarryParagraphBidiLevel();
                    lines = wrapped.Lines; lineHeights = wrapped.LineHeights;
                    floatingLineGaps = null;
                    floatingPageStarts = null;
                    lineIndex = 0; wrappedWidth = textFrame.Width;
                    ResetParagraphBidiLevels(carriedBidi);
                    return;
                }
            }
            while (lineIndex < lines.Count) {
                if (floatingPageStarts?.Remove(lineIndex) == true && (HasFloatingTables || y < frameStart - 0.001)) NewParagraphPage();
                double minimumLineHeight = GetTextLineFitHeight(lines[lineIndex], lineHeights[lineIndex], lineIndex == lines.Count - 1, floatingLineGaps?[lineIndex] ?? 0D);
                if (lineIndex == lines.Count - 1) minimumLineHeight += GetFootnoteClosingTextPadding(lines, lineIndex, spacingAfter);
                if (minimumLineHeight > GetMaximumParagraphContinuationHeight() + .001D &&
                    !CanOverflowImportedExactLine(paragraphStyle) &&
                    !CanOverflowImportedPictureLine(lines[lineIndex]) &&
                    !CanOverlapRunningFooterWithFirstLine(paragraphStyle, minimumLineHeight)) {
                    if (TryAdvanceForRunningContent(ref runningAdmission, minimumLineHeight,
                        preserve => NewParagraphPage(preserve), GetMaximumParagraphContinuationHeight())) continue;
                    if (floatingLineGaps != null && floatingLineGaps[lineIndex] > 0D) {
                        // The next page offers a fresh start when only a header or footer picture is in the way, and an
                        // anchoring line takes its own picture there.
                        if (y < frameStart - .001D && (!HasFloatingTables && !HasOwnPictureExclusions || CurrentPictureExclusions().All(IsOwnStory))) {
                            NewParagraphPage();
                            continue;
                        }
                        // A wrapped float taller than the page leaves no room beside or below it on any
                        // page, so the line keeps its own height and is laid over the float.
                        floatingLineGaps[lineIndex] = 0D;
                        continue;
                    }
                    throw new ArgumentException("Paragraph line height exceeds the available page content height.");
                }
                while (ShouldAdvanceForBlockHeight(minimumLineHeight) || AdvancePastPartialColumn(minimumLineHeight)) {
                    NewParagraphPage();
                    minimumLineHeight = GetTextLineFitHeight(lines[lineIndex], lineHeights[lineIndex], lineIndex == lines.Count - 1, floatingLineGaps?[lineIndex] ?? 0D) + (lineIndex == lines.Count - 1 ? GetFootnoteClosingTextPadding(lines, lineIndex, spacingAfter) : 0D);
                    while (minimumLineHeight > GetMaximumParagraphContinuationHeight() + .001D &&
                        !CanOverflowImportedExactLine(paragraphStyle) &&
                        !CanOverflowImportedPictureLine(lines[lineIndex]) &&
                        !CanOverlapRunningFooterWithFirstLine(paragraphStyle, minimumLineHeight)) {
                        if (!TryAdvanceForRunningContent(ref runningAdmission, minimumLineHeight,
                            preserve => NewParagraphPage(preserve), GetMaximumParagraphContinuationHeight())) {
                            // As above, a line no page has room for beside its float is laid over it.
                            if (floatingLineGaps == null || floatingLineGaps[lineIndex] <= 0D)
                                throw new ArgumentException("Paragraph line height exceeds the available page content height.");
                            floatingLineGaps[lineIndex] = 0D;
                        }
                        minimumLineHeight = GetTextLineFitHeight(lines[lineIndex], lineHeights[lineIndex], lineIndex == lines.Count - 1, floatingLineGaps?[lineIndex] ?? 0D) +
                            (lineIndex == lines.Count - 1 ? GetFootnoteClosingTextPadding(lines, lineIndex, spacingAfter) : 0D);
                    }
                }
                double available = y - FootnoteBodyBottom;
                if (available <= 0) {
                    NewParagraphPage();
                    firstSegment = false;
                    continue;
                }

                double segmentSpacingBefore = firstSegment && y < frameStart - 0.001 ? spacingBefore : 0;
                if (available < segmentSpacingBefore + minimumLineHeight &&
                    !(y >= frameStart - .001D && (CanOverflowImportedExactLine(paragraphStyle) ||
                        CanOverflowImportedPictureLine(lines[lineIndex]) ||
                        CanOverlapRunningFooterWithFirstLine(paragraphStyle, minimumLineHeight)))) {
                    NewParagraphPage();
                    minimumLineHeight = GetTextLineFitHeight(lines[lineIndex], lineHeights[lineIndex], lineIndex == lines.Count - 1, floatingLineGaps?[lineIndex] ?? 0D) + (lineIndex == lines.Count - 1 ? GetFootnoteClosingTextPadding(lines, lineIndex, spacingAfter) : 0D);
                    available = y - FootnoteBodyBottom;
                    if (y >= frameStart - 0.001) {
                        segmentSpacingBefore = 0;
                    }
                    if (available < segmentSpacingBefore + minimumLineHeight) {
                        segmentSpacingBefore = Math.Max(0, available - minimumLineHeight);
                    }
                }

                double roomForText = Math.Max(0, available - segmentSpacingBefore);
                int take = 0;
                double heightSum = 0;
                for (int k = lineIndex; k < lines.Count; k++) {
                    if (k > lineIndex && floatingPageStarts?.Contains(k) == true) break;
                    double lineHeight = lineHeights[k];
                    double closingPadding = k == lines.Count - 1 ? GetFootnoteClosingTextPadding(lines, lineIndex, spacingAfter) : 0D;
                    if (heightSum + GetTextLineFitHeight(lines[k], lineHeight, k == lines.Count - 1, floatingLineGaps?[k] ?? 0D) + closingPadding > roomForText) {
                        break;
                    }

                    heightSum += lineHeight;
                    take++;
                }

                if (take == 0 && y >= frameStart - .001D &&
                    (CanOverflowImportedExactLine(paragraphStyle) || CanOverflowImportedPictureLine(lines[lineIndex]) ||
                        CanOverlapRunningFooterWithFirstLine(paragraphStyle, minimumLineHeight))) {
                    take = 1;
                    heightSum = lineHeights[lineIndex];
                }
                bool noteSliceFits = ConstrainFootnoteSlice(lines, lineHeights, lineIndex,
                    IsKeptInCurrentFrame() ? lines.Count - lineIndex : paragraphStyle == null ? 1 : ResolveMinimumOrphanLines(paragraphStyle),
                    paragraphStyle == null ? 0 : ResolveMinimumWidowLines(paragraphStyle), segmentSpacingBefore,
                    GetFootnoteClosingTextPadding(lines, lineIndex, spacingAfter), spacingAfter, ref take, ref heightSum);
                if (!noteSliceFits && TryLayPageOverPictures()) { WrapForCurrentFrame(); continue; }
                if (!noteSliceFits && !HasCurrentPageBodyContent())
                    throw new ArgumentException("The paragraph reference and first footnote fragment exceed the available page body height.");
                if (!noteSliceFits) { NewParagraphPage(); firstSegment = false; continue; }
                int roomTaken = take;
                ReserveBalancedKeepNextTail(lineHeights, lineIndex, lines.Count, spacingAfter, roomForText, blockList,
                    blockIndex, paragraphStyle?.KeepWithNext == true, paragraphStyle == null ? 1 : ResolveMinimumWidowLines(paragraphStyle),
                    ref take, ref heightSum);
                if (take == 0 && roomTaken > 0) {
                    // The next block does not fit below the paragraph, which moves on with it.
                    NewParagraphPage();
                    firstSegment = false;
                    continue;
                }
                if (!pictureWrapping)
                    ReserveDividedKeepNextTail(paragraphStyle, lineHeights, lineIndex, segmentSpacingBefore, spacingAfter, roomForText, blockList, blockIndex,
                        ref take, ref heightSum);
                if (TryApplyWidowControl(paragraphStyle, lines.Count, lineIndex, ref take, ref heightSum, lineHeights, y < frameStart - 0.001)) {
                    NewParagraphPage();
                    firstSegment = false;
                    continue;
                }

                if (take == 0) {
                    if (!ShouldAdvanceForBlockHeight(minimumLineHeight))
                        throw new ArgumentException("Paragraph line height exceeds the available page content height.");
                    NewParagraphPage();
                    firstSegment = false;
                    continue;
                }

                // Only that line stays on the page of a picture that runs past its text area.
                bool endsPage = picturePastTextArea && firstLogicalLine;
                if (endsPage) {
                    take = 1;
                    heightSum = lineHeights[lineIndex];
                    SkipColumnsBesidePicture(paragraphStyle?.AnchoredCanvas);
                }

                if (activeColumnFlow is { } column && (CanOverflowImportedExactLine(paragraphStyle) ||
                    lines.Skip(lineIndex).Take(take).Any(HasImportedOverflowPicture))) {
                    double physicalHeight = column.Top - column.ParentOptions.MarginBottom.ToPoints();
                    for (int index = lineIndex; index < lineIndex + take; index++) {
                        if (lineHeights[index] > physicalHeight + .001D) {
                            column.RequiresPhysicalContinuation = true;
                            break;
                        }
                    }
                }

                if (segmentSpacingBefore > 0) {
                    y -= segmentSpacingBefore;
                }
                bool admittedNewFootnote = HasUnscheduledFootnote(lines.Skip(lineIndex).Take(take).SelectMany(line => line));
                RequireFootnoteSlice(lines, lineHeights, lineIndex, take, y - heightSum,
                    GetFootnoteClosingTextPadding(lines, lineIndex, spacingAfter), spacingAfter);

                var sliceLines = new System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>>();
                var sliceHeights = new System.Collections.Generic.List<double>();
                for (int k = 0; k < take; k++) {
                    sliceLines.Add(lines[lineIndex + k]);
                    sliceHeights.Add(lineHeights[lineIndex + k]);
                }
                var sliceBidiLevels = new System.ArraySegment<BidiParagraphLine?>(CurrentParagraphBidiLevels(), lineIndex, take);

                bool sliceStartsAtFirstLine = firstLogicalLine;
                // A line laid over a float is still painted below its gap.
                List<double>? paintedGaps = floatingLineGaps == null ? null : sliceLines.Select(line => ((RichLine)line).FragmentTopGap).ToList();
                double firstLineTop = y - (paintedGaps?[0] ?? 0D);
                RecordFlowPlacement(firstLineTop);
                if (paragraphDrawings is { } paragraphCanvas) {
                    int before = paintedCanvasCharacters;
                    // Balanced columns lay out the rest of a paragraph as a paragraph of its own.
                    PdfCanvasBlock? sliceCanvas = activeColumnFlow?.Options.BalanceLastPage == true ? sliceStartsAtFirstLine ? paragraphCanvas : null
                        : SelectParagraphCanvas(paragraphCanvas, sliceLines, sliceStartsAtFirstLine, last: lineIndex + take == lines.Count, ref paintedCanvasCharacters, pictures);
                    if (sliceCanvas != null)
                        RenderParagraphCanvasBesideLines(sliceLines, sliceHeights, () => RenderParagraphCanvas(sliceCanvas, firstLineTop, segmentSpacingBefore, y), before);
                }
                pageDirty = true;
                var paragraphFont = ChooseNormal(currentOpts.DefaultFont);
                int? markedContentId = RegisterTextStructureElement(rpb.StructureType);
                MarkRichFonts(rpb.Runs, ref fontUse);
                ReportRichPaintDiagnostics(PaintDiagnosticCodes.Paragraph, "PdfParagraph", rpb, sliceLines, sliceHeights,
                    FirstTextBaselineFromTop(paragraphFont, size, y), size, leading, textFrame.X, textFrame.Width,
                    new TableCellContentFrame(textFrame.X, currentOpts.PageHeight.ToPoints(), textFrame.Width, currentOpts.PageHeight.ToPoints()), clipsToFrame: false,
                    firstLineX: sliceStartsAtFirstLine ? textFrame.FirstLineX : null,
                    firstLineWidth: sliceStartsAtFirstLine ? textFrame.FirstLineWidth : null,
                    topGaps: floatingLineGaps?.GetRange(lineIndex, take),
                    hasFollowingParagraphLines: lineIndex + take < lines.Count, bidiLevels: sliceBidiLevels);
                int annotationStart = currentPage!.Annotations.Count;
                WriteRichParagraph(sb, rpb, sliceLines, sliceHeights, currentOpts, FirstTextBaselineFromTop(paragraphFont, size, y), size, leading, currentPage!.Annotations, textFrame.X, textFrame.Width, sliceStartsAtFirstLine ? textFrame.FirstLineX : null, sliceStartsAtFirstLine ? textFrame.FirstLineWidth : null, rpb.StructureType, markedContentId, currentPage,
                    lineTopGaps: floatingLineGaps?.GetRange(lineIndex, take),
                    hasFollowingParagraphLines: lineIndex + take < lines.Count,
                    paragraphSpacingAfter: lineIndex + take == lines.Count ? spacingAfter : 0D,
                    paragraphSpacingBefore: segmentSpacingBefore, suppressInlineAccessibility: _suppressCanvasAccessibilityWrappers,
                    paragraphBidiLevels: sliceBidiLevels);
                PaintInlineFrames();
                SetLineFlow(annotationStart);
                NumberLines(sliceLines, sliceHeights, FirstTextBaselineFromTop(paragraphFont, size, y), size,
                    paragraphStyle?.SuppressLineNumbers == true, gaps: paintedGaps);
                y -= heightSum;
                lineIndex += take;
                runningAdmission = null;
                firstSegment = false;
                firstLogicalLine = false;
                if (lineIndex < lines.Count) {
                    if (endsPage || !admittedNewFootnote || y - GetRichLineFrameFitHeight(lines[lineIndex], lineHeights[lineIndex]) < FootnoteBodyBottom - .001D) NewParagraphPage();
                } else {
                    y -= spacingAfter;
                    if (endsPage) EndPageBelowPictureLine();
                }
            }

            MarkRichFonts(rpb.Runs, ref fontUse);
        }

    }
}
