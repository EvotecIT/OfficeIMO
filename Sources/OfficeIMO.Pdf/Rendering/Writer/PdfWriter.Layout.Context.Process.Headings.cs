using System.Globalization;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private void RenderHeadingFlowBlock(HeadingBlock hb, IPdfBlock? nextBlock, System.Collections.Generic.IList<IPdfBlock> blockList, int blockIndex, Action<double>? captureFirstPlacement = null) {
            double frameStart = GetCurrentFramePageStartY();
            PdfHeadingStyle? headingStyle = ResolveHeadingStyle(hb, currentOpts);
            double size = GetHeadingFontSize(hb, headingStyle);
            double leading = GetHeadingLeading(headingStyle, size);
            double spacingBefore = (y < frameStart - 0.001 || headingStyle?.ApplySpacingBeforeAtTop == true) ? (headingStyle?.SpacingBefore.GetValueOrDefault().ToPoints()) ?? 0D : 0D;
            double spacingAfter = GetHeadingSpacingAfter(headingStyle, leading);
            var headingFont = GetHeadingFont(currentOpts, headingStyle);
            global::OfficeIMO.OfficeColor? headingColor = hb.Color ?? headingStyle?.Color;
            System.Collections.Generic.IReadOnlyList<PdfTextRun> headingRuns = CreateHeadingTextRuns(hb, headingStyle, headingColor);
            // Paragraph indents narrow (or, when negative, widen) the heading's text frame, so an indented heading lines up with its body.
            double headingIndentLeft = headingStyle?.LeftIndent ?? 0D;
            double headingIndentRight = headingStyle?.RightIndent ?? 0D;
            if (headingIndentLeft + headingIndentRight > width - 36D) {
                headingIndentLeft = 0D;
                headingIndentRight = 0D;
            }
            double HeadingLeft() => currentOpts.MarginLeft.ToPoints() + headingIndentLeft;
            double HeadingWidth() => width - headingIndentLeft - headingIndentRight;
            // The first line starts a hanging indent before the lines after it.
            double LaterLinesLeft() => HeadingLeft() + GetHeadingHangingIndent(headingStyle, HeadingWidth());
            double LaterLinesWidth() => HeadingWidth() - GetHeadingHangingIndent(headingStyle, HeadingWidth());
            bool pictureWrapping = HasAnchoredPictures(headingStyle?.AnchoredCanvas) || HasPictureExclusions;
            var (lines, lineHeights) = WrapHeadingForFrame(hb, headingRuns, headingStyle,
                HeadingLeft(), HeadingWidth(), size, leading, y - spacingBefore);
            var lineGaps = lines.Select(line => line is RichLine row ? row.FragmentTopGap : 0D).ToList();
            double wrappedWidth = width;
            int lineIndex = 0;
            bool firstLogicalLine = true;
            double appliedSpacingBefore = 0D;
            RunningFrameAdmissionAttempt? runningAdmission = null;
            double textHeight = MeasureRichLinesHeight(lineHeights, lines.Count, leading);
            void NewHeadingFrame(bool preserveEmptyPage = false, bool forcePhysicalPage = false) {
                if (firstLogicalLine) QueueColumnBalanceRemainder(hb, blockList, blockIndex, forcePhysicalPage);
                else QueueColumnBalanceRemainder(new List<ColumnBalanceUnit> {
                    new(lineHeights.Skip(lineIndex).Sum() + spacingAfter) { Notes = GetLineFootnotes(lines.Skip(lineIndex)) }
                }, hb, blockList, blockIndex);
                NewPage(forcePhysicalPage: forcePhysicalPage, preserveEmptyPage: preserveEmptyPage);
                appliedSpacingBefore = 0D;
                WrapForCurrentFrame();
            }
            void WrapForCurrentFrame() {
                frameStart = GetCurrentFramePageStartY();
                pictureWrapping |= HasPictureExclusions;
                if (pictureWrapping || activeColumnFlow != null && Math.Abs(wrappedWidth - width) > 0.001D) {
                    var remainingRuns = firstLogicalLine ? headingRuns :
                        BuildTextRunsFromWrappedLines(lines, lineIndex, lines.Count - lineIndex);
                    PdfHeadingStyle? remainingStyle = headingStyle;
                    HeadingBlock source = hb;
                    if (!firstLogicalLine) {
                        remainingStyle = headingStyle?.Clone();
                        if (remainingStyle != null) {
                            remainingStyle.AnchoredCanvas = null;
                            // The text now starts at the hanging indent, and so do the positions of its stops.
                            PdfTabStop[]? stops = GetHeadingTabStops(remainingStyle, GetHeadingHangingIndent(headingStyle, HeadingWidth()));
                            remainingStyle.ClearTabStops();
                            foreach (PdfTabStop stop in stops ?? Array.Empty<PdfTabStop>()) remainingStyle.AddTabStop(stop);
                            remainingStyle.HangingIndent = 0D;
                        }
                        source = new HeadingBlock(hb.Level, hb.Text, hb.Alignment, hb.Color,
                            hb.LinkUri, remainingStyle, hb.LinkContents, hb.LinkDestinationName, remainingRuns) { IsRightToLeft = hb.IsRightToLeft };
                    }
                    double before = firstLogicalLine && headingStyle?.ApplySpacingBeforeAtTop == true
                        ? headingStyle.SpacingBefore.GetValueOrDefault().ToPoints() : 0D;
                    (lines, lineHeights) = WrapHeadingForFrame(source, remainingRuns, remainingStyle,
                        firstLogicalLine ? HeadingLeft() : LaterLinesLeft(), firstLogicalLine ? HeadingWidth() : LaterLinesWidth(), size, leading, y - before);
                    lineGaps = lines.Select(line => line is RichLine row ? row.FragmentTopGap : 0D).ToList();
                    lineIndex = 0;
                    wrappedWidth = width;
                    textHeight = MeasureRichLinesHeight(lineHeights, lines.Count, leading);
                }
            }
            bool picturePastTextArea = HasPicturePastTextArea(headingStyle?.AnchoredCanvas);
            if (picturePastTextArea && y < frameStart - 0.001) {
                NewHeadingFrame(preserveEmptyPage: true, forcePhysicalPage: !FitsPictureColumn(headingStyle?.AnchoredCanvas));
                spacingBefore = headingStyle?.ApplySpacingBeforeAtTop == true ? headingStyle.SpacingBefore.GetValueOrDefault().ToPoints() : 0D;
                picturePastTextArea = HasPicturePastTextArea(headingStyle?.AnchoredCanvas);
            }
            double needed = spacingBefore + textHeight + spacingAfter;
            bool keepWithNext = headingStyle?.KeepWithNext ?? true;
            if (keepWithNext && nextBlock != null) {
                double keepHeight = needed + MeasureCurrentFrameKeepNextHeight(blockList, blockIndex + 1, currentOpts.MarginLeft.ToPoints(), width, currentOpts.DefaultFontSize.ToPoints(), needed);
                double availableHeight = GetMaximumBlockContinuationHeight();
                while (keepHeight > needed + 0.001 && keepHeight <= availableHeight + 0.001 && ShouldAdvanceForBlockHeight(keepHeight)) {
                    NewHeadingFrame();
                    spacingBefore = headingStyle?.ApplySpacingBeforeAtTop == true ? headingStyle.SpacingBefore.GetValueOrDefault().ToPoints() : 0D;
                    needed = spacingBefore + textHeight + spacingAfter;
                    keepHeight = needed + MeasureCurrentFrameKeepNextHeight(blockList, blockIndex + 1, currentOpts.MarginLeft.ToPoints(), width, currentOpts.DefaultFontSize.ToPoints(), needed);
                    availableHeight = GetMaximumBlockContinuationHeight();
                }
            }

            double fitNeeded = spacingBefore + MeasureRichLinesFrameFitHeight(lines, lineHeights, leading, lineGaps) + spacingAfter;
            if (headingStyle?.LinePagination == null && y < frameStart - 0.001 && y - fitNeeded < FootnoteBodyBottom) {
                NewHeadingFrame();
                spacingBefore = headingStyle?.ApplySpacingBeforeAtTop == true ? headingStyle.SpacingBefore.GetValueOrDefault().ToPoints() : 0D;
                needed = spacingBefore + textHeight + spacingAfter;
            }
            while (lineHeights.Count > 0 && ShouldAdvanceForBlockHeight(spacingBefore + GetRichLineFrameFitHeight(lines[0], lineHeights[0], lineGaps[0]))) {
                NewHeadingFrame();
                spacingBefore = headingStyle?.ApplySpacingBeforeAtTop == true ? headingStyle.SpacingBefore.GetValueOrDefault().ToPoints() : 0D;
            }
            while (lineHeights.Count > 0 && !CanOverflowImportedPictureLine(lines[0]) &&
                spacingBefore + GetRichLineFrameFitHeight(lines[0], lineHeights[0], lineGaps[0]) > frameStart - FootnoteBodyBottom + 0.001) {
                if (!TryAdvanceForRunningContent(ref runningAdmission,
                    spacingBefore + GetRichLineFrameFitHeight(lines[0], lineHeights[0], lineGaps[0]),
                    preserve => NewHeadingFrame(preserve)))
                    throw new ArgumentException("Heading spacing and first line exceed the available page content height.");
                spacingBefore = headingStyle?.ApplySpacingBeforeAtTop == true ? headingStyle.SpacingBefore.GetValueOrDefault().ToPoints() : 0D;
            }
            if (spacingBefore > 0) {
                y -= spacingBefore;
                appliedSpacingBefore = spacingBefore;
            }

            PageStructElement? logicalHeading = null;
            bool endsPage = false;
            while (lineIndex < lines.Count) {
                double available = y - FootnoteBodyBottom;
                int take = 0;
                double heightSum = 0;
                for (int index = lineIndex; index < lines.Count; index++) {
                    double lineHeight = lineHeights[index];
                    double closingPadding = index == lines.Count - 1 ? GetFootnoteClosingTextPadding(lines, lineIndex, spacingAfter) : 0D;
                    if (heightSum + GetTextLineFitHeight(lines[index], lineHeight, index == lines.Count - 1, lineGaps[index]) + closingPadding > available + 0.001) break;
                    heightSum += lineHeight;
                    take++;
                }
                // A picture in a line of its own is painted past the end of a page that is too short for it.
                if (take == 0 && y >= frameStart - spacingBefore - .001D && CanOverflowImportedPictureLine(lines[lineIndex])) {
                    take = 1;
                    heightSum = lineHeights[lineIndex];
                }
                bool noteSliceFits = ConstrainFootnoteSlice(lines, lineHeights, lineIndex,
                    headingStyle?.LinePagination is { } split ? ResolveMinimumOrphanLines(split) : 1,
                    headingStyle?.LinePagination is { } end ? ResolveMinimumWidowLines(end) : 0, 0D, GetFootnoteClosingTextPadding(lines, lineIndex, spacingAfter), spacingAfter, ref take, ref heightSum);
                if (!noteSliceFits && TryLayPageOverPictures()) { WrapForCurrentFrame(); continue; }
                if (!noteSliceFits && !HasCurrentPageBodyContent())
                    throw new ArgumentException("The heading reference and first footnote fragment exceed the available page body height.");
                if (!noteSliceFits) { NewHeadingFrame(); continue; }
                if (take == 0) {
                    double minimumHeight = GetTextLineFitHeight(lines[lineIndex], lineHeights[lineIndex], lineIndex == lines.Count - 1, lineGaps[lineIndex]) +
                        (lineIndex == lines.Count - 1 ? GetFootnoteClosingTextPadding(lines, lineIndex, spacingAfter) : 0D);
                    if (!ShouldAdvanceForBlockHeight(minimumHeight)) {
                        if (TryAdvanceForRunningContent(ref runningAdmission, minimumHeight,
                            preserve => NewHeadingFrame(preserve))) continue;
                        throw new ArgumentException("Heading line height exceeds the available page content height.");
                    }
                    NewHeadingFrame();
                    continue;
                }
                if (TryApplyWidowControl(headingStyle?.LinePagination, lines.Count, lineIndex, ref take, ref heightSum, lineHeights, y < frameStart - 0.001)) {
                    NewHeadingFrame();
                    continue;
                }
                // Only that line stays on the page of a picture that runs past its text area.
                endsPage = picturePastTextArea && firstLogicalLine;
                if (endsPage) {
                    take = 1;
                    heightSum = lineHeights[lineIndex];
                    SkipColumnsBesidePicture(headingStyle?.AnchoredCanvas);
                }
                var sliceLines = lines.GetRange(lineIndex, take);
                var sliceHeights = lineHeights.GetRange(lineIndex, take);
                bool admittedNewFootnote = HasUnscheduledFootnote(sliceLines.SelectMany(line => line));
                RequireFootnoteSlice(lines, lineHeights, lineIndex, take, y - heightSum,
                    GetFootnoteClosingTextPadding(lines, lineIndex, spacingAfter), spacingAfter);
                EnsurePage();
                double firstTextTop = y - lineGaps[lineIndex];
                RecordFlowPlacement(firstTextTop);
                if (firstLogicalLine) captureFirstPlacement?.Invoke(firstTextTop);
                if (firstLogicalLine && headingStyle?.AnchoredCanvas is { } headingCanvas)
                    RenderParagraphCanvasBesideLines(sliceLines, sliceHeights, () => RenderParagraphCanvas(headingCanvas, firstTextTop, appliedSpacingBefore, y));
                pageDirty = true;
                if (firstLogicalLine && CreatesOutlineEntry(hb)) {
                    currentPage!.Bookmarks.Add(new PageBookmark { Level = hb.Level, Title = hb.Text, Y = firstTextTop });
                }
                double firstBaseline = FirstTextBaselineFromTop(headingFont, size, y);
                string headingFontResource = GetHeadingFontResource(headingStyle);
                string structureType = "H" + hb.Level.ToString(CultureInfo.InvariantCulture);
                bool hasLinkTarget = !string.IsNullOrEmpty(hb.LinkUri) || !string.IsNullOrEmpty(hb.LinkDestinationName);
                int? linkStructElementIndex = null;
                string markedStructureType = structureType;
                int? markedContentId;
                if ((logicalHeading != null || hasLinkTarget || take < lines.Count) && emitGeneratedStructure && currentPage != null) {
                    logicalHeading ??= RegisterStructureContainer(structureType, parentElement: null);
                    if (logicalHeading != null && !firstLogicalLine) {
                        logicalHeading.SpansPages = true;
                        // The heading keeps its first-page parent; notify active ancestor scopes
                        // that their descendant has continued onto this page.
                        ResolveFlowSemanticParent();
                    }
                    if (hasLinkTarget) linkStructElementIndex = currentPage.StructElements.Count;
                    markedStructureType = hasLinkTarget ? "Link" : "Span";
                    markedContentId = RegisterTextStructureElement(markedStructureType, logicalHeading);
                } else {
                    markedContentId = RegisterTextStructureElement(structureType);
                }
                if (firstLogicalLine && CreatesOutlineEntry(hb) && currentPage!.Bookmarks.Count > 0)
                    currentPage.Bookmarks[currentPage.Bookmarks.Count - 1].StructureElement = logicalHeading ?? ResolveMarkedStructure(markedContentId);
                AddHeadingLinkAnnotations(hb, sliceLines, headingFont, size, leading, firstLogicalLine ? HeadingLeft() : LaterLinesLeft(), HeadingWidth(), firstBaseline, linkStructElementIndex, sliceHeights);
                int annotationStart = currentPage!.Annotations.Count;
                WriteRichParagraph(sb, new RichParagraphBlock(headingRuns, hb.Alignment, headingColor).InheritRightToLeft(hb.IsRightToLeft), sliceLines, sliceHeights, currentOpts, firstBaseline, size, leading, currentPage!.Annotations, LaterLinesLeft(), LaterLinesWidth(),
                    firstLineXOverride: firstLogicalLine ? HeadingLeft() : null, firstLineWidthOverride: firstLogicalLine ? HeadingWidth() : null, structureType: markedStructureType, markedContentId: markedContentId, structurePage: currentPage, baselineFont: headingFont,
                    paragraphSpacingAfter: lineIndex + take == lines.Count ? spacingAfter : 0D,
                    paragraphSpacingBefore: firstLogicalLine ? appliedSpacingBefore : 0D,
                    lineTopGaps: lineGaps.GetRange(lineIndex, take), suppressInlineAccessibility: _suppressCanvasAccessibilityWrappers);
                SetLineFlow(annotationStart);
                NumberLines(sliceLines, sliceHeights, firstBaseline, size, headingStyle?.SuppressLineNumbers == true, headingFont, lineGaps.GetRange(lineIndex, take));
                MarkRichFonts(headingRuns);
                if (GetHeadingBold(headingStyle)) {
                    currentPage!.UsedBold = true;
                    usedBold = true;
                }
                y -= heightSum;
                lineIndex += take;
                runningAdmission = null;
                firstLogicalLine = false;
                if (lineIndex < lines.Count && (endsPage || !admittedNewFootnote || y - GetRichLineFrameFitHeight(lines[lineIndex], lineHeights[lineIndex], lineGaps[lineIndex]) < FootnoteBodyBottom - .001D)) NewHeadingFrame();
            }
            y -= spacingAfter;
            if (endsPage) EndPageBelowPictureLine();
        }

    }
}
