namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private PdfListNumbering ResolveListNumbering(PdfListBlock block) {
            bool custom = block.HasCustomMarkers;
            if (!custom) return block.IsNumbered ? PdfListNumbering.DecimalNumbers : PdfListNumbering.Disc;
            if (currentOpts.FileVersion < PdfFileVersion.Pdf20) return PdfListNumbering.None;
            return block.IsNumbered ? PdfListNumbering.Ordered : PdfListNumbering.Unordered;
        }

        private void SetListNumbering(int? index, PdfListBlock block) {
            if (index.HasValue && currentPage != null)
                currentPage.StructElements[index.Value].ListNumbering = ResolveListNumbering(block);
        }

        private void RenderListItem(PreparedListLayout prepared, int itemIndex, IList<IPdfBlock> blockList, int blockIndex,
            ref int? listStructureElementIndex, ref LayoutResult.Page? listStructurePage) {
            PreparedListItem preparedItem = prepared.Items[itemIndex];
            PdfListItem item = preparedItem.Item;
            var runs = item.Runs;
            var lines = preparedItem.TextLayout.Lines;
            var lineHeights = preparedItem.TextLayout.LineHeights;
            string marker = preparedItem.Marker;
            PdfStandardFont markerFont = prepared.MarkerFont;
            PdfNamedFontFace? markerNamedFont = prepared.MarkerNamedFont;
            double markerSize = prepared.MarkerSize;
            global::OfficeIMO.OfficeColor? color = prepared.Block.Color ?? prepared.Style?.Color;
            global::OfficeIMO.OfficeColor? markerColor = prepared.Style?.MarkerColor ?? color;
            var markerPlacement = GetListMarkerPlacement(prepared, preparedItem);
            double markerX = currentOpts.MarginLeft.ToPoints() + markerPlacement.X;
            double markerWidth = markerPlacement.Width;
            OfficeAlignment markerAlign = markerPlacement.Align;
            double textX = currentOpts.MarginLeft.ToPoints() + prepared.TextX;
            double textWidth = prepared.AlignmentWidth;
            OfficeAlignment textAlign = prepared.Block.Alignment;
            double size = prepared.Size;
            double leading = prepared.Leading;
            double spacingBefore = itemIndex == 0 ? prepared.SpacingBefore : 0D;
            double spacingAfter = itemIndex == prepared.Items.Count - 1 ? prepared.SpacingAfter : prepared.ItemSpacing;
            string? bookmarkName = item.BookmarkName;
            PdfLineSpacing? lineSpacing = prepared.Style?.LayoutLineSpacing;

            double markerOffset = markerX - currentOpts.MarginLeft.ToPoints();
            double textOffset = textX - currentOpts.MarginLeft.ToPoints();
            double rightInset = width - textOffset - textWidth;
            double wrappedWidth = width;
            int lineIndex = 0;
            bool firstSegment = true;
            LayoutResult.Page? sliceFramePage = null;
            double sliceFrameY = double.NaN;
            int sliceFrameLines = 0;
            var listFont = ChooseNormal(currentOpts.DefaultFont);
            bool splitKeptItemAcrossPages = prepared.Style?.KeepTogether == true &&
                prepared.Style.KeepTogetherOverflow == PdfKeepTogetherOverflowBehavior.SplitAcrossPages &&
                MeasureParagraphFirstLinesFrameFitHeight(lines, lineHeights, leading, lines.Count,
                    itemIndex == prepared.Items.Count - 1 ? GetClosingContainerSpace() : default, spacingAfter) >
                GetMaximumBlockContinuationHeight() + .001D;
            bool closesList = itemIndex == prepared.Items.Count - 1;
            double ClosingPadding() => GetFootnoteClosingTextPadding(lines, lineIndex, spacingAfter, closesContainer: closesList);
            void NewListFrame(bool preserveEmptyPage = false) {
                if (CanQueueColumnBalanceRemainder(blockList)) {
                    QueueColumnBalanceRemainder(MeasureListColumnBalanceUnits(prepared, itemIndex, lineIndex, lineHeights,
                        includeSpacingBefore: false, continuingLines: lines), prepared.Block, blockList, blockIndex);
                }
                NewPage(preserveEmptyPage: preserveEmptyPage, forcePhysicalPage: splitKeptItemAcrossPages);
                if (activeColumnFlow != null && Math.Abs(wrappedWidth - width) > 0.001D) {
                    textWidth = width - textOffset - rightInset;
                    var remainingRuns = firstSegment ? runs : BuildTextRunsFromWrappedLines(lines, lineIndex, lines.Count - lineIndex);
                    (lines, lineHeights) = WrapRichRunsWithSpacing(remainingRuns, textWidth, size, listFont, leading, null,
                        DefaultParagraphTabStopWidth, currentOpts, lineSpacing, GetListWordJustificationMode(prepared.Style, textAlign),
                        cancellationToken: cancellationToken);
                    lineIndex = 0;
                    wrappedWidth = width;
                    if (firstSegment) markerOffset = GetListMarkerPlacement(prepared, preparedItem,
                        GetListFirstLineOffset(prepared.Block, lines, textWidth), width).X;
                }
            }
            PageStructElement? listItemElement = null;
            spacingBefore = ResolveTopLevelSpacingBefore(spacingBefore);
            if (spacingBefore > 0) {
                if (y - spacingBefore < FootnoteBodyBottom) {
                    NewListFrame();
                    spacingBefore = 0D;
                }

                if (spacingBefore > 0) y -= spacingBefore;
            }

            while (lineIndex < lines.Count) {
                RunningFrameAdmissionAttempt? runningAdmission = null;
                double available;
                double closingPadding;
                double firstLineHeight;
                while (true) {
                    available = y - FootnoteBodyBottom;
                    closingPadding = ClosingPadding();
                    firstLineHeight = GetTextLineFitHeight(lines[lineIndex], GetRichLineHeight(lineHeights, lineIndex, leading), closesList && lineIndex == lines.Count - 1) + (lineIndex == lines.Count - 1 ? closingPadding : 0D);
                    if (firstLineHeight > GetMaximumBlockContinuationHeight() + .001D) {
                        if (TryAdvanceForRunningContent(ref runningAdmission, firstLineHeight,
                            preserve => NewListFrame(preserveEmptyPage: preserve))) continue;
                        throw new ArgumentException("List line height exceeds the available page content height.");
                    }
                    if (available + .001D >= firstLineHeight) break;
                    if (!ShouldAdvanceForBlockHeight(firstLineHeight))
                        throw new ArgumentException("List line height exceeds the available page content height.");
                    NewListFrame();
                }

                int take = 0;
                double heightSum = 0;
                for (int k = lineIndex; k < lines.Count; k++) {
                    double lineHeight = GetRichLineHeight(lineHeights, k, leading);
                    if (heightSum + GetTextLineFitHeight(lines[k], lineHeight, closesList && k == lines.Count - 1) + (k == lines.Count - 1 ? closingPadding : 0D) > available) {
                        break;
                    }

                    heightSum += lineHeight;
                    take++;
                }

                int frameTake = take;
                bool noteSliceFits = ConstrainFootnoteSlice(lines, lineHeights, lineIndex, 1, 0, 0D, closingPadding, spacingAfter, ref take, ref heightSum);
                // A slice cut short to admit a new footnote continues in the same frame, so it is not a page split.
                // A slice cut before a footnote that does not fit ends the frame, so widow control still applies.
                bool noteSlice = false;
                for (int k = lineIndex; take < frameTake && !noteSlice && k < lineIndex + take; k++)
                    noteSlice = HasUnscheduledFootnote(lines[k]);
                if (!noteSliceFits && !HasCurrentPageBodyContent())
                    throw new ArgumentException("The list reference and first footnote fragment exceed the available page body height.");
                if (!noteSliceFits) { NewListFrame(); continue; }
                if (take == 0 && !ShouldAdvanceForBlockHeight(firstLineHeight))
                    throw new ArgumentException("List line height exceeds the available page content height.");
                ReserveBalancedKeepNextTail(lineHeights, lineIndex, lines.Count, spacingAfter, available, blockList, blockIndex,
                    itemIndex == prepared.Items.Count - 1 && prepared.Style?.KeepWithNext == true, 1, ref take, ref heightSum);
                // An item split across pages keeps two lines on each side, as a Word paragraph with widow control does.
                // Lines an earlier footnote slice placed in this frame count toward the lines this page keeps.
                int placedInFrame = ReferenceEquals(sliceFramePage, currentPage) && Math.Abs(sliceFrameY - y) < .001D ? sliceFrameLines : 0;
                if (prepared.Style?.WidowControl == true && !noteSlice && take > 0 && take < lines.Count - lineIndex) {
                    int after = lines.Count - lineIndex - take;
                    int onPage = placedInFrame + take;
                    if (after < 2 && take >= 2 - after && onPage - (2 - after) >= 2) {
                        for (int moved = after; moved < 2; moved++) {
                            take--;
                            heightSum -= GetRichLineHeight(lineHeights, lineIndex + take, leading);
                        }
                    } else if ((onPage < 2 || after < 2) && placedInFrame == 0 && HasCurrentPageBodyContent()) {
                        take = 0;
                        heightSum = 0D;
                    }
                }
                if (take == 0) {
                    NewListFrame();
                    continue;
                }

                var segmentLines = new System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>>(take);
                var segmentHeights = new System.Collections.Generic.List<double>(take);
                for (int k = 0; k < take; k++) {
                    segmentLines.Add(lines[lineIndex + k]);
                    segmentHeights.Add(GetRichLineHeight(lineHeights, lineIndex + k, leading));
                }

                double spaceAbove = firstSegment ? spacingBefore : 0D, spaceBelow = lineIndex + take == lines.Count ? spacingAfter : 0D;
                SetParagraphSpacing(segmentLines, spaceAbove, spaceBelow);
                double baselineY = FirstTextBaselineFromTop(listFont, size, y);
                bool admittedNewFootnote = HasUnscheduledFootnote(segmentLines.SelectMany(line => line));
                RequireFootnoteSlice(lines, lineHeights, lineIndex, take, y - heightSum, closingPadding, spacingAfter);
                int? listElementIndex = firstSegment ? EnsurePageStructureContainer("L", ref listStructureElementIndex, ref listStructurePage) : null;
                SetListNumbering(listElementIndex, prepared.Block);
                int? listItemElementIndex = firstSegment ? RegisterStructureContainer("LI", listElementIndex) : null;
                if (firstSegment) {
                    if (listItemElementIndex.HasValue && currentPage != null) {
                        listItemElement = currentPage.StructElements[listItemElementIndex.Value];
                    }

                    if (!string.IsNullOrEmpty(bookmarkName)) {
                        AddNamedDestinationName(bookmarkName!, y, listItemElement);
                    }
                    foreach (string alias in item.BookmarkAliases) AddNamedDestinationName(alias, y, listItemElement);

                    var markerLines = new System.Collections.Generic.List<string>(1) { marker };
                    int? labelMarkedContentId = RegisterTextStructureElement("Lbl", listItemElementIndex);
                    if (!WriteListMarkerFallback(preparedItem.MarkerFallback, currentOpts.MarginLeft.ToPoints() + markerOffset,
                            markerWidth, AdjustRichLineBaseline(baselineY, segmentLines[0], currentOpts, size),
                            markerSize, leading, markerAlign, markerColor ?? color, labelMarkedContentId)) {
                        if (markerNamedFont.HasValue) {
                            currentPage!.UsedNamedFonts.Add(markerNamedFont.Value);
                        } else {
                            MarkSimpleFont(markerFont);
                        }

                        WriteLinesInternal(
                            GetFontResourceName(markerFont, markerNamedFont, ChooseNormal(currentOpts.DefaultFont)),
                            markerSize,
                            leading,
                            currentOpts.MarginLeft.ToPoints() + markerOffset,
                            markerWidth,
                            AdjustRichLineBaseline(baselineY, segmentLines[0], currentOpts, size) +
                                ResolveFontLineAlignmentRise(markerFont, markerNamedFont, markerSize, currentOpts, lineSpacing),
                            markerLines,
                            markerAlign,
                            markerColor ?? color,
                            applyBaselineTweak: true,
                            structureType: "Lbl",
                            markedContentId: labelMarkedContentId,
                            namedFont: markerNamedFont,
                            featureSettings: prepared.Style?.MarkerFeatureSettings);
                    }
                }

                RecordFlowPlacement(y);
                pageDirty = true;
                int? bodyMarkedContentId = firstSegment || listItemElement == null
                    ? RegisterTextStructureElement("LBody", listItemElementIndex)
                    : RegisterTextStructureElement("LBody", listItemElement);
                int annotationStart = currentPage!.Annotations.Count;
                WriteRichParagraph(sb, new RichParagraphBlock(runs, textAlign, color, prepared.TextStyle).InheritRightToLeft(prepared.Block.IsRightToLeft), segmentLines, segmentHeights, currentOpts, baselineY, size, leading, currentPage!.Annotations, currentOpts.MarginLeft.ToPoints() + textOffset, textWidth, structureType: "LBody", markedContentId: bodyMarkedContentId, structurePage: currentPage,
                    hasFollowingParagraphLines: lineIndex + take < lines.Count, paragraphSpacingAfter: spaceBelow, paragraphSpacingBefore: spaceAbove,
                    suppressInlineAccessibility: _suppressCanvasAccessibilityWrappers);
                MarkRichFonts(runs);
                SetLineFlow(annotationStart);
                NumberLines(segmentLines, segmentHeights, baselineY, size, prepared.Style?.SuppressLineNumbers == true);
                y -= heightSum;
                lineIndex += take;
                firstSegment = false;
                sliceFrameLines = placedInFrame + take;
                sliceFramePage = currentPage;
                sliceFrameY = y;
                if (lineIndex < lines.Count) {
                    if (!admittedNewFootnote || y - GetRichLineFrameFitHeight(lines[lineIndex], GetRichLineHeight(lineHeights, lineIndex, leading)) < FootnoteBodyBottom - .001D) NewListFrame();
                } else {
                    y -= spacingAfter;
                }
            }
        }

    }
}
