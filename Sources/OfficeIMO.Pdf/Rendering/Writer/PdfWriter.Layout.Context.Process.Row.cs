using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private delegate void RowFragmentDecorator(
            StringBuilder content,
            int insertionIndex,
            double top,
            double bottom,
            bool isFirstFragment,
            bool isLastFragment);

        private void RenderRowFlowBlock(
            RowBlock rb,
            IPdfBlock? nextBlock,
            System.Collections.Generic.IList<IPdfBlock> blockList,
            int blockIndex,
            RowFragmentDecorator? fragmentDecorator = null) {
            double contentWidth = currentOpts.PageWidth.ToPoints() - currentOpts.MarginLeft.ToPoints() - currentOpts.MarginRight.ToPoints();
            int ncols = rb.Columns.Count;
            PdfRowStyle? rowStyle = rb.StyleSnapshot ?? currentOpts.DefaultRowStyleSnapshot;
            double rowGap = rb.GapOverride ?? ((rowStyle?.Gap)?.ToPoints()) ?? PdfRowStyle.DefaultGap.ToPoints();
            double rowSpacingBefore = ResolveTopLevelSpacingBefore(rowStyle?.SpacingBefore.ToPoints() ?? 0D);
            double rowSpacingAfter = rowStyle?.SpacingAfter.ToPoints() ?? 0D;
            double totalGap = rowGap * Math.Max(0, ncols - 1);
            if (totalGap >= contentWidth) {
                throw new ArgumentException("Row column gaps must be smaller than the available page content width.");
            }

            double columnAreaWidth = contentWidth - totalGap;
            double[] colXs = new double[ncols];
            double[] colWs = ResolveRowColumnWidths(rb, columnAreaWidth);
            void PlaceColumns() {
                double offset = 0D;
                for (int i = 0; i < ncols; i++) {
                    colXs[i] = currentOpts.MarginLeft.ToPoints() + (rb.IsRightToLeft ? contentWidth - offset - colWs[i] : offset);
                    offset += colWs[i] + rowGap;
                }
            }
            PlaceColumns();

            void DrawRowColumnSeparators(double topY, double bottomY) {
                if (ncols <= 1 || rowStyle?.ColumnSeparatorColor == null || rowStyle.ColumnSeparatorWidth.ToPoints() <= 0D || topY - bottomY <= 0.001D) {
                    return;
                }

                for (int boundary = 0; boundary < ncols - 1; boundary++) {
                    double separatorX = rb.IsRightToLeft ? colXs[boundary] - (rowGap / 2D) : colXs[boundary] + colWs[boundary] + (rowGap / 2D);
                    DrawVLine(sb, rowStyle.ColumnSeparatorColor.Value, rowStyle.ColumnSeparatorWidth.ToPoints(), separatorX, topY, bottomY, emitGeneratedStructure);
                }

                pageDirty = true;
            }

            var colStates = CreateRowColumnStates(ncols);
            bool paintedRowItems = paintsRowItems;
            paintsRowItems = true;
            var colItems = BuildRowColumnItems(rb, colWs);
            paintsRowItems = paintedRowItems;
            var columnRepeats = Enumerable.Range(0, ncols).Select(_ => new List<RepeatedFlow>()).ToArray();
            var closingColumnSpaces = colItems.Select(items => BuildClosingColumnGroupSpaces(items, rowSpacingAfter)).ToArray();
            var columnGroups = Enumerable.Range(0, ncols).Select(_ => new List<ColumnGroup>()).ToArray();
            var columnListStructureElementIndexes = new int?[ncols];
            var columnListStructurePages = new LayoutResult.Page?[ncols];
            var columnActiveListGroupIds = new int[ncols];
            for (int i = 0; i < ncols; i++) {
                columnActiveListGroupIds[i] = -1;
            }

            static System.Collections.Generic.List<(int idx, int line, int subline)> CreateRowColumnStates(int columnCount) {
                var states = new System.Collections.Generic.List<(int idx, int line, int subline)>(columnCount);
                for (int i = 0; i < columnCount; i++) {
                    states.Add((0, 0, 0));
                }

                return states;
            }

            (double FlowAdvance, double PaintExtent)? rowMeasurementCache = null;
            (double FlowAdvance, double PaintExtent) GetRowMeasurement() {
                if (rowMeasurementCache.HasValue) {
                    return rowMeasurementCache.Value;
                }

                double advance = 0D;
                double paint = 0D;
                foreach (var items in colItems) {
                    var measurement = MeasureColumnSequence(items);
                    advance = Math.Max(advance, measurement.FlowAdvance);
                    paint = Math.Max(paint, measurement.PaintExtent);
                }

                rowMeasurementCache = (advance, paint);
                return rowMeasurementCache.Value;
            }

            if (rowStyle?.KeepTogether == true) {
                double rowContentHeight = GetRowMeasurement().PaintExtent;
                double continuationKeepHeight = rowContentHeight + rowSpacingAfter + GetClosingContainerPadding();
                double rowKeepHeight = rowSpacingBefore + continuationKeepHeight;
                while (ShouldAdvanceForBlockHeight(rowKeepHeight)) {
                    if (continuationKeepHeight > GetMeasuredContinuationFrameHeight() + .001D)
                        throw new ArgumentException("Row height exceeds the available page content height.");
                    NewPage();
                    rowSpacingBefore = 0D;
                    rowKeepHeight = continuationKeepHeight;
                }
                if (rowKeepHeight > GetFullPageContentHeight() + 0.001) {
                    throw new ArgumentException("Row height exceeds the available page content height.");
                }
            }

            if (rowStyle?.KeepWithNext == true && nextBlock != null) {
                var measurement = GetRowMeasurement();
                double rowHeight = rowSpacingBefore + measurement.PaintExtent + rowSpacingAfter;
                double flowHeight = rowSpacingBefore + measurement.FlowAdvance + rowSpacingAfter;
                double nextHeight = MeasureKeepWithNextChainHeight(blockList, blockIndex + 1, currentOpts.MarginLeft.ToPoints(), width, currentOpts.DefaultFontSize.ToPoints(), flowHeight);
                double keepHeight = Math.Max(rowHeight, flowHeight + nextHeight);
                double availableHeight = GetFullPageContentHeight();
                if (nextHeight > 0.001 && rowHeight <= availableHeight + 0.001 && keepHeight <= availableHeight + 0.001 && y < GetCurrentFramePageStartY() - 0.001 && y - keepHeight < currentOpts.MarginBottom.ToPoints()) {
                    NewPage();
                    rowSpacingBefore = 0D;
                }
            }

            if (rowSpacingBefore > 0) {
                if (y - rowSpacingBefore < currentOpts.MarginBottom.ToPoints()) {
                    NewPage();
                    rowSpacingBefore = 0D;
                }

                if (rowSpacingBefore > 0) y -= rowSpacingBefore;
            }

            bool AnyRemaining() {
                for (int i = 0; i < ncols; i++) if (colStates[i].idx < colItems[i].Count) return true; return false;
            }

            int rowColumnFlowGuard = 0;
            bool isFirstFragment = true;
            while (AnyRemaining()) {
                rowColumnFlowGuard++;
                if (rowColumnFlowGuard > 10000) {
                    throw new InvalidOperationException("Row column layout did not make forward progress.");
                }

                double avail = y - currentOpts.MarginBottom.ToPoints();
                if (avail <= 0.5) { NewPage(); avail = y - currentOpts.MarginBottom.ToPoints(); }
                PlaceColumns();

                int fragmentInsertionIndex = sb.Length;
                double maxConsumed = 0;
                bool anyColumnAdvanced = false;
                for (int ci = 0; ci < ncols; ci++) {
                    var items = colItems[ci];
                    var (idx, line, subline) = colStates[ci];
                    var startState = (idx, line, subline);
                    double xCol = colXs[ci];
                    double wCol = colWs[ci];
                    double yCol = y;
                    double consumed = 0;
                    double remain = avail;
                    List<ColumnGroup> activeGroups = columnGroups[ci];
                    activeColumnRepeats = columnRepeats[ci];
                    if (columnRepeats[ci].Count > 0 && idx < items.Count) {
                        double repeatedHeight = PrepareRepeatedCopies(columnRepeats[ci], xCol, wCol);
                        EnsureRepeatedContentFits(repeatedHeight, remain);
                        PaintRepeatedCopies(columnRepeats[ci], xCol, yCol, wCol);
                        ConsumeColumnSpace(repeatedHeight, ref yCol, ref remain, ref consumed);
                    }
                    ResumeColumnGroups(activeGroups, colXs[ci], ref yCol, ref remain, ref consumed);
                    while (idx < items.Count && (remain > 0.1 || items[idx] is ColGroupEnd)) {
                        if ((idx & 255) == 0) cancellationToken.ThrowIfCancellationRequested();
                        var it = items[idx];
                        ContainerClosingSpace closingSpace = closingColumnSpaces[ci][idx + 1];
                        double closingPadding = closingSpace.Padding;
                        double remainingForFinalItem = remain - closingPadding;
                        xCol = colXs[ci] + it.ColumnXOffset;
                        wCol = it.ColumnWidth;
                        if (it is ColGroupStart groupStart) {
                            if (!TryBeginColumnGroup(groupStart.Group, activeGroups, items, idx, colXs[ci], ref yCol, ref remain, ref consumed)) break;
                            idx++;
                            continue;
                        }
                        if (it is ColGroupEnd groupEnd) {
                            EndColumnGroupFragment(groupEnd.Group, colXs[ci], ref yCol, ref remain, ref consumed);
                            activeGroups.RemoveAt(activeGroups.Count - 1);
                            double after = Math.Min((groupEnd.Group.Style?.SpacingAfter.ToPoints()) ?? 0D, Math.Max(0D, remain));
                            ConsumeColumnSpace(after, ref yCol, ref remain, ref consumed);
                            idx++;
                            continue;
                        }
                        if (it is ColListItem currentListItem) {
                            if (columnActiveListGroupIds[ci] != currentListItem.ListGroupId) {
                                columnActiveListGroupIds[ci] = currentListItem.ListGroupId;
                                columnListStructureElementIndexes[ci] = null;
                                columnListStructurePages[ci] = null;
                            }
                        } else {
                            columnActiveListGroupIds[ci] = -1;
                            columnListStructureElementIndexes[ci] = null;
                            columnListStructurePages[ci] = null;
                        }

                        if (it is ColPar par) {
                            var pblock = par.Block;
                            var lines = par.Lines;
                            var heights = par.Heights;
                            double leading = par.Leading;
                            double size = par.Size;
                            PdfParagraphStyle? paragraphStyle = EffectiveParagraphStyle(pblock);
                            double spacingBefore = line == 0 && consumed > 0.001 ? GetParagraphSpacingBefore(paragraphStyle) : 0;
                            double spacingAfter = GetParagraphSpacingAfter(paragraphStyle, leading);
                            if (paragraphStyle?.KeepWithNext == true && line == 0 && idx + 1 < items.Count) {
                                double nextHeight = MeasureColKeepWithNextChainHeight(items, idx + 1);
                                double keepHeight = spacingBefore + heights.Sum() + spacingAfter + nextHeight;
                                double availableHeight = GetFullPageContentHeight() - GetColumnReservation(activeGroups);
                                if (nextHeight > 0.001 && keepHeight <= availableHeight + 0.001 && keepHeight > remain + 0.001) {
                                    if (consumed > 0) break;
                                    remain = 0;
                                    break;
                                }
                            }

                            if (paragraphStyle?.KeepTogether == true && line == 0 &&
                                !(lines.Count == 1 && CanOverflowImportedPictureLine(lines[0]))) {
                                double paragraphHeight = spacingBefore + heights.Sum() + spacingAfter + closingPadding;
                                double availableHeight = GetFullPageContentHeight() - GetColumnReservation(activeGroups);
                                bool importedPictureOverflow = paragraphHeight > availableHeight + .001D &&
                                    lines.Any(HasImportedOverflowPicture);
                                if (paragraphHeight > remain + 0.001 && !importedPictureOverflow) {
                                    var continuationFrame = GetRowColumnContinuationFrame(activeGroups);
                                    double continuationHeight = paragraphHeight - spacingBefore +
                                        ResolveColumnSpacingBefore(GetParagraphSpacingBefore(paragraphStyle), continuationFrame.ConsumedBefore);
                                    if (continuationHeight > continuationFrame.Height + 0.001)
                                        throw new ArgumentException("Paragraph height exceeds the available page content height.");
                                    if (consumed > 0) break;
                                    remain = 0;
                                    break;
                                }
                            }

                            double availableForLines = remain - spacingBefore;
                            if (availableForLines < 0) {
                                if (consumed > 0) break;
                                remain = 0;
                                break;
                            }

                            int start = line;
                            int take = 0; double hsum = 0;
                            for (int li2 = start; li2 < lines.Count; li2++) {
                                double hAdd = heights[li2];
                                if (hsum + hAdd + (li2 == lines.Count - 1 ? spacingAfter + closingPadding : 0) > availableForLines) break;
                                hsum += hAdd; take++;
                            }

                            double resumedTopPadding = activeGroups.Sum(group => group.Style?.GetFragmentTopPadding(isContinuation: true) ?? 0D) + ActiveColumnRepeatHeight;
                            bool canMoveParagraph = consumed > resumedTopPadding + 0.001D || y < GetCurrentFramePageStartY() - 0.001D;
                            if (take == 0 && !canMoveParagraph && CanOverflowImportedPictureLine(lines[start])) {
                                take = 1;
                                hsum = heights[start];
                            }
                            if (TryApplyWidowControl(paragraphStyle, lines.Count, start, ref take, ref hsum, heights, canMoveParagraph)) {
                                break;
                            }

                            if (take == 0) break;
                            if (spacingBefore > 0) {
                                yCol -= spacingBefore;
                                remain -= spacingBefore;
                                consumed += spacingBefore;
                            }

                            var sliceLines = new System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>>();
                            var sliceHeights = new System.Collections.Generic.List<double>();
                            for (int k = 0; k < take; k++) { sliceLines.Add(lines[start + k]); sliceHeights.Add(heights[start + k]); }
                            // Resolved once per paragraph; every page fragment slices the same levels.
                            par.BidiLevels ??= ResolveRichParagraphBidiLevels(lines, pblock.ExplicitBidiLevel);
                            var sliceBidiLevels = new System.ArraySegment<BidiParagraphLine?>(par.BidiLevels, start, take);
                            if (start == 0 && paragraphStyle?.AnchoredCanvas is { } paragraphCanvas)
                                RenderParagraphCanvasBesideLines(sliceLines, sliceHeights, () => RenderParagraphCanvas(paragraphCanvas, yCol, spacingBefore));
                            RecordFlowPlacement(yCol);
                            pageDirty = true;
                            var paragraphFont = ChooseNormal(currentOpts.DefaultFont);
                            int? markedContentId = RegisterTextStructureElement(pblock.StructureType);
                            ReportRichPaintDiagnostics(PaintDiagnosticCodes.Paragraph, "PdfColumnParagraph", pblock, sliceLines, sliceHeights,
                                FirstTextBaselineFromTop(paragraphFont, size, yCol), size, leading, xCol + par.XOffset, par.TextWidth,
                                new TableCellContentFrame(xCol + par.XOffset, currentOpts.PageHeight.ToPoints(), par.TextWidth, currentOpts.PageHeight.ToPoints()), clipsToFrame: false,
                                firstLineX: start == 0 ? xCol + par.FirstLineXOffset : null, firstLineWidth: start == 0 ? par.FirstLineTextWidth : null,
                                hasFollowingParagraphLines: start + take < lines.Count, bidiLevels: sliceBidiLevels);
                            WriteRichParagraph(sb, pblock, sliceLines, sliceHeights, currentOpts, FirstTextBaselineFromTop(paragraphFont, size, yCol), size, leading, currentPage!.Annotations, xCol + par.XOffset, par.TextWidth, start == 0 ? xCol + par.FirstLineXOffset : null, start == 0 ? par.FirstLineTextWidth : null, pblock.StructureType, markedContentId, currentPage,
                                hasFollowingParagraphLines: start + take < lines.Count,
                                paragraphSpacingAfter: start + take == lines.Count && spacingAfter <= remain - hsum ? spacingAfter : 0D,
                                paragraphSpacingBefore: spacingBefore, suppressInlineAccessibility: _suppressCanvasAccessibilityWrappers,
                                paragraphBidiLevels: sliceBidiLevels);
                            MarkRichFonts(pblock.Runs);
                            yCol -= hsum; remain -= hsum; consumed += hsum; line += take;
                            if (line >= lines.Count) { double space = spacingAfter; if (space <= remain) { yCol -= space; remain -= space; consumed += space; } idx++; line = 0; }
                        } else if (it is ColHead ch) {
                            var hb2 = ch.Block;
                            var lines = ch.Lines;
                            var heights = ch.Heights;
                            double leading = ch.Leading;
                            double size = ch.Size;
                            double spacingBefore = (consumed > 0.001 || ch.ApplySpacingBeforeAtTop) ? ch.SpacingBefore : 0D;
                            double textHeight = MeasureRichLinesHeight(heights, lines.Count, leading);
                            double needed = spacingBefore + textHeight + ch.SpacingAfter;
                            double fullFrameHeight = GetFullPageContentHeight() - GetColumnReservation(activeGroups);
                            double requiredAtFrameStart = (ch.ApplySpacingBeforeAtTop ? ch.SpacingBefore : 0D) + textHeight + ch.SpacingAfter;
                            if (requiredAtFrameStart > fullFrameHeight + 0.001D)
                                throw new ArgumentException("Heading height exceeds the available column content height.");
                            if (ch.KeepWithNext && idx + 1 < items.Count) {
                                double nextHeight = MeasureColKeepWithNextChainHeight(items, idx + 1);
                                double keepHeight = needed + nextHeight;
                                double availableHeight = GetFullPageContentHeight() - GetColumnReservation(activeGroups);
                                if (nextHeight > 0.001 && keepHeight <= availableHeight + 0.001 && keepHeight > remain + 0.001) {
                                    if (consumed > 0) break;
                                    remain = 0;
                                    break;
                                }
                            }

                            if (needed > remainingForFinalItem && consumed > 0) break;
                            if (needed > remainingForFinalItem && consumed == 0) { remain = 0; break; }
                            if (spacingBefore > 0) {
                                yCol -= spacingBefore;
                                remain -= spacingBefore;
                                consumed += spacingBefore;
                            }

                            if (hb2.Style?.AnchoredCanvas is { } headingCanvas)
                                RenderParagraphCanvasBesideLines(lines, heights, () => RenderParagraphCanvas(headingCanvas, yCol, spacingBefore));
                            if (currentOpts.CreateOutlineFromHeadings) {
                                if (!hb2.IsTitle) currentPage!.Bookmarks.Add(new PageBookmark { Level = hb2.Level, Title = hb2.Text, Y = yCol });
                            }
                            var headingFont = ch.Bold ? ChooseBold(ChooseNormal(currentOpts.DefaultFont)) : ChooseNormal(currentOpts.DefaultFont);
                            double firstBaseline = FirstTextBaselineFromTop(headingFont, size, yCol);
                            string structureType = "H" + hb2.Level.ToString(CultureInfo.InvariantCulture);
                            bool hasLinkTarget = !string.IsNullOrEmpty(hb2.LinkUri) || !string.IsNullOrEmpty(hb2.LinkDestinationName);
                            int? linkStructElementIndex = null;
                            string markedStructureType = structureType;
                            int? markedContentId;
                            if (hasLinkTarget && emitGeneratedStructure && currentPage != null) {
                                int? headingElementIndex = RegisterStructureContainer(structureType);
                                linkStructElementIndex = currentPage.StructElements.Count;
                                markedStructureType = "Link";
                                markedContentId = RegisterTextStructureElement(markedStructureType, headingElementIndex);
                            } else {
                                markedContentId = RegisterTextStructureElement(structureType);
                            }

                            if (line == 0 && currentOpts.CreateOutlineFromHeadings && currentPage!.Bookmarks.Count > 0)
                                currentPage.Bookmarks[currentPage.Bookmarks.Count - 1].StructureElement = ResolveMarkedStructure(markedContentId);
                            AddHeadingLinkAnnotations(hb2, lines, headingFont, size, leading, xCol, wCol, firstBaseline, linkStructElementIndex, heights);
                            RecordFlowPlacement(yCol);
                            pageDirty = true;
                            WriteRichParagraph(sb, new RichParagraphBlock(ch.Runs, hb2.Alignment, ch.Color).InheritRightToLeft(hb2.IsRightToLeft), lines, heights, currentOpts, firstBaseline, size, leading, currentPage!.Annotations, xCol, wCol, structureType: markedStructureType, markedContentId: markedContentId, structurePage: currentPage, baselineFont: headingFont, paragraphSpacingAfter: ch.SpacingAfter,
                                paragraphSpacingBefore: spacingBefore, suppressInlineAccessibility: _suppressCanvasAccessibilityWrappers);
                            MarkRichFonts(ch.Runs);
                            if (ch.Bold) {
                                currentPage!.UsedBold = true;
                                usedBold = true;
                            }
                            double consumedHeight = textHeight + ch.SpacingAfter;
                            yCol -= consumedHeight; remain -= consumedHeight; consumed += consumedHeight; idx++;
                        } else if (it is ColListItem listItem) {
                            var lines = listItem.Lines;
                            double leading = listItem.Leading;
                            double spacingBefore = line == 0 ? ResolveColumnSpacingBefore(listItem.SpacingBefore, consumed) : 0D;
                            if (line == 0 && listItem.KeepTogether && listItem.IsFirstInKeepGroup) {
                                double keepGroupHeight = listItem.KeepGroupHeight - listItem.SpacingBefore + spacingBefore +
                                    closingColumnSpaces[ci][idx + listItem.KeepGroupItemCount].Padding;
                                if (keepGroupHeight > remain + 0.001) {
                                    var continuationFrame = GetRowColumnContinuationFrame(activeGroups);
                                    double continuationHeight = keepGroupHeight - spacingBefore +
                                        ResolveColumnSpacingBefore(listItem.SpacingBefore, continuationFrame.ConsumedBefore);
                                    if (continuationHeight > continuationFrame.Height + 0.001)
                                        throw new ArgumentException("List height exceeds the available page content height.");
                                    if (consumed > 0) break;
                                    remain = 0;
                                    break;
                                }
                            }

                            if (line == 0 && listItem.KeepWithNext && listItem.IsFirstInKeepWithNextGroup) {
                                int nextItemIndex = idx + listItem.KeepWithNextGroupItemCount;
                                if (nextItemIndex < items.Count) {
                                    double nextHeight = MeasureColKeepWithNextChainHeight(items, nextItemIndex);
                                    double keepHeight = listItem.KeepWithNextGroupHeight - listItem.SpacingBefore + spacingBefore + nextHeight;
                                    double availableHeight = GetFullPageContentHeight() - GetColumnReservation(activeGroups);
                                    if (nextHeight > 0.001 && keepHeight <= availableHeight + 0.001 && keepHeight > remain + 0.001) {
                                        if (consumed > 0) break;
                                        remain = 0;
                                        break;
                                    }
                                }
                            }

                            if (line == 0 && spacingBefore > 0) {
                                if (spacingBefore > remain && consumed > 0) break;
                                if (spacingBefore > remain && consumed == 0) { remain = 0; break; }
                                yCol -= spacingBefore;
                                remain -= spacingBefore;
                                consumed += spacingBefore;
                            }

                            double availableForLines = remain;
                            int start = line;
                            int take = 0;
                            double hsum = 0;
                            for (int li2 = start; li2 < lines.Count; li2++) {
                                double lineHeight = GetRichLineHeight(listItem.Heights, li2, leading);
                                if (hsum + lineHeight + (li2 == lines.Count - 1 ? closingPadding : 0D) > availableForLines) break;
                                hsum += lineHeight;
                                take++;
                            }
                            if (take == 0) break;

                            var sliceLines = new System.Collections.Generic.List<System.Collections.Generic.List<RichSeg>>(take);
                            var sliceHeights = new System.Collections.Generic.List<double>(take);
                            for (int k = 0; k < take; k++) {
                                sliceLines.Add(lines[start + k]);
                                sliceHeights.Add(GetRichLineHeight(listItem.Heights, start + k, leading));
                            }

                            RecordFlowPlacement(yCol);
                            pageDirty = true;
                            var listFont = ChooseNormal(currentOpts.DefaultFont);
                            double spaceBelow = line + take == lines.Count && listItem.SpacingAfter <= remain - hsum ? listItem.SpacingAfter : 0D;
                            SetParagraphSpacing(sliceLines, spacingBefore, spaceBelow);
                            double baselineY = FirstTextBaselineFromTop(listFont, listItem.Size, yCol);
                            int? listElementIndex = line == 0 || listItem.StructureElement == null
                                ? EnsurePageStructureContainer("L", ref columnListStructureElementIndexes[ci], ref columnListStructurePages[ci])
                                : null;
                            if (listElementIndex.HasValue) currentPage!.StructElements[listElementIndex.Value].ListNumbering = listItem.ListNumbering;
                            int? listItemElementIndex = line == 0 || listItem.StructureElement == null
                                ? RegisterStructureContainer("LI", listElementIndex)
                                : null;
                            if (listItemElementIndex.HasValue && currentPage != null) {
                                listItem.StructureElement = currentPage.StructElements[listItemElementIndex.Value];
                            }

                            if (line == 0) {
                                if (!string.IsNullOrEmpty(listItem.BookmarkName)) {
                                    AddNamedDestinationName(listItem.BookmarkName!, yCol, listItem.StructureElement);
                                }
                                foreach (string alias in listItem.BookmarkAliases)
                                    AddNamedDestinationName(alias, yCol, listItem.StructureElement);

                                var markerLines = new System.Collections.Generic.List<string>(1) { listItem.Marker };
                                int? labelMarkedContentId = RegisterTextStructureElement("Lbl", listItemElementIndex);
                                if (!WriteListMarkerFallback(listItem.MarkerFallback, xCol + listItem.MarkerXOffset,
                                        listItem.MarkerWidth, AdjustRichLineBaseline(baselineY, sliceLines[0], currentOpts, listItem.Size),
                                        listItem.MarkerSize, leading, listItem.MarkerAlignment, listItem.MarkerColor ?? listItem.Color,
                                        labelMarkedContentId)) {
                                    if (listItem.MarkerNamedFont.HasValue) {
                                        currentPage!.UsedNamedFonts.Add(listItem.MarkerNamedFont.Value);
                                    } else {
                                        MarkSimpleFont(listItem.MarkerFont);
                                    }

                                    WriteLinesInternal(
                                        GetFontResourceName(listItem.MarkerFont, listItem.MarkerNamedFont, ChooseNormal(currentOpts.DefaultFont)),
                                        listItem.MarkerSize,
                                        leading,
                                        xCol + listItem.MarkerXOffset,
                                        listItem.MarkerWidth,
                                        AdjustRichLineBaseline(baselineY, sliceLines[0], currentOpts, listItem.Size),
                                        markerLines,
                                        listItem.MarkerAlignment,
                                        listItem.MarkerColor ?? listItem.Color,
                                        applyBaselineTweak: true,
                                        structureType: "Lbl",
                                        markedContentId: labelMarkedContentId,
                                        namedFont: listItem.MarkerNamedFont,
                                        featureSettings: listItem.MarkerFeatureSettings);
                                }
                            }

                            int? bodyMarkedContentId = line == 0 || listItem.StructureElement == null
                                ? RegisterTextStructureElement("LBody", listItemElementIndex)
                                : RegisterTextStructureElement("LBody", listItem.StructureElement);
                            WriteRichParagraph(sb, new RichParagraphBlock(listItem.Runs, listItem.TextAlignment, listItem.Color, listItem.TextStyle).InheritRightToLeft(listItem.IsRightToLeft), sliceLines, sliceHeights, currentOpts, baselineY, listItem.Size, leading, currentPage!.Annotations, xCol + listItem.TextXOffset, listItem.TextWidth, structureType: "LBody", markedContentId: bodyMarkedContentId, structurePage: currentPage,
                                hasFollowingParagraphLines: line + take < lines.Count, paragraphSpacingAfter: spaceBelow, paragraphSpacingBefore: spacingBefore,
                                suppressInlineAccessibility: _suppressCanvasAccessibilityWrappers);
                            MarkRichFonts(listItem.Runs);
                            yCol -= hsum;
                            remain -= hsum;
                            consumed += hsum;
                            line += take;
                            if (line >= lines.Count) {
                                double space = listItem.SpacingAfter;
                                if (space <= remain) {
                                    yCol -= space;
                                    remain -= space;
                                    consumed += space;
                                }

                                idx++;
                                line = 0;
                            }
                        } else if (it is ColTable table) {
                            int pendingSpanLines = table.PendingSpanTailRow == line
                                ? GetTableSpanRemainingLineCount(table.SpanFlow, table.PreparedRows, line) : 0;
                            var state = new ColumnTableCursor { Index = idx, Line = line, Subline = subline, Y = yCol, Remaining = remain, Consumed = consumed };
                            bool completed = RenderColumnTable(table, items, state, xCol, wCol,
                                GetFullPageContentHeight() - GetColumnReservation(activeGroups),
                                GetCurrentFramePageStartY() - activeGroups.Sum(group => group.Style?.GetFragmentTopPadding(group.Decoration?.IsContinuation == true) ?? 0D), activeGroups, closingSpace);
                            // A merged-cell tail can advance without changing the row cursor.
                            // Repainting only a repeated header consumes space but does not advance content.
                            if (pendingSpanLines > 0 &&
                                GetTableSpanRemainingLineCount(table.SpanFlow, table.PreparedRows, line) < pendingSpanLines)
                                anyColumnAdvanced = true;
                            (idx, line, subline) = (state.Index, state.Line, state.Subline);
                            (yCol, remain, consumed) = (state.Y, state.Remaining, state.Consumed);
                            if (!completed) break;
                        } else if (it is ColRule cr) {
                            PdfHorizontalRuleStyle hr2 = ResolveHorizontalRuleStyle(cr.Block, currentOpts);
                            ValidateHorizontalRule(hr2);
                            double spacingBefore = ResolveColumnSpacingBefore(hr2.SpacingBefore.ToPoints(), consumed);
                            double needed = spacingBefore + hr2.FrameHeight + hr2.SpacingAfter.ToPoints();
                            EnsureFixedFlowBlockFits("Horizontal rule", wCol, needed, wCol, GetColumnReservation(activeGroups));
                            if (line == 0 && hr2.KeepWithNext && idx + 1 < items.Count) {
                                double nextHeight = MeasureColKeepWithNextChainHeight(items, idx + 1);
                                double keepHeight = needed + nextHeight;
                                double availableHeight = GetFullPageContentHeight() - GetColumnReservation(activeGroups);
                                if (nextHeight > 0.001 && keepHeight <= availableHeight + 0.001 && keepHeight > remain + 0.001) {
                                    if (consumed > 0) break;
                                    remain = 0;
                                    break;
                                }
                            }

                            if (needed > remainingForFinalItem && consumed > 0) break;
                            if (needed > remainingForFinalItem && consumed == 0) { remain = 0; break; }
                            if (spacingBefore > 0) yCol -= spacingBefore;
                            double x1 = xCol, x2 = xCol + wCol, yLine = yCol - hr2.LeadingOffset - hr2.Thickness.ToPoints() * 0.5;
                            RecordFlowPlacement(yCol);
                            pageDirty = true;
                            DrawHLine(sb, hr2.Color, hr2.Thickness.ToPoints(), x1 - hr2.SideOutset, x2 + hr2.SideOutset, yLine, emitGeneratedStructure);
                            yCol -= hr2.FrameHeight + hr2.SpacingAfter.ToPoints(); remain -= needed; consumed += needed; idx++;
                        } else if (it is ColImg ciimg) {
                            var ib2 = ciimg.Block;
                            PdfImageStyle imageStyle = ciimg.Style;
                            PdfDocument.ValidateImageStyleForBox(imageStyle, ib2.Width, ib2.Height, nameof(imageStyle.ClipPath));
                            PdfDocument.ValidateImageFitDimensions(ib2.Info, imageStyle.Fit, nameof(imageStyle.Fit));
                            double spacingBefore = ResolveColumnSpacingBefore(imageStyle.SpacingBefore.ToPoints(), consumed);
                            double imageReservation = activeGroups.Sum(group => group.Style is { } style
                                ? style.GetFragmentTopPadding(group.Decoration?.IsContinuation == true) + Math.Max(style.BottomPadding, style.FragmentBottomInset.ToPoints()) : 0D) + ActiveColumnRepeatHeight;
                            var imageBox = ResolveImageFlowBox(ib2, imageStyle, wCol, spacingBefore, imageStyle.SpacingAfter.ToPoints(), imageReservation);
                            ciimg.Width = imageBox.Width;
                            ciimg.Height = imageBox.Height;
                            double needed = spacingBefore + ciimg.Height + imageStyle.SpacingAfter.ToPoints();
                            double continuationImageReservation = activeGroups.Sum(group => group.Style is { } style
                                ? style.GetFragmentTopPadding(isContinuation: true) + Math.Max(style.BottomPadding, style.FragmentBottomInset.ToPoints()) : 0D) + ActiveColumnRepeatHeight;
                            EnsureFixedFlowBlockFits("Image", ciimg.Width, needed, wCol, continuationImageReservation);
                            if (imageStyle.KeepWithNext && idx + 1 < items.Count) {
                                double nextHeight = MeasureColKeepWithNextChainHeight(items, idx + 1);
                                double keepHeight = needed + nextHeight;
                                double availableHeight = GetFullPageContentHeight() - GetColumnReservation(activeGroups);
                                if (nextHeight > 0.001 && keepHeight <= availableHeight + 0.001 && keepHeight > remain + 0.001) {
                                    if (consumed > 0) break;
                                    remain = 0;
                                    break;
                                }
                            }

                            if (needed > remainingForFinalItem && consumed > 0) break;
                            if (needed > remainingForFinalItem && consumed == 0) { remain = 0; break; }
                            if (spacingBefore > 0) yCol -= spacingBefore;
                            double xImg = xCol;
                            if (imageStyle.Alignment == OfficeAlignment.Center) xImg = xCol + Math.Max(0, (wCol - ciimg.Width) / 2);
                            else if (imageStyle.Alignment == OfficeAlignment.Right) xImg = xCol + Math.Max(0, wCol - ciimg.Width);
                            PageImage pageImage = CreatePageImage(ib2, imageStyle, xImg, yCol - ciimg.Height, ciimg.Width, ciimg.Height);
                            RecordFlowPlacement(yCol);
                            ReserveImageNavigationTarget(pageImage);
                            DrawImageShadow(pageImage, imageStyle.Shadow);
                            currentPage!.Images.Add(pageImage);
                            if (activeContainerScopes.Count > 0 || activeGroups.Any(group => group.Decoration != null)) {
                                pageImage.InlineDrawToken = AllocateInlineImageDrawToken(currentPage!);
                                sb.Append(pageImage.InlineDrawToken);
                            }
                            AddImageLinkAnnotation(ib2, imageStyle, pageImage, xImg, yCol - ciimg.Height, ciimg.Width, ciimg.Height);
                            pageDirty = true;
                            yCol -= ciimg.Height + imageStyle.SpacingAfter.ToPoints(); remain -= needed; consumed += needed; idx++;
                        } else if (it is ColShape cs) {
                            var shape = cs.Block;
                            PdfDrawingStyle shapeStyle = ResolveDrawingStyle(shape, currentOpts);
                            PdfDocument.ValidateDrawingStyle(shapeStyle, "Shape");
                            double spacingBefore = ResolveColumnSpacingBefore(shapeStyle.SpacingBefore.ToPoints(), consumed);
                            double needed = spacingBefore + shape.Shape.Height + shapeStyle.SpacingAfter.ToPoints();
                            EnsureFixedFlowBlockFits("Shape", shape.Shape.Width, needed, wCol, GetColumnReservation(activeGroups));
                            if (shapeStyle.KeepWithNext && idx + 1 < items.Count) {
                                double nextHeight = MeasureColKeepWithNextChainHeight(items, idx + 1);
                                double keepHeight = needed + nextHeight;
                                double availableHeight = GetFullPageContentHeight() - GetColumnReservation(activeGroups);
                                if (nextHeight > 0.001 && keepHeight <= availableHeight + 0.001 && keepHeight > remain + 0.001) {
                                    if (consumed > 0) break;
                                    remain = 0;
                                    break;
                                }
                            }

                            if (needed > remainingForFinalItem && consumed > 0) break;
                            if (needed > remainingForFinalItem && consumed == 0) { remain = 0; break; }
                            if (spacingBefore > 0) yCol -= spacingBefore;
                            RecordFlowPlacement(yCol);
                            int? structElementIndex = DrawShapeAt(shape, shapeStyle, xCol, wCol, yCol);
                            AddShapeLinkAnnotation(shape, shapeStyle, xCol, wCol, yCol, structElementIndex);
                            yCol -= shape.Shape.Height + shapeStyle.SpacingAfter.ToPoints();
                            remain -= needed;
                            consumed += needed;
                            idx++;
                        } else if (it is ColDrawing cd) {
                            var drawing = cd.Block;
                            PdfDrawingStyle drawingStyle = ResolveDrawingStyle(drawing, currentOpts);
                            PdfDocument.ValidateDrawingStyle(drawingStyle, "Drawing");
                            double spacingBefore = ResolveColumnSpacingBefore(drawingStyle.SpacingBefore.ToPoints(), consumed);
                            var drawingBox = ResolveDrawingFlowBox(drawing, drawingStyle, wCol);
                            double needed = spacingBefore + drawingBox.Height + drawingStyle.SpacingAfter.ToPoints();
                            EnsureFixedFlowBlockFits("Drawing", drawingBox.Width, needed, wCol, GetColumnReservation(activeGroups));
                            if (drawingStyle.KeepWithNext && idx + 1 < items.Count) {
                                double nextHeight = MeasureColKeepWithNextChainHeight(items, idx + 1);
                                double keepHeight = needed + nextHeight;
                                double availableHeight = GetFullPageContentHeight() - GetColumnReservation(activeGroups);
                                if (nextHeight > 0.001 && keepHeight <= availableHeight + 0.001 && keepHeight > remain + 0.001) {
                                    if (consumed > 0) break;
                                    remain = 0;
                                    break;
                                }
                            }

                            if (needed > remainingForFinalItem && consumed > 0) break;
                            if (needed > remainingForFinalItem && consumed == 0) { remain = 0; break; }
                            if (spacingBefore > 0) yCol -= spacingBefore;
                            RecordFlowPlacement(yCol);
                            int? structElementIndex = DrawDrawingAt(drawing, drawingStyle, xCol, wCol, yCol);
                            AddDrawingLinkAnnotation(drawing, drawingStyle, xCol, wCol, yCol, structElementIndex);
                            yCol -= drawingBox.Height + drawingStyle.SpacingAfter.ToPoints();
                            remain -= needed;
                            consumed += needed;
                            idx++;
                        } else if (it is ColTransform transform) {
                            if (!TryRenderColumnTransform(transform, items, idx, activeGroups, xCol, closingPadding, ref yCol, ref remain, ref consumed)) break;
                            idx++;
                        } else if (it is ColPagedFlow pagedFlow) {
                            if (!TryRenderColumnPagedFlow(pagedFlow, ref line, activeGroups, xCol, closingPadding, ref yCol, ref remain, ref consumed)) break;
                            idx++;
                        } else if (it is ColRepeat repeat) {
                            if (!TryRenderColumnRepeat(repeat, activeGroups, columnRepeats[ci], xCol, closingPadding, ref yCol, ref remain, ref consumed)) break;
                            idx++;
                        } else if (it is ColForm form) {
                            double spacingBefore = ResolveColumnSpacingBefore(form.Block.SpacingBefore, consumed);
                            double fieldWidth = GetFormFieldWidth(form.Block, wCol);
                            double fieldHeight = form.Block.Height;
                            double spacingAfter = form.Block.SpacingAfter;
                            double needed = spacingBefore + fieldHeight + spacingAfter;
                            EnsureFixedFlowBlockFits(form.Block.DisplayName, fieldWidth, needed, wCol, GetColumnReservation(activeGroups));
                            if (needed > remainingForFinalItem && consumed > 0) break;
                            if (needed > remainingForFinalItem && consumed == 0) { remain = 0; break; }
                            if (spacingBefore > 0) yCol -= spacingBefore;
                            double xField = GetAlignedObjectX(xCol, wCol, fieldWidth, form.Block.Alignment);
                            AddFormFieldAnnotation(form.Block, xField, yCol, fieldWidth);
                            pageDirty = true;
                            yCol -= fieldHeight + spacingAfter;
                            remain -= needed;
                            consumed += needed;
                            idx++;
                        } else if (it is ColAnnotation annotation) {
                            double spacingBefore = ResolveColumnSpacingBefore(GetAnnotationSpacingBefore(annotation.Block), consumed);
                            double annotationWidth = GetAnnotationWidth(annotation.Block);
                            double annotationHeight = GetAnnotationHeight(annotation.Block);
                            double spacingAfter = GetAnnotationSpacingAfter(annotation.Block);
                            double needed = spacingBefore + annotationHeight + spacingAfter;
                            EnsureFixedFlowBlockFits("Annotation", annotationWidth, needed, wCol, GetColumnReservation(activeGroups));
                            if (needed > remainingForFinalItem && consumed > 0) break;
                            if (needed > remainingForFinalItem && consumed == 0) { remain = 0; break; }
                            if (spacingBefore > 0) yCol -= spacingBefore;
                            double xAnnotation = GetAlignedObjectX(xCol, wCol, annotationWidth, GetAnnotationAlign(annotation.Block));
                            double bottomY = yCol - annotationHeight;
                            if (annotation.Block is TextAnnotationBlock textAnnotation) {
                                AddTextAnnotation(xAnnotation, bottomY, annotationWidth, annotationHeight, textAnnotation.Contents, textAnnotation.Icon, textAnnotation.Color, textAnnotation.Open);
                            } else if (annotation.Block is FreeTextAnnotationBlock freeTextAnnotation) {
                                AddFreeTextAnnotation(xAnnotation, bottomY, annotationWidth, annotationHeight, freeTextAnnotation.Contents, freeTextAnnotation.FontSize, freeTextAnnotation.TextColor, freeTextAnnotation.BorderColor, freeTextAnnotation.BorderWidth, freeTextAnnotation.FillColor, freeTextAnnotation.TextAlignment, freeTextAnnotation.Padding, freeTextAnnotation.LineHeight);
                            } else if (annotation.Block is HighlightAnnotationBlock highlightAnnotation) {
                                AddHighlightAnnotation(xAnnotation, bottomY, annotationWidth, annotationHeight, highlightAnnotation.Contents, highlightAnnotation.Color);
                            }

                            DrawDebugFlowObjectBox(xAnnotation, bottomY, annotationWidth, annotationHeight);
                            RecordFlowPlacement(yCol);
                            pageDirty = true;
                            yCol -= annotationHeight + spacingAfter;
                            remain -= needed;
                            consumed += needed;
                            idx++;
                        } else if (it is ColBookmark bookmarkItem) {
                            AddNamedDestination(bookmarkItem.Block, yCol);
                            idx++;
                        } else if (it is ColSpacer spacerItem) {
                            double needed = spacerItem.Block.Height;
                            double availableHeight = GetFullPageContentHeight() - GetColumnReservation(activeGroups);
                            if (needed > availableHeight + 0.001) {
                                throw new ArgumentException("Spacer height exceeds the available page content height.");
                            }

                            if (needed > remainingForFinalItem && consumed > 0) break;
                            if (needed > remainingForFinalItem && consumed == 0) { remain = 0; break; }
                            yCol -= needed;
                            remain -= needed;
                            consumed += needed;
                            idx++;
                        }
                    }
                    FinishColumnGroupsFragment(activeGroups, colXs[ci], ref yCol, ref remain, ref consumed);
                    activeColumnRepeats = null;
                    colStates[ci] = (idx, line, subline);
                    if (colStates[ci] != startState) {
                        anyColumnAdvanced = true;
                    }

                    if (consumed > maxConsumed) maxConsumed = consumed;
                }

                if (!anyColumnAdvanced || maxConsumed <= 0.01) {
                    if (anyColumnAdvanced && !AnyRemaining()) {
                        break;
                    }

                    if (Math.Abs(y - GetCurrentFramePageStartY()) <= 0.001) {
                        throw new InvalidOperationException("Row column layout could not make progress on an empty page.");
                    }

                    NewPage();
                    continue;
                }
                DrawRowColumnSeparators(y, y - maxConsumed);
                fragmentDecorator?.Invoke(
                    sb,
                    fragmentInsertionIndex,
                    y,
                    y - maxConsumed,
                    isFirstFragment,
                    !AnyRemaining());
                y -= maxConsumed;
                isFirstFragment = false;
                if (AnyRemaining()) NewPage();
            }

            if (rowSpacingAfter > 0) {
                y -= rowSpacingAfter;
            }
        }

    }
}
