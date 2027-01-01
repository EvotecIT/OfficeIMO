using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private void EnsureFixedFlowBlockFits(string blockName, double blockWidth, double blockHeight, double availableWidth, double reservedHeight = 0D) {
            if (blockWidth > availableWidth + 0.001) {
                throw new ArgumentException(blockName + " width exceeds the available page content width.");
            }

            double availableHeight = GetMaximumBlockContinuationHeight() - reservedHeight;
            if (blockHeight > availableHeight + 0.001) {
                throw new ArgumentException(blockName + " height exceeds the available page content height.");
            }
        }

        private (double Width, double Height) ResolveImageFlowBox(ImageBlock image, PdfImageStyle style, double frameWidth, double spacingBefore, double spacingAfter, double reservedHeight = 0D) {
            double imageWidth = image.Width;
            double imageHeight = image.Height;
            if (!style.ScaleDownToFit) {
                return (imageWidth, imageHeight);
            }

            double availableHeight = GetMaximumBlockContinuationHeight() - reservedHeight - imageMeasurementReservedHeight
                - activeContainerScopes.Sum(scope => scope.Style.GetActiveFragmentImageReservation(scope.IsContinuation)) - spacingBefore - spacingAfter;
            double scale = 1D;
            if (imageWidth > frameWidth) {
                scale = Math.Min(scale, frameWidth / imageWidth);
            }

            if (availableHeight > 0D && imageHeight * scale > availableHeight) {
                scale = Math.Min(scale, availableHeight / imageHeight);
            }

            if (scale >= 1D) {
                return (imageWidth, imageHeight);
            }

            if (scale <= 0D || double.IsNaN(scale) || double.IsInfinity(scale)) {
                return (imageWidth, imageHeight);
            }

            return (imageWidth * scale, imageHeight * scale);
        }

        private static void ValidateHorizontalRule(PdfHorizontalRuleStyle rule) {
            if (rule.Thickness.ToPoints() <= 0 || double.IsNaN(rule.Thickness.ToPoints()) || double.IsInfinity(rule.Thickness.ToPoints())) {
                throw new ArgumentException("Horizontal rule thickness must be a positive finite value.");
            }

            if (rule.SpacingBefore.ToPoints() < 0 || double.IsNaN(rule.SpacingBefore.ToPoints()) || double.IsInfinity(rule.SpacingBefore.ToPoints())) {
                throw new ArgumentException("Horizontal rule spacing before must be a non-negative finite value.");
            }

            if (rule.SpacingAfter.ToPoints() < 0 || double.IsNaN(rule.SpacingAfter.ToPoints()) || double.IsInfinity(rule.SpacingAfter.ToPoints())) {
                throw new ArgumentException("Horizontal rule spacing after must be a non-negative finite value.");
            }
        }

        private static void ValidatePanelStyle(PdfPanelStyle style, double panelWidth) {
            Guard.LeftCenterRightAlign(style.Alignment, nameof(style.Alignment), "Panel box");

            if (style.BorderWidth.ToPoints() < 0 || double.IsNaN(style.BorderWidth.ToPoints()) || double.IsInfinity(style.BorderWidth.ToPoints())) {
                throw new ArgumentException("Panel border width must be a non-negative finite value.");
            }

            if (style.MaxWidth.HasValue && (style.MaxWidth.Value.ToPoints() <= 0 || double.IsNaN(style.MaxWidth.Value.ToPoints()) || double.IsInfinity(style.MaxWidth.Value.ToPoints()))) {
                throw new ArgumentException("Panel maximum width must be a positive finite value.");
            }

            if (style.SpacingBefore.ToPoints() < 0 || double.IsNaN(style.SpacingBefore.ToPoints()) || double.IsInfinity(style.SpacingBefore.ToPoints())) {
                throw new ArgumentException("Panel spacing before must be a non-negative finite value.");
            }

            if (style.SpacingAfter.ToPoints() < 0 || double.IsNaN(style.SpacingAfter.ToPoints()) || double.IsInfinity(style.SpacingAfter.ToPoints())) {
                throw new ArgumentException("Panel spacing after must be a non-negative finite value.");
            }

            if (panelWidth - style.HorizontalPadding <= 0) {
                throw new ArgumentException("Panel horizontal padding must leave a positive text width.");
            }
        }

        private void EnsurePanelSegmentCanFitLine(double topPadding, double lineHeight) {
            double availableHeight = currentOpts.PageHeight.ToPoints() - currentOpts.MarginTop.ToPoints() - currentOpts.MarginBottom.ToPoints();
            if (topPadding + lineHeight > availableHeight + 0.001D) {
                throw new ArgumentException("Panel vertical padding and first line height exceed the available page content height.");
            }
        }

        private PdfParagraphStyle? EffectiveParagraphStyle(RichParagraphBlock paragraph) {
            PdfParagraphStyle? style = paragraph.GetLayoutStyle(currentOpts.DefaultParagraphStyleSnapshot);
            if (!cutsRunningStory || style?.KeepTogether != true) return style;
            style = style.Clone();
            style.KeepTogether = false;
            return style;
        }

        private static double MeasureParagraphFirstLinesFrameFitHeight(
            IReadOnlyList<List<RichSeg>> lines, IReadOnlyList<double> heights, double leading, int count,
            ContainerClosingSpace closingSpace = default, double spacingAfter = 0D) {
            if (count == 0) return 0D;
            double advance = GetRichLineHeight(heights, count - 1, leading);
            return MeasureRichLinesHeight(heights, count, leading) - advance +
                (count == lines.Count ? closingSpace : default).GetTextHeight(lines[count - 1], advance, spacingAfter);
        }

        private PdfKeepTogetherOverflowBehavior ResolveParagraphConstraintOverflow(
            PdfParagraphStyle? style, IReadOnlyList<List<RichSeg>> lines, IReadOnlyList<double> heights, double leading,
            ContainerClosingSpace closingSpace = default) {
            if (style == null || style.KeepTogetherOverflow == PdfKeepTogetherOverflowBehavior.Reject)
                return PdfKeepTogetherOverflowBehavior.Reject;
            int minimumLines = style.KeepTogether ? lines.Count : Math.Min(ResolveMinimumOrphanLines(style), lines.Count);
            // Preflight of an enclosing panel runs before its render scope, so its padding is still in the reservation.
            return minimumLines > 1 && MeasureParagraphFirstLinesFrameFitHeight(lines, heights, leading, minimumLines,
                closingSpace, GetParagraphSpacingAfter(style, leading)) >
                GetMaximumBlockContinuationHeight() - imageMeasurementReservedHeight + .001D ? style.KeepTogetherOverflow : PdfKeepTogetherOverflowBehavior.Reject;
        }

        private (double Height, PdfKeepTogetherOverflowBehavior Overflow) MeasureParagraphFirstVisual(
            RichParagraphBlock paragraph, double frameX, double frameWidth, double fontSize, bool suppressSpacingBefore = false,
            ContainerClosingSpace closingSpace = default, bool reserveSingleLine = false) {
            PdfParagraphStyle? paragraphStyle = EffectiveParagraphStyle(paragraph);
            fontSize = paragraphStyle?.FontSize?.ToPoints() ?? currentOpts.DefaultFontSize.ToPoints();
            double leading = GetParagraphLeading(paragraphStyle, fontSize);
            double spacingBefore = suppressSpacingBefore ? 0D : GetParagraphSpacingBefore(paragraphStyle);
            var textFrame = GetParagraphTextFrame(paragraphStyle, frameX, frameWidth);
            var wrap = HasParagraphPictures(paragraphStyle) || HasPictureExclusions
                ? WrapPictureParagraph(paragraph, frameX, frameWidth, fontSize,
                    y - (suppressSpacingBefore ? 0D : ResolveTopLevelSpacingBefore(spacingBefore)))
                : WrapRichRunsCoreWithFirstLineOrigin(paragraph.Runs, textFrame.Width, fontSize, ChooseNormal(currentOpts.DefaultFont), leading, textFrame.FirstLineWidth, textFrame.Width - textFrame.FirstLineWidth, GetParagraphTabStopWidth(paragraphStyle), currentOpts, GetParagraphTabStops(paragraphStyle, frameWidth), lineSpacing: paragraphStyle?.LayoutLineSpacing, textWhitespaceMode: paragraphStyle?.TextWhitespaceMode, wordJustificationMode: paragraphStyle?.WordCompressionMode(paragraph.Alignment), cancellationToken: cancellationToken);
            if (wrap.LineHeights.Count == 0) {
                return (spacingBefore, PdfKeepTogetherOverflowBehavior.Reject);
            }

            int linesToReserve = 1;
            PdfKeepTogetherOverflowBehavior overflow = ResolveParagraphConstraintOverflow(paragraphStyle, wrap.Lines, wrap.LineHeights, leading, closingSpace);
            bool keepAllLines = !reserveSingleLine && paragraphStyle?.KeepTogether == true && overflow == PdfKeepTogetherOverflowBehavior.Reject;
            if (keepAllLines) {
                linesToReserve = wrap.LineHeights.Count;
            } else if (paragraphStyle != null && !reserveSingleLine) {
                int minimumOrphanLines = ResolveMinimumOrphanLines(paragraphStyle);
                if (minimumOrphanLines > 1 && wrap.LineHeights.Count > 1) {
                    linesToReserve = Math.Min(minimumOrphanLines, wrap.LineHeights.Count);
                }
                // A short paragraph cannot leave both an orphan and a widow
                // fragment. Its first placement must reserve the whole paragraph,
                // before an enclosing decoration is opened on the old frame.
                int minimumWidowLines = ResolveMinimumWidowLines(paragraphStyle);
                if (wrap.LineHeights.Count < (long)Math.Max(1, minimumOrphanLines) + Math.Max(1, minimumWidowLines))
                    linesToReserve = wrap.LineHeights.Count;
            }

            // Closing space belongs only to the terminal line. Reserving the whole
            // paragraph must include it without reducing intermediate-fragment capacity.
            double MeasureReservedLines() =>
                MeasureParagraphFirstLinesFrameFitHeight(wrap.Lines, wrap.LineHeights, leading, linesToReserve,
                    closingSpace, GetParagraphSpacingAfter(paragraphStyle, leading));
            double height = MeasureReservedLines();
            // The renderer yields unavoidable widow constraints on a fresh frame.
            // Its preflight must not reject a breakable paragraph before that fallback.
            while (!keepAllLines && linesToReserve > 1 && height > GetMaximumBlockContinuationHeight() + .001D) {
                linesToReserve--;
                height = MeasureReservedLines();
            }
            (height, overflow) = ReserveAnchoredPictures(paragraphStyle?.AnchoredCanvas, height, spacingBefore,
                y - (suppressSpacingBefore ? 0D : ResolveTopLevelSpacingBefore(spacingBefore)), overflow);
            if (CanOverflowImportedPictureLine(wrap.Lines[0])) {
                double admissionHeight = Math.Max(0D, GetMaximumBlockContinuationHeight() -
                    imageMeasurementReservedHeight - closingSpace.Padding);
                if (height > admissionHeight + .001D) {
                    // Admit the source picture on a fresh decorated frame; its
                    // full line advance remains available to actual rendering.
                    height = admissionHeight;
                    overflow = PdfKeepTogetherOverflowBehavior.SplitAcrossPages;
                }
            }
            return (spacingBefore + height, overflow);
        }

        private (double Height, PdfKeepTogetherOverflowBehavior Overflow) MeasureContainerFirstVisual(
            ContainerBlock container, PdfPanelStyle style, double contentX, double contentWidth,
            ContainerClosingSpace enclosingClosingSpace = default) {
            var blocks = ExpandTransparentMeasurementBlocks(container.Blocks).Where(block => !IsNonVisualFlowMarker(block)).Take(2).ToArray();
            if (blocks.Length == 0) return (0D, PdfKeepTogetherOverflowBehavior.Reject);
            ContainerClosingSpace closingSpace = blocks.Length == 1 ? enclosingClosingSpace.Include(style) : default;
            var visual = MeasureWithContainerPaddingReservation(style, () =>
                MeasureFirstVisualAdmission(blocks[0], contentX, contentWidth, currentOpts.DefaultFontSize.ToPoints(),
                    allowTableFragments: true, closingSpace: closingSpace));
            // A row that no page has room for runs past the end of its page, so it needs a whole page and no more.
            return container.FrameTable?.Style?.FitRowsToPage != true ? visual : visual with {
                Height = Math.Min(visual.Height, Math.Max(0D, GetMaximumBlockContinuationHeight() - style.TopPadding -
                    style.FragmentPaddingReservation - style.FragmentBottomInset.ToPoints()))
            };
        }

        // Far more blocks than a page usually holds. A longer chain is measured until it is too tall to keep together.
        private const int MaxKeepWithNextChainBlocks = 256;
        private sealed class KeepLookahead {
            internal readonly Dictionary<(int Start, double X, double Width, double Size, PdfCreateOptions Options), (int End, double Height)> Paragraphs = new();
            internal readonly Dictionary<(RichParagraphBlock Paragraph, double X, double Width, PdfCreateOptions Options), KeepChainParagraph> Divisible = new();
            internal long Inspected;
            internal bool Reported;
        }
        private readonly System.Runtime.CompilerServices.ConditionalWeakTable<IList<IPdfBlock>, KeepLookahead> _keepLookahead = new();

        private double MeasureKeepWithNextChainHeight(System.Collections.Generic.IList<IPdfBlock> blocks, int startIndex, double frameX, double frameWidth, double fontSize, double precedingHeight,
            bool measureExistingFloatingTables = false) =>
            MeasureKeepWithNextGroup(blocks, startIndex, frameX, frameWidth, fontSize, precedingHeight,
                measureExistingFloatingTables).Height;

        private (double Height, double? ContinuationCapacity) MeasureKeepWithNextGroup(IList<IPdfBlock> blocks, int startIndex,
            double frameX, double frameWidth, double fontSize, double precedingHeight, bool measureExistingFloatingTables,
            RichParagraphBlock? continuationLead = null) {
            double savedY = y;
            int? savedPicturePage = picturePhysicalPage;
            var savedOptions = currentOpts;
            double savedWidth = width;
            var savedKeepPage = measuredKeepPageOptions;
            double? savedKeepTop = measuredKeepFrameTop;
            var savedFloats = floatingTables.ToArray();
            var savedPictures = pictureAnchors.Working.ToArray();
            try {
                double leadHeight = 0;
                double? capacity = null;
                if (continuationLead != null) {
                    // Recompose the lead and its following blocks in the same destination frame.
                    picturePhysicalPage = PicturePage + 1;
                    floatingTables.Clear();
                    if (MeasureKeepContinuationFrame() is not { } continuation) return (0, null);
                    measuredKeepPageOptions = continuation.Page;
                    measuredKeepFrameTop = continuation.Top;
                    currentOpts = continuation.Body;
                    width = frameWidth = continuation.Width;
                    frameX = currentOpts.MarginLeft.ToPoints();
                    y = continuation.Top;
                    capacity = y - currentOpts.MarginBottom.ToPoints();
                    leadHeight = MeasurePictureParagraph(continuationLead, frameX, frameWidth, fontSize);
                    precedingHeight = leadHeight;
                }
                int initialFloats = floatingTables.Count;
                y -= precedingHeight;
                double startY = y;
                double deepest = y;
                int inspectedBlocks = 0;
                var lookahead = _keepLookahead.GetValue(blocks, static _ => new KeepLookahead());
                if (continuationLead == null && MeasureDividedKeepChain(blocks, startIndex, frameX, frameWidth, fontSize, lookahead) is { } divided)
                    return (divided, null);
                IPdfBlock? precedingBlock = continuationLead == null ? GetPrecedingFlowBlock(blocks, startIndex) : null;
                // A plain paragraph with no leading space has the same height wherever it starts.
                // Cache every suffix so the next paragraph can skip the rest of the same chain.
                if (!HasPictureExclusions && !HasFloatingTables && startIndex < blocks.Count &&
                    blocks[startIndex] is RichParagraphBlock) {
                    var key = (startIndex, frameX, frameWidth, fontSize, currentOpts);
                    if (!lookahead.Paragraphs.TryGetValue(key, out var span)) {
                        var heights = new List<double>();
                        int end = startIndex;
                        while (end < blocks.Count && blocks[end] is RichParagraphBlock paragraph && KeepsWithNext(paragraph)) {
                            var style = EffectiveParagraphStyle(paragraph);
                            if (HasParagraphPictures(style) || GetParagraphSpacingBefore(style) != 0D) break;
                            heights.Add(MeasureParagraphBlockHeight(paragraph, frameX, frameWidth, fontSize));
                            end++;
                        }
                        double height = 0;
                        for (int i = heights.Count - 1; i >= 0; i--) {
                            height += heights[i];
                            lookahead.Paragraphs[(startIndex + i, frameX, frameWidth, fontSize, currentOpts)] = (end, height);
                        }
                        span = (end, height);
                    }
                    if (span.End > startIndex) {
                        y -= span.Height;
                        deepest = Math.Min(deepest, y);
                        precedingBlock = blocks[span.End - 1];
                        startIndex = span.End;
                    }
                }
                foreach (IPdfBlock block in EnumerateFollowingKeepBlocks(blocks, startIndex)) {
                    // Repeated probes of the same long chain should cost a constant number of passes
                    // over the story. Keep short groups intact even after a pathological chain.
                    if (++lookahead.Inspected > 32L * blocks.Count + MaxKeepWithNextChainBlocks && inspectedBlocks >= 32) {
                        if (!lookahead.Reported) {
                            currentOpts.AddLayoutDiagnostic("keep-chain-shortened", "KeepWithNext",
                                "Only nearby paragraphs were kept together in a long chain.", PdfLayoutDiagnosticKind.SimplifiedContent, lossKind: OfficeConversionLossKind.None);
                            lookahead.Reported = true;
                        }
                        break;
                    }
                    if (IsNonVisualFlowMarker(block)) continue;
                    if (++inspectedBlocks > MaxKeepWithNextChainBlocks && startY - y > GetFullPageContentHeight()) break;
                    bool keepWithNext = KeepsWithNext(block);
                    if (block is TableBlock floating && TryMeasureFloatingTable(floating, frameWidth, fontSize, out double floatingBottom, precedingBlock)) {
                        deepest = Math.Min(deepest, floatingBottom);
                        if (!keepWithNext) break;
                        continue;
                    }
                    if (precedingBlock != null) precedingBlock = block;
                    double blockHeight;
                    if (keepWithNext) {
                        double? measured = MeasureWholeBlockHeight(block, frameX, frameWidth, fontSize);
                        if (!measured.HasValue) {
                            throw new NotSupportedException("KeepWithNext requires content whose height can be determined before rendering. Remove KeepWithNext or move dynamic, multi-column, deferred-table, table-of-contents, canvas, or explicit page-boundary content outside the element.");
                        }

                        blockHeight = measured.Value;
                    } else {
                        blockHeight = MeasureNextBlockFirstVisualHeight(block, frameX, frameWidth, fontSize,
                            allowTableFragments: StartsWithTableRowFragment(block));
                    }

                    if (floatingTables.Count > initialFloats || HasPictureExclusions ||
                        block is SpacerBlock { IsEmptyLine: true } && measureExistingFloatingTables && HasFloatingTables ||
                        block is RichParagraphBlock pictureParagraph && (measureExistingFloatingTables && HasFloatingTables ||
                            HasParagraphPictures(EffectiveParagraphStyle(pictureParagraph)))) {
                        if (block is RichParagraphBlock paragraph)
                            blockHeight = MeasurePictureParagraph(paragraph, frameX, frameWidth, fontSize, firstVisualOnly: !keepWithNext);
                        else if (block is SpacerBlock { IsEmptyLine: true } emptyLine) ClearEmptyLineOfExclusions(emptyLine.FitHeight, frameX, frameWidth);
                        else AvoidFloatingBlock(blockHeight);
                    }
                    // Keep the table's physical fit requirement, without adding
                    // its height to the following flow when painting restores y.
                    double paintHeight = block is RowBlock row && keepWithNext
                        ? MeasureRowBlockHeight(row, frameX, frameWidth, fontSize, firstVisualOnly: false, includeOverlayPaint: true)
                        : blockHeight;
                    deepest = Math.Min(deepest, y - paintHeight);
                    bool restoresTableFlow = false;
                    if (block is TableBlock overlay) {
                        PdfTableStyle style = overlay.GetLayoutStyle(currentOpts);
                        if (!style.ConsumesVerticalFlow && style.Position == null)
                            restoresTableFlow = RestoresMeasuredTableFlow(style,
                                MeasureTableBlockHeight(overlay, frameWidth, fontSize, firstVisualOnly: false),
                                y - currentOpts.MarginBottom.ToPoints());
                    }
                    if (!restoresTableFlow) y -= blockHeight;
                    if (!keepWithNext) {
                        break;
                    }
                }

                return (leadHeight + (startY - deepest), capacity);
            } finally {
                y = savedY;
                picturePhysicalPage = savedPicturePage;
                currentOpts = savedOptions;
                width = savedWidth;
                measuredKeepPageOptions = savedKeepPage;
                measuredKeepFrameTop = savedKeepTop;
                floatingTables.Clear(); floatingTables.AddRange(savedFloats);
                pictureAnchors.Working.Clear();
                foreach (var entry in savedPictures) pictureAnchors.Working.Add(entry.Key, entry.Value);
            }
        }

        private static bool IsNonVisualFlowMarker(IPdfBlock block) =>
            block is BookmarkBlock or RunningContentSectionBlock;

        private double MeasureKeepWithNextBlockHeight(IPdfBlock block, double frameX, double frameWidth, double fontSize) {
            if (block is HeadingBlock heading) {
                return MeasureHeadingBlockHeight(heading, frameX, frameWidth);
            }

            if (block is RichParagraphBlock paragraph) {
                return MeasureParagraphBlockHeight(paragraph, frameX, frameWidth, fontSize);
            }

            if (block is PdfListBlock list) {
                return MeasureListBlockHeight(list, frameWidth, fontSize);
            }

            if (block is TableBlock table) {
                return MeasureTableBlockHeight(table, frameWidth, fontSize, firstVisualOnly: false);
            }

            if (block is HorizontalRuleBlock rule) {
                PdfHorizontalRuleStyle style = ResolveHorizontalRuleStyle(rule, currentOpts);
                return ResolveTopLevelSpacingBefore(style.SpacingBefore.ToPoints()) + style.FrameHeight + style.SpacingAfter.ToPoints();
            }

            if (block is ImageBlock image) {
                return MeasureImageBlockHeight(image, frameWidth);
            }

            if (block is ShapeBlock shape) {
                return MeasureShapeBlockHeight(shape);
            }

            if (block is DrawingBlock drawing) {
                return MeasureDrawingBlockHeight(drawing, frameWidth);
            }

            if (block is TransformBlock transform) {
                return MeasureTransformHeight(transform, frameWidth);
            }

            if (block is PagedFlowBlock pagedFlow) return MeasurePagedFlow(pagedFlow, frameWidth).Height;

            if (block is RowBlock row) {
                return MeasureRowBlockHeight(row, frameX, frameWidth, fontSize, firstVisualOnly: false);
            }

            return MeasureNextBlockFirstVisualHeight(block, frameX, frameWidth, fontSize);
        }

        private double MeasureHeadingBlockHeight(HeadingBlock heading, double frameX, double frameWidth) {
            PdfHeadingStyle? headingStyle = ResolveHeadingStyle(heading, currentOpts);
            double headingSize = GetHeadingFontSize(heading, headingStyle);
            double headingLeading = GetHeadingLeading(headingStyle, headingSize);
            double spacingBefore = y < GetCurrentFramePageStartY() - 0.001D || headingStyle?.ApplySpacingBeforeAtTop == true
                ? (headingStyle?.SpacingBefore.GetValueOrDefault().ToPoints()) ?? 0D
                : 0D;
            double spacingAfter = GetHeadingSpacingAfter(headingStyle, headingLeading);
            global::OfficeIMO.OfficeColor? headingColor = heading.Color ?? headingStyle?.Color;
            System.Collections.Generic.IReadOnlyList<PdfTextRun> headingRuns = CreateHeadingTextRuns(heading, headingStyle, headingColor);
            double indentLeft = headingStyle?.LeftIndent ?? 0D;
            double indentRight = headingStyle?.RightIndent ?? 0D;
            if (indentLeft + indentRight > frameWidth - 36D) {
                indentLeft = 0D;
                indentRight = 0D;
            }
            var wrap = WrapHeadingForFrame(heading, headingRuns, headingStyle, frameX + indentLeft, frameWidth - indentLeft - indentRight,
                headingSize, headingLeading, y - spacingBefore);
            return spacingBefore + MeasureRichLinesHeight(wrap.LineHeights, wrap.Lines.Count, headingLeading) + spacingAfter;
        }

        private double MeasureParagraphBlockHeight(RichParagraphBlock paragraph, double frameX, double frameWidth, double fontSize) {
            PdfParagraphStyle? paragraphStyle = EffectiveParagraphStyle(paragraph);
            if (HasParagraphPictures(paragraphStyle) || HasPictureExclusions)
                return MeasurePictureParagraph(paragraph, frameX, frameWidth, fontSize);
            fontSize = paragraphStyle?.FontSize?.ToPoints() ?? currentOpts.DefaultFontSize.ToPoints();
            double leading = GetParagraphLeading(paragraphStyle, fontSize);
            double spacingBefore = ResolveTopLevelSpacingBefore(GetParagraphSpacingBefore(paragraphStyle));
            double spacingAfter = GetParagraphSpacingAfter(paragraphStyle, leading);
            var textFrame = GetParagraphTextFrame(paragraphStyle, frameX, frameWidth);
            var wrap = WrapRichRunsCoreWithFirstLineOrigin(paragraph.Runs, textFrame.Width, fontSize, ChooseNormal(currentOpts.DefaultFont), leading, textFrame.FirstLineWidth, textFrame.Width - textFrame.FirstLineWidth, GetParagraphTabStopWidth(paragraphStyle), currentOpts, GetParagraphTabStops(paragraphStyle, frameWidth), lineSpacing: paragraphStyle?.LayoutLineSpacing, textWhitespaceMode: paragraphStyle?.TextWhitespaceMode, wordJustificationMode: paragraphStyle?.WordCompressionMode(paragraph.Alignment), cancellationToken: cancellationToken);
            return spacingBefore + wrap.LineHeights.Sum() + spacingAfter;
        }

        private double MeasureListBlockHeight(PdfListBlock list, double frameWidth, double fontSize) {
            PreparedListLayout prepared = PrepareListLayout(list, frameWidth, fontSize, topLevelSpacing: true);
            return MeasurePreparedListHeight(prepared);
        }

        private bool KeepsTogetherAsWhole(IPdfBlock block) => block switch {
            RowBlock row => row.StyleSnapshot?.KeepTogether == true,
            ContainerBlock container => container.ResolveStyle(currentOpts).KeepTogether,
            RichParagraphBlock paragraph => EffectiveParagraphStyle(paragraph)?.KeepTogether == true,
            _ => false
        };

        private bool KeepsWithNext(IPdfBlock block) {
            if (block is HeadingBlock heading) {
                return ResolveHeadingStyle(heading, currentOpts)?.KeepWithNext ?? true;
            }

            if (block is RichParagraphBlock paragraph) {
                return EffectiveParagraphStyle(paragraph)?.KeepWithNext == true;
            }

            if (block is PdfListBlock list) {
                return ResolveListStyle(list, currentOpts)?.KeepWithNext == true;
            }

            if (block is TableBlock table) {
                return (table.GetLayoutStyle(currentOpts)).KeepWithNext;
            }

            if (block is HorizontalRuleBlock rule) {
                return ResolveHorizontalRuleStyle(rule, currentOpts).KeepWithNext;
            }

            if (block is ImageBlock image) {
                return ResolveImageStyle(image, currentOpts).KeepWithNext;
            }

            if (block is ShapeBlock shape) {
                return ResolveDrawingStyle(shape, currentOpts).KeepWithNext;
            }

            if (block is DrawingBlock drawing) {
                return ResolveDrawingStyle(drawing, currentOpts).KeepWithNext;
            }

            if (block is TransformBlock transform) {
                return transform.KeepWithNext;
            }

            if (block is RowBlock row) {
                return (row.StyleSnapshot ?? currentOpts.DefaultRowStyleSnapshot)?.KeepWithNext == true;
            }

            if (block is ContainerBlock container) {
                return ResolveContainerStyle(container).KeepWithNext;
            }

            return false;
        }

        /// <summary>
        /// Whether a table that asks for no whole body rows at its start comes first, so that a row that may break
        /// across pages starts beside the block before it with the lines that fit.
        /// </summary>
        private bool StartsWithTableRowFragment(IPdfBlock block) => block switch {
            TableBlock table => (table.Style ?? currentOpts.DefaultTableStyleSnapshot ?? PdfTableStyles.Light()).MinimumBodyRowsOnFirstPage == 0,
            ContainerBlock container => container.Blocks.FirstOrDefault(nested => !IsNonVisualFlowMarker(nested)) is { } first && StartsWithTableRowFragment(first),
            _ => false
        };

        private double MeasureNextBlockFirstVisualHeight(IPdfBlock block, double frameX, double frameWidth, double fontSize,
            bool allowTableFragments = false, bool suppressParagraphSpacingBefore = false,
            ContainerClosingSpace closingSpace = default) {
            if (block is TableOfContentsBlock or SemanticBlock or LayerBlock or SectionBlock or ContainerBlock or MultiColumnBlock or RichParagraphBlock or HeadingBlock or PdfListBlock ||
                IsStaticFlow(block)) {
                return MeasureFirstVisualAdmission(block, frameX, frameWidth, fontSize, allowTableFragments, suppressParagraphSpacingBefore, closingSpace).Height;
            }

            return MeasureLeafFirstVisualHeight(block, frameX, frameWidth, fontSize, allowTableFragments, closingSpace);
        }

        private static bool IsStaticFlow(IPdfBlock block) =>
            block is FlowBlock { IsReplayable: false, StaticBlocks: not null } flow && flow.Options.ShowIf == null;

        // Containers and transparent wrappers pass their first visual's split policy
        // outward, so a decoration is not opened on a frame the content must leave.
        private (double Height, PdfKeepTogetherOverflowBehavior Overflow) MeasureFirstVisualAdmission(
            IPdfBlock block, double frameX, double frameWidth, double fontSize,
            bool allowTableFragments = false, bool suppressParagraphSpacingBefore = false,
            ContainerClosingSpace closingSpace = default) {
            const PdfKeepTogetherOverflowBehavior reject = PdfKeepTogetherOverflowBehavior.Reject;
            if (block is TableOfContentsBlock contents) {
                return MeasureFirstNestedVisual(CreateTableOfContentsBlocks(contents), frameX, frameWidth,
                    fontSize, allowTableFragments, suppressParagraphSpacingBefore, closingSpace);
            }
            if (block is SemanticBlock semantic) {
                return MeasureFirstNestedVisual(semantic.Blocks, frameX, frameWidth, fontSize, allowTableFragments, suppressParagraphSpacingBefore, closingSpace);
            }

            if (block is LayerBlock layer) {
                return MeasureFirstNestedVisual(layer.Blocks, frameX, frameWidth, fontSize, allowTableFragments, suppressParagraphSpacingBefore, closingSpace);
            }

            if (block is SectionBlock section) {
                if (section.Options.StartOnNewPage) {
                    return (0D, reject);
                }

                if (section.Options.IncludeHeading) {
                    var sectionHeading = new HeadingBlock(section.Options.Level, section.Title, OfficeAlignment.Left, color: null, style: section.Options.HeadingStyle);
                    return (MeasureNextBlockFirstVisualHeight(sectionHeading, frameX, frameWidth, fontSize,
                        closingSpace: section.Blocks.Count == 0 ? closingSpace : default), reject);
                }

                return MeasureFirstNestedVisual(section.Blocks, frameX, frameWidth, fontSize, allowTableFragments, suppressParagraphSpacingBefore, closingSpace);
            }

            if (block is ContainerBlock container) {
                PdfPanelStyle style = ResolveContainerStyle(container);
                // A panel kept together, such as a short code listing, arrives whole: what keeps with it must
                // fit beside all of it, not only its first line, or a lead-in is stranded above an empty gap.
                if (style.KeepTogether && MeasureWholeBlockHeight(container, frameX, frameWidth, fontSize) is double whole &&
                    whole <= GetMaximumBlockContinuationHeight() + .001D) {
                    return (whole, reject);
                }
                var containerFrame = ResolveContainerFrame(container, style, frameX, frameWidth, fontSize);
                double contentWidth = containerFrame.ContentWidth;
                if (contentWidth <= 0.001D) {
                    throw new ArgumentException("Container padding must leave positive content width.");
                }

                var visual = MeasureWithContainerPaddingReservation(style, () =>
                    MeasureFirstNestedVisual(container.Blocks, containerFrame.X + style.LeftPadding, contentWidth, fontSize,
                        allowTableFragments, suppressParagraphSpacingBefore, closingSpace.Include(style)));
                return (ResolveContainerSpacingBefore(style) + style.TopPadding + style.FragmentPaddingReservation +
                    style.FragmentBottomInset.ToPoints() + visual.Height, visual.Overflow);
            }

            if (block is FlowBlock flow && IsStaticFlow(flow)) {
                if (IsHiddenOccurrence(flow)) return (0D, reject);
                // A kept flow arrives whole, like a kept panel, so a preceding keep reserves all of it.
                if ((flow.Options.KeepTogether || flow.Options.Occurrence == PdfFlowOccurrence.Repeat) && MeasureWholeBlockHeight(flow, frameX, frameWidth, fontSize) is double whole &&
                    whole <= GetMaximumBlockContinuationHeight() + .001D) {
                    return (whole, reject);
                }
                return MeasureFirstNestedVisual(flow.StaticBlocks!, frameX, frameWidth, fontSize, allowTableFragments, suppressParagraphSpacingBefore, closingSpace);
            }

            if (block is MultiColumnBlock columns) {
                double totalGap = columns.Options.Gap.ToPoints() * (columns.Options.ColumnCount - 1);
                if (totalGap >= frameWidth) {
                    return (0D, reject);
                }

                double columnWidth = (frameWidth - totalGap) / columns.Options.ColumnCount;
                return MeasureFirstNestedVisual(columns.Blocks, frameX, columnWidth, fontSize);
            }

            if (block is RichParagraphBlock paragraph) {
                return MeasureParagraphFirstVisual(paragraph, frameX, frameWidth, fontSize, suppressParagraphSpacingBefore, closingSpace);
            }

            if (block is PdfListBlock list) {
                return MeasureListFirstVisual(list, frameWidth, fontSize, closingSpace);
            }

            if (block is HeadingBlock heading) return MeasureHeadingFirstVisual(heading, frameX, frameWidth, closingSpace);
            return (MeasureLeafFirstVisualHeight(block, frameX, frameWidth, fontSize, allowTableFragments, closingSpace), reject);
        }

        private (double Height, PdfKeepTogetherOverflowBehavior Overflow) MeasureHeadingFirstVisual(HeadingBlock heading,
            double frameX, double frameWidth, ContainerClosingSpace closingSpace) {
            PdfHeadingStyle? headingStyle = ResolveHeadingStyle(heading, currentOpts);
            double headingSize = GetHeadingFontSize(heading, headingStyle);
            double headingLeading = GetHeadingLeading(headingStyle, headingSize);
            double spacingBefore = y < GetCurrentFramePageStartY() - 0.001D || headingStyle?.ApplySpacingBeforeAtTop == true
                ? (headingStyle?.SpacingBefore.GetValueOrDefault().ToPoints()) ?? 0D
                : 0D;
            if (!closingSpace.RequiresFullAdvance && !HasAnchoredPictures(headingStyle?.AnchoredCanvas) && !HasPictureExclusions &&
                !(headingStyle?.LayoutLineSpacing?.FontLineBoxMultiplier != null && headingStyle.LayoutLineSpacing.Rule == OfficeLineSpacingRule.Multiple))
                return (spacingBefore + headingLeading, PdfKeepTogetherOverflowBehavior.Reject);
            var runs = CreateHeadingTextRuns(heading, headingStyle, heading.Color ?? headingStyle?.Color);
            var wrap = WrapHeadingForFrame(heading, runs, headingStyle, frameX, frameWidth,
                headingSize, headingLeading, y - spacingBefore);
            if (wrap.Lines.Count == 0) return (spacingBefore, PdfKeepTogetherOverflowBehavior.Reject);
            double height = (wrap.Lines.Count == 1 ? closingSpace : default).GetTextHeight(wrap.Lines[0], wrap.LineHeights[0],
                GetHeadingSpacingAfter(headingStyle, headingLeading));
            PdfKeepTogetherOverflowBehavior overflow = PdfKeepTogetherOverflowBehavior.Reject;
            if (CanOverflowImportedPictureLine(wrap.Lines[0])) (height, overflow) = AdmitTallPicture(height, spacingBefore, overflow);
            (height, overflow) = ReserveAnchoredPictures(headingStyle?.AnchoredCanvas, height, spacingBefore, y - spacingBefore, overflow);
            return (spacingBefore + height, overflow);
        }

        /// <summary>Adds the room that the wrapped pictures of a line need below its top to the height of the line.</summary>
        private (double Height, PdfKeepTogetherOverflowBehavior Overflow) ReserveAnchoredPictures(PdfCanvasBlock? canvas, double height,
            double spacingBefore, double lineTop, PdfKeepTogetherOverflowBehavior overflow) {
            double depth = GetDepthOfPicturesPastTextArea(canvas, lineTop);
            return depth <= height ? (height, overflow) : AdmitTallPicture(depth, spacingBefore, overflow);
        }

        /// <summary>A picture taller than the text area starts on a fresh page and runs past its end, so it needs a whole page and no more.</summary>
        private (double Height, PdfKeepTogetherOverflowBehavior Overflow) AdmitTallPicture(double height, double spacingBefore,
            PdfKeepTogetherOverflowBehavior overflow) {
            double room = Math.Max(0D, GetMaximumBlockContinuationHeight() - imageMeasurementReservedHeight - spacingBefore);
            return height > room + .001D ? (room, PdfKeepTogetherOverflowBehavior.SplitAcrossPages) : (height, overflow);
        }

        private double MeasureLeafFirstVisualHeight(IPdfBlock block, double frameX, double frameWidth, double fontSize,
            bool allowTableFragments, ContainerClosingSpace closingSpace) {

            if (block is SpacerBlock spacer) {
                return spacer.Height;
            }


            if (block is TableBlock table) {
                return MeasureTableBlockHeight(table, frameWidth, fontSize, firstVisualOnly: true, allowTableFragments, closingSpace);
            }

            if (block is DeferredTableBlock deferredTable) {
                return MeasureDeferredTableFirstVisualHeight(deferredTable, frameWidth, fontSize);
            }

            if (block is HorizontalRuleBlock rule) {
                PdfHorizontalRuleStyle style = ResolveHorizontalRuleStyle(rule, currentOpts);
                return ResolveTopLevelSpacingBefore(style.SpacingBefore.ToPoints()) + style.FrameHeight + style.SpacingAfter.ToPoints();
            }

            if (block is FormFieldBlock formField) {
                return ResolveTopLevelSpacingBefore(formField.SpacingBefore) + formField.Height + formField.SpacingAfter;
            }

            if (block is TextAnnotationBlock textAnnotation)
                return ResolveTopLevelSpacingBefore(textAnnotation.SpacingBefore) + textAnnotation.Height + textAnnotation.SpacingAfter;
            if (block is FreeTextAnnotationBlock freeTextAnnotation)
                return ResolveTopLevelSpacingBefore(freeTextAnnotation.SpacingBefore) + freeTextAnnotation.Height + freeTextAnnotation.SpacingAfter;
            if (block is HighlightAnnotationBlock highlightAnnotation)
                return ResolveTopLevelSpacingBefore(highlightAnnotation.SpacingBefore) + highlightAnnotation.Height + highlightAnnotation.SpacingAfter;

            if (block is ImageBlock image) {
                return MeasureImageBlockHeight(image, frameWidth);
            }

            if (block is ShapeBlock shape) {
                return MeasureShapeBlockHeight(shape);
            }

            if (block is DrawingBlock drawing) {
                return MeasureDrawingBlockHeight(drawing, frameWidth);
            }

            if (block is TransformBlock transform) {
                return MeasureTransformHeight(transform, frameWidth);
            }

            if (block is PagedFlowBlock pagedFlow) return MeasurePagedFlow(pagedFlow, frameWidth).FirstPieceHeight;

            if (block is RowBlock row) {
                return MeasureRowBlockHeight(row, frameX, frameWidth, fontSize, firstVisualOnly: true, closingSpace: closingSpace, allowTableFragments: allowTableFragments);
            }

            return 0D;
        }

        private (double Height, PdfKeepTogetherOverflowBehavior Overflow) MeasureFirstNestedVisual(
            IReadOnlyList<IPdfBlock> blocks, double frameX, double frameWidth, double fontSize,
            bool allowTableFragments = false, bool suppressParagraphSpacingBefore = false,
            ContainerClosingSpace closingSpace = default) {
            for (int index = 0; index < blocks.Count; index++) {
                IPdfBlock block = blocks[index];
                if (block is BookmarkBlock or RunningContentSectionBlock or ColumnBreakBlock) {
                    continue;
                }

                bool closesSequence = true;
                for (int next = index + 1; next < blocks.Count; next++) {
                    if (!IsNonVisualFlowMarker(blocks[next])) { closesSequence = false; break; }
                }
                var visual = MeasureFirstVisualAdmission(block, frameX, frameWidth, fontSize, allowTableFragments,
                    suppressParagraphSpacingBefore, closesSequence ? closingSpace : default);
                if (visual.Height <= .001D && (block is SemanticBlock or LayerBlock or ContainerBlock or SpacerBlock || IsStaticFlow(block))) continue;
                return visual;
            }

            return (0D, PdfKeepTogetherOverflowBehavior.Reject);
        }

        private double MeasureDeferredTableFirstVisualHeight(DeferredTableBlock table, double frameWidth, double fontSize) {
            PdfTableStyle style = table.Style ?? currentOpts.DefaultDeferredTableStyleSnapshot ?? PdfTableStyles.Light();
            using System.Collections.Generic.IEnumerator<DeferredTableBatch> batches = table.CreateBatches(style).GetEnumerator();
            return batches.MoveNext()
                ? MeasureTableBlockHeight(batches.Current.Table, frameWidth, fontSize, firstVisualOnly: true)
                : 0D;
        }

        private double MeasureImageBlockHeight(ImageBlock image, double frameWidth) {
            PdfImageStyle style = ResolveImageStyle(image, currentOpts);
            double spacingBefore = ResolveTopLevelSpacingBefore(style.SpacingBefore.ToPoints());
            var box = ResolveImageFlowBox(image, style, frameWidth, spacingBefore, style.SpacingAfter.ToPoints());
            return spacingBefore + box.Height + style.SpacingAfter.ToPoints();
        }

        private double MeasureShapeBlockHeight(ShapeBlock shape) {
            PdfDrawingStyle style = ResolveDrawingStyle(shape, currentOpts);
            return ResolveTopLevelSpacingBefore(style.SpacingBefore.ToPoints()) + shape.Shape.Height + style.SpacingAfter.ToPoints();
        }

        private double MeasureDrawingBlockHeight(DrawingBlock drawing, double frameWidth) {
            PdfDrawingStyle style = ResolveDrawingStyle(drawing, currentOpts);
            var box = ResolveDrawingFlowBox(drawing, style, frameWidth);
            return ResolveTopLevelSpacingBefore(style.SpacingBefore.ToPoints()) + box.Height + style.SpacingAfter.ToPoints();
        }


        private double MeasureRowBlockHeight(RowBlock row, double frameX, double frameWidth, double fontSize, bool firstVisualOnly, bool includeOverlayPaint = false,
            ContainerClosingSpace closingSpace = default, bool allowTableFragments = false) {
            int columns = row.Columns.Count;
            PdfRowStyle? rowStyle = row.StyleSnapshot ?? currentOpts.DefaultRowStyleSnapshot;
            double spacingBefore = ResolveTopLevelSpacingBefore(rowStyle?.SpacingBefore.ToPoints() ?? 0D);
            if (columns == 0) {
                double spacingAfter = firstVisualOnly ? 0D : rowStyle?.SpacingAfter.ToPoints() ?? 0D;
                return spacingBefore + spacingAfter;
            }

            double rowGap = row.GapOverride ?? ((rowStyle?.Gap)?.ToPoints()) ?? PdfRowStyle.DefaultGap.ToPoints();
            double totalGap = rowGap * Math.Max(0, columns - 1);
            if (totalGap >= frameWidth) {
                return spacingBefore;
            }

            double columnAreaWidth = frameWidth - totalGap;
            double[] columnWidths = ResolveRowColumnWidths(row, columnAreaWidth);
            double tallestFirstVisual = 0D;
            for (int columnIndex = 0; columnIndex < columns; columnIndex++) {
                RowColumn column = row.Columns[columnIndex];
                double columnWidth = columnWidths[columnIndex];
                if (firstVisualOnly && column.Blocks.Count > 0) {
                    tallestFirstVisual = Math.Max(tallestFirstVisual, MeasureNextBlockFirstVisualHeight(column.Blocks[0], frameX, columnWidth, fontSize, allowTableFragments));
                }
            }

            if (firstVisualOnly && !closingSpace.RequiresFullAdvance) {
                return spacingBefore + tallestFirstVisual;
            }

            var columnItems = BuildRowColumnItems(row, columnWidths);
            if (firstVisualOnly && rowStyle?.KeepTogether != true && !CanRowCompleteOnItsFirstVisual(columnItems))
                return spacingBefore + tallestFirstVisual;
            double contentHeight = 0D;
            foreach (var items in columnItems) {
                var measurement = MeasureColumnSequence(items);
                contentHeight = Math.Max(contentHeight, includeOverlayPaint || firstVisualOnly ? measurement.PaintExtent : measurement.FlowAdvance);
            }

            return spacingBefore + contentHeight + (rowStyle?.SpacingAfter.ToPoints() ?? 0D) + (firstVisualOnly ? closingSpace.Padding : 0D);
        }

        private double MeasureTableBlockHeight(TableBlock table, double frameWidth, double fontSize, bool firstVisualOnly,
            bool allowTableFragments = false, ContainerClosingSpace closingSpace = default) {
            PdfTableStyle style = table.GetLayoutStyle(currentOpts);
            if (HasContainedCellBlocks(table)) {
                PreparedTableGeometry geometry = PrepareTableGeometry(table, PreparePairedTableBorders(table, style), frameWidth);
                if (firstVisualOnly && allowTableFragments) {
                    TableFragmentPlan? fragment = PlanTableFragment(geometry, null, double.PositiveInfinity,
                        GetFullPageContentHeight(), minimumOnly: true);
                    return fragment?.Height ?? 0D;
                }
                // A later row that starts a new page splits the table, so a block kept with it reserves the first rows.
                bool reserveWhole = firstVisualOnly && style.KeepTogether && style.Position == null &&
                    !TableSplitsAtRowPageBreak(style, table.Rows.Count);
                double before = ResolveTopLevelSpacingBefore(style.SpacingBefore.ToPoints());
                double rowsHeight = firstVisualOnly && !reserveWhole
                    ? MeasureTableStartingRows(style, geometry.Rows.Heights, geometry.Gap, before, out _,
                        GetTableFirstPageBodyRowPreference(style, geometry.Rows.Heights.Length))
                    : GetTableRowsHeight(geometry.Rows.Heights, 0, geometry.Rows.Heights.Length, geometry.Gap);
                return before + rowsHeight +
                    (firstVisualOnly && !reserveWhole ? 0D : style.SpacingAfter.ToPoints());
            }
            int columns = GetTableColumnCount(table);
            if (columns == 0 || table.Rows.Count == 0) {
                return ResolveTopLevelSpacingBefore(style.SpacingBefore.ToPoints()) + (firstVisualOnly ? 0D : style.SpacingAfter.ToPoints());
            }

            double columnGap = GetTableCellSpacing(style);
            double rowGap = columnGap;
            ValidateTableRoleRowCounts(style, table.Rows.Count);
            int headerRowCount = style.HeaderRowCount;
            int footerRowCount = style.FooterRowCount;
            int footerStartRowIndex = table.Rows.Count - footerRowCount;
            ValidateTableCellStyleCoordinates(style, table, columns);
            ValidateTableColumnStyleBounds(style, columns);
            ValidateTableRowStyleBounds(style, table.Rows.Count);
            ValidateTableRowSpansWithinRoleBoundaries(table, columns, headerRowCount, footerStartRowIndex);
            style = FitSetRowHeightsToPage(table, PreparePairedTableBorders(table, style));
            double tableFontSize = GetTableBodyFontSize(style, fontSize);
            TableColumnLayout columnLayout = ResolveTableColumnLayout(table, currentOpts, style, columns, frameWidth, tableFontSize, headerRowCount, footerStartRowIndex);

            PreparedFlowTableRows prepared = PrepareFlowTableRows(table, style, columns, columnLayout.Widths,
                columnGap, rowGap, headerRowCount, footerStartRowIndex, fallbackFontSize: fontSize);
            double[] rowHeights = prepared.Heights;
            style = FitRowsToPage(table, style, rowHeights);
            double captionHeight = 0D;
            if (!string.IsNullOrWhiteSpace(style.Caption)) {
                double captionSize = style.CaptionFontSize?.ToPoints() ?? fontSize;
                double captionLeading = captionSize * 1.25D;
                var captionRuns = new[] { PdfTextRun.Create(style.Caption!, style.CaptionColor, global::OfficeIMO.OfficeLength.Points(captionSize)) };
                var captionWrap = WrapRichRunsCore(captionRuns, columnLayout.Width, captionSize, ChooseNormal(currentOpts.DefaultFont), captionLeading, null, DefaultParagraphTabStopWidth, currentOpts, cancellationToken: cancellationToken);
                captionHeight = MeasureRichLinesHeight(captionWrap.LineHeights, captionWrap.Lines.Count, captionLeading) + style.CaptionSpacingAfter.ToPoints();
            }

            // A later row that starts a new page splits the table, so a block kept with it reserves the first rows.
            // Running content keeps its rows together.
            bool reserveWholeTable = firstVisualOnly && style.KeepTogether && style.Position == null &&
                (isRunningContent || !TableSplitsAtRowPageBreak(style, table.Rows.Count));
            double leadingHeight = (style.Position == null ? ResolveTopLevelSpacingBefore(style.SpacingBefore.ToPoints()) : 0D) + captionHeight;
            int measuredRowCount = firstVisualOnly && !reserveWholeTable ? 1 : rowHeights.Length;
            bool completesFirstRow = true;
            double rowHeight = firstVisualOnly && allowTableFragments && !reserveWholeTable
                ? MeasureTableFirstFragmentHeight(table, style, prepared, columns, columnLayout.Widths, columnGap,
                    out completesFirstRow, out measuredRowCount)
                : firstVisualOnly && !reserveWholeTable
                    ? MeasureTableStartingRows(style, rowHeights, rowGap, leadingHeight, out measuredRowCount)
                    : GetTableRowsHeight(rowHeights, 0, measuredRowCount, rowGap);
            // Starting rows that would leave a repeated header by itself reserve the group placement starts with.
            if (firstVisualOnly && !allowTableFragments && !reserveWholeTable && measuredRowCount <= style.HeaderRowCount &&
                MeasureTableHeaderStartingGroup(table, style, prepared, columns, columnLayout.Widths, columnGap,
                    GetMeasuredContinuationFrameHeight(), out bool completesGroup, out int groupRows) is double headerGroup &&
                headerGroup > rowHeight) {
                rowHeight = headerGroup;
                measuredRowCount = groupRows;
                completesFirstRow = completesGroup;
            }
            double tableHeight = leadingHeight + rowHeight;
            if (style.Position != null) return tableHeight;
            if (!firstVisualOnly) return tableHeight + style.SpacingAfter.ToPoints();
            bool completesTable = reserveWholeTable || measuredRowCount == table.Rows.Count && completesFirstRow;
            return tableHeight + (reserveWholeTable || completesTable && closingSpace.RequiresFullAdvance ? style.SpacingAfter.ToPoints() : 0D) +
                (completesTable ? closingSpace.Padding : 0D);
        }

        private double MeasureTableStartingRows(PdfTableStyle style, double[] heights, double gap, double leadingHeight, out int count,
            int? minimumBodyRows = null) {
            int rowCount = heights.Length;
            int bodyRows = Math.Max(0, rowCount - style.HeaderRowCount - style.FooterRowCount);
            count = style.Position != null ? Math.Min(1, rowCount)
                : Math.Min(rowCount, Math.Max(1, style.HeaderRowCount + Math.Min(minimumBodyRows ?? style.MinimumBodyRowsOnFirstPage, bodyRows)));
            // A row that starts a new page ends the first fragment, so the starting rows stop before it.
            if (!isRunningContent) count = GetTableRowsBeforePageBreak(style, 0, count);
            double capacity = count > 1 ? GetMaximumTableContinuationFrameHeight(style, GetFullPageContentHeight()) : double.PositiveInfinity;
            double height = 0D;
            for (int row = 0; row < count; row++) {
                height += heights[row] + GetTableRowGapAfter(row, rowCount, gap);
                // Starting-row preferences are best effort. Stop at the full-frame limit,
                // retaining the first-row keep without scanning an oversized preferred group.
                if (leadingHeight + height > capacity + 0.001D) {
                    count = Math.Min(1, rowCount);
                    return GetTableRowsHeight(heights, 0, count, gap);
                }
            }
            return height;
        }

        private void ConsumeSpacer(double height) {
            // A single imported dimension must not request an effectively unbounded
            // number of page or column transitions when no page limit was configured.
            if (height / currentOpts.PageHeight.ToPoints() > 1000D)
                throw new InvalidDataException("PDF spacer exceeds the page traversal bound.");
            double remaining = height;
            int traversals = 0;
            while (remaining > 0.001D) {
                if (++traversals > 1000)
                    throw new InvalidDataException("PDF spacer exceeds the page traversal bound.");
                double available = y - FootnoteBodyBottom;
                double closingPadding = GetClosingContainerPadding();
                if (remaining <= available && remaining + closingPadding > available) available -= closingPadding;
                if (available <= 0.001D) {
                    NewPage();
                    continue;
                }

                // Empty pages are discarded by FlushPage. Jump over complete
                // blank spacer pages instead of allocating and discarding each
                // one; count them against the generated-page limit regardless.
                if (activeColumnFlow == null && remaining > available &&
                    System.Math.Abs(y - yStart) <= 0.001D && !pageDirty &&
                    !HasCurrentPageNonContentObjects() && sb.Length == 0 &&
                    activeLayers.Count == 0 && activeContainerScopes.Count == 0 &&
                    activeFloatingFlowCaptures.Count == 0 && pendingFloatingBookmarks.Count == 0 &&
                    behindTextCanvases.Count == 0 && inFrontOfTextCanvases.Count == 0 && !HasFloatingTables && !HasPageFootnotes) {
                    double completePages = System.Math.Floor((remaining - 0.001D) / available);
                    if (completePages >= 2D) {
                        if (completePages > long.MaxValue - startedPageCount)
                            throw new InvalidDataException("PDF spacer traversed too many generated pages.");
                        long skippedPages = (long)completePages;
                        startedPageCount += skippedPages - 1;
                        remaining = System.Math.Max(0D, remaining - skippedPages * available);
                        NewPage();
                        continue;
                    }
                }

                RecordFlowPlacement(y);
                double consumed = Math.Min(remaining, available);
                if (consumed > 0D) RecordRunningContentSection();
                y -= consumed;
                double nextRemaining = remaining - consumed;
                if (nextRemaining >= remaining)
                    throw new InvalidDataException("PDF spacer could not make numerical progress.");
                remaining = nextRemaining;
                if (remaining > 0.001D) {
                    NewPage();
                }
            }
        }

        private void RenderHorizontalRuleBlock(HorizontalRuleBlock block, double containerX, double containerWidth) {
            double frameMarginLeft = currentOpts.MarginLeft.ToPoints();
            PdfHorizontalRuleStyle ruleStyle = ResolveHorizontalRuleStyle(block, currentOpts);
            ValidateHorizontalRule(ruleStyle);
            // The border below a paragraph stays with its last line, whether or not the page holds the space after it.
            bool closesParagraph = ruleStyle.LeadsParagraph == false;
            double spacingAfter = ruleStyle.SpacingAfter.ToPoints();
            double spacingBefore = PlaceFixedFlowBlock("Horizontal rule", 0D, ruleStyle.FrameHeight,
                ruleStyle.SpacingBefore.ToPoints(), closesParagraph ? 0D : spacingAfter, ref containerWidth);
            double top = y;
            if (spacingBefore > 0) y -= spacingBefore;
            containerX += currentOpts.MarginLeft.ToPoints() - frameMarginLeft;
            RecordFlowPlacement(y);
            double yLine = y - ruleStyle.LeadingOffset - ruleStyle.Thickness.ToPoints() * 0.5;
            DrawHLine(sb, ruleStyle.Color, ruleStyle.Thickness.ToPoints(), containerX - ruleStyle.SideOutset,
                containerX + containerWidth + ruleStyle.SideOutset, yLine, emitGeneratedStructure);
            pageDirty = true;
            y -= ruleStyle.FrameHeight;
            if (ruleStyle.LeadsParagraph is { } leads) AddLineSpace(top, y - spacingAfter, aboveLine: leads);
            y -= closesParagraph ? Math.Min(spacingAfter, Math.Max(0D, y - FootnoteBodyBottom)) : spacingAfter;
        }

    }
}
