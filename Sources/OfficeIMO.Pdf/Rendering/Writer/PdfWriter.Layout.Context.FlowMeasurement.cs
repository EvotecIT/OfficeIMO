namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private double imageMeasurementReservedHeight;
        private double containerMeasurementTopPadding;
        private double containerMeasurementBottomInset;

        // Preflight visits containers before their render scopes exist. Preserve the
        // same image content height while recursively measuring those containers.
        private T MeasureWithContainerPaddingReservation<T>(PdfPanelStyle style, Func<T> measure, bool isContinuation = false) {
            double saved = imageMeasurementReservedHeight;
            double savedTopPadding = containerMeasurementTopPadding;
            double savedBottomInset = containerMeasurementBottomInset;
            imageMeasurementReservedHeight += style.GetFragmentTopPadding(isContinuation) + Math.Max(style.BottomPadding, style.FragmentBottomInset.ToPoints());
            containerMeasurementTopPadding += style.GetFragmentTopPadding(isContinuation: true);
            containerMeasurementBottomInset += style.FragmentBottomInset.ToPoints();
            try {
                return measure();
            } finally {
                imageMeasurementReservedHeight = saved;
                containerMeasurementTopPadding = savedTopPadding;
                containerMeasurementBottomInset = savedBottomInset;
            }
        }

        private double? MeasureBlockSequence(
            IReadOnlyList<IPdfBlock> blocks,
            double frameX,
            double frameWidth,
            double fontSize,
            double initialConsumedHeight = 0D,
            double? initialY = null) {
            double savedY = y;
            var savedFloats = floatingTables.ToArray();
            var savedPictures = pictureAnchors.Working.ToArray();
            var savedDisplacements = pictureAnchors.Displacements.ToArray();
            try {
                if (initialY.HasValue) {
                    y = initialY.Value;
                }

                y -= initialConsumedHeight;
                double startY = y;
                double deepest = y;
                foreach (IPdfBlock block in ExpandTransparentMeasurementBlocks(blocks)) {
                    if (block is BookmarkBlock or RunningContentSectionBlock) {
                        continue;
                    }

                    if (block is TableBlock floating && TryMeasureFloatingTable(floating, frameWidth, fontSize, out double floatingBottom)) {
                        // A header or footer is sized by its flow; a positioned table or
                        // frame in it floats over the page without growing the story.
                        // Its paint may extend past the story's flow, so the story keeps the
                        // whole page available for painting it.
                        if (!isRunningContent) deepest = Math.Min(deepest, floatingBottom);
                        // Word lets such a frame run past the page edge rather than raising the footer.
                        else measuredNonFlowTablePaint = true;
                        continue;
                    }
                    RecordPictureDisplacement(block, frameX, frameWidth, fontSize);
                    double flowTop = y;
                    if (block is TableBlock table) ClearMeasuredTableOfPictures(table, frameX, frameWidth);
                    double? height = block is RichParagraphBlock paragraph &&
                        (floatingTables.Count > savedFloats.Length || HasPictureExclusions || HasParagraphPictures(EffectiveParagraphStyle(paragraph)))
                        ? MeasurePictureParagraph(paragraph, frameX, frameWidth, fontSize)
                        : MeasureWholeBlockHeight(block, frameX, frameWidth, fontSize);
                    if (!height.HasValue) {
                        return null;
                    }

                    if (block is TableBlock overlay && RestoresMeasuredTableFlow(
                        overlay.GetLayoutStyle(currentOpts), height.Value,
                        y - currentOpts.MarginBottom.ToPoints())) {
                        if (isRunningContent)
                            measuredRunningPaintBottom = Math.Min(measuredRunningPaintBottom, y - height.Value);
                        y = flowTop;
                        continue;
                    }

                    // Rows restore overlay cursors inside their columns. Their
                    // paint extent still needs room below the running-story origin.
                    if (isRunningContent && measuredNonFlowTablePaint && block is RowBlock row)
                        measuredRunningPaintBottom = Math.Min(measuredRunningPaintBottom,
                            y - MeasureRowBlockHeight(row, frameX, frameWidth, fontSize,
                                firstVisualOnly: false, includeOverlayPaint: true));

                    if (block is SpacerBlock { IsEmptyLine: true } emptyLine) ClearEmptyLineOfExclusions(emptyLine.FitHeight, frameX, frameWidth);
                    else if (floatingTables.Count > savedFloats.Length && block is not RichParagraphBlock && block is not SpacerBlock &&
                        block is not FlowBlock && block is not SemanticBlock && block is not LayerBlock)
                        AvoidFloatingBlock(height.Value);
                    y -= height.Value;
                    deepest = Math.Min(deepest, y);
                }

                return startY - deepest;
            } finally {
                y = savedY;
                floatingTables.Clear(); floatingTables.AddRange(savedFloats);
                pictureAnchors.Working.Clear();
                foreach (var entry in savedPictures) pictureAnchors.Working.Add(entry.Key, entry.Value);
                pictureAnchors.Displacements.Clear();
                foreach (var entry in savedDisplacements) pictureAnchors.Displacements.Add(entry.Key, entry.Value);
            }
        }

        private double? MeasureWholeBlockHeight(IPdfBlock block, double frameX, double frameWidth, double fontSize) {
            if (block is SemanticBlock semantic) {
                return MeasureBlockSequence(semantic.Blocks, frameX, frameWidth, fontSize);
            }

            if (block is LayerBlock layer) {
                return MeasureBlockSequence(layer.Blocks, frameX, frameWidth, fontSize);
            }

            if (block is SectionBlock section) {
                if (section.Options.StartOnNewPage) {
                    return null;
                }

                var blocks = new List<IPdfBlock>(section.Blocks.Count + (section.Options.IncludeHeading ? 1 : 0));
                if (section.Options.IncludeHeading) {
                    blocks.Add(new HeadingBlock(
                        section.Options.Level,
                        section.Title,
                        OfficeAlignment.Left,
                        color: null,
                        style: section.Options.HeadingStyle));
                }

                blocks.AddRange(section.Blocks);
                return MeasureBlockSequence(blocks, frameX, frameWidth, fontSize);
            }

            if (block is ContainerBlock container) {
                PdfPanelStyle style = ResolveContainerStyle(container);
                var containerFrame = ResolveContainerFrame(container, style, frameX, frameWidth, fontSize);
                double contentWidth = containerFrame.ContentWidth;
                if (contentWidth <= 0.001D) {
                    throw new ArgumentException("Container padding must leave positive content width.");
                }

                double spacingBefore = ResolveTopLevelSpacingBefore(style.SpacingBefore.ToPoints());
                double? contentHeight = MeasureWithContainerPaddingReservation(style, () => MeasureBlockSequence(
                    container.Blocks,
                    containerFrame.X + style.LeftPadding,
                    contentWidth,
                    fontSize,
                    spacingBefore + style.TopPadding));
                return contentHeight.HasValue
                    ? spacingBefore + style.TopPadding + Math.Max(contentHeight.Value, style.MinimumContentHeight) + style.BottomPadding + style.SpacingAfter.ToPoints()
                    : null;
            }

            if (block is FlowBlock flow) {
                if (IsHiddenOccurrence(flow)) return 0D;
                IReadOnlyList<IPdfBlock>? flowBlocks = flow.StaticBlocks;
                if (flow.IsReplayable || flow.Options.ShowIf != null ||
                    flow.Options.MinimumRemainingHeight.ToPoints() > 0D ||
                    flow.Options.OverflowBehavior != PdfFlowOverflowBehavior.Continue ||
                    flowBlocks == null) {
                    return null;
                }

                double flowStart = y;
                try {
                    double? measured = MeasureBlockSequence(flowBlocks, frameX, frameWidth, fontSize);
                    if (flow.Options.KeepTogether && measured.HasValue) {
                        while (HasFloatingTables) {
                            double previousY = y;
                            AvoidFloatingBlock(measured.Value);
                            if (y >= previousY - 0.001) break;
                            measured = MeasureBlockSequence(flowBlocks, frameX, frameWidth, fontSize);
                            if (!measured.HasValue) return null;
                        }
                    }
                    return measured.HasValue ? flowStart - y + measured.Value : null;
                } finally { y = flowStart; }
            }

            if (block is TableOfContentsBlock contents) {
                return MeasureBlockSequence(CreateTableOfContentsBlocks(contents), frameX, frameWidth, fontSize);
            }
            if (block is PageBreakBlock or PageBlock or DeferredTableBlock or
                MultiColumnBlock or ColumnBreakBlock or PdfCanvasBlock) {
                return null;
            }

            double height = MeasureKeepWithNextBlockHeight(block, frameX, frameWidth, fontSize);
            // A row containing only overlay tables can have visible paint and
            // a valid zero flow advance, and a paragraph holding only anchored
            // content has no lines of its own.
            return height > 0D || block is SpacerBlock or ShapeBlock or RowBlock or RichParagraphBlock ? height : null;
        }

        // Resolve against this frame after image scaling. The same padded block
        // sequence feeds page and row-column rendering, rather than relying on
        // a consumer's requested image dimensions.
        private IReadOnlyList<IPdfBlock> ResolveContainerContentBlocks(ContainerBlock container, PdfPanelStyle style,
            double frameX, double frameWidth, double fontSize, double reservedImageHeight = 0D) {
            if (style.MinimumContentHeight <= 0D) return container.Blocks;
            double savedReservation = imageMeasurementReservedHeight;
            double? height;
            try {
                imageMeasurementReservedHeight += reservedImageHeight;
                height = MeasureWithContainerPaddingReservation(style, () => MeasureBlockSequence(
                    container.Blocks, frameX, frameWidth, fontSize, style.TopPadding));
            } finally {
                imageMeasurementReservedHeight = savedReservation;
            }
            if (!height.HasValue) throw new NotSupportedException("Minimum panel content height requires measurable content.");
            double padding = style.MinimumContentHeight - height.Value;
            if (padding <= 0.001D) return container.Blocks;
            var result = new List<IPdfBlock>(container.Blocks.Count + 2);
            double above = padding * style.ContentAlignment;
            if (above > 0D) result.Add(new SpacerBlock(above));
            result.AddRange(container.Blocks);
            if (padding > above) result.Add(new SpacerBlock(padding - above));
            return result;
        }

        private double GetCurrentFramePageStartY() {
            if (measuredKeepFrameTop is double keepTop) return keepTop;
            double pageStart = yStart;
            for (int index = activeColumnFlow?.ContainerDepth ?? 0; index < activeContainerScopes.Count; index++) {
                ContainerRenderScope scope = activeContainerScopes[index];
                pageStart -= scope.Style.GetFragmentTopPadding(scope.IsContinuation);
            }

            return pageStart;
        }

        private double? MeasureWholeBlockAtFrameStart(IPdfBlock block, double frameX, double frameWidth, double fontSize) {
            double savedY = y;
            try {
                y = GetCurrentFramePageStartY();
                return MeasureWholeBlockHeight(block, frameX, frameWidth, fontSize);
            } finally {
                y = savedY;
            }
        }

        private double? MeasureBlockSequenceAtFrameStart(IReadOnlyList<IPdfBlock> blocks, double frameX, double frameWidth, double fontSize) {
            return MeasureBlockSequence(blocks, frameX, frameWidth, fontSize, initialY: GetCurrentFramePageStartY());
        }
    }
}
