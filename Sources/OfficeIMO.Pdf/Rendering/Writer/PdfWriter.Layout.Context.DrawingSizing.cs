using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>Resolves drawing dimensions against the current frame without changing the retained scene.</summary>
        private (double Width, double Height) ResolveDrawingFlowBox(DrawingBlock block, PdfDrawingStyle style, double frameWidth) {
            OfficeDrawing drawing = block.Drawing;
            double scale = 1D;
            if (style.ConstrainToContentWidth && drawing.Width > frameWidth) {
                Guard.Positive(frameWidth, nameof(frameWidth));
                scale = frameWidth / drawing.Width;
            }

            if (style.ConstrainToContentHeight) {
                double availableHeight = GetMaximumBlockContinuationHeight() - style.SpacingAfter.ToPoints();
                if (availableHeight > 0D && drawing.Height * scale > availableHeight) scale = availableHeight / drawing.Height;
            }

            return scale == 1D ? (drawing.Width, drawing.Height) : (drawing.Width * scale, drawing.Height * scale);
        }

        /// <summary>Uses a drawing transform so vector geometry, text, images, and embedded links share the proportional fit.</summary>
        private OfficeDrawing ResolveDrawingFlowScene(DrawingBlock block, PdfDrawingStyle style, double frameWidth) {
            var box = ResolveDrawingFlowBox(block, style, frameWidth);
            if (box.Width == block.Drawing.Width) return block.Drawing;
            double scale = box.Width / block.Drawing.Width;
            return new OfficeDrawing(box.Width, box.Height)
                .AddEffectDrawing(block.Drawing, OfficeTransform.Scale(scale, scale));
        }

        /// <summary>Recomputes the fit after advancing to a column or page with a different available width.</summary>
        private (double Width, double Height, double SpacingBefore) PlaceDrawingFlowBlock(DrawingBlock block, PdfDrawingStyle style, ref double containerWidth) {
            double before = ResolveTopLevelSpacingBefore(style.SpacingBefore.ToPoints());
            while (true) {
                var box = ResolveDrawingFlowBox(block, style, containerWidth);
                double closingPadding = GetClosingContainerPadding();
                EnsureDrawingFitsAFlowFrame(block, style, containerWidth, closingPadding);
                if (box.Width <= containerWidth + .001D &&
                    before + box.Height + style.SpacingAfter.ToPoints() + closingPadding <= y - currentOpts.MarginBottom.ToPoints() + .001D) {
                    return (box.Width, box.Height, before);
                }
                AdvanceFixedFlowFrame(ref containerWidth);
                before = 0D;
            }
        }

        /// <summary>Measures the kept drawing and following content again when their destination frame changes.</summary>
        private void KeepDrawingBlockWithNext(DrawingBlock block, PdfDrawingStyle style, IList<IPdfBlock> blocks, int blockIndex) {
            while (true) {
                var box = ResolveDrawingFlowBox(block, style, width);
                double needed = ResolveTopLevelSpacingBefore(style.SpacingBefore.ToPoints()) + box.Height + style.SpacingAfter.ToPoints();
                EnsureDrawingFitsAFlowFrame(block, style, width);
                if (box.Width > width + .001D || box.Height + style.SpacingAfter.ToPoints() > GetMaximumBlockContinuationHeight() + .001D || ShouldAdvanceForBlockHeight(needed)) {
                    NewBlockFrame();
                    continue;
                }
                double nextHeight = MeasureKeepWithNextChainHeight(blocks, blockIndex + 1, currentOpts.MarginLeft.ToPoints(),
                    width, currentOpts.DefaultFontSize.ToPoints(), needed);
                double keepHeight = needed + nextHeight;
                if (nextHeight <= .001D || keepHeight > GetMaximumBlockContinuationHeight() + .001D || !ShouldAdvanceForBlockHeight(keepHeight)) break;
                NewBlockFrame();
            }
        }

        /// <summary>Rejects only a drawing that cannot fit any supported continuation width.</summary>
        private void EnsureDrawingFitsAFlowFrame(DrawingBlock block, PdfDrawingStyle style, double containerWidth, double reservedHeight = 0D) {
            double fitWidth = style.ConstrainToContentWidth ? GetMinimumFixedFlowWidth(containerWidth) : containerWidth;
            var minimumBox = ResolveDrawingFlowBox(block, style, fitWidth);
            EnsureFixedFlowBlockFits("Drawing", minimumBox.Width, minimumBox.Height + style.SpacingAfter.ToPoints(),
                GetMaximumFixedFlowWidth(containerWidth), reservedHeight);
        }
    }
}
