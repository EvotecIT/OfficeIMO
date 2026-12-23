namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>Uses canonical frame geometry for a candidate after excluding widths that cannot contain its padding.</summary>
        private bool TryResolveContainerFrame(ContainerBlock? container, PdfPanelStyle style, double parentLeft, double parentWidth,
            out (double X, double Width, double ContentWidth) frame) {
            frame = default;
            if (container?.FrameTable == null && ResolveContainerOuterWidth(style, parentWidth) - style.HorizontalPadding <= .001D)
                return false;
            frame = ResolveContainerFrame(container, style, parentLeft, parentWidth);
            return frame.ContentWidth > .001D;
        }

        /// <summary>Checks only candidate container widths; actual layout continues to use strict frame validation.</summary>
        private bool HasUsableContainerMeasurementWidths(IReadOnlyList<IPdfBlock> blocks, double frameWidth, bool wholeContainer) {
            foreach (IPdfBlock block in ExpandTransparentMeasurementBlocks(blocks)) {
                if (IsNonVisualFlowMarker(block)) continue;
                if (block is ContainerBlock child) {
                    PdfPanelStyle childStyle = ResolveContainerStyle(child);
                    if (!TryResolveContainerFrame(child, childStyle, 0D, frameWidth, out var childFrame) ||
                        !HasUsableContainerMeasurementWidths(child.Blocks, childFrame.ContentWidth, wholeContainer)) return false;
                } else if (block is FlowBlock flow && flow.StaticBlocks != null &&
                           !HasUsableContainerMeasurementWidths(flow.StaticBlocks, frameWidth, wholeContainer)) return false;
                if (!wholeContainer) break;
            }
            return true;
        }

        /// <summary>Allows a width-dependent first drawing or kept container to start in another valid physical-column width.</summary>
        private bool CanContainerFitAnotherFlowWidth(ContainerBlock container, PdfPanelStyle style, double parentWidth, bool wholeContainer) {
            return CanFitAnotherFixedFlowWidth(parentWidth, candidateWidth => {
                if (!TryResolveContainerFrame(container, style, currentOpts.MarginLeft.ToPoints(), candidateWidth, out var frame) ||
                    !HasUsableContainerMeasurementWidths(container.Blocks, frame.ContentWidth, wholeContainer)) return null;
                if (wholeContainer) {
                    return MeasureWholeBlockAtFrameStart(container, currentOpts.MarginLeft.ToPoints(), candidateWidth, currentOpts.DefaultFontSize.ToPoints());
                }
                var firstVisual = MeasureContainerFirstVisual(container, style, frame.X + style.LeftPadding,
                    frame.ContentWidth, GetClosingContainerSpace());
                return style.TopPadding + style.FragmentPaddingReservation + style.FragmentBottomInset.ToPoints() + firstVisual.Height;
            });
        }

        private static double ResolveContainerOuterWidth(PdfPanelStyle style, double parentWidth) =>
            style.MaxWidth.HasValue ? Math.Min(ResolveContainerAvailableWidth(style, parentWidth), style.MaxWidth.Value.ToPoints()) :
                ResolveContainerAvailableWidth(style, parentWidth);

        private static double ResolveContainerAvailableWidth(PdfPanelStyle style, double parentWidth) {
            (double left, double right) = ResolveContainerInsets(style, parentWidth);
            return parentWidth - left - right;
        }

        private const double MinimumFittedPanelTextWidth = 12D;

        private static (double Left, double Right) ResolveContainerInsets(PdfPanelStyle style, double parentWidth) {
            double left = style.LeftInset.ToPoints();
            double right = style.RightInset.ToPoints();
            if (!style.FitInsetsToFrame) return (left, right);
            double minimum = Math.Min(Math.Max(0D, parentWidth),
                Math.Max(style.HorizontalPadding + MinimumFittedPanelTextWidth, style.MaxWidth?.ToPoints() ?? 0D));
            double excess = left + right - (parentWidth - minimum);
            double positive = Math.Max(0D, left) + Math.Max(0D, right);
            if (excess <= 0D || positive <= 0D) return (left, right);
            // Only indents into the frame shrink; an indent into the margin keeps its position.
            double factor = Math.Max(0D, (positive - excess) / positive);
            return (left > 0D ? left * factor : left, right > 0D ? right * factor : right);
        }
    }
}
