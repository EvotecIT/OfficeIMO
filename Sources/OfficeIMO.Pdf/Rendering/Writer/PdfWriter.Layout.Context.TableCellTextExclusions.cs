namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>
        /// Keeps a cell's text out of the drawings its paragraphs anchor. Positions are measured from the cell's content
        /// corner; like the page, they grow upward, so everything in the cell lies below zero.
        /// </summary>
        internal sealed class TableCellTextExclusions {
            private readonly List<TextExclusionBounds> regions = new();

            /// <summary>The depth of the lowest drawing, which Word makes the row hold.</summary>
            internal double Depth { get; private set; }

            internal void Add(PdfTableCellParagraph paragraph, double lineDepth) {
                if (paragraph.AnchoredCanvas is not { } canvas) return;
                foreach (PdfCanvasAnchoredImageItem item in canvas.Items.OfType<PdfCanvasAnchoredImageItem>()) {
                    if (item.Exclusion == null) continue;
                    PdfAnchoredImagePosition position = item.Position;
                    double top = -lineDepth + (position.FirstLineY ? 0D : paragraph.SpacingBefore.ToPoints() + canvas.SpaceAbove) - position.Y;
                    regions.Add(GetPictureTextExclusion(new PictureAnchorPlacement(default, 0, 0D, true,
                        position.X - position.AuthoredLeftMargin, top, item.Width, item.Height, item.Exclusion)));
                    Depth = Math.Max(Depth, item.Height - top);
                }
            }

            /// <summary>The free room of each row of a paragraph that starts at this depth, or null when nothing is beside or below it.</summary>
            internal RichRowLayout? CreateRowLayout((double X, double Width, double FirstLineX, double FirstLineWidth) frame, double lineDepth) =>
                !regions.Any(region => region.Bottom < -lineDepth) ? null : (row, completed, height, minimumWidth, clearance) => {
                    double left = row == 0 ? frame.FirstLineX : frame.X, width = row == 0 ? frame.FirstLineWidth : frame.Width;
                    double flowTop = -lineDepth - completed;
                    double top = clearance == PdfFloatClearance.None ? flowTop : ClearTextRowOfFloats(left, width, flowTop, height, clearance, regions);
                    RichTextRowFrame free = ResolveTextRowFrame(left, width, top, height, minimumWidth > 0D ? minimumWidth : MinimumWrappedLineWidth, regions);
                    return new RichTextRowFrame(free.Intervals.Select(slot => new RichTextInterval(slot.X - frame.X, slot.Width)).ToArray(), free.Gap + flowTop - top);
                };
        }
    }
}
