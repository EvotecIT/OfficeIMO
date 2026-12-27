namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>
        /// Keeps a cell's text out of the drawings its paragraphs anchor. Positions are measured from the cell's content
        /// corner; like the page, they grow upward, so everything in the cell lies below zero.
        /// </summary>
        /// <remarks>
        /// Word places the drawings of a paragraph when it reaches the paragraph. When one of them lies over text before
        /// the paragraph, the cell is laid out again with the drawings placed so far. Those stay where they are, also when
        /// the text that goes around them moves their paragraph down.
        /// </remarks>
        internal sealed class TableCellTextExclusions {
            // Every pass places at least one more paragraph; beyond this many, later drawings leave the text before them alone.
            private const int MaximumPasses = 64;
            private readonly CellAnchorArea area;
            private readonly List<TextExclusionBounds> regions = new();
            // The depth of the paragraphs whose drawings are placed, by the paragraph's index.
            private readonly Dictionary<int, double> placed = new();
            // The layout of Word 2010 and earlier.
            private readonly bool olderLayout;
            private int pass = 1;
            private readonly int maximumPasses;
            private bool startsAgain;

            internal TableCellTextExclusions(CellAnchorArea area, bool olderLayout, bool singlePass = false) =>
                (this.area, this.olderLayout, maximumPasses) = (area, olderLayout, singlePass ? 1 : MaximumPasses);

            /// <summary>True when a drawing lies over text before it that no further pass moves out of the way.</summary>
            internal bool KeepsFirstPlacement { get; private set; }

            /// <summary>Prepares the next pass, or returns false when the last one laid all text out around the drawings.</summary>
            internal bool StartNextPass() {
                if (!startsAgain) return false;
                startsAgain = false;
                pass++;
                return true;
            }

            /// <summary>The depth of the lowest drawing, which Word makes the row hold, from Word 2013 layout on with its distance from the text.</summary>
            internal double Depth { get; private set; }

            internal double Add(PdfTableCellParagraph paragraph, int index, double lineDepth) =>
                Add(paragraph.AnchoredCanvas, paragraph.SpacingBefore.ToPoints(), index, lineDepth);

            /// <summary>The depth the paragraph had when what floats at it was placed, or the depth it has now.</summary>
            internal double GetPlacedDepth(int index, double depth) => placed.TryGetValue(index, out double before) ? before : depth;

            /// <summary>Adds a table that floats beside the text, from the depth its anchor paragraph starts at.</summary>
            internal void Add(TextExclusionBounds table, int index, double depth, double bottom) {
                if (startsAgain || placed.ContainsKey(index)) return;
                placed.Add(index, depth);
                regions.Add(table);
                StartAgainFor(table, index, -depth);
                Depth = Math.Max(Depth, bottom);
            }

            /// <summary>Places the drawings of a paragraph and returns how far the paragraph has moved down since it was first reached.</summary>
            internal double Add(PdfCanvasBlock? anchored, double spacingBefore, int index, double lineDepth) {
                if (anchored is not { } canvas) return 0D;
                if (placed.TryGetValue(index, out double before)) return lineDepth - before;
                if (startsAgain) return 0D;
                bool holdsDrawing = false;
                foreach (PdfCanvasCellAnchorItem item in canvas.Items.OfType<PdfCanvasCellAnchorItem>()) {
                    if (item.Wrapped is not { } wrapped || item.Anchor.OutsideCell) continue;
                    PdfAnchoredImagePosition position = wrapped.Position;
                    double left = ResolveCellAnchorLeft(item.Anchor, area, position.X - position.AuthoredLeftMargin, wraps: true);
                    double top = ResolveCellAnchorTop(item.Anchor, position, -lineDepth, spacingBefore + canvas.SpaceAbove);
                    (double boxLeft, double down, double width, double height) = wrapped.FittedBox ?? (0D, 0D, wrapped.Width, wrapped.Height);
                    top -= down;
                    TextExclusionBounds region = GetPictureTextExclusion(new PictureAnchorPlacement(default, 0, 0D, true,
                        left + boxLeft, top, width, height, wrapped.Exclusion!));
                    holdsDrawing = true;
                    regions.Add(region);
                    StartAgainFor(region, index, -lineDepth + spacingBefore);
                    Depth = Math.Max(Depth, olderLayout ? height - top : Math.Max(height - top, -region.Bottom));
                }
                if (holdsDrawing) placed.Add(index, lineDepth);
                return 0D;
            }

            private void StartAgainFor(TextExclusionBounds region, int index, double paragraphTop) {
                if (index == 0 || region.Top <= paragraphTop + .001D) return;
                if (pass < maximumPasses) startsAgain = true;
                else KeepsFirstPlacement = true;
            }

            /// <summary>The free room of each row of a paragraph that starts at this depth, or null when nothing is beside or below it.</summary>
            internal RichRowLayout? CreateRowLayout((double X, double Width, double FirstLineX, double FirstLineWidth) frame, double lineDepth) =>
                !regions.Any(region => region.Bottom < -lineDepth) ? null : (row, completed, height, minimumWidth, clearance) => {
                    double indent = row == 0 ? Math.Max(0D, frame.FirstLineX - frame.X) : 0D;
                    double left = row == 0 ? frame.FirstLineX - indent : frame.X, width = row == 0 ? frame.FirstLineWidth + indent : frame.Width;
                    double flowTop = -lineDepth - completed;
                    double top = clearance == PdfFloatClearance.None ? flowTop : ClearTextRowOfFloats(left, width, flowTop, height, clearance, regions);
                    RichTextRowFrame free = IndentFirstRow(ResolveTextRowFrame(left, width, top, height,
                        minimumWidth > 0D ? minimumWidth : MinimumTextGapWidth, regions, minimumWidth > 0D ? indent : 0D, olderLayout), indent);
                    return new RichTextRowFrame(free.Intervals.Select(slot => new RichTextInterval(slot.X - frame.X, slot.Width)).ToArray(), free.Gap + flowTop - top);
                };
        }
    }
}
