namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>
        /// Keeps a cell's text out of the drawings its paragraphs anchor. Positions are measured from the cell's content
        /// corner; like the page, they grow upward, so everything in the cell lies below zero.
        /// </summary>
        internal sealed class TableCellTextExclusions {
            private const int MaximumPasses = 4;
            private readonly List<TextExclusionBounds> regions = new();
            // Drawings that rise above their own paragraph, and the ones the previous pass left for the text before them.
            private readonly List<(int Paragraph, TextExclusionBounds Region)> rising = new();
            private readonly IReadOnlyList<(int Paragraph, TextExclusionBounds Region)> expected;
            private readonly int pass;

            internal TableCellTextExclusions() : this(Array.Empty<(int, TextExclusionBounds)>(), 1) { }

            private TableCellTextExclusions(IReadOnlyList<(int Paragraph, TextExclusionBounds Region)> expected, int pass) {
                this.expected = expected;
                this.pass = pass;
                regions.AddRange(expected.Select(item => item.Region));
            }

            /// <summary>Whether the text was laid out around the drawings where its own layout puts them.</summary>
            internal bool IsSettled => rising.Count == expected.Count && rising.Zip(expected, (found, before) =>
                found.Paragraph == before.Paragraph && Math.Abs(found.Region.Top - before.Region.Top) <= .001D).All(same => same);

            /// <summary>
            /// The exclusions for laying the cell out again, now that the drawings of later paragraphs are known, or null
            /// when text and drawings keep moving each other.
            /// </summary>
            internal TableCellTextExclusions? NextPass() => pass < MaximumPasses ? new(rising, pass + 1) : null;

            /// <summary>The depth of the lowest drawing, which Word makes the row hold.</summary>
            internal double Depth { get; private set; }

            internal void Add(PdfTableCellParagraph paragraph, int index, double lineDepth) {
                regions.RemoveAll(region => expected.Any(item => item.Paragraph == index && item.Region == region));
                if (paragraph.AnchoredCanvas is not { } canvas) return;
                foreach (PdfCanvasAnchoredImageItem item in canvas.Items.OfType<PdfCanvasAnchoredImageItem>()) {
                    if (item.Exclusion == null) continue;
                    PdfAnchoredImagePosition position = item.Position;
                    double top = -lineDepth + (position.FirstLineY ? 0D : paragraph.SpacingBefore.ToPoints() + canvas.SpaceAbove) - position.Y;
                    TextExclusionBounds region = GetPictureTextExclusion(new PictureAnchorPlacement(default, 0, 0D, true,
                        position.X - position.AuthoredLeftMargin, top, item.Width, item.Height, item.Exclusion));
                    regions.Add(region);
                    if (index > 0 && region.Top > -lineDepth + paragraph.SpacingBefore.ToPoints() + .001D) rising.Add((index, region));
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
