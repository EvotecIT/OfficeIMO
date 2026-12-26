namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>
        /// Keeps a cell's text out of the drawings its paragraphs anchor. Positions are measured from the cell's content
        /// corner; like the page, they grow upward, so everything in the cell lies below zero.
        /// </summary>
        internal sealed class TableCellTextExclusions {
            // The passes that follow the drawings, and the ones that also keep every place the drawings have taken.
            private const int FollowingPasses = 4, MaximumPasses = 12;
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
            internal bool IsSettled => (pass > FollowingPasses || rising.Count == expected.Count) && rising.All(IsExpected);

            private bool IsExpected((int Paragraph, TextExclusionBounds Region) found) => expected.Any(before => found.Paragraph == before.Paragraph &&
                Math.Abs(found.Region.Top - before.Region.Top) <= .001D && Math.Abs(found.Region.Left - before.Region.Left) <= .001D);

            /// <summary>
            /// The exclusions for laying the cell out again, now that the drawings of later paragraphs are known. Text and
            /// drawings can keep moving each other; the text then stays out of every place the drawings have taken, so
            /// they do not end up over it.
            /// </summary>
            internal TableCellTextExclusions? NextPass() =>
                pass < FollowingPasses ? new(rising, pass + 1) :
                pass < MaximumPasses ? new(expected.Concat(rising.Where(found => !IsExpected(found))).ToArray(), pass + 1) : null;

            /// <summary>The depth of the lowest drawing, which Word makes the row hold.</summary>
            internal double Depth { get; private set; }

            internal void Add(PdfTableCellParagraph paragraph, int index, double lineDepth) =>
                Add(paragraph.AnchoredCanvas, paragraph.SpacingBefore.ToPoints(), index, lineDepth);

            /// <summary>Adds a table that floats beside the text, from the depth its anchor paragraph starts at.</summary>
            internal void Add(TextExclusionBounds table, int index, double depth, double bottom) {
                regions.RemoveAll(region => expected.Any(item => item.Paragraph == index && item.Region == region));
                regions.Add(table);
                if (table.Top > -depth + .001D) rising.Add((index, table));
                Depth = Math.Max(Depth, bottom);
            }

            internal void Add(PdfCanvasBlock? anchored, double spacingBefore, int index, double lineDepth) {
                regions.RemoveAll(region => expected.Any(item => item.Paragraph == index && item.Region == region));
                if (anchored is not { } canvas) return;
                foreach (PdfCanvasAnchoredImageItem item in canvas.Items.OfType<PdfCanvasAnchoredImageItem>()) {
                    if (item.Exclusion == null) continue;
                    PdfAnchoredImagePosition position = item.Position;
                    double top = -lineDepth + (position.FirstLineY ? 0D : spacingBefore + canvas.SpaceAbove) - position.Y;
                    TextExclusionBounds region = GetPictureTextExclusion(new PictureAnchorPlacement(default, 0, 0D, true,
                        position.X - position.AuthoredLeftMargin, top, item.Width, item.Height, item.Exclusion));
                    regions.Add(region);
                    if (index > 0 && region.Top > -lineDepth + spacingBefore + .001D) rising.Add((index, region));
                    Depth = Math.Max(Depth, item.Height - top);
                }
            }

            /// <summary>The free room of each row of a paragraph that starts at this depth, or null when nothing is beside or below it.</summary>
            internal RichRowLayout? CreateRowLayout((double X, double Width, double FirstLineX, double FirstLineWidth) frame, double lineDepth) =>
                !regions.Any(region => region.Bottom < -lineDepth) ? null : (row, completed, height, minimumWidth, clearance) => {
                    double indent = row == 0 ? Math.Max(0D, frame.FirstLineX - frame.X) : 0D;
                    double left = row == 0 ? frame.FirstLineX - indent : frame.X, width = row == 0 ? frame.FirstLineWidth + indent : frame.Width;
                    double flowTop = -lineDepth - completed;
                    double top = clearance == PdfFloatClearance.None ? flowTop : ClearTextRowOfFloats(left, width, flowTop, height, clearance, regions);
                    RichTextRowFrame free = IndentFirstRow(ResolveTextRowFrame(left, width, top, height,
                        minimumWidth > 0D ? minimumWidth : MinimumWrappedLineWidth, regions, minimumWidth > 0D ? indent : 0D), indent);
                    return new RichTextRowFrame(free.Intervals.Select(slot => new RichTextInterval(slot.X - frame.X, slot.Width)).ToArray(), free.Gap + flowTop - top);
                };
        }
    }
}
