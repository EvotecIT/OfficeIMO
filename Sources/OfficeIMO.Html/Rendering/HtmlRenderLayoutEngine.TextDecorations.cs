using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    // How far, in pixels, a text may start from the end of the one before it and still continue its line.
    private const double MaximumDecorationGap = 0.05D;

    /// <summary>
    /// A line under, over or through text that is still being laid out. Words, justified spaces and nested elements arrive
    /// one by one; together they get one shape, so that patterns go on and the texts stay next to each other.
    /// </summary>
    private sealed class InlineTextDecoration {
        internal List<HtmlRenderVisual> Target = null!;
        internal int Index;
        internal int PaintOrder;
        internal string Line = string.Empty;
        internal string Source = string.Empty;
        internal OfficeTextDecorationStyle Pattern;
        internal OfficeColor Color;
        internal double Thickness, Top, Left, Right, LayoutY, LayoutHeight, PaintOffsetX, PaintOffsetY;
        internal readonly List<(double Start, double End)> Gaps = new();
        private int _checked = -1;

        internal bool Continues(InlineTextDecoration next) =>
            ReferenceEquals(Target, next.Target) && Line == next.Line && Pattern == next.Pattern && Color.Equals(next.Color)
            && Thickness == next.Thickness && Math.Abs(Top - next.Top) < 0.001D && LayoutY == next.LayoutY
            && PaintOffsetX == next.PaintOffsetX && PaintOffsetY == next.PaintOffsetY
            && (Math.Abs(next.Left - Right) <= MaximumDecorationGap || Math.Abs(next.Right - Left) <= MaximumDecorationGap);

        /// <summary>Whether a background was painted since the line began, which would hide the part of the line above it.</summary>
        internal bool IsCoveredBefore(InlineTextDecoration next) {
            for (int index = Math.Max(Index, _checked); index < next.Index; index++)
                if (!IsText(Target[index])) return true;
            _checked = next.Index;
            return false;
        }

        private static bool IsText(HtmlRenderVisual visual) => visual is HtmlRenderText or HtmlRenderLogicalTextGroup
            || visual is HtmlRenderSemanticGroup group && group.Visuals.All(IsText);
    }

    private void AddInlineTextDecorations(List<InlineTextDecoration> decorations, List<HtmlRenderVisual> visuals,
        IDictionary<IElement, List<HtmlRenderVisual>> ownedVisuals, HtmlInlineRun run,
        IElement? formattingContainer, IReadOnlyList<HtmlRenderVisual> textVisuals, bool aboveText) {
        HtmlRenderBoxStyle style = run.Style;
        if (aboveText ? style.StrikethroughStyle == OfficeTextDecorationStyle.None
            : style.UnderlineStyle == OfficeTextDecorationStyle.None
                && style.OverlineStyle == OfficeTextDecorationStyle.None) return;
        HtmlTextDecorationGeometry? geometry = style.DecorationGeometry;
        bool ownsAllText = geometry != null;
        foreach (HtmlRenderText text in textVisuals.OfType<HtmlRenderText>()) {
            // Unprepared siblings retain their existing native text decorations.
            if (!ownsAllText && text.PreparedShaping == null) continue;
            geometry ??= HtmlTextDecorationGeometry.Create(style.Font.Size, style.BaselineOffset, style.DecorationColor);
            double width = Math.Max(0D, text.TextAdvanceWidth ?? text.TextPaintWidth ?? text.Width);
            if (width <= 0D) continue;
            double thickness = geometry.Thickness;
            double lineBaseline = text.Y + style.Font.Size, baseline = lineBaseline + style.BaselineOffset;
            if (aboveText) {
                Paint(style.StrikethroughStyle, baseline - style.Font.Size * 0.3D - thickness / 2D, "line-through", geometry.LineThroughColor);
            } else {
                Paint(style.UnderlineStyle, lineBaseline + geometry.BaselineOffset + geometry.UnderlineOffset, "underline", style.DecorationColor);
                Paint(style.OverlineStyle, baseline - style.Font.Size - thickness / 2D, "overline", style.DecorationColor);
            }

            void Paint(OfficeTextDecorationStyle pattern, double top, string line, OfficeColor color) {
                if (pattern == OfficeTextDecorationStyle.None) return;
                double height = pattern is OfficeTextDecorationStyle.Double or OfficeTextDecorationStyle.Wavy ? thickness * 3D : thickness;
                List<(double Start, double End)>? gaps = aboveText || style.DecorationInkSkipping == HtmlDecorationInkSkipping.None ? null
                    : ResolveDecorationInkGaps(text, style, top - baseline, top - baseline + height, thickness);
                List<HtmlRenderVisual> target = ResolveInlineStackingVisuals(ownedVisuals, run.OwnerElement, formattingContainer) ?? visuals;
                var piece = new InlineTextDecoration {
                    Target = target, Index = target.Count, PaintOrder = visuals.Count, Line = line, Source = run.Source + ":decoration:" + line,
                    Pattern = pattern, Color = color, Thickness = thickness, Top = top, Left = text.X, Right = text.X + width,
                    LayoutY = text.LayoutY, LayoutHeight = text.LayoutHeight, PaintOffsetX = run.PaintOffsetX, PaintOffsetY = run.PaintOffsetY
                };
                if (gaps != null) foreach ((double start, double end) in gaps) piece.Gaps.Add((text.X + start, text.X + end));
                // Only the last line of each kind can go on.
                int open = decorations.FindLastIndex(item => item.Line == line);
                if (open < 0 || !decorations[open].Continues(piece) || !aboveText && decorations[open].IsCoveredBefore(piece)) {
                    decorations.Add(piece);
                    return;
                }
                InlineTextDecoration current = decorations[open];
                current.Left = Math.Min(current.Left, piece.Left);
                current.Right = Math.Max(current.Right, piece.Right);
                current.LayoutHeight = Math.Max(current.LayoutHeight, piece.LayoutHeight);
                current.Gaps.AddRange(piece.Gaps);
                if (aboveText) {
                    // The line crosses all of its text, so it is painted after the last of it.
                    current.Index = piece.Index;
                    current.PaintOrder = piece.PaintOrder;
                }
            }
        }
    }

    /// <summary>Puts the finished lines of one line of text among its visuals.</summary>
    private void PlaceInlineTextDecorations(List<InlineTextDecoration> decorations) {
        if (decorations.Count == 0) return;
        // From the last position to the first, so that the earlier positions stay valid.
        foreach (InlineTextDecoration line in Enumerable.Reverse(decorations.OrderBy(static item => item.Index))) {
            ChargeLayoutOperations(line.Gaps.Count * 5L, line.Source);
            // A patterned line can be longer than one shape may be, and then goes on in the next shape.
            double step = OfficeTextDecorationGeometry.GetMaximumBandWidth(line.Thickness, line.Pattern);
            int index = line.Index;
            for (double left = line.Left; left < line.Right; left += step) {
                double width = Math.Min(step, line.Right - left);
                ChargeLayoutOperations(OfficeTextDecorationGeometry.GetCommandCount(width, line.Thickness, line.Pattern), line.Source);
                OfficeShape? shape = OfficeTextDecorationGeometry.CreateHorizontalBand(width, line.Thickness, line.Pattern, line.Color,
                    MergeDecorationGaps(line.Gaps, left));
                if (shape == null) continue;
                line.Target.Insert(index++, new HtmlRenderShape(shape, left, line.Top, line.PaintOrder,
                        source: line.Source, layoutY: line.LayoutY, layoutHeight: line.LayoutHeight)
                    .TranslateRelativePaint(line.PaintOffsetX, line.PaintOffsetY, line.PaintOrder));
            }
        }
        decorations.Clear();
    }

    private static List<(double Start, double End)>? MergeDecorationGaps(List<(double Start, double End)> gaps, double origin) {
        if (gaps.Count == 0) return null;
        gaps.Sort(static (left, right) => left.Start.CompareTo(right.Start));
        var merged = new List<(double Start, double End)>(gaps.Count);
        foreach ((double start, double end) in gaps) {
            if (merged.Count > 0 && start - origin <= merged[merged.Count - 1].End)
                merged[merged.Count - 1] = (merged[merged.Count - 1].Start, Math.Max(merged[merged.Count - 1].End, end - origin));
            else merged.Add((start - origin, end - origin));
        }
        return merged;
    }
}
