namespace OfficeIMO.Pdf;

internal static partial class TableDetector {
    /// <summary>
    /// Proves that text-only recovery has no column splits to build from. The stricter bounds also
    /// cover recovery that combines nearby baselines or rebuilds lines from their retained spans.
    /// </summary>
    internal static bool HasOnlyContiguousBaselines(
        IReadOnlyList<TextLayoutEngine.TextLine> lines,
        PdfUnderstandingPageContext context) {
        double previousBaseline = double.PositiveInfinity;
        double minimumBaselineGap = double.PositiveInfinity;
        double maximumBaselineAssociation = StrongTwoRowLayout.LineMergeMaxPoints;
        // Geometry is already charged when native lines are built. A rejected probe must leave the
        // full detector's work budget intact.
        foreach (TextLayoutEngine.TextLine line in lines) {
            context.ThrowIfCancellationRequested();
            if (!IsFiniteRulingCoordinate(line.Y) || line.Spans.Count == 0) return false;
            minimumBaselineGap = Math.Min(minimumBaselineGap, previousBaseline - line.Y);
            if (minimumBaselineGap <= maximumBaselineAssociation) return false;
            previousBaseline = line.Y;

            double previousX = double.NegativeInfinity;
            double previousEnd = double.NegativeInfinity;
            for (int index = 0; index < line.Spans.Count; index++) {
                if ((index & 255) == 0) context.ThrowIfCancellationRequested();
                PdfTextSpan span = line.Spans[index];
                if (span.RotationDegrees != 0D || span.LogicalLayoutY != line.Y ||
                    span.LogicalLayoutX != span.X || span.X <= previousX ||
                    !IsFiniteRulingCoordinate(span.X) || !IsFiniteRulingCoordinate(span.Advance) ||
                    span.Text.Length >= 3 && IsLeaderSpan(span.Text)) return false;

                if (index > 0 && span.X - previousEnd >= GetCompactCellGapThreshold(line.Spans[index - 1], span)) return false;
                previousX = span.X;
                previousEnd = span.X + Math.Max(0D, span.Advance);
                if (!IsFiniteRulingCoordinate(previousEnd)) return false;
                maximumBaselineAssociation = Math.Max(maximumBaselineAssociation,
                    TextLayoutEngine.GetMaximumInlineScriptBaselineOffset(span));
            }
        }
        return minimumBaselineGap > maximumBaselineAssociation;
    }
}
