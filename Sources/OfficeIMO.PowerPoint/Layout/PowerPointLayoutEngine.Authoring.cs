namespace OfficeIMO.PowerPoint {
    internal static partial class PowerPointLayoutEngine {
        /// <summary>Uses the same measured content zone and column allocation as the semantic renderer.</summary>
        internal static PowerPointLayoutRect[] AuthoringFrames(PowerPointLayoutContext context,
            PowerPointLayoutSlide content, int count, double titleBottom,
            PowerPointLayoutRect? templateSubtitle = null) {
            if (count < 1 || count > 2) throw new ArgumentOutOfRangeException(nameof(count));
            PowerPointLayoutRect zone = ContentZone(context, MeasureHeader(context, content));
            if (titleBottom > zone.Y - 12D) zone = zone.Inset(0, titleBottom + 12D - zone.Y, 0, 0);
            if (templateSubtitle is { } subtitle && zone.Height > 0D &&
                subtitle.X < zone.X + zone.Width && subtitle.X + subtitle.Width > zone.X &&
                subtitle.Y < zone.Y + zone.Height && subtitle.Y + subtitle.Height > zone.Y) {
                // The template decides where its subtitle goes, so the content takes the larger space above or below it.
                double above = subtitle.Y - 12D - zone.Y;
                double below = zone.Y + zone.Height - (subtitle.Y + subtitle.Height + 12D);
                zone = below >= above ? zone.Inset(0, zone.Height - below, 0, 0) : zone.Inset(0, 0, 0, zone.Height - above);
            }
            if (zone.Width <= 0D || zone.Height <= 0D)
                throw new InvalidOperationException("The title and subtitle leave no content frame. Use another slide or explicit geometry.");
            if (count == 1) return new[] { zone };
            return TwoContentFrames(context, zone, false, false);
        }

        /// <summary>Shared allocation for semantic TwoContent and attached ordinary authoring.</summary>
        private static PowerPointLayoutRect[] TwoContentFrames(PowerPointLayoutContext context,
            PowerPointLayoutRect zone, bool leftText, bool rightText) {
            (int Column, int Span)[] columns;
            PowerPointAutoLayoutStrategy strategy = context.Intent?.LayoutStrategy ?? PowerPointAutoLayoutStrategy.ContentFirst;
            if (strategy == PowerPointAutoLayoutStrategy.Compact) {
                columns = new[] { (1, 6), (7, 6) };
            } else if (leftText != rightText && strategy == PowerPointAutoLayoutStrategy.VisualFirst) {
                columns = context.Grid.IsNarrow
                    ? leftText ? new[] { (1, 4), (5, 8) } : new[] { (1, 8), (9, 4) }
                    : leftText ? new[] { (1, 3), (5, 8) } : new[] { (1, 8), (10, 3) };
            } else if (leftText == rightText && strategy == PowerPointAutoLayoutStrategy.DesignFirst) {
                columns = context.Intent!.Pick(3, "two-content") switch {
                    1 => new[] { (1, 7), (9, 4) },
                    2 => new[] { (1, 4), (6, 7) },
                    _ => new[] { (1, 6), (7, 6) }
                };
            } else if (leftText != rightText) {
                columns = context.Grid.IsNarrow
                    ? leftText ? new[] { (1, 5), (6, 7) } : new[] { (1, 7), (8, 5) }
                    : leftText ? new[] { (1, 4), (6, 7) } : new[] { (1, 7), (9, 4) };
            } else {
                columns = new[] { (1, 6), (7, 6) };
            }
            return columns.Select(column => new PowerPointLayoutRect(context.Grid.X(column.Column), zone.Y,
                context.Grid.W(column.Span), zone.Height)).ToArray();
        }

        internal static PowerPointLayoutBox PhysicalBox(PowerPointLayoutRect box) => new(
            OfficeLength.Points(box.X), OfficeLength.Points(box.Y), OfficeLength.Points(box.Width), OfficeLength.Points(box.Height));
    }
}
