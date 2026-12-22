namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>
    /// Cell styles with the insets their table gives them. Cells with one resolved style mostly get the same
    /// insets, so they share one adjusted copy; the styles are read-only.
    /// </summary>
    private sealed class UsedTableCellStyles {
        // Header, body and edge cells of one table differ in a few combinations; others get their own copy.
        private const int MaximumEntries = 16;
        private readonly List<(HtmlRenderBoxStyle Source, HtmlRenderBorderInsets? Insets, HtmlRenderBoxStyle Used)> _entries = new();
        private readonly int _legacyBorderWidth;

        internal UsedTableCellStyles(int legacyBorderWidth) => _legacyBorderWidth = legacyBorderWidth;

        internal HtmlRenderBoxStyle Get(HtmlRenderBoxStyle source, HtmlRenderBorderInsets? collapsedInsets) {
            foreach ((HtmlRenderBoxStyle entrySource, HtmlRenderBorderInsets? entryInsets, HtmlRenderBoxStyle entryUsed) in _entries) {
                if (ReferenceEquals(entrySource, source) && SameInsets(entryInsets, collapsedInsets)) return entryUsed;
            }

            HtmlRenderBoxStyle used = source.Clone();
            ApplyTableCellFallbackInsets(used, _legacyBorderWidth);
            if (collapsedInsets.HasValue) used.TableCollapsedBorderInsets = collapsedInsets.Value;
            if (_entries.Count < MaximumEntries) _entries.Add((source, collapsedInsets, used));
            return used;
        }

        private static bool SameInsets(HtmlRenderBorderInsets? left, HtmlRenderBorderInsets? right) =>
            left is not { } first ? right is null
                : right is { } second && first.Top.Equals(second.Top) && first.Right.Equals(second.Right)
                    && first.Bottom.Equals(second.Bottom) && first.Left.Equals(second.Left);
    }
}
