using System.Text;

namespace OfficeIMO.Drawing;

internal static partial class OfficeTextLayoutEngine {
    // Measurements include every styled run in the following field, including delimiters
    // split across run boundaries. Each tab starts a new kerning/measurement context.
    private static double ResolveTabAdvance(OfficeTextTabStops tabs, double current,
        IReadOnlyList<RichTextToken> tokens, int tabIndex,
        OfficeRichTextMeasurement measure, CancellationToken cancellationToken, out OfficeTextTabStop? selectedStop) {
        selectedStop = null;
        foreach (OfficeTextTabStop stop in tabs.Stops) {
            cancellationToken.ThrowIfCancellationRequested();
            double anchor = tabs.Origin + stop.Position;
            if (anchor <= current + .000001D) continue;
            double alignedWidth = 0;
            if (stop.Alignment != OfficeTextTabAlignment.Left) {
                alignedWidth = MeasureTabField(tokens, tabIndex,
                    stop.Alignment == OfficeTextTabAlignment.Character ? stop.Character : null, measure, cancellationToken);
                if (stop.Alignment == OfficeTextTabAlignment.Center) alignedWidth /= 2;
            }
            double start = anchor - alignedWidth;
            // The next stop is consumed even when right/center/character alignment
            // would overlap preceding text. It advances zero rather than selecting
            // a later stop; subsequent tabs resolve from the resulting text cursor.
            selectedStop = stop;
            return Math.Max(0, start - current);
        }
        double last = tabs.Stops.Count == 0 ? 0 : tabs.Stops[tabs.Stops.Count - 1].Position;
        double coordinate = Math.Max(current - tabs.Origin, last);
        double next = (Math.Floor(coordinate / tabs.DefaultInterval) + 1) * tabs.DefaultInterval + tabs.Origin;
        if (double.IsNaN(next) || double.IsInfinity(next)) return double.PositiveInfinity;
        return Math.Max(0, next - current);
    }

    /// <summary>The width of the word, or the part of it a line can end after, directly behind a tab.</summary>
    private static double MeasureWordAfterTab(IReadOnlyList<RichTextToken> tokens, int tabIndex, OfficeRichTextMeasurement measure) {
        if (tabIndex + 1 >= tokens.Count) return 0D;
        RichTextToken next = tokens[tabIndex + 1];
        return next.IsTab || next.HardBreak || next.IsWhitespace || next.GeneratedHyphen ? 0D : MeasureRichToken(next, measure);
    }

    private static double MeasureTabField(IReadOnlyList<RichTextToken> tokens, int tabIndex, string? character,
        OfficeRichTextMeasurement measure, CancellationToken cancellationToken) {
        if (measure.UsesPublisherContext) {
            var field = new RichTextLineBuilder(measure);
            int offset = 0;
            int? prefix = null;
            for (int i = tabIndex + 1; i < tokens.Count; i++) {
                cancellationToken.ThrowIfCancellationRequested();
                RichTextToken token = tokens[i];
                if (token.IsTab || token.HardBreak) break;
                if (character != null && !prefix.HasValue) {
                    int delimiter = token.Text.IndexOf(character, StringComparison.Ordinal);
                    if (delimiter >= 0) prefix = offset + delimiter;
                }
                // Keep the full field: the last prefix glyph can kern into the delimiter.
                field.Add(token);
                offset += token.Text.Length;
            }
            return prefix.HasValue ? field.MeasurePrefix(prefix.Value) : field.Width;
        }
        var text = new StringBuilder();
        OfficeRichTextSegment? context = null;
        double width = 0;
        for (int i = tabIndex + 1; i < tokens.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            RichTextToken token = tokens[i];
            if (token.IsTab || token.HardBreak) break;
            int delimiter = character == null ? -1 : token.Text.IndexOf(character, StringComparison.Ordinal);
            int length = delimiter < 0 ? token.Text.Length : delimiter;
            if (length > 0) {
                if (context != null && !RichTextLineBuilder.CanMerge(context, token.Run)) {
                    width += MeasureContext();
                    text.Clear();
                    context = null;
                }
                // Keep the first token's style as the context; merge rules match painting.
                context ??= RichTextLineBuilder.CreateSegment(token.Run, token.Text, 0);
                text.Append(token.Text, 0, length);
            }
            if (delimiter >= 0) break;
        }
        return width + MeasureContext();

        double MeasureContext() {
            cancellationToken.ThrowIfCancellationRequested();
            return context == null ? 0 : measure.Measure(text.ToString(), context);
        }
    }
}
