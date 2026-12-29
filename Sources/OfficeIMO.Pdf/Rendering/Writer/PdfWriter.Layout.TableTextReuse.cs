using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    // One layout pass owns these plans for as long as its options stay the same, so text repeated across tables is laid out once. Rendering only reads the
    // line lists, and every retained plan has already recorded its font usage.
    // Cells of several runs, special runs and callbacks still take the ordinary path. With a diagnostics report, a plan is kept only when
    // creating it recorded no finding, so text that reports one is laid out, and reported, at every occurrence.
    private sealed class TableTextLayoutReuse {
        private const int MaxEntries = 64;
        private const int MaximumSeenTexts = 1024;
        private const int MaxTextLength = 256;
        private readonly PdfCreateOptions options;
        private readonly System.Threading.CancellationToken cancellationToken;
        private readonly Dictionary<PlanKey, LinkedListNode<Entry>> entries = new();
        private readonly LinkedList<Entry> recent = new();
        // Texts met once. A plan is kept from a text's second occurrence on, so the many texts that never repeat
        // (amounts, identifiers) don't hold their plans long enough to be promoted.
        private readonly HashSet<PlanKey> seen = new();

        public TableTextLayoutReuse(PdfCreateOptions options, System.Threading.CancellationToken cancellationToken) {
            this.options = options;
            this.cancellationToken = cancellationToken;
        }

        public bool Serves(PdfCreateOptions currentOptions) => ReferenceEquals(options, currentOptions);

        public TableCellTextLayout Create(TableCellLayout cell, double innerWidth, PdfStandardFont baseFont, double fontSize, double leading, double runFontSizeScale, double minimumShrinkFontSize, bool wrapOversizedNoWrap = false) {
            if (!CanReuse(cell, runFontSizeScale)) {
                return CreateTableCellTextLayout(cell, innerWidth, baseFont, fontSize, leading, options, runFontSizeScale, minimumShrinkFontSize, wrapOversizedNoWrap, cancellationToken: cancellationToken);
            }

            var key = new PlanKey(cell.Runs[0], innerWidth, cell.NoWrap, baseFont, fontSize, leading, wrapOversizedNoWrap);
            if (entries.TryGetValue(key, out LinkedListNode<Entry>? node)) {
                recent.Remove(node);
                recent.AddFirst(node);
                return node.Value.Layout;
            }

            long recorded = options.RecordedDiagnosticCount;
            TableCellTextLayout layout = CreateTableCellTextLayout(cell, innerWidth, baseFont, fontSize, leading, options, runFontSizeScale, minimumShrinkFontSize, wrapOversizedNoWrap, cancellationToken: cancellationToken);
            // A plan whose creation recorded a finding is created again each time, so every occurrence reports it.
            if (options.RecordedDiagnosticCount != recorded) return layout;
            if (seen.Count >= MaximumSeenTexts) seen.Clear();
            if (seen.Add(key)) return layout;
            node = recent.AddFirst(new Entry(key, layout));
            entries.Add(key, node);
            if (entries.Count > MaxEntries) {
                LinkedListNode<Entry> oldest = recent.Last!;
                entries.Remove(oldest.Value.Key);
                recent.RemoveLast();
            }
            return layout;
        }

        private bool CanReuse(TableCellLayout cell, double runFontSizeScale) {
            if (cell.Blocks.Count != 0 || cell.TextRotation != 0 || cell.ShrinkTextToFit || runFontSizeScale < 0.999D || cell.Paragraphs.Count != 0 || cell.Runs.Count != 1 ||
                options.TextShapingProviderSnapshot != null ||
                options.TextHyphenationCallbackSnapshot != null || options.TextLineBreakCallbackSnapshot != null) {
                return false;
            }

            PdfTextRun run = cell.Runs[0];
            if (run.LinkUri != null || run.LinkDestinationName != null || run.LinkContents != null || run.LayoutAnchor != null || run.SourceText != null ||
                run.BaselineShift != 0D || run.Hyphenation != null || run.LineBreakRules != null || run.Effects != null || run.Embedding != null ||
                run.HorizontalTextScaling != 100D || run.CharacterSpacing.ToPoints() != 0D ||
                run.TabLeader != PdfTabLeaderStyle.None || run.TabAlignment != PdfTabAlignment.Left || run.RelativeTabStop != null ||
                run.InlineElement != null || run.FormField != null || run.FootnoteReference != null || run.EndSpacing != 0D || run.HorizontalOffset != 0D || run.ShowsPageNumber ||
                run.IsLabel || run.IsLineBoxStrut || !run.ContributesLineBoxDescent || run.PreservesPaintedGlyphs ||
                !run.FeatureSettings.IsDefault || run.TextDirection != OfficeTextDirection.Auto ||
                run.Text.Length == 0 || run.Text.Length > MaxTextLength) {
                return false;
            }

            foreach (char character in run.Text) {
                if (character < ' ' || character > '~') return false;
            }
            return true;
        }

        // Everything a layout is made from: the frame, and the run's text and formatting, which its segments carry.
        private readonly struct PlanKey : IEquatable<PlanKey> {
            private readonly PdfTextRun run;
            private readonly double width, size, leading;
            private readonly PdfStandardFont font;
            private readonly bool noWrap, wrapOversizedNoWrap;

            public PlanKey(PdfTextRun run, double width, bool noWrap, PdfStandardFont font, double size, double leading, bool wrapOversizedNoWrap) {
                this.run = run;
                this.width = width;
                this.noWrap = noWrap;
                this.font = font;
                this.size = size;
                this.leading = leading;
                this.wrapOversizedNoWrap = wrapOversizedNoWrap;
            }

            public bool Equals(PlanKey other) =>
                width.Equals(other.width) && size.Equals(other.size) && leading.Equals(other.leading) &&
                font == other.font && noWrap == other.noWrap && wrapOversizedNoWrap == other.wrapOversizedNoWrap &&
                string.Equals(run.Text, other.run.Text, StringComparison.Ordinal) && HasSameFormatting(run, other.run);

            public override bool Equals(object? obj) => obj is PlanKey other && Equals(other);

            // Text and column tell almost all plans apart; the rest is left to Equals.
            public override int GetHashCode() => unchecked(StringComparer.Ordinal.GetHashCode(run.Text) * 31 + width.GetHashCode());

            private static bool HasSameFormatting(PdfTextRun left, PdfTextRun right) =>
                ReferenceEquals(left, right) ||
                left.Bold == right.Bold && left.Italic == right.Italic && left.Baseline == right.Baseline &&
                left.UnderlineStyle == right.UnderlineStyle && left.StrikethroughStyle == right.StrikethroughStyle &&
                Nullable.Equals(left.Color, right.Color) && Nullable.Equals(left.BackgroundColor, right.BackgroundColor) &&
                Nullable.Equals(left.DecorationColor, right.DecorationColor) && Nullable.Equals(left.FontSize, right.FontSize) &&
                left.StandardFont == right.StandardFont && string.Equals(left.FontFamily, right.FontFamily, StringComparison.Ordinal) &&
                left.ScriptLineBox.Equals(right.ScriptLineBox) && ReferenceEquals(left.PlannedFontFallback, right.PlannedFontFallback);
        }

        private sealed class Entry {
            public Entry(PlanKey key, TableCellTextLayout layout) {
                Key = key;
                Layout = layout;
            }

            public PlanKey Key { get; }
            public TableCellTextLayout Layout { get; }
        }
    }
}
