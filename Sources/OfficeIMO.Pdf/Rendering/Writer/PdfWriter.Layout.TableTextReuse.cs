using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    // One layout pass owns these plans for as long as its options stay the same, so text repeated across tables is laid out once. Rendering only reads the
    // line lists, and every retained plan has already recorded its font usage.
    // Rich runs and callbacks still take the ordinary path. With a diagnostics report, a plan is kept only when
    // creating it recorded no finding, so text that reports one is laid out, and reported, at every occurrence.
    private sealed class TableTextLayoutReuse {
        private const int MaxEntries = 64;
        private const int MaximumSeenTexts = 1024;
        private const int MaxTextLength = 256;
        private readonly PdfCreateOptions options;
        private readonly System.Threading.CancellationToken cancellationToken;
        private readonly Dictionary<(string Text, double Width, bool NoWrap, PdfStandardFont Font, double Size, double Leading, bool WrapOversizedNoWrap), LinkedListNode<Entry>> entries = new();
        private readonly LinkedList<Entry> recent = new();
        // Texts met once. A plan is kept from a text's second occurrence on, so the many texts that never repeat
        // (amounts, identifiers) don't hold their plans long enough to be promoted.
        private readonly HashSet<(string Text, double Width, bool NoWrap, PdfStandardFont Font, double Size, double Leading, bool WrapOversizedNoWrap)> seen = new();

        public TableTextLayoutReuse(PdfCreateOptions options, System.Threading.CancellationToken cancellationToken) {
            this.options = options;
            this.cancellationToken = cancellationToken;
        }

        public bool Serves(PdfCreateOptions currentOptions) => ReferenceEquals(options, currentOptions);

        public TableCellTextLayout Create(TableCellLayout cell, double innerWidth, PdfStandardFont baseFont, double fontSize, double leading, double runFontSizeScale, double minimumShrinkFontSize, bool wrapOversizedNoWrap = false) {
            if (!CanReuse(cell, runFontSizeScale)) {
                return CreateTableCellTextLayout(cell, innerWidth, baseFont, fontSize, leading, options, runFontSizeScale, minimumShrinkFontSize, wrapOversizedNoWrap, cancellationToken: cancellationToken);
            }

            var key = (cell.Runs[0].Text, innerWidth, cell.NoWrap, baseFont, fontSize, leading, wrapOversizedNoWrap);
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
            if (run.Bold || run.Italic || run.Underline || run.Strikethrough || run.Color.HasValue ||
                run.BackgroundColor.HasValue || run.DecorationColor.HasValue || (run.FontSize?.ToPoints()).HasValue || run.StandardFont.HasValue ||
                run.FontFamily != null || run.LinkUri != null || run.LinkDestinationName != null || run.LinkContents != null ||
                run.Baseline != OfficeTextBaseline.Normal || run.BaselineShift != 0D || run.Hyphenation != null || run.LineBreakRules != null || run.Effects != null || run.Embedding != null || run.HorizontalTextScaling != 100D || (run.CharacterSpacing.ToPoints()) != 0D ||
                run.TabLeader != PdfTabLeaderStyle.None ||
                run.TabAlignment != PdfTabAlignment.Left || run.InlineElement != null || run.FormField != null || run.FootnoteReference != null || run.LayoutAnchor != null || run.EndSpacing != 0D || run.HorizontalOffset != 0D ||
                !run.FeatureSettings.IsDefault || run.TextDirection != OfficeTextDirection.Auto ||
                run.Text.Length == 0 || run.Text.Length > MaxTextLength) {
                return false;
            }

            foreach (char character in run.Text) {
                if (character < ' ' || character > '~') return false;
            }
            return true;
        }

        private sealed class Entry {
            public Entry((string Text, double Width, bool NoWrap, PdfStandardFont Font, double Size, double Leading, bool WrapOversizedNoWrap) key, TableCellTextLayout layout) {
                Key = key;
                Layout = layout;
            }

            public (string Text, double Width, bool NoWrap, PdfStandardFont Font, double Size, double Leading, bool WrapOversizedNoWrap) Key { get; }
            public TableCellTextLayout Layout { get; }
        }
    }
}
