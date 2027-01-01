using System.Text;

namespace OfficeIMO.Drawing;

internal static partial class OfficeTextLayoutEngine {
    private static IReadOnlyList<OfficeRichTextRun> NormalizeRichTextRuns(
        IReadOnlyList<OfficeRichTextRun> runs,
        out bool truncated,
        CancellationToken cancellationToken = default) {
        int runCapacity = Math.Min(runs.Count, MaximumLayoutTextRuns);
        var normalized = new List<OfficeRichTextRun>(runCapacity);
        int remainingCharacters = MaximumLayoutTextCharacters;
        int processedRuns = 0;
        truncated = runs.Count > MaximumLayoutTextRuns;
        for (int i = 0; i < runs.Count && i < MaximumLayoutTextRuns && remainingCharacters > 0; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeRichTextRun run = runs[i];
            string text = run.Text ?? string.Empty;
            if (text.Length > remainingCharacters) {
                truncated = true;
                int length = remainingCharacters;
                if (length > 0 && char.IsHighSurrogate(text[length - 1])) length--;
                text = text.Substring(0, length) + "...";
            }
            normalized.Add(new OfficeRichTextRun(
                NormalizePositive(run.FontSizePoints, 1D),
                text,
                run.Color,
                run.Bold,
                run.Italic,
                run.Underline,
                run.FontFamily,
                run.Strikethrough,
                run.BackgroundColor,
                run.UnderlineStyle,
                run.StrikethroughStyle,
                run.Baseline,
                run.ParagraphIndent) { AutomaticPairKerningThreshold = run.AutomaticPairKerningThreshold, LanguageId = run.LanguageId, LinkUri = run.LinkUri, LinkDestinationName = run.LinkDestinationName, DecorationColor = run.DecorationColor });
            remainingCharacters -= Math.Min(remainingCharacters, run.Text?.Length ?? 0);
            processedRuns = i + 1;
        }

        truncated |= processedRuns < runs.Count;

        return normalized;
    }

    private static IReadOnlyList<OfficeRichTextRun> ScaleRichTextRuns(
        IReadOnlyList<OfficeRichTextRun> runs,
        double scale,
        CancellationToken cancellationToken = default) {
        double factor = Math.Max(0D, scale);
        var scaled = new List<OfficeRichTextRun>(runs.Count);
        for (int i = 0; i < runs.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeRichTextRun run = runs[i];
            scaled.Add(new OfficeRichTextRun(
                Math.Max(1D, run.FontSizePoints * factor),
                run.Text,
                run.Color,
                run.Bold,
                run.Italic,
                run.Underline,
                run.FontFamily,
                run.Strikethrough,
                run.BackgroundColor,
                run.UnderlineStyle,
                run.StrikethroughStyle,
                run.Baseline,
                factor > 0D ? run.ParagraphIndent?.Scale(factor) : null) { AutomaticPairKerningThreshold = run.AutomaticPairKerningThreshold, LanguageId = run.LanguageId, LinkUri = run.LinkUri, LinkDestinationName = run.LinkDestinationName, DecorationColor = run.DecorationColor });
        }

        return scaled;
    }

    private static double MeasureMaxUnwrappedRichTextWidth(
        IReadOnlyList<OfficeRichTextRun> runs,
        OfficeRichTextMeasurement measure,
        OfficeTextParagraphIndent paragraphIndent,
        CancellationToken cancellationToken) {
        OfficeTextParagraphIndent currentParagraphIndent = runs.Count > 0
            ? runs[0].ParagraphIndent ?? paragraphIndent
            : paragraphIndent;
        double current = ResolveLineOffset(currentParagraphIndent, firstVisualLine: true);
        double max = 0D;
        bool atParagraphStart = true;
        foreach (RichTextToken token in CreateRichTextTokens(runs, cancellationToken)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (token.HardBreak) {
                max = Math.Max(max, current);
                currentParagraphIndent = token.Run.ParagraphIndent ?? paragraphIndent;
                current = ResolveLineOffset(currentParagraphIndent, firstVisualLine: true);
                atParagraphStart = true;
                continue;
            }

            if (atParagraphStart && token.Run.ParagraphIndent is { } runIndent) {
                currentParagraphIndent = runIndent;
                current = ResolveLineOffset(currentParagraphIndent, firstVisualLine: true);
            }

            atParagraphStart = false;

            current += Measure(token.Text, token.Run.EffectiveFontSizePoints, token.Run.FontFamily, token.Run.FontStyle, measure);
        }

        return Math.Max(max, current);
    }

    private static double ResolveMaxRichTextFontSize(IReadOnlyList<OfficeRichTextRun> runs) {
        double max = 1D;
        for (int i = 0; i < runs.Count; i++) {
            max = Math.Max(max, NormalizePositive(runs[i].FontSizePoints, 1D));
        }

        return max;
    }

    private static double ResolveMaxEffectiveRichTextFontSize(IReadOnlyList<OfficeRichTextRun> runs) {
        double max = 1D;
        for (int i = 0; i < runs.Count; i++) {
            max = Math.Max(max, NormalizePositive(runs[i].EffectiveFontSizePoints, 1D));
        }

        return max;
    }

    private static IEnumerable<RichTextToken> CreateRichTextTokens(
        IReadOnlyList<OfficeRichTextRun> runs,
        CancellationToken cancellationToken, bool preserveTabs = false, bool keepNoBreakSpaces = false) {
        int sourceOffset = 0;
        bool skipLeadingLineFeed = false;
        for (int i = 0; i < runs.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeRichTextRun run = runs[i];
            string normalized = run.Text;
            cancellationToken.ThrowIfCancellationRequested();
            var word = new StringBuilder();
            int wordStart = sourceOffset, column = 0;
            for (int c = 0; c < normalized.Length; c++) {
                cancellationToken.ThrowIfCancellationRequested();
                char value = normalized[c];
                if (skipLeadingLineFeed && c == 0 && value == '\n') {
                    skipLeadingLineFeed = false;
                    continue;
                }
                skipLeadingLineFeed = false;
                bool consumesNextLineFeed = false;
                if (value == '\r') {
                    if (c + 1 < normalized.Length && normalized[c + 1] == '\n') c++;
                    else if (c + 1 == normalized.Length)
                        consumesNextLineFeed = NextRichTextRunStartsWithLineFeed(runs, i, cancellationToken);
                    skipLeadingLineFeed = consumesNextLineFeed;
                    value = '\n';
                }
                if (value == '\t') {
                    foreach (RichTextToken token in FlushRichTextWord(run, word, wordStart)) yield return token;
                    int spaces = DefaultTabSize - column % DefaultTabSize;
                    if (preserveTabs) yield return RichTextToken.CreateText(run, "\t", false, sourceOffset + c, sourceOffset + c + 1);
                    else for (int space = 0; space < spaces; space++)
                        yield return RichTextToken.CreateText(run, " ", true, sourceOffset + c, sourceOffset + c + 1);
                    column += spaces;
                    continue;
                }
                if (value == '\n') {
                    foreach (RichTextToken token in FlushRichTextWord(run, word, wordStart)) {
                        yield return token;
                    }

                    // A CRLF split by a style boundary is one break with both source characters consumed.
                    yield return RichTextToken.CreateHardBreak(run, sourceOffset + c + 1 + (consumesNextLineFeed ? 1 : 0));
                    column = 0;
                    continue;
                }

                // A word goes on across a no-break space, which is then drawn as a space.
                if (char.IsWhiteSpace(value) && !(keepNoBreakSpaces && value is '\u00A0' or '\u202F')) {
                    foreach (RichTextToken token in FlushRichTextWord(run, word, wordStart)) {
                        yield return token;
                    }

                    yield return RichTextToken.CreateText(run, " ", true, sourceOffset + c, sourceOffset + c + 1);
                    column++;
                    continue;
                }

                if (word.Length == 0) wordStart = sourceOffset + c;
                word.Append(value); column++;
            }

            foreach (RichTextToken token in FlushRichTextWord(run, word, wordStart)) {
                yield return token;
            }
            sourceOffset += normalized.Length;
        }
    }

    private static bool NextRichTextRunStartsWithLineFeed(IReadOnlyList<OfficeRichTextRun> runs, int current,
        CancellationToken cancellationToken) {
        for (int next = current + 1; next < runs.Count; next++) {
            cancellationToken.ThrowIfCancellationRequested();
            string text = runs[next].Text;
            if (text.Length != 0) return text[0] == '\n';
        }
        return false;
    }

    private static IEnumerable<RichTextToken> FlushRichTextWord(OfficeRichTextRun run, StringBuilder word, int start) {
        if (word.Length == 0) {
            yield break;
        }

        yield return RichTextToken.CreateText(run, word.ToString(), false, start, start + word.Length);
        word.Clear();
    }

    private readonly struct RichTextToken {
        private RichTextToken(OfficeRichTextRun run, string text, bool hardBreak, bool isWhitespace, int sourceStart, int sourceEnd) {
            Run = run;
            Text = text;
            HardBreak = hardBreak;
            IsWhitespace = isWhitespace;
            SourceStart = sourceStart; SourceEnd = sourceEnd;
        }

        internal OfficeRichTextRun Run { get; }

        internal string Text { get; }

        internal bool HardBreak { get; }

        internal bool IsWhitespace { get; }
        internal int SourceStart { get; }
        internal int SourceEnd { get; }
        internal bool IsTab => Text == "\t";
        internal bool GeneratedHyphen { get; private init; }
        /// <summary>Whether the rest of the word follows in another token.</summary>
        internal bool EndsInsideWord { get; init; }
        internal IReadOnlyList<RichTextToken>? Parts { get; private init; }

        internal static RichTextToken CreateWord(IReadOnlyList<RichTextToken> parts) {
            var text = new StringBuilder();
            foreach (var part in parts) text.Append(part.Text);
            return new RichTextToken(parts[0].Run, text.ToString(), false, false, parts[0].SourceStart,
                parts[parts.Count - 1].SourceEnd) { Parts = parts };
        }

        internal static RichTextToken CreateText(OfficeRichTextRun run, string text, bool isWhitespace, int sourceStart, int sourceEnd) =>
            new RichTextToken(run, text, false, isWhitespace, sourceStart, sourceEnd);

        internal static RichTextToken CreateGeneratedHyphen(OfficeRichTextRun run, int sourceEnd) =>
            new RichTextToken(run, "-", false, false, sourceEnd, sourceEnd) { GeneratedHyphen = true };

        internal static RichTextToken CreateHardBreak(OfficeRichTextRun run, int sourceEnd) =>
            new RichTextToken(run, string.Empty, true, false, sourceEnd - 1, sourceEnd);
    }

    private sealed partial class RichTextLineBuilder {
        private readonly OfficeRichTextMeasurement _measure;
        private readonly List<OfficeRichTextSegment> _segments = new List<OfficeRichTextSegment>();

        internal RichTextLineBuilder(OfficeRichTextMeasurement measure) {
            _measure = measure;
        }

        internal bool IsEmpty => _segments.Count == 0;

        internal double Width { get; private set; }
        private double? _fittingWidth;
        private List<OfficeTextTabPlacement>? _nativeTabs;
        private bool _generatedHyphen;

        internal double OffsetX { get; private set; }
        internal int SourceTextEnd { get; set; }
        internal double HangingAdvance { get; set; }

        internal void SetOffset(double offsetX) {
            if (IsEmpty) {
                OffsetX = offsetX > 0D && !double.IsNaN(offsetX) && !double.IsInfinity(offsetX) ? offsetX : 0D;
            }
        }

        internal double MeasureWidthAfter(OfficeRichTextRun run, string text) {
            if (_measure.UsesPublisherContext) return ContextCandidate(run, text).Width;
            if (_segments.Count > 0 && CanMerge(_segments[_segments.Count - 1], run)) {
                OfficeRichTextSegment previous = _segments[_segments.Count - 1];
                return Width - previous.Width + _measure.Measure(previous.Text + text, run);
            }
            return Width + _measure.Measure(text, run);
        }

        internal void Add(OfficeRichTextRun run, string text) {
            if (string.IsNullOrEmpty(text)) {
                return;
            }
            _fittingWidth = null;

            if (_measure.UsesPublisherContext) {
                var candidate = ContextCandidate(run, text);
                _segments.Clear(); _segments.AddRange(candidate.Segments);
                Width = candidate.Width; _pendingContext = null;
                return;
            }

            double measured = _measure.Measure(text, run);
            if (_segments.Count > 0 && CanMerge(_segments[_segments.Count - 1], run)) {
                OfficeRichTextSegment previous = _segments[_segments.Count - 1];
                string mergedText = previous.Text + text;
                double mergedWidth = _measure.Measure(mergedText, run);
                measured = mergedWidth - previous.Width;
                _segments[_segments.Count - 1] = CreateSegment(run, mergedText, mergedWidth);
            } else {
                _segments.Add(CreateSegment(run, text, measured));
            }

            Width += measured;
        }

        internal void AddAdvance(OfficeRichTextRun run, double width) {
            _fittingWidth = null;
            _pendingContext = null;
            // A separate empty segment advances every renderer without painting a tab glyph,
            // and prevents kerning or run merging across the tab boundary.
            _segments.Add(new OfficeRichTextSegment(string.Empty, width, run.FontSizePoints, run.Color, false, false, false,
                run.FontFamily, baseline: run.Baseline) { AutomaticPairKerningThreshold = run.AutomaticPairKerningThreshold, LanguageId = run.LanguageId });
            Width += width;
        }

        internal bool AddTabAdvance(OfficeRichTextRun run, double width, OfficeTextTabStop? stop, OfficeTextTabLeaderLayout.Budget budget, bool keepsUnderline, CancellationToken cancellationToken) {
            string? leaderText = stop?.LeaderText;
            OfficeRichTextRun? leaderRun = stop?.LeaderStyle?.Resolve(run, leaderText ?? string.Empty) ?? (stop?.LeaderStyle == null ? run : null);
            OfficeTextTabLeaderLayout.Paint paint = leaderText == null ? default : OfficeTextTabLeaderLayout.Create(leaderText, width, budget.Remaining,
                text => leaderRun == null ? double.NaN : _measure.Measure(text, leaderRun), cancellationToken);
            if (!string.IsNullOrEmpty(paint.Text)) {
                _segments.Add(CreateSegment(leaderRun!, paint.Text!, paint.Width));
                Width += paint.Width; budget.Remaining -= paint.Text!.Length;
            }
            // Retain an explicit tab boundary even when the glyphs fill the gap.
            AddAdvance(run, Math.Max(0, width - paint.Width));
            bool lineLimited = false;
            if (leaderText == null) {
                OfficeTextTabLineLeader? underline = keepsUnderline && stop?.LineLeader == null ? OfficeTextTabLineLeader.ForUnderline(run.UnderlineStyle) : null;
                OfficeTextTabLineLeaderPaint? line = OfficeTextTabLineLeaderLayout.Create(underline ?? stop?.LineLeader,
                    width, run.EffectiveFontSizePoints, underline == null ? run.Color : run.DecorationColor ?? run.Color, budget, cancellationToken, out lineLimited);
                if (line != null) line.IsUnderline = underline != null;
                _segments[_segments.Count - 1].TabLinePaint = line;
            }
            return paint.Limited || lineLimited;
        }

        internal void AddGeneratedHyphen(OfficeRichTextRun run) { Add(run, "-"); _generatedHyphen = true; }

        internal void RetainNativeTab(int sourceEnd, double advance, int stopIndex) {
            if (_measure.UsesPublisherContext) (_nativeTabs ??= new List<OfficeTextTabPlacement>())
                .Add(new OfficeTextTabPlacement(sourceEnd, advance, stopIndex));
        }

        internal OfficeRichTextLine ToLine() {
            var line = new OfficeRichTextLine(new List<OfficeRichTextSegment>(_segments), offsetX: OffsetX) {
                SourceTextEnd = SourceTextEnd, EndsWithGeneratedHyphen = _generatedHyphen, HangingAdvance = HangingAdvance
            };
            if (_fittingWidth.HasValue) line.FittingBounds = (OffsetX, OffsetX + _fittingWidth.Value);
            if (_nativeTabs != null) line.NativeTabs = new List<OfficeTextTabPlacement>(_nativeTabs).AsReadOnly();
            if (_measure.UsesPublisherContext) line.RenderTokens = OfficeTextBlockRenderer.CreateRichTextRenderTokens(line, _measure);
            return line;
        }

        internal void Clear() {
            _fittingWidth = null;
            HangingAdvance = 0D;
            _generatedHyphen = false;
            _nativeTabs?.Clear();
            _pendingContext = null;
            _segments.Clear();
            Width = 0D;
        }

        internal static bool CanMerge(OfficeRichTextSegment segment, OfficeRichTextRun run) =>
            segment.Text.Length > 0 && segment.LinkUri == run.LinkUri &&
            segment.LinkDestinationName == run.LinkDestinationName &&
            segment.LanguageId == run.LanguageId &&
            segment.AutomaticPairKerningThreshold == run.AutomaticPairKerningThreshold &&
            segment.FontSize == run.FontSizePoints &&
            segment.Color.Equals(run.Color) &&
            segment.Bold == run.Bold &&
            segment.Italic == run.Italic &&
            segment.Underline == run.Underline &&
            segment.Strikethrough == run.Strikethrough &&
            segment.UnderlineStyle == run.UnderlineStyle &&
            segment.StrikethroughStyle == run.StrikethroughStyle &&
            segment.Baseline == run.Baseline &&
            Nullable.Equals(segment.BackgroundColor, run.BackgroundColor) &&
            (segment.DecorationColor ?? segment.Color).Equals(run.DecorationColor ?? run.Color) &&
            string.Equals(segment.FontFamily, run.FontFamily, StringComparison.Ordinal);

        internal static OfficeRichTextSegment CreateSegment(OfficeRichTextRun run, string text, double width) =>
            new OfficeRichTextSegment(text, width, run.FontSizePoints, run.Color, run.Bold, run.Italic, run.Underline, run.FontFamily, run.Strikethrough, run.BackgroundColor, run.UnderlineStyle, run.StrikethroughStyle, run.Baseline) { AutomaticPairKerningThreshold = run.AutomaticPairKerningThreshold, LanguageId = run.LanguageId, LinkUri = run.LinkUri, LinkDestinationName = run.LinkDestinationName, DecorationColor = run.DecorationColor };
    }
}
