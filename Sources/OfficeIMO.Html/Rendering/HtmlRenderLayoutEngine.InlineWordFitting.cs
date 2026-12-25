using System.Text;
using System.Globalization;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>
    /// Maps real text adjacency across styled runs without changing their shaping,
    /// logical offsets, or inline-box ownership. Only the next word is previewed.
    /// </summary>
    private InlineWordFitting CreateInlineWordFitting(IReadOnlyList<HtmlInlineRun> runs,
        HtmlRenderBoxStyle paragraphStyle, Func<HtmlInlineRun, HtmlRenderBoxStyle>? styleSelector = null,
        List<InlineLine>? lines = null) =>
        new(this, runs, paragraphStyle, styleSelector, lines);

    private void ChargeInlineWordSourceMapping(IReadOnlyList<HtmlInlineRun> runs) {
        for (int index = 0; index < runs.Count; index++) {
            CheckCancellation();
            ChargeLayoutOperations(1L + (runs[index].Text.Length + 31L) / 32L, "inline word source mapping");
        }
    }

    private InlineWordMap BuildInlineWordFitting(IReadOnlyList<HtmlInlineRun> runs,
        HtmlRenderBoxStyle paragraphStyle, Func<HtmlInlineRun, HtmlRenderBoxStyle>? styleSelector = null) {
        bool singleRun = runs.Count == 1;
        StringBuilder? source = singleRun ? null : new StringBuilder();
        List<InlineWordSourceRun>? mapped = singleRun ? null : new List<InlineWordSourceRun>();
        List<int>? explicitBoundaries = singleRun ? null : new List<int> { 0 };
        HashSet<object>? wordBreakElements = singleRun ? null : new HashSet<object>();
        string? text = null;
        InlineWordSourceRun[]? singleSource = null;
        bool[]? breaks = null;
        foreach (HtmlInlineRun run in runs) {
            CheckCancellation();
            if (run.IsBidiBoundary) continue;
            bool wordBreak = run.OwnerElement?.LocalName == "wbr"
                && !paragraphStyle.PreventTextWrapping && !run.Style.PreventTextWrapping
                && (wordBreakElements ??= new HashSet<object>()).Add(run.OwnerElement);
            bool suppressedBreak = run.IsSuppressedWhitespaceBreak
                && !paragraphStyle.PreventTextWrapping && !run.Style.PreventTextWrapping;
            bool insertsBoundary = wordBreak || suppressedBreak || run.AtomicBlock != null && !run.IsFlowMarker || run.IsBlockInterruption;
            if (singleRun && run.Text.Length > 0 && !insertsBoundary && !run.EndsFirstLine) {
                text = run.Text;
                singleSource = new[] { new InlineWordSourceRun(run, 0) };
                breaks = new bool[text.Length + 1];
                breaks[0] = true;
                for (int offset = 0; offset < text.Length; offset++) {
                    if ((offset & 1023) == 0) CheckCancellation();
                    char value = text[offset];
                    if (IsCollapsibleCssWhitespace(value) || value == '\u2028')
                        breaks[offset] = breaks[offset + 1] = true;
                }
                continue;
            }
            source ??= new StringBuilder();
            mapped ??= new List<InlineWordSourceRun>();
            explicitBoundaries ??= new List<int> { 0 };
            if (insertsBoundary) {
                explicitBoundaries.Add(source.Length);
                source.Append('\u2028');
                explicitBoundaries.Add(source.Length);
            }
            if (run.Text.Length == 0) {
                if (run.InlineEdgeBoundary != null) mapped.Add(new InlineWordSourceRun(run, source.Length));
                continue;
            }
            mapped.Add(new InlineWordSourceRun(run, source.Length));
            for (int offset = 0; offset < run.Text.Length; offset++) {
                if ((offset & 1023) == 0) CheckCancellation();
                char value = run.Text[offset];
                if (IsCollapsibleCssWhitespace(value) || value == '\u2028') {
                    explicitBoundaries.Add(source.Length);
                    explicitBoundaries.Add(source.Length + 1);
                }
                source.Append(value);
            }
            if (run.EndsFirstLine) {
                explicitBoundaries.Add(source.Length);
                source.Append('\u2028');
                explicitBoundaries.Add(source.Length);
            }
        }

        text ??= source!.ToString();
        breaks ??= new bool[text.Length + 1];
        if (explicitBoundaries != null) foreach (int point in explicitBoundaries) breaks[point] = true;
        breaks[text.Length] = true;
        IReadOnlyList<int> preferred = GetHtmlPreferredBreakPositions(text, allowCjkBreaks: true);
        InlineWordSourceRun[] textRuns = singleSource ?? mapped!.Where(item => item.Run.Text.Length > 0).ToArray();
        HashSet<int>? nonCjk = textRuns.Any(item => item.Run.Style.WordBreak == "keep-all")
            ? new HashSet<int>(GetHtmlPreferredBreakPositions(text, allowCjkBreaks: false)) : null;
        int owner = 0;
        foreach (int point in preferred) {
            while (owner + 1 < textRuns.Length && textRuns[owner + 1].Start <= point) owner++;
            if (textRuns.Length == 0 || textRuns[owner].Run.Style.WordBreak != "keep-all"
                || nonCjk!.Contains(point)) breaks[point] = true;
        }
        CheckCancellation();
        return new InlineWordMap(this, text, singleSource ?? mapped!.ToArray(), breaks, paragraphStyle.PreventTextWrapping, styleSelector);
    }

    private sealed class InlineWordFitting {
        private readonly HtmlRenderLayoutEngine _engine;
        private readonly IReadOnlyList<HtmlInlineRun> _runs;
        private readonly HtmlRenderBoxStyle _paragraphStyle;
        private readonly Func<HtmlInlineRun, HtmlRenderBoxStyle>? _styleSelector;
        private readonly List<InlineLine>? _lines;
        private bool _charged;
        private InlineWordMap? _map;

        internal InlineWordFitting(HtmlRenderLayoutEngine engine, IReadOnlyList<HtmlInlineRun> runs, HtmlRenderBoxStyle paragraphStyle,
            Func<HtmlInlineRun, HtmlRenderBoxStyle>? styleSelector, List<InlineLine>? lines) {
            _engine = engine;
            _runs = runs;
            _paragraphStyle = paragraphStyle;
            _styleSelector = styleSelector;
            _lines = lines;
        }

        private InlineWordMap Map {
            get {
                if (_map != null) return _map;
                ChargeSourceMapping();
                return _map = _engine.BuildInlineWordFitting(_runs, _paragraphStyle, _styleSelector);
            }
        }

        private void ChargeSourceMapping() {
            if (_charged) return;
            _charged = true;
            _engine.ChargeInlineWordSourceMapping(_runs);
        }

        // The start of a sole run is always a boundary and nothing follows its end, so a paragraph or table
        // cell that holds one word needs no map of its breaks. The work limit still counts its source.
        private bool IsSoleRun(HtmlInlineRun run) {
            if (_map != null || _runs.Count != 1 || !ReferenceEquals(run, _runs[0]) || run.Text.Length == 0 || run.EndsFirstLine) return false;
            ChargeSourceMapping();
            return true;
        }

        internal UnicodeCategory? GetPrecedingCategory(HtmlInlineRun run, int sourceOffset) =>
            Map.GetPrecedingCategory(run, sourceOffset);
        internal bool CanBreakBefore(HtmlInlineRun run, int sourceOffset) =>
            sourceOffset == 0 && IsSoleRun(run) || Map.CanBreakBefore(run, sourceOffset);
        internal bool HasBreakInside(HtmlInlineRun run, int sourceStart, int sourceEnd) => Map.HasBreakInside(run, sourceStart, sourceEnd);
        internal double PreviewWithContinuation(InlineLine line, HtmlInlineRun run, int sourceEnd,
            double contentWidth, bool completesToken = true) =>
            sourceEnd == run.Text.Length && IsSoleRun(run)
                ? line.PreviewAdvance(run, contentWidth, completesToken)
                : Map.PreviewWithContinuation(line, run, sourceEnd, contentWidth, completesToken, _lines);
    }

    private sealed class InlineWordMap {
        private readonly HtmlRenderLayoutEngine _owner;
        private readonly string _source;
        private readonly InlineWordSourceRun[] _runs;
        private readonly Dictionary<HtmlInlineRun, int>? _indices;
        private readonly int[] _previousBreak;
        private readonly int[] _nextBreak;
        private readonly Func<HtmlInlineRun, HtmlRenderBoxStyle>? _styleSelector;
        private readonly bool _preventWrapping;
        private Dictionary<(int Run, int Offset), InlineWordPreview[]>? _continuations;
        private Dictionary<(HtmlInlineRun Run, int End), int[]>? _hyphenationBreaks;

        internal InlineWordMap(HtmlRenderLayoutEngine owner, string source, InlineWordSourceRun[] runs,
            bool[] breaks, bool preventWrapping, Func<HtmlInlineRun, HtmlRenderBoxStyle>? styleSelector) {
            _owner = owner;
            _source = source;
            _runs = runs;
            _styleSelector = styleSelector;
            _preventWrapping = preventWrapping;
            if (runs.Length != 1) {
                _indices = new Dictionary<HtmlInlineRun, int>();
                for (int index = 0; index < runs.Length; index++) _indices.Add(runs[index].Run, index);
            }
            _previousBreak = new int[breaks.Length];
            _nextBreak = new int[breaks.Length];
            int previous = 0, next = breaks.Length - 1;
            for (int index = 0; index < breaks.Length; index++) {
                if ((index & 1023) == 0) owner.CheckCancellation();
                if (breaks[index]) previous = index;
                _previousBreak[index] = previous;
                int reverse = breaks.Length - index - 1;
                if (breaks[reverse]) next = reverse;
                _nextBreak[reverse] = next;
            }
        }

        // Only a sole mapped source omits the dictionary; zero and multiple sources retain it.
        private bool TryGetSourceRunIndex(HtmlInlineRun run, out int index) {
            if (_indices != null) return _indices.TryGetValue(run, out index);
            index = 0;
            return ReferenceEquals(run, _runs[0].Run);
        }

        internal UnicodeCategory? GetPrecedingCategory(HtmlInlineRun run, int sourceOffset) =>
            TryGetSourceRunIndex(run, out int index) ? GetPrecedingTextCategory(_source, _runs[index].Start + sourceOffset) : null;

        internal bool CanBreakBefore(HtmlInlineRun run, int sourceOffset) =>
            !TryGetSourceRunIndex(run, out int index)
            || _previousBreak[_runs[index].Start + sourceOffset] == _runs[index].Start + sourceOffset;

        internal bool HasBreakInside(HtmlInlineRun run, int sourceStart, int sourceEnd) =>
            sourceEnd > sourceStart && TryGetSourceRunIndex(run, out int index)
            && _previousBreak[_runs[index].Start + sourceEnd - 1] > _runs[index].Start + sourceStart;

        // Shaping uses the same authored boundaries and Unicode opportunities as
        // fitting. Source ownership is retained; identical text in another word
        // is a different range, rather than a cache key for contextual glyphs.
        internal IEnumerable<InlineWordSlice[]> CrossRunWords() {
            int firstRun = 0;
            for (int start = 0; start < _source.Length;) {
                _owner.CheckCancellation();
                int end = _nextBreak[start + 1];
                while (firstRun < _runs.Length && _runs[firstRun].End <= start) firstRun++;
                var pieces = new List<InlineWordSlice>();
                for (int index = firstRun; index < _runs.Length && _runs[index].Start < end; index++) {
                    _owner.CheckCancellation();
                    _owner.ChargeLayoutOperation("inline shaping source range");
                    InlineWordSourceRun source = _runs[index];
                    int from = Math.Max(start, source.Start) - source.Start;
                    int length = Math.Min(end, source.End) - source.Start - from;
                    if (length > 0) pieces.Add(new InlineWordSlice(source.Run, from, length));
                    else if (source.Run.InlineEdgeBoundary != null)
                        pieces.Add(new InlineWordSlice(source.Run, 0, 0));
                }
                if (pieces.Count(static piece => piece.Length > 0) > 1) yield return pieces.ToArray();
                start = end;
            }
        }

        /// <summary>Previews a source-mapped tail without consuming scopes or altering future runs.</summary>
        internal double PreviewWithContinuation(InlineLine line, HtmlInlineRun run, int sourceEnd,
            double contentWidth, bool completesToken, List<InlineLine>? lines) {
            if (!TryGetSourceRunIndex(run, out int runIndex)) return line.PreviewAdvance(run, contentWidth, completesToken);
            int offset = _runs[runIndex].Start + sourceEnd;
            int end = _nextBreak[offset];
            // A token that ends at a break inside its own run, or that ends the last run, continues nowhere.
            if (sourceEnd < run.Text.Length ? end == offset : runIndex + 1 == _runs.Length) {
                if (sourceEnd < run.Text.Length) {
                    _owner.CheckCancellation();
                    _owner.ChargeLayoutOperation("inline word continuation");
                }
                return line.PreviewAdvance(run, contentWidth, completesToken);
            }
            _continuations ??= new Dictionary<(int Run, int Offset), InlineWordPreview[]>();
            var key = (runIndex, offset);
            if (!_continuations.TryGetValue(key, out InlineWordPreview[]? pieces)) {
                var tail = new List<InlineWordPreview>();
                int first = sourceEnd < run.Text.Length ? runIndex : runIndex + 1;
                for (int index = first; index < _runs.Length && _runs[index].Start <= end; index++) {
                    _owner.CheckCancellation();
                    _owner.ChargeLayoutOperation("inline word continuation");
                    InlineWordSourceRun source = _runs[index];
                    if (source.Run.InlineEdgeBoundary != null) {
                        tail.Add(new InlineWordPreview(source.Run, 0D, true, Array.Empty<double>()));
                        continue;
                    }
                    int from = Math.Max(offset, source.Start) - source.Start;
                    int to = Math.Min(end, source.End) - source.Start;
                    if (to <= from) continue;
                    string value = source.Run.Text.Substring(from, to - from).Replace("\u00AD", string.Empty);
                    if (to == source.Run.Text.Length && source.Run.EndsFirstLine) value += source.Run.FirstLineHyphen;
                    HtmlRenderBoxStyle style = _styleSelector?.Invoke(source.Run) ?? source.Run.Style;
                    double width = _owner.MeasureInlineText(value, style, source.Run);
                    var hyphenatedWidths = new List<double>();
                    // The current token has already attempted its own hyphenation. Only
                    // later runs will reach the normal hyphenation path after this preview.
                    if (index != runIndex) {
                        foreach (int point in GetHyphenationBreaks(source.Run, to)) {
                            if (point <= from || point >= to) continue;
                            _owner.CheckCancellation();
                            _owner.ChargeLayoutOperations(1L + (point - from + 31L) / 32L, "inline word hyphenation preview");
                            string prefix = source.Run.Text.Substring(from, point - from).Replace("\u00AD", string.Empty);
                            hyphenatedWidths.Add(_owner.MeasureInlineText(prefix + source.Run.Style.HyphenateCharacter, style));
                        }
                    }
                    tail.Add(new InlineWordPreview(source.Run, width, to == source.Run.Text.Length, hyphenatedWidths.ToArray()));
                }
                pieces = tail.ToArray();
                _continuations.Add(key, pieces);
            }
            if (pieces.Length == 0) return line.PreviewAdvance(run, contentWidth, completesToken);
            int hyphenatedLines = lines != null && pieces.Any(static piece => piece.HyphenatedWidths.Count > 0)
                ? CountConsecutiveHyphenatedLines(lines) : 0;
            return line.PreviewWordAdvance(run, contentWidth, completesToken, pieces, hyphenatedLines);
        }

        /// <summary>Uses the same prepared token and authored character limits as actual line breaking.</summary>
        private IReadOnlyList<int> GetHyphenationBreaks(HtmlInlineRun run, int sourceEnd) {
            var key = (run, sourceEnd);
            _hyphenationBreaks ??= new Dictionary<(HtmlInlineRun Run, int End), int[]>();
            if (_hyphenationBreaks.TryGetValue(key, out int[]? cached)) return cached;
            var points = new List<int>();
            if (!_preventWrapping && !run.Style.PreventTextWrapping && run.Style.Hyphens != "none"
                && run.Style.WordBreak != "break-all") {
                int sourceOffset = 0, logicalOffset = 0;
                foreach (string token in Tokenize(run.Text, run.Style.PreserveWhitespace, run.Style.BreakSpaces)) {
                    if (sourceOffset >= sourceEnd) break;
                    _owner.CheckCancellation();
                    _owner.ChargeLayoutOperations(1L + (token.Length + 31L) / 32L, "inline word hyphenation mapping");
                    int sourceStart = sourceOffset;
                    sourceOffset += run.Style.PreserveWhitespace && token == "\n" && run.Text[sourceOffset] == '\r'
                        && sourceOffset + 1 < run.Text.Length && run.Text[sourceOffset + 1] == '\n' ? 2 : token.Length;
                    string logicalToken = SliceLogicalToken(run, token, ref logicalOffset);
                    if (IsWhitespaceToken(token)) continue;
                    HyphenationToken prepared = run.PreparedHyphenation.HasValue
                        ? run.PreparedHyphenation.Value.SliceSource(logicalOffset - token.Length, logicalToken.Length)
                        : _owner.PrepareHyphenationToken(token, logicalToken, run.Style, reportUnsupportedLanguage: false);
                    if (prepared.PaintText.Length != prepared.LogicalText.Length) continue;
                    foreach (int point in prepared.PrimaryBreaks.Concat(prepared.SecondaryBreaks)) {
                        int boundary = point < prepared.SourceBoundaries.Count ? prepared.SourceBoundaries[point] : point;
                        points.Add(sourceStart + boundary);
                    }
                }
            }
            cached = points.Distinct().OrderBy(point => point).ToArray();
            _hyphenationBreaks.Add(key, cached);
            return cached;
        }
    }

    private sealed class InlineWordSourceRun {
        internal InlineWordSourceRun(HtmlInlineRun run, int start) { Run = run; Start = start; }
        internal HtmlInlineRun Run { get; }
        internal int Start { get; }
        internal int End => Start + Run.Text.Length;
    }

    private readonly struct InlineWordPreview {
        internal InlineWordPreview(HtmlInlineRun run, double width, bool endsRun, IReadOnlyList<double> hyphenatedWidths) {
            Run = run; Width = width; EndsRun = endsRun; HyphenatedWidths = hyphenatedWidths;
        }
        internal HtmlInlineRun Run { get; }
        internal double Width { get; }
        internal bool EndsRun { get; }
        internal IReadOnlyList<double> HyphenatedWidths { get; }
    }

    private readonly struct InlineWordSlice {
        internal InlineWordSlice(HtmlInlineRun run, int offset, int length) {
            Run = run; Offset = offset; Length = length;
        }
        internal HtmlInlineRun Run { get; }
        internal int Offset { get; }
        internal int Length { get; }
    }

    private sealed partial class InlineLine {
        /// <summary>Extends the canonical advance preview; live scopes and their first/last content remain untouched.</summary>
        internal double PreviewWordAdvance(HtmlInlineRun run, double contentWidth, bool completesToken,
            IReadOnlyList<InlineWordPreview> continuation, int consecutiveHyphenatedLines) {
            var preview = new InlineAdvancePreview(this);
            preview.AddContent(run, contentWidth);
            double hyphenated = double.PositiveInfinity;
            HtmlInlineRun lastRun = run;
            bool completesLastRun = completesToken && run.InlineTokenEndsRun;
            foreach (InlineWordPreview piece in continuation) {
                if (piece.Run.InlineEdgeBoundary is { } boundary) {
                    if (!boundary.Opening) preview.CloseScope(piece.Run);
                } else {
                    if (!piece.Run.Style.HyphenateLimitLines.HasValue
                        || consecutiveHyphenatedLines < piece.Run.Style.HyphenateLimitLines.Value) {
                        foreach (double width in piece.HyphenatedWidths)
                            hyphenated = Math.Min(hyphenated, preview.PreviewContent(piece.Run, width));
                    }
                    preview.AddContent(piece.Run, piece.Width);
                }
                lastRun = piece.Run;
                completesLastRun = piece.EndsRun;
            }
            return Math.Min(hyphenated, preview.Width + (completesLastRun ? lastRun.InlineClosingAdvance : 0D));
        }
    }
}
