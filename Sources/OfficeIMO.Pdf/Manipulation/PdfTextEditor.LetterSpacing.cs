namespace OfficeIMO.Pdf;

internal static partial class PdfTextEditor {
    // In font sizes. A wider gap belongs to columns rather than to letter spacing.
    private const double MaximumLetterGap = 1.2D;

    /// <summary>True when a line holds letter-spaced words, which text built from logical blocks shows as separate letters.</summary>
    internal static bool HasLetterSpacedWords(IReadOnlyList<PdfTextSpan> spans) =>
        BuildSearchLines(spans).Any(static line => new TextSearchUnit(line.Spans).HasLetterSpacedWords);

    /// <summary>
    /// Block candidates for letter-spaced matches. The glyph text keeps repeated spaces, so its letters have measured
    /// positions. A match without them is marked with everything its source text covers rather than an estimated part.
    /// </summary>
    internal static IReadOnlyList<PdfRedactionBlockCandidate> FindLetterSpacedBlockCandidates(byte[] pdf, string literal, bool matchCase, int[] pages,
        PdfLoadOptions? readOptions, PdfRedactionSearchWorkBudget budget, CancellationToken cancellationToken) {
        var candidates = new List<PdfRedactionBlockCandidate>();
        Dictionary<int, TextSearchHit[]> logical = ByPage(FindHits(pdf, literal, SpacedTextOptions(matchCase, pages), readOptions, budget, cancellationToken: cancellationToken));
        Dictionary<int, TextSearchHit[]> glyphs = ByPage(FindGlyphHits(pdf, literal, null, matchCase, pages, readOptions, budget, cancellationToken));
        foreach (int pageNumber in logical.Keys.Union(glyphs.Keys).OrderBy(static page => page)) {
            TextSearchHit[] read = logical.TryGetValue(pageNumber, out TextSearchHit[]? found) ? found : Array.Empty<TextSearchHit>();
            TextSearchHit[] measured = glyphs.TryGetValue(pageNumber, out found) ? found : Array.Empty<TextSearchHit>();
            foreach (TextSearchHit hit in measured.Length >= read.Length ? measured : measured.Concat(read)) {
                foreach (PdfTextSpan[] line in hit.Lines) {
                    TextSourceSegment[] segments = hit.Segments.Where(segment => line.Contains(segment.Span)).ToArray();
                    PdfTextSpanBounds[] bounds = segments.Select(static segment => {
                        if (!PdfTextAdvanceProjection.TryGetResolvedBoundaries(segment.Span, out _)) return PdfTextSpanGeometry.GetRedactionBounds(segment.Span);
                        SpanBounds slice = SliceBounds(segment.Span, segment.Start, segment.Length);
                        return new PdfTextSpanBounds(slice.X, slice.Y, slice.X + slice.Width, slice.Y + slice.Height);
                    }).ToArray();
                    candidates.Add(new PdfRedactionBlockCandidate(pageNumber, new PdfTextSpanBounds(bounds.Min(static value => value.Left), bounds.Min(static value => value.Bottom),
                        bounds.Max(static value => value.Right), bounds.Max(static value => value.Top)), "literal:" + literal, line));
                }
            }
        }
        return candidates;

        static Dictionary<int, TextSearchHit[]> ByPage(IReadOnlyList<TextSearchHit> hits) =>
            hits.Where(static hit => hit.IsLetterSpaced).GroupBy(static hit => hit.PageNumber)
                .ToDictionary(static group => group.Key, static group => group.ToArray());
    }

    /// <summary>
    /// Searches the glyph text, which includes clipped text. A page with text that has no readable mapping is searched
    /// in its logical text instead, so letter spacing alone doesn't make it fail.
    /// </summary>
    private static IReadOnlyList<TextSearchHit> FindGlyphHits(byte[] pdf, string text, Func<TextSearchUnit, IEnumerable<TextSearchRange>>? findRanges,
        bool matchCase, int[] pages, PdfLoadOptions? readOptions, PdfRedactionSearchWorkBudget budget, CancellationToken cancellationToken) {
        try {
            return FindHits(pdf, text, SpacedTextOptions(matchCase, pages), readOptions, budget, findRanges, includeUnsafeSpans: true, cancellationToken: cancellationToken);
        } catch (PdfUnsupportedTextMappingException) {
            if (pages.Length > 1) return pages.SelectMany(page => FindGlyphHits(pdf, text, findRanges, matchCase, new[] { page }, readOptions, budget, cancellationToken)).ToArray();
            return FindHits(pdf, text, SpacedTextOptions(matchCase, pages), readOptions, budget, findRanges, cancellationToken: cancellationToken);
        }
    }

    private static PdfTextSearchOptions SpacedTextOptions(bool matchCase, int[] pages) =>
        new() { MatchCase = matchCase, IncludeTextRenderingMode3 = true, PageSelector = OfficePageSelector.From(pages) };

    /// <summary>
    /// Regular expressions and entity searches read a letter-spaced word as separate letters. This names the pages where
    /// they would have matched the joined word, so the text isn't left in the file without notice.
    /// </summary>
    internal static IEnumerable<PdfDiagnosticFinding> FindMissedLetterSpacing(byte[] pdf, PdfReadDocument document, PdfRedactionSearchOptions search,
        System.Text.RegularExpressions.Regex[] expressions, PdfLoadOptions? readOptions, PdfRedactionSearchWorkBudget budget) {
        if (expressions.Length == 0 && search.EntitySearch is null) return Array.Empty<PdfDiagnosticFinding>();
        int[] pages = Enumerable.Range(1, document.Pages.Count)
            .Where(page => search.SearchedPages.Count == 0 || search.SearchedPages.Contains(page)).ToArray();
        int[] spacedPages = pages.Where(page => HasLetterSpacedWords(document.Pages[page - 1].GetTextSpans(search.CancellationToken))).ToArray();
        var hits = new List<TextSearchHit>();
        if (spacedPages.Length > 0) hits.AddRange(FindGlyphHits(pdf, string.Empty, FindMissed, matchCase: false, spacedPages, readOptions, budget, search.CancellationToken));
        // Hidden layers are searched on their own, so their text cannot interleave with the visible lines.
        if (HasOptionalContent(pdf, readOptions, search.CancellationToken)) {
            hits.AddRange(FindHits(pdf, string.Empty, SpacedTextOptions(matchCase: false, pages), readOptions, budget, FindMissed, includeUnsafeSpans: true,
                hiddenOptionalContentOnly: true, cancellationToken: search.CancellationToken));
        }
        return hits.Select(static hit => hit.PageNumber).Distinct().OrderBy(static page => page)
            .Select(static page => new PdfDiagnosticFinding(OfficeDiagnosticSeverity.Warning, "redaction-search-letter-spaced-text",
                "This page has a letter-spaced word that a regular expression or entity search would match if its letters were joined. " +
                "It isn't included. Search for the word as literal text, or draw the area by hand.", pageNumber: page)).ToArray();

        IEnumerable<TextSearchRange> FindMissed(TextSearchUnit unit) => unit.FindMissedLetterSpacing(Match).Take(1);

        IEnumerable<(int Start, int Length)> Match(string text) {
            foreach (System.Text.RegularExpressions.Regex expression in expressions) {
                foreach (System.Text.RegularExpressions.Match match in budget.Matches(expression, text)) yield return (match.Index, match.Length);
            }
            if (search.EntitySearch is null) yield break;
            budget.Charge(text.Length);
            foreach (var match in search.EntitySearch.Find(text, search.CancellationToken)) yield return (match.Start, match.Length);
        }
    }

    private sealed partial class TextSearchUnit {
        // Two neighbouring single letters are too common in ordinary text and narrow columns to read as a word.
        private const int MinimumSpacedCharacters = 3;
        // Shorter runs count only when they fill the line: "let a b c be" isn't a letter-spaced word.
        private const int MinimumInlineSpacedCharacters = 4;
        private const double MinimumLetterGap = 0.08D;
        private LetterSpacing? _letterSpacing;

        internal bool HasLetterSpacedWords => GetLetterSpacing().HasWords;

        /// <summary>Ranges that match only when letter-spaced words are joined, and that hold a character no match in the text as read covers.</summary>
        internal IEnumerable<TextSearchRange> FindMissedLetterSpacing(Func<string, IEnumerable<(int Start, int Length)>> find) {
            LetterSpacing spacing = GetLetterSpacing();
            if (!spacing.HasWords) yield break;
            var covered = new bool[Text.Length];
            foreach ((int start, int length) in find(Text)) {
                for (int index = start; index < start + length; index++) covered[index] = true;
            }
            PdfNormalizedSearchText closed = PdfNormalizedSearchText.Create(Text, _lineBreakCounts, removeLineEndHyphens: false, out _, spacing.IgnoredWhitespace);
            foreach ((int start, int length) in find(closed.Text)) {
                if (length == 0) continue;
                int sourceStart = closed.GetSourceStart(start), sourceEnd = closed.GetSourceEnd(start + length - 1);
                if (!spacing.Accepts(sourceStart, sourceEnd)) continue;
                for (int index = sourceStart; index < sourceEnd; index++) {
                    if (covered[index] || char.IsWhiteSpace(Text[index])) continue;
                    yield return new TextSearchRange(sourceStart, sourceEnd - sourceStart, closed.Text.Substring(start, length), isLetterSpaced: true);
                    break;
                }
            }
        }

        private LetterSpacing GetLetterSpacing() => _letterSpacing ??= FindLetterSpacing();

        /// <summary>
        /// Finds words drawn as single characters with an even gap between them. The gap is measured on the page, so a wider
        /// gap still separates words, and a gap wider than letter spacing, such as one between columns, joins nothing.
        /// </summary>
        private LetterSpacing FindLetterSpacing() {
            var result = new LetterSpacing(Text);
            if (!MayHaveLetterSpacing()) return result;
            List<SpacedCharacter> characters = ReadCharacters();
            var gaps = new LetterGap[characters.Count];
            for (int index = 0; index + 1 < characters.Count; index++)
                gaps[index] = MeasureGap(characters[index], characters[index + 1]);
            int first = 0;
            while (first < characters.Count) {
                int last = first;
                if (IsSeparate(first)) {
                    while (last + 1 < characters.Count && gaps[last].Kind == LetterGapKind.Spaced && IsSeparate(last + 1)) last++;
                    int count = last - first + 1;
                    bool fillsLine = (first == 0 || gaps[first - 1].Kind == LetterGapKind.LineBreak) &&
                        (last == characters.Count - 1 || gaps[last].Kind == LetterGapKind.LineBreak);
                    if (count >= (fillsLine ? MinimumSpacedCharacters : MinimumInlineSpacedCharacters))
                        AddWords(result, characters, gaps, first, last);
                }
                first = last + 1;
            }
            return result;

            // Punctuation may touch the last letter, as in "S E C R E T,".
            bool IsSeparate(int index) =>
                (index == 0 || gaps[index - 1].Kind != LetterGapKind.Touching || !characters[index - 1].IsLetterOrDigit) &&
                (index == characters.Count - 1 || gaps[index].Kind != LetterGapKind.Touching || !characters[index + 1].IsLetterOrDigit);
        }

        private bool MayHaveLetterSpacing() {
            int separate = 0;
            int index = 0;
            while (index < Text.Length) {
                if (char.IsWhiteSpace(Text[index])) { index++; continue; }
                int end = GetCharacterEnd(index);
                bool startsPiece = index == 0 || !SharesSpan(index - 1, index);
                bool endsPiece = end == Text.Length || !SharesSpan(end - 1, end) || !char.IsLetterOrDigit(Text, end);
                separate = startsPiece && endsPiece ? separate + 1 : 0;
                if (separate >= MinimumSpacedCharacters) return true;
                index = end;
            }
            return false;

            bool SharesSpan(int left, int right) => !char.IsWhiteSpace(Text[left]) && !char.IsWhiteSpace(Text[right]) &&
                ReferenceEquals(_sources[left]?.Span, _sources[right]?.Span);
        }

        private int GetCharacterEnd(int index) {
            int end = index + (char.IsHighSurrogate(Text[index]) && index + 1 < Text.Length && char.IsLowSurrogate(Text[index + 1]) ? 2 : 1);
            while (end < Text.Length && char.GetUnicodeCategory(Text, end) is System.Globalization.UnicodeCategory.NonSpacingMark or
                System.Globalization.UnicodeCategory.SpacingCombiningMark or System.Globalization.UnicodeCategory.EnclosingMark) end++;
            return end;
        }

        private List<SpacedCharacter> ReadCharacters() {
            var characters = new List<SpacedCharacter>();
            PdfTextSpan? measured = null;
            double[]? boundaries = null;
            double origin = 0D;
            for (int index = 0; index < Text.Length;) {
                if (char.IsWhiteSpace(Text[index]) || !_sources[index].HasValue) { index++; continue; }
                int end = GetCharacterEnd(index);
                TextCharacterSource source = _sources[index]!.Value;
                PdfTextSpan span = source.Span;
                if (!ReferenceEquals(span, measured)) {
                    measured = span;
                    origin = BaselinePosition(span);
                    boundaries = PdfTextAdvanceProjection.TryGetResolvedBoundaries(span, out double[] resolved) ? resolved : EstimateBoundaries(span);
                }
                double start = double.NaN, finish = double.NaN;
                if (boundaries != null) {
                    int spanEnd = Math.Min(boundaries.Length - 1, source.CharacterIndex + end - index);
                    double from = origin + boundaries[source.CharacterIndex], to = origin + boundaries[spanEnd];
                    start = Math.Min(from, to);
                    finish = Math.Max(from, to);
                }
                characters.Add(new SpacedCharacter(index, end, start, finish, EffectiveFontSize(span), char.IsLetterOrDigit(Text, index)));
                index = end;
            }
            return characters;
        }

        // Text whose repeated spaces were collapsed has no measured characters, but its source text still shows which gaps are wider.
        private static double[]? EstimateBoundaries(PdfTextSpan span) {
            string authored = TrimAuthoredEdgeWhitespace(span.RestampText);
            int[]? positions = TryBuildAuthoredBoundaryMap(span.Text, authored);
            if (positions is null) return span.Text.Length == 1 ? new[] { 0D, Math.Abs(span.Advance) } : null;
            double advance = Math.Abs(span.Advance) / Math.Max(1, authored.Length);
            return positions.Select(position => position * advance).ToArray();
        }

        private LetterGap MeasureGap(SpacedCharacter left, SpacedCharacter right) {
            bool hasWhitespace = false, hasMappedWhitespace = false;
            for (int index = left.TextEnd; index < right.TextStart; index++) {
                if (_lineBreakCounts[index] > 0) return new LetterGap(LetterGapKind.LineBreak, 0D, false);
                hasWhitespace = true;
                hasMappedWhitespace |= _sources[index].HasValue;
            }
            // Reading order can run either way along the baseline.
            double gap = Math.Max(right.Start - left.End, left.Start - right.End);
            double fontSize = Math.Min(left.FontSize, right.FontSize);
            bool isSpaced = gap >= (hasWhitespace ? 0D : fontSize * MinimumLetterGap);
            return new LetterGap(isSpaced ? LetterGapKind.Spaced : hasWhitespace ? LetterGapKind.Separated : LetterGapKind.Touching, gap, hasMappedWhitespace);
        }

        private void AddWords(LetterSpacing result, List<SpacedCharacter> characters, LetterGap[] gaps, int first, int last) {
            int[] letterGaps = Enumerable.Range(first, last - first).ToArray();
            int written = letterGaps.Count(index => gaps[index].HasMappedWhitespace);
            // Letters placed one by one keep a written space for the gap between words.
            bool writtenSpacesSeparateWords = written > 0 && written < letterGaps.Length - written;
            if (writtenSpacesSeparateWords) letterGaps = letterGaps.Where(index => !gaps[index].HasMappedWhitespace).ToArray();
            double[] ordered = letterGaps.Select(index => gaps[index].Width).OrderBy(static width => width).ToArray();
            double letterGap = ordered[(ordered.Length - 1) / 3];
            double pitch = letterGaps.Min(Pitch);
            // Characters centred in equal cells have uneven gaps but an even distance between their centres.
            bool isEvenlyPitched = pitch > 0D && letterGaps.All(index => {
                double cells = Pitch(index) / pitch;
                return Math.Abs(cells - Math.Round(cells)) <= 0.1D;
            });
            int start = first;
            for (int index = first; index <= last; index++) {
                bool endsWord = index == last ||
                    gaps[index].Width > Math.Min(characters[index].FontSize, characters[index + 1].FontSize) * MaximumLetterGap ||
                    writtenSpacesSeparateWords && gaps[index].HasMappedWhitespace ||
                    (isEvenlyPitched ? Pitch(index) > pitch * 1.5D
                        : gaps[index].Width > letterGap * 1.6D + characters[index].FontSize * 0.05D);
                if (!endsWord) continue;
                result.AddWord(characters, start, index);
                start = index + 1;
            }

            double Pitch(int index) => Math.Abs(characters[index + 1].Start + characters[index + 1].End - characters[index].Start - characters[index].End) / 2D;
        }

        private enum LetterGapKind { Touching, Spaced, Separated, LineBreak }

        private readonly struct LetterGap {
            internal LetterGap(LetterGapKind kind, double width, bool hasMappedWhitespace) { Kind = kind; Width = width; HasMappedWhitespace = hasMappedWhitespace; }
            internal LetterGapKind Kind { get; }
            internal double Width { get; }
            internal bool HasMappedWhitespace { get; }
        }

        private readonly struct SpacedCharacter {
            internal SpacedCharacter(int textStart, int textEnd, double start, double end, double fontSize, bool isLetterOrDigit) {
                TextStart = textStart; TextEnd = textEnd; Start = start; End = end; FontSize = fontSize; IsLetterOrDigit = isLetterOrDigit;
            }
            internal int TextStart { get; }
            internal int TextEnd { get; }
            internal double Start { get; }
            internal double End { get; }
            internal double FontSize { get; }
            internal bool IsLetterOrDigit { get; }
        }

        private sealed class LetterSpacing {
            private readonly string _text;
            private readonly List<(int Start, int End)> _words = new();
            private readonly bool[] _characterStarts;

            internal LetterSpacing(string text) {
                _text = text;
                _characterStarts = new bool[text.Length];
                IgnoredWhitespace = new bool[text.Length];
            }

            internal bool[] IgnoredWhitespace { get; }
            internal bool HasWords { get; private set; }

            /// <summary>Adds the next word in text order.</summary>
            internal void AddWord(List<SpacedCharacter> characters, int first, int last) {
                int start = characters[first].TextStart, end = characters[last].TextEnd;
                _words.Add((start, end));
                for (int index = first; index <= last; index++) _characterStarts[characters[index].TextStart] = true;
                for (int index = start; index < end; index++) {
                    if (!char.IsWhiteSpace(_text[index])) continue;
                    IgnoredWhitespace[index] = true;
                    HasWords = true;
                }
            }

            /// <summary>
            /// Accepts a match that needs the joined letters. Part of a spaced number is refused, because a row of
            /// separate digits, such as page links, contains every short number. A code such as "A 1 2 3" can match in part.
            /// </summary>
            internal bool Accepts(int start, int end) {
                int matched = 0;
                bool joinsLetters = false;
                for (int index = start; index < end; index++) {
                    if (_characterStarts[index]) matched++;
                    joinsLetters |= IgnoredWhitespace[index];
                }
                return joinsLetters && matched >= MinimumSpacedCharacters && !SplitsNumber(start, start, end) && !SplitsNumber(end, start, end);
            }

            private bool SplitsNumber(int position, int matchStart, int matchEnd) {
                // Words are in text order, so the last one that starts before the position is the only one that can hold it.
                int low = 0, high = _words.Count;
                while (low < high) {
                    int middle = (low + high) / 2;
                    if (_words[middle].Start < position) low = middle + 1; else high = middle;
                }
                if (low == 0 || _words[low - 1].End <= position) return false;
                int left = position - 1, right = position;
                while (char.IsWhiteSpace(_text[left])) left--;
                while (char.IsWhiteSpace(_text[right])) right++;
                if (!char.IsDigit(_text, left) || !char.IsDigit(_text, right)) return false;
                // Only a letter matched in the same spaced word makes it a code; one elsewhere in the phrase doesn't.
                int wordEnd = Math.Min(_words[low - 1].End, matchEnd);
                for (int index = Math.Max(_words[low - 1].Start, matchStart); index < wordEnd; index++) {
                    if (char.IsLetter(_text, index)) return false;
                }
                return true;
            }
        }
    }
}
