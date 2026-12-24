namespace OfficeIMO.Pdf;

internal static partial class PdfTextEditor {
    // In font sizes. A wider gap belongs to columns rather than to letter spacing.
    private const double MaximumLetterGap = 1.2D;

    /// <summary>True when a line holds letter-spaced words, which text built from logical blocks shows as separate letters.</summary>
    internal static bool HasLetterSpacedWords(IReadOnlyList<PdfTextSpan> spans) =>
        BuildSearchLines(spans).Any(static line => new TextSearchUnit(line.Spans).HasLetterSpacedWords);

    private sealed partial class TextSearchUnit {
        // Two neighbouring single letters are too common in ordinary text and narrow columns to read as a word.
        private const int MinimumSpacedCharacters = 3;
        // Shorter runs count only when they fill the line: "let a b c be" isn't a letter-spaced word.
        private const int MinimumInlineSpacedCharacters = 4;
        private const double MinimumLetterGap = 0.08D;
        private LetterSpacing? _letterSpacing;

        internal bool HasLetterSpacedWords => GetLetterSpacing().HasWords;

        private LetterSpacing GetLetterSpacing() => _letterSpacing ??= FindLetterSpacing();

        /// <summary>
        /// Finds words drawn as single characters with an even gap between them. The gap is measured on the page, so a wider
        /// gap still separates words, and a gap wider than letter spacing, such as one between columns, joins nothing.
        /// </summary>
        private LetterSpacing FindLetterSpacing() {
            var result = new LetterSpacing(Text.Length);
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
                result.AddWord(Text, characters, start, index);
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
            private readonly List<(int Start, int End, int[] Characters, bool IsNumber)> _words = new();

            internal LetterSpacing(int textLength) => IgnoredWhitespace = new bool[textLength];

            internal bool[] IgnoredWhitespace { get; }
            internal bool HasWords { get; private set; }

            internal void AddWord(string text, List<SpacedCharacter> characters, int first, int last) {
                int start = characters[first].TextStart, end = characters[last].TextEnd;
                int[] starts = characters.GetRange(first, last - first + 1).Select(static character => character.TextStart).ToArray();
                _words.Add((start, end, starts, starts.All(index => char.IsDigit(text, index))));
                for (int index = start; index < end; index++) {
                    if (!char.IsWhiteSpace(text[index])) continue;
                    IgnoredWhitespace[index] = true;
                    HasWords = true;
                }
            }

            /// <summary>
            /// Accepts a match that needs the joined letters. Part of a spaced number is refused, because a row of
            /// separate digits, such as page links, contains every short number.
            /// </summary>
            internal bool Accepts(int start, int end) {
                int matched = 0;
                bool joinsLetters = false;
                foreach ((int wordStart, int wordEnd, int[] characters, bool isNumber) in _words) {
                    if (wordEnd <= start || wordStart >= end) continue;
                    if (isNumber && characters.Length > 1 && (wordStart < start || wordEnd > end)) return false;
                    matched += characters.Count(index => index >= start && index < end);
                    for (int index = Math.Max(start, wordStart); !joinsLetters && index < Math.Min(end, wordEnd); index++)
                        joinsLetters = IgnoredWhitespace[index];
                }
                return joinsLetters && matched >= MinimumSpacedCharacters;
            }
        }
    }
}
