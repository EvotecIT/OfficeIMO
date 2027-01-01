using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static class PdfTextDirectionAnalysis {
    internal static T[] RestoreLogicalFragmentOrder<T>(IReadOnlyList<T> visualFragments,
        Func<T, string> getText, PdfReadingDirection direction,
        Func<T, T, bool>? areParted = null, System.Threading.CancellationToken token = default) where T : class {
        if (direction != PdfReadingDirection.RightToLeft && !HasRightToLeftFragment(visualFragments, getText, token)) {
            // A left-to-right base with no right-to-left fragment resolves every fragment left to right,
            // which keeps the visual order; skip the bidi resolution and its buffers.
            var ordered = new T[visualFragments.Count];
            for (int index = 0; index < ordered.Length; index++) ordered[index] = visualFragments[index];
            return ordered;
        }
        if (areParted is not null) {
            // "15, 2026" holds two numbers and "15,2026" one. Only the space between them tells.
            List<T?>? parted = null;
            for (int index = 1; index < visualFragments.Count; index++) {
                if (areParted(visualFragments[index - 1], visualFragments[index])) (parted ??= visualFragments.Take(index).ToList<T?>()).Add(null);
                parted?.Add(visualFragments[index]);
            }
            if (parted is not null) return OfficeBidiTextResolver.RestoreLogicalFragmentOrder(parted, fragment => fragment is null ? " " : getText(fragment),
                direction == PdfReadingDirection.RightToLeft ? OfficeTextDirection.RightToLeft : OfficeTextDirection.LeftToRight, token)
                .Where(static fragment => fragment is not null).ToArray()!;
        }
        return OfficeBidiTextResolver.RestoreLogicalFragmentOrder(visualFragments, getText,
            direction == PdfReadingDirection.RightToLeft ? OfficeTextDirection.RightToLeft : OfficeTextDirection.LeftToRight, token);
    }

    internal static bool HasRightToLeftFragment<T>(IReadOnlyList<T> fragments, Func<T, string> getText,
        System.Threading.CancellationToken token) {
        for (int index = 0; index < fragments.Count; index++) {
            if ((index & 255) == 0) token.ThrowIfCancellationRequested();
            string text = getText(fragments[index]);
            if (text is "\u061C" or "\u200F" ||
                OfficeTextElements.ResolveBaseDirection(text) == OfficeTextDirection.RightToLeft) return true;
        }
        return false;
    }

    internal static PdfReadingDirection Resolve(
        PdfReadingDirection requested,
        IEnumerable<string> textInSourceOrder) {
        if (requested != PdfReadingDirection.Auto) return requested;
        foreach (string text in textInSourceOrder) {
            OfficeTextDirection direction = OfficeTextElements.ResolveBaseDirection(text);
            if (direction == OfficeTextDirection.RightToLeft) return PdfReadingDirection.RightToLeft;
            if (direction == OfficeTextDirection.LeftToRight) return PdfReadingDirection.LeftToRight;
        }
        return PdfReadingDirection.LeftToRight;
    }

    /// <summary>
    /// Resolves the direction of the first strongly directional span in source order
    /// (content order, then paint order, then list position) without sorting the spans.
    /// </summary>
    internal static PdfReadingDirection ResolveInSourceOrder(
        PdfReadingDirection requested,
        IReadOnlyList<PdfTextSpan> spans) {
        if (requested != PdfReadingDirection.Auto) return requested;
        PdfTextSpan? first = null;
        OfficeTextDirection firstDirection = OfficeTextDirection.Auto;
        FindFirstStrongInSourceOrder(spans, ref first, ref firstDirection);
        if (!MayHoldRightToLeftLetters(spans)) return ToReadingDirection(firstDirection);
        var painted = new PaintedDirection();
        for (int index = 0; index < spans.Count; index++) painted.Add(spans[index]);
        return painted.Resolve(ToReadingDirection(firstDirection));
    }

    /// <summary>
    /// <see cref="ResolveInSourceOrder(PdfReadingDirection, IReadOnlyList{PdfTextSpan})"/> for the spans of several
    /// lists read one after another, without joining them.
    /// </summary>
    internal static PdfReadingDirection ResolveInSourceOrder<TSource>(IReadOnlyList<TSource> sources,
        Func<TSource, IReadOnlyList<PdfTextSpan>> spans) {
        PdfTextSpan? first = null;
        OfficeTextDirection firstDirection = OfficeTextDirection.Auto;
        for (int index = 0; index < sources.Count; index++) {
            FindFirstStrongInSourceOrder(spans(sources[index]), ref first, ref firstDirection);
        }
        bool mayHoldRightToLeft = false;
        for (int index = 0; index < sources.Count && !mayHoldRightToLeft; index++) mayHoldRightToLeft = MayHoldRightToLeftLetters(spans(sources[index]));
        if (!mayHoldRightToLeft) return ToReadingDirection(firstDirection);
        var painted = new PaintedDirection();
        for (int index = 0; index < sources.Count; index++) {
            foreach (PdfTextSpan span in spans(sources[index])) painted.Add(span);
        }
        return painted.Resolve(ToReadingDirection(firstDirection));
    }

    /// <summary>
    /// Whether any span can hold a right-to-left letter. Without one, <see cref="PaintedDirection"/> always gives the
    /// source direction, so most pages need no look at how their words are painted.
    /// </summary>
    internal static bool MayHoldRightToLeftLetters(IReadOnlyList<PdfTextSpan> spans) {
        for (int index = 0; index < spans.Count; index++) {
            foreach (char character in spans[index].Text) {
                // Right-to-left scripts lie between Hebrew and Arabic Extended-A, among the presentation forms and
                // outside the basic plane.
                if (character >= '\u0590' && character is <= '\u08FF' or >= '\uFB1D' || char.IsSurrogate(character)) return true;
            }
        }
        return false;
    }

    /// <summary>The direction most text of a page has. A watermark or a foreign title does not turn its columns around.</summary>
    internal static PdfReadingDirection ResolveDominant(PdfReadingDirection requested, IEnumerable<string> texts) {
        if (requested != PdfReadingDirection.Auto) return requested;
        long leftToRight = 0, rightToLeft = 0;
        foreach (string text in texts) {
            OfficeTextDirection direction = OfficeTextElements.ResolveBaseDirection(text);
            if (direction == OfficeTextDirection.RightToLeft) rightToLeft += PdfUnicodeScalarAnalysis.CountScalars(text);
            else if (direction == OfficeTextDirection.LeftToRight) leftToRight += PdfUnicodeScalarAnalysis.CountScalars(text);
        }
        return rightToLeft > leftToRight ? PdfReadingDirection.RightToLeft : PdfReadingDirection.LeftToRight;
    }

    private static void FindFirstStrongInSourceOrder(IReadOnlyList<PdfTextSpan> spans,
        ref PdfTextSpan? first, ref OfficeTextDirection firstDirection) {
        for (int index = 0; index < spans.Count; index++) {
            PdfTextSpan span = spans[index];
            if (first != null && CompareSourceOrder(span, first) >= 0) continue;
            OfficeTextDirection direction = OfficeTextElements.ResolveBaseDirection(span.Text);
            if (direction is not (OfficeTextDirection.RightToLeft or OfficeTextDirection.LeftToRight)) continue;
            first = span;
            firstDirection = direction;
        }
    }

    private static PdfReadingDirection ToReadingDirection(OfficeTextDirection direction) =>
        direction == OfficeTextDirection.RightToLeft
            ? PdfReadingDirection.RightToLeft
            : PdfReadingDirection.LeftToRight;

    /// <summary>Orders spans by content order key (missing keys first), then paint order.</summary>
    internal static int CompareSourceOrder(PdfTextSpan left, PdfTextSpan right) {
        int key = Comparer<PdfContentOrderKey?>.Default.Compare(left.ContentOrderKey, right.ContentOrderKey);
        return key != 0 ? key : left.PaintOrder.CompareTo(right.PaintOrder);
    }

    /// <summary>
    /// Whether the second of two neighbors in reading order is painted to the left of the first. Right-to-left text does
    /// that inside a left-to-right line too. The doubled centers tell, because a mark can start a little inside the letter
    /// it follows; left-to-right text is not measured, because its runs can overlap.
    /// </summary>
    internal static bool ReadsFromRight(string first, double firstCenter, string second, double secondCenter, PdfReadingDirection direction) {
        if (direction != PdfReadingDirection.RightToLeft && !OfficeTextElements.ContainsRightToLeft(first) &&
            !OfficeTextElements.ContainsRightToLeft(second)) return false;
        return firstCenter == secondCenter ? direction == PdfReadingDirection.RightToLeft : firstCenter > secondCenter;
    }

    /// <summary>The logical text of a run. Only right-to-left runs painted from left to right are in another order.</summary>
    internal static string GetLogicalText(PdfTextSpan run, PdfReadingDirection? lineDirection = null) =>
        run.VisualGlyphLengths is null ? NormalizeArabicForms(run.Text) : new VisualRunReader(run, lineDirection).Read(0, run.Text.Length);

    /// <summary>
    /// The logical text of a number painted with its punctuation in a right-to-left line, where the period that ends a
    /// sentence is on the left of the number before it. Text with letters is returned as it is, and so is a number with
    /// its sign on the left, which only a number that keeps its own direction has.
    /// </summary>
    internal static string RestoreNumberPunctuation(string text, bool afterArabicLetter = false) {
        bool digit = false, punctuation = false;
        foreach (char character in text) {
            if (char.IsLetter(character) || char.IsSurrogate(character)) return NormalizeArabicForms(text);
            if (char.IsDigit(character)) digit = true;
            else punctuation |= !char.IsWhiteSpace(character);
        }
        if (!digit || !punctuation || IsSignedNumber(text)) return text;
        return OfficeBidiTextResolver.RestoreLogicalGlyphText(text.Select(static character => character.ToString()).ToArray(),
            OfficeTextDirection.RightToLeft, marksPrecedeLetters: false, afterArabicLetter);
    }

    /// <summary>
    /// Whether the last letter up to the end of <paramref name="text"/> is a left-to-right one. A number after it, such as
    /// "12%" in "CPU 12%", reads with that letter, also within Arabic text.
    /// </summary>
    internal static bool EndsLeftToRight(string text, bool before) {
        for (int index = text.Length - 1; index >= 0; index--) {
            if (char.IsLetter(text[index])) return !IsRightToLeft(text, index);
        }
        return before;
    }

    /// <summary>
    /// The logical text of a run of punctuation alone, such as the end of a bracket and of its sentence. It is painted from
    /// left to right, and reads from the right unless it stands between left-to-right words.
    /// </summary>
    internal static string RestorePunctuation(string text, string? before, string? after) {
        if (text.Length < 2 || text.Any(static character => char.IsLetterOrDigit(character) || char.IsSurrogate(character) ||
            OfficeTextElements.ContainsCombiningMark(character.ToString())) || IsLeftToRight(before) && IsLeftToRight(after)) return text;
        char[] characters = text.ToCharArray();
        Array.Reverse(characters);
        return new string(characters);

        static bool IsLeftToRight(string? neighbor) => neighbor != null &&
            OfficeTextElements.ResolveBaseDirection(neighbor) == OfficeTextDirection.LeftToRight;
    }

    private static bool IsSignedNumber(string text) {
        string number = text.Trim();
        if (number.Length < 2 || number[0] is not ('-' or '+' or '\u2212')) return false;
        // "-.5" is signed too, while "-." ends a sentence.
        int first = number[1] is '.' or ',' or '\u066B' ? 2 : 1;
        return first < number.Length && char.IsDigit(number[first]);
    }

    /// <summary>
    /// Appends text to a line. The brackets of a replacement text already are in reading order, so
    /// <see cref="RestoreBrackets"/> leaves such <paramref name="ranges"/> alone.
    /// </summary>
    internal static void AppendLineText(System.Text.StringBuilder line, string text, bool replaced, ref List<(int Start, int End)>? ranges) {
        if (replaced && text.IndexOfAny(s_brackets) >= 0) (ranges ??= new List<(int, int)>()).Add((line.Length, line.Length + text.Length));
        line.Append(text);
    }

    /// <summary>
    /// Mirrors the brackets of right-to-left text that name their painted shape: such a pair closes before it opens in
    /// the logical text of its line.
    /// </summary>
    internal static string RestoreBrackets(string line, List<(int Start, int End)>? replaced = null) {
        if (line.IndexOfAny(s_brackets) < 0) return line;
        if (!OfficeTextElements.ContainsRightToLeft(line)) return RestoreReplacedBrackets(line, replaced);
        char[]? restored = null;
        (int first, int last) = FindRightToLeft(line);
        (int[] Letters, int[] RightToLeft)? counts = null;
        var painted = new Stack<int>();
        for (int index = 0, open = 0, range = 0; index < line.Length; index++) {
            if (replaced != null && range < replaced.Count && index == replaced[range].Start) {
                index = replaced[range++].End - 1;
                continue;
            }
            char character = line[index];
            if (character is ')' or ']' or '}') {
                if (open > 0) open--;
                else painted.Push(index);
            } else if (character is '(' or '[' or '{') {
                if (IsWrittenPair(line, index, out int end) && !EndsPaintedPair(index, end)) {
                    open++;
                    continue;
                }
                // A pair in a left-to-right phrase of the line is not mirrored: right-to-left letters are in the pair or on both sides.
                // A number has no direction of its own, so letters on one side are enough.
                if (painted.Count > 0 && painted.Peek() is var start && line[start] == OfficeBidiMirroring.Mirror(character) &&
                    (first < start && last > index || IsPaintedPair(start, index) || ReadsWithRightToLeft(start, index))) {
                    restored ??= line.ToCharArray();
                    restored[start] = character;
                    restored[index] = line[start];
                    painted.Pop();
                } else {
                    open++;
                    painted.Clear();
                }
            }
        }
        RestoreSingleBrackets(ref restored, line, replaced);
        return restored == null ? line : new string(restored);

        // In "A )word( B" the text stands on the inner side of both brackets, as no written text has it.
        bool IsPaintedPair(int start, int end) => end - start > 1 && char.IsLetterOrDigit(line[start + 1]) && char.IsLetterOrDigit(line[end - 1]) &&
            (start == 0 || char.IsWhiteSpace(line[start - 1])) && (end == line.Length - 1 || !char.IsLetterOrDigit(line[end + 1]));

        // In "A )B(C)D(", with right-to-left capitals, "(C)" stands between two painted pairs: ")B(" is one already.
        bool EndsPaintedPair(int index, int end) {
            if (painted.Count == 0 || line[painted.Peek()] != line[end] ||
                char.IsWhiteSpace(line[painted.Peek() + 1]) || char.IsWhiteSpace(line[index - 1])) return false;
            counts ??= CountLetters(line);
            return counts.Value.RightToLeft[end] > counts.Value.RightToLeft[index];
        }

        bool ReadsWithRightToLeft(int start, int end) {
            counts ??= CountLetters(line);
            (int[] letters, int[] rightToLeft) = counts.Value;
            return rightToLeft[end] > rightToLeft[start] || (first < start || last > end) && letters[end] == letters[start];
        }
    }

    // A replacement text names the written bracket. In a right-to-left paragraph "(37)" then is painted as ")37(", also on a
    // line that has no letter to tell.
    private static string RestoreReplacedBrackets(string line, List<(int Start, int End)>? replaced) {
        if (replaced is null) return line;
        char[]? restored = null;
        var open = new Stack<char>();
        for (int range = 0, closing = -1; range < replaced.Count; range++) {
            (int start, int end) = replaced[range];
            if (end - start != 1) closing = -1;
            else if (Array.IndexOf(s_closingBrackets, line[start]) >= 0) {
                // "f(x) + g(y)" has its brackets in order already.
                if (open.Count > 0 && open.Peek() == OfficeBidiMirroring.Mirror(line[start])) open.Pop();
                else closing = start;
            }
            else if (closing >= 0 && OfficeBidiMirroring.Mirror(line[start]) == line[closing]) {
                restored ??= line.ToCharArray();
                (restored[closing], restored[start]) = (line[start], line[closing]);
                closing = -1;
            } else if (Array.IndexOf(s_brackets, line[start]) >= 0) open.Push(line[start]);
        }
        return restored is null ? line : new string(restored);
    }

    // The other bracket of a pair can be on the next line, and a list label such as "1)" has none. No text opens a bracket
    // right after a word and before a space, so a bracket standing there names its painted shape. At the end of a line it can
    // also open "f(" of a left-to-right phrase that goes on below, so there it is kept.
    private static void RestoreSingleBrackets(ref char[]? restored, string line, List<(int Start, int End)>? replaced) {
        var single = new List<int>();
        for (int index = 0, range = 0; index < line.Length; index++) {
            if (replaced != null && range < replaced.Count && index == replaced[range].Start) {
                index = replaced[range++].End - 1;
                continue;
            }
            char character = restored?[index] ?? line[index];
            if (Array.IndexOf(s_brackets, character) < 0) continue;
            int last = single.Count - 1;
            if (Array.IndexOf(s_closingBrackets, character) >= 0 && last >= 0 &&
                (restored?[single[last]] ?? line[single[last]]) == OfficeBidiMirroring.Mirror(character)) single.RemoveAt(last);
            else single.Add(index);
        }
        foreach (int index in single) {
            char character = restored?[index] ?? line[index];
            bool closes = Array.IndexOf(s_closingBrackets, character) >= 0;
            int inside = closes ? index + 1 : index - 1, outside = closes ? index - 1 : index + 1;
            if (inside < 0 || inside >= line.Length || !char.IsLetterOrDigit(line[inside]) ||
                outside >= 0 && outside < line.Length && !char.IsWhiteSpace(line[outside]) ||
                outside == line.Length && EndsWithLeftToRightWord(line, index)) continue;
            restored ??= line.ToCharArray();
            restored[index] = OfficeBidiMirroring.Mirror(character);
        }
    }

    private static bool EndsWithLeftToRightWord(string line, int end) {
        for (int index = end - 1; index >= 0 && char.IsLetterOrDigit(line[index]); index--) {
            if (char.IsLetter(line[index])) return !IsRightToLeft(line, index);
        }
        return false;
    }

    /// <summary>
    /// The neighbors whose distance tells whether a space parts two pieces that follow each other in reading order. Where the
    /// direction turns, those two are not beside each other: in "SHALOM Hello World", with right-to-left capitals, the space
    /// before "Hello" is painted between "SHALOM" and "World".
    /// </summary>
    /// <param name="visual">The place of each piece of the reading order in the painted line.</param>
    /// <param name="reading">The place in the reading order of each piece of the painted line.</param>
    /// <param name="current">The second of the two pieces.</param>
    internal static (int Previous, int Current) GetPaintedNeighbors(int[] visual, int[] reading, int current) {
        int previous = current - 1;
        int step = Math.Sign(visual[current] - visual[previous]);
        if (visual[previous] + step == visual[current]) return (previous, current);
        int beside = reading[visual[previous] + step];
        return beside > current ? (previous, beside) : (reading[visual[current] - step], current);
    }

    /// <summary>Maps the reading order to the painted one and back, or returns null when the two are the same.</summary>
    internal static (int[] Visual, int[] Reading)? MapPaintedOrder<T>(IReadOnlyList<T> readingOrder, IReadOnlyList<T> paintedOrder) where T : class {
        var places = new Dictionary<T, int>(paintedOrder.Count);
        bool moved = false;
        for (int index = 0; index < paintedOrder.Count; index++) places[paintedOrder[index]] = index;
        var visual = new int[readingOrder.Count];
        var reading = new int[readingOrder.Count];
        for (int index = 0; index < visual.Length; index++) {
            int place = places[readingOrder[index]];
            visual[index] = place;
            reading[place] = index;
            moved |= place != index;
        }
        return moved ? (visual, reading) : null;
    }

    // "(Word)" already is in reading order, while a bracket that closes before it opens has a space or no text after it.
    private static bool IsWrittenPair(string line, int start, out int end) {
        char closing = OfficeBidiMirroring.Mirror(line[start]);
        end = start + 1;
        bool hasText = false;
        // Stopping at the next bracket of the same kind keeps a long row of brackets from being read again for each of them.
        while (end < line.Length && line[end] != closing && line[end] != line[start]) hasText |= char.IsLetterOrDigit(line[end++]);
        return hasText && end < line.Length && line[end] == closing && !char.IsWhiteSpace(line[start + 1]) && !char.IsWhiteSpace(line[end - 1]);
    }

    /// <summary>Counts the letters and the right-to-left characters before each place of the line.</summary>
    private static (int[] Letters, int[] RightToLeft) CountLetters(string line) {
        var letters = new int[line.Length + 1];
        var rightToLeft = new int[line.Length + 1];
        for (int index = 0; index < line.Length; index++) {
            letters[index + 1] = letters[index] + (char.IsLetter(line[index]) ? 1 : 0);
            rightToLeft[index + 1] = rightToLeft[index] + (IsRightToLeft(line, index) ? 1 : 0);
        }
        return (letters, rightToLeft);
    }

    // The first and the last right-to-left character.
    private static (int First, int Last) FindRightToLeft(string line) {
        int first = 0, last = line.Length - 1;
        while (first < line.Length && !IsRightToLeft(line, first)) first++;
        while (last > first && !IsRightToLeft(line, last)) last--;
        return (first, last);
    }

    private static bool IsRightToLeft(string line, int index) => OfficeTextElements.IsRightToLeftScalar(
        char.IsHighSurrogate(line[index]) && index + 1 < line.Length && char.IsLowSurrogate(line[index + 1])
            ? char.ConvertToUtf32(line[index], line[index + 1]) : line[index]);

    private static readonly char[] s_closingBrackets = { ')', ']', '}' };
    private static readonly char[] s_brackets = { '(', '[', '{', ')', ']', '}' };

    /// <summary>
    /// Whether a line reads as written from its painted fragments alone. In "Left SHALOM 42", with right-to-left capitals, the
    /// number is painted before the word, exactly as in "Left 42 SHALOM"; such a line needs a replacement text. With
    /// <paramref name="exact"/>, for a text that comes from the caller, punctuation and word boundaries have to agree too.
    /// </summary>
    internal static bool ReadsAsPainted(IEnumerable<(double X, string Text)> line, string text, bool exact = false) {
        var fragments = new List<(string Text, bool RightToLeft)>();
        (double X, string Text)[] items = line.ToArray();
        foreach ((_, string fragment) in items.OrderBy(static item => item.X)) AddPaintedFragments(fragments, fragment);
        (string Text, bool RightToLeft)[] letters = fragments.Where(static fragment => fragment.Text.Any(char.IsLetter)).ToArray();
        if (letters.Length == 0) return !exact;
        bool sameEnds = letters[0].RightToLeft == letters[letters.Length - 1].RightToLeft;
        // The text painted first decides between as many words of each direction, as in PaintedDirection.
        OfficeTextDirection direction = !sameEnds ? GetDominantDirection(string.Join(" ", items.Select(static item => item.Text)))
            : letters[0].RightToLeft ? OfficeTextDirection.RightToLeft : OfficeTextDirection.LeftToRight;
        (string Text, bool RightToLeft)[] read = OfficeBidiTextResolver.RestoreLogicalFragmentOrder(fragments, static fragment => fragment.Text, direction, default);
        return exact ? HasSameText(read, text) : KeepLettersAndDigits(string.Concat(read.Select(static fragment => fragment.Text))) == KeepLettersAndDigits(text);
    }

    private static bool HasSameText(IEnumerable<(string Text, bool RightToLeft)> pieces, string text) {
        text = Normalize(text).Trim();
        int position = 0;
        foreach ((string painted, _) in pieces) {
            string piece = Normalize(painted);
            for (int index = 0; index < piece.Length; index++) {
                bool space = piece[index] == ' ';
                // The space after one piece can be painted again before the next one, or at an end of the line.
                if (space && (index == 0 || index == piece.Length - 1) && (position == 0 || position == text.Length || text[position - 1] == ' ')) continue;
                if (position == text.Length || text[position] != piece[index]) return false;
                position++;
            }
        }
        return position == text.Length;

        // Painted text can hold joined letters and mirrored brackets.
        static string Normalize(string value) {
            var kept = new System.Text.StringBuilder(value.Length);
            foreach (char character in NormalizeArabicForms(value)) {
                if (char.IsWhiteSpace(character)) {
                    if (kept.Length == 0 || kept[kept.Length - 1] != ' ') kept.Append(' ');
                } else if (char.GetUnicodeCategory(character) != System.Globalization.UnicodeCategory.Format) {
                    char mirrored = OfficeBidiMirroring.Mirror(character);
                    kept.Append(mirrored < character ? mirrored : character);
                }
            }
            return kept.ToString();
        }
    }

    // Adds the pieces of one direction, from left to right.
    private static void AddPaintedFragments(List<(string Text, bool RightToLeft)> fragments, string text) {
        if (!OfficeTextElements.ContainsRightToLeft(text)) {
            fragments.Add((text, false));
            return;
        }
        int[] scalars = OfficeUnicodeBidi.ToScalars(text, out _);
        byte[] levels = OfficeUnicodeBidi.Resolve(scalars, paragraphLevel: null).GetLineLevels(0, scalars.Length);
        int[] order = OfficeUnicodeBidi.ReorderLine(levels);
        for (int start = 0, end; start < order.Length; start = end) {
            byte level = levels[order[start]];
            for (end = start + 1; end < order.Length && levels[order[end]] == level;) end++;
            string piece = string.Concat(order.Skip(start).Take(end - start).OrderBy(static index => index).Select(index => char.ConvertFromUtf32(scalars[index])));
            fragments.Add((piece, (level & 1) == 1));
        }
    }

    private static string KeepLettersAndDigits(string text) => new(NormalizeArabicForms(text).Where(char.IsLetterOrDigit).ToArray());

    /// <summary>Reads parts of a run painted from left to right in logical order, each part after the previous one.</summary>
    internal sealed class VisualRunReader {
        private readonly string _text;
        private readonly IReadOnlyList<int> _glyphLengths;
        private readonly OfficeTextDirection _direction;
        private readonly bool _marksPrecedeLetters;
        private int _glyph;
        private int _offset;

        internal VisualRunReader(PdfTextSpan run, PdfReadingDirection? lineDirection = null) {
            _text = run.Text;
            _glyphLengths = run.VisualGlyphLengths!;
            _direction = lineDirection is { } direction ? ToTextDirection(direction) : GetDominantDirection(_text);
            var glyphs = new List<string>(_glyphLengths.Count);
            int offset = 0;
            foreach (int length in _glyphLengths) {
                glyphs.Add(_text.Substring(offset, length));
                offset += length;
            }
            _marksPrecedeLetters = OfficeBidiTextResolver.PaintsMarksBeforeLetters(glyphs);
        }

        internal string Read(int start, int length) {
            var glyphs = new List<string>(length);
            int end = start + length;
            while (_glyph < _glyphLengths.Count && _offset < end) {
                int glyphEnd = _offset + _glyphLengths[_glyph];
                int from = Math.Max(start, _offset), to = Math.Min(end, glyphEnd);
                if (to > from) glyphs.Add(_text.Substring(from, to - from));
                // One glyph can stand for text with a space in it; the next part starts with the rest of it.
                if (glyphEnd > end) break;
                _offset = glyphEnd;
                _glyph++;
            }
            return NormalizeArabicForms(OfficeBidiTextResolver.RestoreLogicalGlyphText(glyphs, _direction, _marksPrecedeLetters));
        }
    }

    /// <summary>
    /// The direction of text painted glyph after glyph from left to right. Its first letter says nothing about it,
    /// because that letter ends a right-to-left line, so the direction of most words decides. With as many words of each
    /// direction the first one does: a label before one right-to-left word reads from the left. A line that starts and ends
    /// with words of one direction has that direction, however long the phrase between them is.
    /// </summary>
    internal struct PaintedDirection {
        private PdfTextSpan? _previous;
        private PdfTextSpan? _previousRightToLeft;
        private OfficeTextDirection _word;
        private bool _isPaintedLeftToRight;
        private int _leftToRight;
        private int _rightToLeft;
        private PdfTextSpan? _line;
        private bool _isSeveralLines;
        private double _left;
        private double _right;
        private OfficeTextDirection _leftmost;
        private OfficeTextDirection _rightmost;

        internal void Add(PdfTextSpan span) {
            FindEnds(span);
            // Glyphs placed one by one still make one word, in whichever order they come.
            if (_previous is not { } before || before.LogicalTrailingSpace || span.LogicalLeadingSpace || !Touches(before, span)) _word = OfficeTextDirection.Auto;
            _previous = span;
            CountWords(span.Text, ref _word, out int leftToRight, out int rightToLeft, out bool hasRightToLeft);
            _leftToRight += leftToRight;
            _rightToLeft += rightToLeft;
            if (span.HasActualText || !hasRightToLeft) {
                if (span.Text != " ") _previousRightToLeft = null;
                return;
            }
            _isPaintedLeftToRight |= span.VisualGlyphLengths is not null ||
                _previousRightToLeft is { } previous && Continues(previous, span, 1D);
            _previousRightToLeft = span;
        }

        /// <param name="sourceDirection">The direction of the first word in the order the page paints them.</param>
        /// <param name="equalDirection">The direction of a line with as many words of each direction, when the page tells.</param>
        internal readonly PdfReadingDirection Resolve(PdfReadingDirection sourceDirection, PdfReadingDirection? equalDirection = null) =>
            !_isPaintedLeftToRight ? sourceDirection
                : !_isSeveralLines && _leftmost != OfficeTextDirection.Auto && _leftmost == _rightmost ? ToReadingDirection(_leftmost)
                : _rightToLeft == _leftToRight ? equalDirection ?? sourceDirection
                : _rightToLeft > _leftToRight ? PdfReadingDirection.RightToLeft : PdfReadingDirection.LeftToRight;

        private void FindEnds(PdfTextSpan span) {
            if (_isSeveralLines) return;
            _line ??= span;
            if (Math.Abs(span.RotationDegrees) > 0.5D || Math.Abs(span.Y - _line.Y) > Math.Max(span.FontSize, _line.FontSize) * 0.5D) {
                _isSeveralLines = true;
                return;
            }
            string text = span.Text;
            int start = 0, end = text.Length - 1;
            while (start < text.Length && !char.IsLetter(text, start)) start += char.IsSurrogatePair(text, start) ? 2 : 1;
            if (start == text.Length) return;
            if (IsPairEnd(text, end)) end--;
            while (!char.IsLetter(text, end)) end -= IsPairEnd(text, end - 1) ? 2 : 1;
            OfficeTextDirection first = GetLetterDirection(text, start), last = GetLetterDirection(text, end);
            // Mixed text that is already in logical order does not tell which of its ends is painted on the left.
            if (first != last && span.VisualGlyphLengths is null) { _isSeveralLines = true; return; }
            double right = span.X + Math.Max(0D, span.Advance);
            if (_leftmost == OfficeTextDirection.Auto || span.X < _left) { _leftmost = first; _left = span.X; }
            if (_rightmost == OfficeTextDirection.Auto || right > _right) { _rightmost = last; _right = right; }
        }

        private static bool IsPairEnd(string text, int index) => index > 0 && char.IsSurrogatePair(text[index - 1], text[index]);

        private static bool Continues(PdfTextSpan previous, PdfTextSpan span, double gap) {
            double size = Math.Max(previous.FontSize, span.FontSize);
            return CompareSourceOrder(previous, span) <= 0 && previous.PaintOrder <= span.PaintOrder &&
                Math.Abs(previous.RotationDegrees - span.RotationDegrees) <= 0.5D &&
                FollowsOnBaseline(previous, span, size, gap);
        }

        private static bool Touches(PdfTextSpan previous, PdfTextSpan span) {
            double size = Math.Max(previous.FontSize, span.FontSize);
            return Math.Abs(previous.RotationDegrees - span.RotationDegrees) <= 0.5D &&
                (FollowsOnBaseline(previous, span, size, 0.1D) || FollowsOnBaseline(span, previous, size, 0.1D));
        }

        private static bool FollowsOnBaseline(PdfTextSpan previous, PdfTextSpan span, double size, double gap) {
            double radians = span.RotationDegrees * Math.PI / 180D;
            double dx = span.X - previous.X, dy = span.Y - previous.Y;
            double along = dx * Math.Cos(radians) + dy * Math.Sin(radians);
            double across = dy * Math.Cos(radians) - dx * Math.Sin(radians);
            return Math.Abs(across) <= size * 0.1D && along > 0D && along - previous.Advance <= size * gap;
        }
    }

    private static OfficeTextDirection GetDominantDirection(string text) {
        OfficeTextDirection word = OfficeTextDirection.Auto;
        CountWords(text, ref word, out int leftToRight, out int rightToLeft, out _);
        if (rightToLeft == leftToRight) return OfficeTextElements.ResolveBaseDirection(text);
        return rightToLeft > leftToRight ? OfficeTextDirection.RightToLeft : OfficeTextDirection.LeftToRight;
    }

    private static void CountWords(string text, ref OfficeTextDirection word, out int leftToRight, out int rightToLeft, out bool hasRightToLeft) {
        leftToRight = 0;
        rightToLeft = 0;
        hasRightToLeft = false;
        for (int index = 0; index < text.Length; index += char.IsSurrogatePair(text, index) ? 2 : 1) {
            if (!char.IsLetter(text, index)) {
                if (char.IsWhiteSpace(text[index])) word = OfficeTextDirection.Auto;
                continue;
            }
            OfficeTextDirection direction = GetLetterDirection(text, index);
            hasRightToLeft |= direction == OfficeTextDirection.RightToLeft;
            if (direction == word) continue;
            word = direction;
            if (direction == OfficeTextDirection.RightToLeft) rightToLeft++;
            else leftToRight++;
        }
    }

    private static OfficeTextDirection GetLetterDirection(string text, int index) =>
        OfficeUnicodeTextData.GetBidiClass(PdfUnicodeScalarAnalysis.ScalarAt(text, index)) is OfficeBidiClass.R or OfficeBidiClass.AL
            ? OfficeTextDirection.RightToLeft : OfficeTextDirection.LeftToRight;

    private static OfficeTextDirection ToTextDirection(PdfReadingDirection direction) =>
        direction == PdfReadingDirection.RightToLeft ? OfficeTextDirection.RightToLeft : OfficeTextDirection.LeftToRight;

    /// <summary>Replaces Arabic presentation forms, which name a letter's painted shape, with the letters themselves.</summary>
    internal static string NormalizeArabicForms(string text) {
        int first = 0;
        while (first < text.Length && !IsArabicForm(text[first])) first++;
        if (first == text.Length) return text;
        var builder = new System.Text.StringBuilder(text.Length + 8);
        builder.Append(text, 0, first);
        for (int index = first; index < text.Length; index++) {
            char character = text[index];
            if (!IsArabicForm(character)) builder.Append(character);
            else if (character >= '\uFEF5') builder.Append('\u0644').Append("\u0622\u0623\u0625\u0627"[(character - '\uFEF5') / 2]);
            else {
                // The compatibility mapping puts a space or tatweel before a mark that is shown on its own.
                string letters = character.ToString().Normalize(System.Text.NormalizationForm.FormKC);
                builder.Append(letters[0] is ' ' or '\u0640' && letters.Length > 1 ? letters.Substring(1) : letters);
            }
        }
        return builder.ToString();
    }

    private static bool IsArabicForm(char character) =>
        character is >= '\uFB50' and <= '\uFBB1' or >= '\uFBD3' and <= '\uFD3D' or >= '\uFD50' and <= '\uFDFC' or >= '\uFE70' and <= '\uFEFC';
}
