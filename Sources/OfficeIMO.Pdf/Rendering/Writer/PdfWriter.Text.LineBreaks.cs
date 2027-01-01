using OfficeIMO.Drawing;
using OfficeIMO.TextAnalysis;
using System.Globalization;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private readonly struct PdfTextTokenChunk {
        public PdfTextTokenChunk(string text, double width) {
            Text = text;
            Width = width;
        }

        public string Text { get; }

        public double Width { get; }
    }

    private static System.Collections.Generic.List<PdfTextTokenChunk>? TryBuildMultilingualTokenChunks(
        string token,
        Func<string, double> measure,
        double firstMaxWidth,
        double subsequentMaxWidth) {
        return TryBuildTokenChunks(token, OfficeTextLineBreaks.GetBreakPositions(token).ToArray(), measure, firstMaxWidth, subsequentMaxWidth);
    }

    private static System.Collections.Generic.List<PdfTextTokenChunk>? TryBuildSoftLineBreakTokenChunks(
        string token,
        PdfCreateOptions? options,
        Func<string, double> measure,
        double firstMaxWidth,
        double subsequentMaxWidth) {
        return TryBuildTokenChunks(token, GetValidSoftLineBreakpoints(token, options), measure, firstMaxWidth, subsequentMaxWidth, allowFinalOverflow: true);
    }

    private static System.Collections.Generic.List<PdfTextTokenChunk>? TryBuildTokenChunks(
        string token,
        int[] breakpoints,
        Func<string, double> measure,
        double firstMaxWidth,
        double subsequentMaxWidth,
        bool allowFinalOverflow = false,
        Func<string, double>? firstChunkBoundary = null,
        bool appendHyphen = false,
        bool allowSingleChunk = false,
        System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (breakpoints.Length == 0) {
            return null;
        }

        var chunks = new System.Collections.Generic.List<PdfTextTokenChunk>();
        long remainingMeasurementWork = Math.Max(4096L, 64L * token.Length);
        int position = 0;
        int nextBreakpoint = 0;
        while (position < token.Length) {
            double currentMaxWidth = Math.Max(0D, chunks.Count == 0 ? firstMaxWidth : subsequentMaxWidth);
            if (!TrySelectTokenChunk(token, breakpoints, measure, currentMaxWidth,
                chunks.Count == 0 ? firstChunkBoundary : null, appendHyphen, allowFinalOverflow && chunks.Count > 0,
                ref position, ref nextBreakpoint, ref remainingMeasurementWork, cancellationToken, out PdfTextTokenChunk chunk))
                return null;
            chunks.Add(chunk);
        }

        return chunks.Count > 1 || allowSingleChunk ? chunks : null;
    }

    private static bool TrySelectTokenChunk(string token, int[] breakpoints,
        Func<string, double> measure, double maxWidth, Func<string, double>? boundaryAdvance,
        bool appendHyphen, bool allowFinalOverflow, ref int position, ref int nextBreakpoint,
        ref long remainingMeasurementWork, System.Threading.CancellationToken cancellationToken,
        out PdfTextTokenChunk chunk) {
        chunk = default;
        int selected = -1;
        for (int index = nextBreakpoint; index <= breakpoints.Length; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            int candidate = index == breakpoints.Length ? token.Length : breakpoints[index];
            bool hyphen = appendHyphen && candidate < token.Length;
            long cost = (candidate - position + (hyphen ? 1L : 0L)) * (boundaryAdvance != null ? 2L : 1L);
            if (cost > remainingMeasurementWork) break;
            remainingMeasurementWork -= cost;
            string text = token.Substring(position, candidate - position);
            if (hyphen) text += "-";
            double width = measure(text);
            if (width + (boundaryAdvance?.Invoke(text) ?? 0D) <= maxWidth ||
                allowFinalOverflow && candidate == token.Length && selected < 0) {
                selected = index;
                chunk = new PdfTextTokenChunk(text, width);
            } else if (selected >= 0) {
                break;
            }
        }
        if (selected < 0) return false;
        position = selected == breakpoints.Length ? token.Length : breakpoints[selected];
        nextBreakpoint = selected + 1;
        return true;
    }

    // The basic Latin path keeps its scalar loop. Other text uses the same pinned
    // extended-grapheme boundaries as shaping, even when a whole grapheme overflows.
    private static IReadOnlyList<int>? GetEmergencyWrapBoundaries(string token) =>
        OfficeTextElements.HasOnlyIndependentCodeUnits(token)
            ? null : UnicodeTextSegmenter.GetGraphemeClusterBoundaries(token);

    private static int[] GetValidSoftLineBreakpoints(string token, PdfCreateOptions? options) {
        Func<string, IReadOnlyList<int>>? callback = options?.TextLineBreakCallbackSnapshot;
        if (callback == null || string.IsNullOrEmpty(token)) {
            return Array.Empty<int>();
        }

        System.Collections.Generic.IReadOnlyList<int>? points = callback(token);
        if (points == null || points.Count == 0) {
            return Array.Empty<int>();
        }

        int[]? boundaries = GetEmergencyWrapBoundaries(token)?.ToArray();
        return points
            .Where(point => IsValidTokenBreakIndex(token, point, boundaries))
            .Distinct()
            .OrderBy(point => point)
            .ToArray();
    }

    // Largest prefix ending at a UAX #14 opportunity (or a hyphenation point, which adds a hyphen)
    // that fits the space left on the line. Word-style text breaks inside a word only after a hyphen or dash.
    private static bool TrySplitTokenAtLineEnd(string token, double available, PdfCreateOptions? options, bool dashBreaksOnly,
        Func<string, double> measure, out string head, out double headWidth, out int consumed, out bool addedHyphen,
        PdfTextHyphenation? hyphenation = null, string wordStart = "", string precedingText = "", PdfTextLineBreakRules? rules = null,
        System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        head = string.Empty;
        headWidth = 0D;
        consumed = 0;
        addedHyphen = false;
        if (available <= 0D) return false;
        dashBreaksOnly |= rules?.OnlyDashes == true;
        SortedDictionary<int, bool> candidates = GetLineEndBreakPositions(token, precedingText, dashBreaksOnly,
            options?.BreaksBetweenIdeographs == true, rules ?? GetDefaultLineBreakRules(options), cancellationToken);
        foreach (int position in GetValidHyphenationBreakpoints(token, options, hyphenation, wordStart)) {
            if (!candidates.ContainsKey(position)) candidates[position] = true;
        }
        // Composed text keeps identifiers such as invoice numbers whole; Word breaks after their hyphens.
        bool identifier = !dashBreaksOnly && IsHyphenatedIdentifier(token);
        // Try short prefixes first. On long CJK or zero-width tokens, measuring every
        // overlapping prefix would make one line's layout quadratic in token length.
        long remainingMeasurementWork = Math.Max(4096L, 32L * token.Length);
        foreach (KeyValuePair<int, bool> candidate in candidates) {
            cancellationToken.ThrowIfCancellationRequested();
            if (candidate.Key <= 0 || candidate.Key >= token.Length) continue;
            if (identifier && !candidate.Value && IsHyphenCharacter(token[candidate.Key - 1])) continue;
            int length = candidate.Key + (candidate.Value ? 1 : 0);
            if (length > remainingMeasurementWork) break;
            remainingMeasurementWork -= length;
            string text = token.Substring(0, candidate.Key);
            if (candidate.Value) text += "-";
            double width = measure(dashBreaksOnly ? PdfTextLineBreakRules.WithoutEndingWideSpaces(text) : text);
            if (width > available && (candidate.Value || rules?.OnlyDashes != true || measure(token.Substring(0, candidate.Key - 1)) > available)) continue;
            head = text;
            headWidth = width;
            consumed = candidate.Key;
            addedHyphen = candidate.Value;
        }
        return consumed > 0;
    }

    // Positions in the token, and whether a line that ends there shows a hyphen the text does not have. The rules decide after which dashes imported text breaks; the text before the token in the same
    // word matters between ideographs. A word of several runs can follow different rules at each character.
    private static SortedDictionary<int, bool> GetLineEndBreakPositions(string token, string precedingText, bool dashBreaksOnly,
        bool ideographicBreaks, PdfTextLineBreakRules rules, System.Threading.CancellationToken cancellationToken,
        Func<int, PdfTextLineBreakRules>? rulesAt = null) {
        var candidates = new SortedDictionary<int, bool>();
        if (dashBreaksOnly && precedingText.Length > 0) {
            foreach (KeyValuePair<int, bool> candidate in GetLineEndBreakPositions(precedingText + token, "", dashBreaksOnly, ideographicBreaks, rules, cancellationToken,
                         rulesAt == null ? null : index => rulesAt(Math.Max(0, index - precedingText.Length))))
                if (candidate.Key > precedingText.Length) candidates[candidate.Key - precedingText.Length] = candidate.Value;
            return candidates;
        }
        foreach (int position in OfficeTextLineBreaks.GetBreakPositions(token, allowCjkBreaks: true, cancellationToken)) {
            if (!dashBreaksOnly || position > 0 && position <= token.Length && (rules.UsesContext && rules.Dashes.Contains(token[position - 1]) ||
                ideographicBreaks && (IsEastAsianText(token[position - 1]) || position < token.Length && IsEastAsianText(token[position])))) candidates[position] = false;
        }
        if (dashBreaksOnly && ideographicBreaks) {
            for (int index = 1; index < token.Length; index++)
                if ((rulesAt?.Invoke(index) ?? rules).BreaksAroundMarks && BreaksBetweenEastAsianMarks(token, index)) candidates[index] = false;
        }
        if (dashBreaksOnly) {
            for (int index = 1; index < token.Length; index++)
                if (rules.UsesContext
                        // The Unicode rules keep 2023-2024 together; joiners and combining marks after the hyphen are not digits.
                        ? index > 1 && IsHyphenCharacter(token[index - 1]) && token[index - 1] != '\u2011' &&
                            char.IsLetterOrDigit(token[index - 2]) && char.IsDigit(token[index])
                        : (rulesAt?.Invoke(index - 1) ?? rules).BreaksBetween(token[index - 1], token, index, rulesAt?.Invoke(index) ?? rules)) candidates[index] = token[index - 1] == PdfTextLineBreakRules.OptionalHyphen;
        }
        return candidates;
    }

    // Two East Asian characters, or one beside a mark both scripts share, a letter or a digit.
    private static bool BreaksBetweenEastAsianMarks(string text, int index) {
        char before = text[index - 1], after = text[index];
        return !char.IsLowSurrogate(after) && (IsEastAsianText(before) || IsEastAsianText(after)) &&
            (IsEastAsianText(before) || IsShared(before)) && (IsEastAsianText(after) || IsShared(after)) &&
            CharUnicodeInfo.GetUnicodeCategory(after) is not (UnicodeCategory.NonSpacingMark or UnicodeCategory.EnclosingMark or UnicodeCategory.SpacingCombiningMark);

        static bool IsShared(char value) => char.IsLetterOrDigit(value) || value is '%' or '\u00B0' or '\u00B7' or '\u2014' or '\u2018' or '\u2019' or '\u201C' or '\u201D' or
            '\u2025' or '\u2026' or '\u2103';
    }

    private static PdfTextLineBreakRules GetDefaultLineBreakRules(PdfCreateOptions? options) =>
        options?.UseFontUnitTextLayout == true ? PdfTextLineBreakRules.Default : PdfTextLineBreakRules.Unicode;

    // CJK symbols, kana, ideographs, compatibility and full-width forms, and the surrogates of supplementary ideographs.
    // Hangul separates words with spaces, so its words stay whole.
    internal static bool IsEastAsianText(char value) =>
        value >= '\u2E80' && value <= '\uA4CF' ||
        value >= '\uD840' && value <= '\uD8BF' || value >= '\uF900' && value <= '\uFAFF' ||
        value >= '\uFE30' && value <= '\uFE6F' || value >= '\uFF00' && value <= '\uFFEF';

    // Text in scripts that write words without spaces between them, which break by their own rules.
    private static bool HasUnspacedScript(string text) => text.Any(character => IsEastAsianText(character) && character != '\u3000' ||
        character >= '\u0E00' && character <= '\u0EFF' || character >= '\u1000' && character <= '\u109F' || character >= '\u1780' && character <= '\u17FF');

    // The last position in a word made of several runs where Word may end the line after a hyphen or dash that still
    // fits: a position in the token, or beyond its length when the break is in one of the following runs. 0 without one.
    private static (int Consumed, double Width) FindDashBreakAcrossRuns(string token, double tokenWidth, IReadOnlyList<RichSeg>? parts, double available,
        string precedingText, Func<string, double> measureToken, PdfCreateOptions? options, PdfTextLineBreakRules? rules, System.Threading.CancellationToken cancellationToken) {
        if (available <= 0D) return (0, 0D);
        parts ??= Array.Empty<RichSeg>();
        // A word this long has no line of its own; its pieces are placed one by one.
        int room = 4096 - token.Length;
        if (room < 0 || parts.Count > 4096) return (0, 0D);
        foreach (RichSeg part in parts)
            if ((room -= part.Text.Length) < 0) return (0, 0D);
        string word = token + string.Concat(parts.Select(part => part.Text));
        long remainingMeasurementWork = Math.Max(4096L, 32L * word.Length);
        rules ??= GetDefaultLineBreakRules(options);
        PdfTextLineBreakRules[]? wordRules = null;
        if (parts.Any(part => (part.LineBreakRules ?? GetDefaultLineBreakRules(options)) != rules)) {
            wordRules = new PdfTextLineBreakRules[word.Length];
            int offset = 0;
            while (offset < token.Length) wordRules[offset++] = rules;
            foreach (RichSeg part in parts)
                for (int index = 0; index < part.Text.Length; index++) wordRules[offset++] = part.LineBreakRules ?? GetDefaultLineBreakRules(options);
        }
        int found = 0;
        double foundWidth = 0D;
        foreach (KeyValuePair<int, bool> candidate in GetLineEndBreakPositions(word, precedingText, dashBreaksOnly: true, options?.BreaksBetweenIdeographs == true,
                     rules, cancellationToken, wordRules == null ? null : index => wordRules[index])) {
            int position = candidate.Key;
            string hyphen = candidate.Value ? "-" : string.Empty;
            if (position <= 0 || position >= word.Length) continue;
            if ((remainingMeasurementWork -= position + 1) < 0) break;
            bool endsInToken = position < token.Length || position == token.Length && PdfTextLineBreakRules.IsWideSpace(word[position - 1]);
            double width = endsInToken || candidate.Value && position == token.Length
                ? measureToken(PdfTextLineBreakRules.WithoutEndingWideSpaces(word.Substring(0, position)) + hyphen) : tokenWidth;
            int start = token.Length;
            for (int index = 0; index < parts.Count && start < position && width <= available; index++) {
                RichSeg part = parts[index];
                string fragment = position - start > part.Text.Length ? part.Text
                    : PdfTextLineBreakRules.WithoutEndingWideSpaces(part.Text.Substring(0, position - start)) + hyphen;
                width += MeasureRichText(fragment, part.Font, part.NamedFont, part.FontSize, part.Baseline, options,
                    part.FeatureSettings, part.HorizontalTextScaling, part.CharacterSpacing, part.TextDirection);
                start += part.Text.Length;
            }
            if (width > available) {
                // Text after an optional hyphen can still fit where only the hyphen shown there does not.
                if (candidate.Value && width - (position <= token.Length ? measureToken(hyphen) : MeasureHyphenAt(position)) <= available) continue;
                break;
            }
            found = position;
            foundWidth = width;
        }
        return (found, foundWidth);

        double MeasureHyphenAt(int position) {
            int end = token.Length;
            return MeasureHyphen(parts.First(part => (end += part.Text.Length) >= position), options);
        }
    }

    // The wide spaces at the end of a line take no room, whatever runs they are in. An underline or another decoration covers
    // them up to the end of the line, which text that is stretched reaches by itself.
    // Justification decides which lines are stretched, so it takes that part away again from those that are.
    private static void HangEndingWideSpaces(List<RichSeg> line, double availableWidth, bool stretched, PdfCreateOptions? options) {
        var decorated = new Stack<(RichSeg Segment, double Hanging)>();
        for (int index = line.Count - 1; index >= 0; index--) {
            RichSeg segment = line[index];
            // The spaces before a tab stand inside the line.
            if (segment.InlineElement != null || segment.Text.Length == 0 && segment.LeadingIsTab) break;
            if (segment.Text.Length == 0) continue;
            string text = PdfTextLineBreakRules.WithoutEndingWideSpaces(segment.Text);
            if (text.Length == segment.Text.Length) break;
            segment.MeasuredWidth = Measure(text);
            if (!stretched && (segment.Underline || segment.Strike || segment.BackgroundColor.HasValue))
                decorated.Push((segment, Measure(segment.Text) - segment.MeasuredWidth));
            if (text.Length > 0 || segment.LeadingSpace) break;

            double Measure(string part) => MeasureRichText(part, segment.Font, segment.NamedFont, segment.FontSize, segment.Baseline, options,
                segment.FeatureSettings, segment.HorizontalTextScaling, segment.CharacterSpacing, segment.TextDirection);
        }
        if (decorated.Count == 0) return;
        double remaining = availableWidth - MeasureRichLineWidth(line);
        foreach ((RichSeg segment, double hanging) in decorated) {
            double kept = Math.Min(hanging, Math.Max(0D, remaining));
            segment.MeasuredWidth += kept;
            remaining -= kept;
        }
    }

    private static bool FollowsWordLines(PdfTextWhitespaceMode whitespaceMode, PdfCreateOptions? options) =>
        whitespaceMode != PdfTextWhitespaceMode.Collapse && options?.UseFontUnitTextLayout == true;

    // Whether a line can end after a space of the token that does not separate words here, such as an en space.
    private static bool BreaksAfterInnerSpace(string token) {
        for (int index = 1; index < token.Length; index++)
            if ((token[index - 1] == '\u200B' || PdfTextLineBreakRules.IsWideSpace(token[index - 1])) &&
                PdfTextLineBreakRules.Default.BreaksBetween(token[index - 1], token, index)) return true;
        return false;
    }

    // Whether a word that earlier runs began can end a line right before the token, whose own rules may differ.
    private static bool StartsAtLineEndBreak(string precedingText, string token, PdfCreateOptions? options, PdfTextLineBreakRules? rules,
        PdfTextLineBreakRules? tokenRules, System.Threading.CancellationToken cancellationToken) {
        if (precedingText.Length == 0 || token.Length == 0) return false;
        bool ideographicBreaks = options?.BreaksBetweenIdeographs == true;
        char last = precedingText[precedingText.Length - 1];
        // Only the text around the boundary decides, so a long run is not scanned again.
        rules ??= GetDefaultLineBreakRules(options);
        if (!rules.UsesContext && rules.BreaksBetween(last, token, 0, tokenRules ?? GetDefaultLineBreakRules(options))) return true;
        if (!rules.UsesContext && !(ideographicBreaks && (IsEastAsianText(last) || IsEastAsianText(token[0])))) return false;
        string following = token.Length > 64 ? token.Substring(0, 64) : token;
        return GetLineEndBreakPositions(precedingText + following, "", dashBreaksOnly: true, ideographicBreaks, rules, cancellationToken,
            tokenRules == null ? null : index => index < precedingText.Length ? rules : tokenRules).ContainsKey(precedingText.Length);
    }

    // The end of the line's last word that belongs to earlier runs, when the next token continues it.
    private static string GetUnfinishedWord(List<RichSeg> line) {
        string word = string.Empty;
        for (int index = line.Count - 1; index >= 0 && word.Length < 64; index--) {
            RichSeg segment = line[index];
            if (segment.InlineElement != null || segment.EndsWithTextSeparator || segment.EndsWithHardBreak) break;
            int remaining = 64 - word.Length;
            word = (segment.Text.Length > remaining ? segment.Text.Substring(segment.Text.Length - remaining) : segment.Text) + word;
            if (segment.LeadingSpace) break;
        }
        return word;
    }

    private static bool IsHyphenatedIdentifier(string token) {
        bool hasDigit = false, hasHyphen = false;
        foreach (char ch in token) {
            if (char.IsDigit(ch)) hasDigit = true;
            else if (IsHyphenCharacter(ch)) hasHyphen = true;
            else if (!char.IsLetter(ch) && ch != '.' && ch != '/' && ch != '_' && ch != '#') return false;
        }
        return hasDigit && hasHyphen;
    }

    private static bool IsHyphenCharacter(char ch) => ch == '-' || ch == '\u2010' || ch == '\u2011';
}
