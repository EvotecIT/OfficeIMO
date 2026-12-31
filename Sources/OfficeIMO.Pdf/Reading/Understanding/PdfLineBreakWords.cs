using System.Globalization;

namespace OfficeIMO.Pdf;

/// <summary>How the text of a line goes on in the next line of the same paragraph.</summary>
internal enum PdfLineJoin {
    /// <summary>A space separates the lines.</summary>
    Space,
    /// <summary>The line ends within a hyphenated word: the hyphen stays and no space follows.</summary>
    Hyphen,
    /// <summary>The line ends within a word that was divided to fit the line: neither its hyphen nor a space belongs to it.</summary>
    Word
}

/// <summary>
/// Decides what a hyphen at the end of a line means from the words the document itself uses elsewhere, so that no
/// dictionary and no language setting is needed: "informa-|tion" where "information" is a word of the document,
/// "well-|known" where "well-known" is one.
/// </summary>
internal sealed class PdfLineBreakWords {
    private const char HyphenKey = '-';
    private readonly Dictionary<string, int> _words = new(StringComparer.Ordinal);
    private readonly HashSet<string> _afterOpenHyphen = new(StringComparer.Ordinal);
    private bool _dividesWords;

    private PdfLineBreakWords() { }

    /// <summary>Reads the words of the document, or returns null when no line ends with a hyphen.</summary>
    internal static PdfLineBreakWords? Read(IReadOnlyList<PdfUnderstandingSemanticElement>[] pages, PdfUnderstandingWorkBudget budget) {
        var breaks = new List<(string Before, string After)>();
        ForEachLine(pages, budget, (line, next) => {
            if (next is not null && TryGetBreak(line, next, out string before, out string after)) breaks.Add((before, after));
        });
        if (breaks.Count == 0) return null;

        var words = new PdfLineBreakWords();
        bool continues = false;
        ForEachLine(pages, budget, (line, next) => {
            bool divided = next is not null && TryGetBreak(line, next, out _, out _);
            words.Add(line, continues, divided);
            continues = divided;
        });
        int divides = 0, keeps = 0;
        foreach ((string before, string after) in breaks) {
            budget.Consume();
            int joined = words.Count(before + after), hyphenated = words.Count(before + HyphenKey + after);
            if (joined > hyphenated) divides++;
            else if (hyphenated > joined) keeps++;
        }
        words._dividesWords = divides >= 3 && divides >= keeps * 4;
        return words;
    }

    internal PdfLineJoin GetJoin(string line, string next) {
        string start = next.TrimStart();
        string end = line.TrimEnd();
        if (end.Length < 2 || start.Length == 0 || !IsHyphen(end[end.Length - 1])) return PdfLineJoin.Space;
        // Some languages repeat the hyphen of a hyphenated word on the next line.
        if (IsHyphen(start[0]) && start.Length > 1 && char.IsLetter(start[1]) && char.IsLetter(end[end.Length - 2])) return PdfLineJoin.Word;
        if (!TryGetBreak(end, start, out string before, out string after)) return PdfLineJoin.Space;
        if (end[end.Length - 1] == '\u00AD') return PdfLineJoin.Word;
        int joined = Count(before + after), hyphenated = Count(before + HyphenKey + after);
        if (joined > hyphenated) return PdfLineJoin.Word;
        if (hyphenated > 0) return PdfLineJoin.Hyphen;
        // Codes, ranges and versions divide like words only when the document shows them whole.
        if (HasDigit(before) || HasDigit(after)) return PdfLineJoin.Space;
        // "pre- and postwar": the hyphen stands for a word left out.
        if (_afterOpenHyphen.Contains(after)) return PdfLineJoin.Space;
        bool lowercase = char.IsLower(end[end.Length - 2]) && char.IsLower(start[0]);
        return _dividesWords && lowercase && before.Length > 1 && after.Length > 1 && (Count(before) == 0 || Count(after) == 0)
            ? PdfLineJoin.Word
            : PdfLineJoin.Hyphen;
    }

    private int Count(string word) => _words.TryGetValue(word, out int count) ? count : 0;

    private void Add(string line, bool continues, bool divided) {
        string text = line.Trim();
        string? previous = null;
        int end = divided ? GetWordStart(text, text.Length - 1) : text.Length;
        for (int index = 0; index < end;) {
            if (!IsWordCharacter(text[index])) {
                // An open hyphen at the end of a word, then a space and a word.
                if (previous is not null && IsHyphen(text[index]) && index + 2 < end && text[index + 1] == ' ' && char.IsLetter(text[index + 2])) {
                    int openEnd = GetWordEnd(text, index + 2);
                    _afterOpenHyphen.Add(Normalize(text, index + 2, openEnd));
                }
                if (!IsHyphen(text[index]) || index + 1 >= end || !IsWordCharacter(text[index + 1])) previous = null;
                index++;
                continue;
            }
            int wordEnd = GetWordEnd(text, index);
            // The rest of a word divided at the end of the line above is not a word by itself.
            if (index > 0 || !continues) {
                string word = Normalize(text, index, wordEnd);
                bool compound = previous is not null || wordEnd + 1 < text.Length && IsHyphen(text[wordEnd]) && IsWordCharacter(text[wordEnd + 1]);
                if (previous is not null) Increment(previous + HyphenKey + word);
                if (!compound) Increment(word);
                previous = word;
            }
            index = wordEnd;
        }
    }

    private void Increment(string word) => _words[word] = Count(word) + 1;

    private static void ForEachLine(IReadOnlyList<PdfUnderstandingSemanticElement>[] pages, PdfUnderstandingWorkBudget budget, Action<string, string?> read) {
        foreach (IReadOnlyList<PdfUnderstandingSemanticElement> elements in pages) {
            foreach (PdfUnderstandingSemanticElement element in elements) {
                IReadOnlyList<PdfUnderstandingLine> lines = element.Region.Lines;
                budget.Consume(1 + lines.Count);
                for (int index = 0; index < lines.Count; index++) read(lines[index].Text, index + 1 < lines.Count ? lines[index + 1].Text : null);
            }
        }
    }

    /// <summary>The parts of a word on both sides of a line end, unless they belong to an address or a path.</summary>
    private static bool TryGetBreak(string line, string next, out string before, out string after) {
        before = after = string.Empty;
        int hyphen = line.Length - 1;
        while (hyphen >= 0 && char.IsWhiteSpace(line[hyphen])) hyphen--;
        int first = 0;
        while (first < next.Length && char.IsWhiteSpace(next[first])) first++;
        if (hyphen < 1 || !IsHyphen(line[hyphen]) || first == next.Length || !IsWordCharacter(line[hyphen - 1]) || !IsWordCharacter(next[first])) return false;
        for (int index = hyphen - 1; index >= 0 && !char.IsWhiteSpace(line[index]); index--) {
            if (line[index] is '/' or '\\' or '@' or '=' or '&' or '_' or '.') return false;
        }
        before = Normalize(line, GetWordStart(line, hyphen), hyphen);
        after = Normalize(next, first, GetWordEnd(next, first));
        return true;
    }

    private static int GetWordStart(string text, int end) {
        while (end > 0 && IsWordCharacter(text[end - 1])) end--;
        return end;
    }

    private static int GetWordEnd(string text, int start) {
        while (start < text.Length && IsWordCharacter(text[start])) start++;
        return start;
    }

    private static string Normalize(string text, int start, int end) => text.Substring(start, end - start).ToLowerInvariant();

    private static bool HasDigit(string word) {
        foreach (char value in word) {
            if (char.IsDigit(value)) return true;
        }
        return false;
    }

    private static bool IsHyphen(char value) => value is HyphenKey or '\u2010' or '\u00AD';

    // Marks and the halves of characters beyond the basic plane belong to the word they stand in.
    private static bool IsWordCharacter(char value) => char.IsLetterOrDigit(value) || char.IsSurrogate(value) ||
        value > 0x02FF && CharUnicodeInfo.GetUnicodeCategory(value) is UnicodeCategory.NonSpacingMark or UnicodeCategory.SpacingCombiningMark;
}
