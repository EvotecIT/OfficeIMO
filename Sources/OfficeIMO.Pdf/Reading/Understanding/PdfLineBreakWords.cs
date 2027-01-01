using System.Globalization;
using System.Text;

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
    private const char HyphenKey = '-', SoftHyphen = '\u00AD';
    // Shorter parts, such as "re" or "up", are syllables just as often.
    private const int PartLength = 4;
    // Longer runs of letters, such as encoded data, are no words.
    private const int MaximumWordLength = 100;
    private readonly Dictionary<string, int> _words = new(StringComparer.Ordinal);
    private readonly HashSet<string> _afterOpenHyphen = new(StringComparer.Ordinal);
    // The longer parts of the words written with a hyphen, those words themselves where both parts are in small letters, and all with a longer first part.
    private readonly HashSet<string> _firstParts = new(StringComparer.Ordinal), _lastParts = new(StringComparer.Ordinal), _compounds = new(StringComparer.Ordinal),
        _hyphenated = new(StringComparer.Ordinal);
    // The first parts that several of those words share.
    private readonly HashSet<string> _sharedFirstParts = new(StringComparer.Ordinal);
    private readonly HashSet<string> _dividedCompounds = new(StringComparer.Ordinal);
    private bool _dividesWords, _dividesSomeWords, _joinsCompounds;

    // Words that follow the open hyphen of "pre- and postwar" in the languages that write it that way.
    private static readonly HashSet<string> Conjunctions = new(StringComparer.Ordinal) {
        "and", "or", "to", "und", "oder", "bzw", "bis", "et", "ou", "y", "o", "e", "en", "of", "i", "oraz", "lub", "och", "og"
    };

    private PdfLineBreakWords() { }

    /// <summary>Reads the words of the document, or returns null when no line, also in a table cell, ends with a hyphen.</summary>
    internal static PdfLineBreakWords? Read(IReadOnlyList<PdfUnderstandingSemanticElement>[] pages,
        IReadOnlyList<PdfUnderstandingTableCandidate>[] tables, PdfUnderstandingWorkBudget budget) {
        var breaks = new List<(string Before, string After)>();
        ForEachLine(pages, budget, (line, next) => {
            if (next is not null && TryGetBreak(line, next, out string before, out string after)) breaks.Add((before, after));
        });
        if (breaks.Count == 0 && !HasDividedCell(tables, budget)) return null;

        var words = new PdfLineBreakWords();
        bool continues = false;
        ForEachLine(pages, budget, (line, next) => {
            // The piece before a hyphen at the end of a line isn't a word by itself, whatever follows the line.
            string end = line.TrimEnd();
            words.Add(line, continues, divided: end.Length > 1 && IsHyphen(end[end.Length - 1]) && IsWordCharacter(end[end.Length - 2]));
            continues = next is not null && TryGetBreak(line, next, out _, out _);
        });
        int divides = 0, keeps = 0;
        foreach ((string before, string after) in breaks) {
            budget.Consume();
            int joined = words.Count(before + after), hyphenated = words.Count(before + HyphenKey + after);
            if (joined > hyphenated) divides++;
            // "W-|2" says nothing about ordinary words.
            else if (hyphenated > joined && !HasDigit(before) && !HasDigit(after)) keeps++;
        }
        words._dividesSomeWords = divides >= 3;
        words._dividesWords = divides >= 3 && divides >= keeps * 4;
        // A language such as German writes its compounds as one word, so that two known words say nothing about the hyphen.
        words._joinsCompounds = divides >= 20 && keeps == 0 && words._compounds.Count < 3;
        if (words._compounds.Count >= 3) words.FindDividedCompounds(breaks, budget);
        return words;
    }

    /// <summary>
    /// Finds the breaks at the hyphen of a compound that the document has nowhere else: "task-|specific" where "task-based" and
    /// "task-oriented" are two of its words, or where "language-specific" is one and "task" or "specific" stands there on its own.
    /// One such word with the same first part is enough if the second part is a word, or begins one as in "specifically": "after-school" doesn't tell about "after-|noon".
    /// The rest of a divided word, as in "general-|ization", ends other words too.
    /// </summary>
    private void FindDividedCompounds(List<(string Before, string After)> breaks, PdfUnderstandingWorkBudget budget) {
        var endings = new Dictionary<string, List<string>>(StringComparer.Ordinal);
        var joined = new Dictionary<string, string>(StringComparer.Ordinal);
        string[]? sorted = null;
        foreach ((string before, string after) in breaks) {
            if (before.Length < PartLength || after.Length < PartLength) continue;
            // The rest of a word can look like the second part of a compound, as in "misunder-|standing" where "long-standing" is one.
            bool first = _sharedFirstParts.Contains(before) || _firstParts.Contains(before) && BeginsWord(after);
            if (!first && (!_lastParts.Contains(after) || Count(before) == 0 && Count(after) == 0)) continue;
            string compound = before + HyphenKey + after;
            if (!_dividedCompounds.Add(compound)) continue;
            joined[before + after] = compound;
            if (!endings.TryGetValue(after, out List<string>? compounds)) endings.Add(after, compounds = new List<string>());
            compounds.Add(compound);
        }
        if (joined.Count == 0) return;
        foreach (string word in _words.Keys) {
            budget.Consume();
            if (word.Length > MaximumWordLength || word.IndexOf(HyphenKey) > 0) continue;
            for (int start = 1; start <= word.Length - PartLength; start++) {
                if (endings.TryGetValue(word.Substring(start), out List<string>? compounds)) _dividedCompounds.ExceptWith(compounds);
            }
            for (int length = 2 * PartLength; length < word.Length; length++) {
                if (joined.TryGetValue(word.Substring(0, length), out string? compound)) _dividedCompounds.Remove(compound);
            }
        }

        bool BeginsWord(string part) {
            if (sorted is null) {
                budget.Consume(_words.Count);
                sorted = _words.Keys.ToArray();
                Array.Sort(sorted, StringComparer.Ordinal);
            }
            int index = Array.BinarySearch(sorted, part, StringComparer.Ordinal);
            return index >= 0 || ~index < sorted.Length && sorted[~index].StartsWith(part, StringComparison.Ordinal);
        }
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
        // "pre- and postwar": the hyphen stands for a word left out.
        if (_afterOpenHyphen.Contains(after) || Conjunctions.Contains(after)) return PdfLineJoin.Space;
        // "state-of-the-art": the word has a hyphen already.
        int wordStart = GetWordStart(end, end.Length - 1);
        if (wordStart > 1 && IsHyphen(end[wordStart - 1])) return PdfLineJoin.Hyphen;
        // Codes, ranges and versions, such as "COVID-19", keep their hyphen unless the document shows them without it.
        if (HasDigit(before) || HasDigit(after)) return PdfLineJoin.Hyphen;
        bool lowercase = char.IsLower(end[end.Length - 2]) && char.IsLower(start[0]);
        if (lowercase && char.IsLower(end[wordStart]) && _dividedCompounds.Contains(before + HyphenKey + after)) return PdfLineJoin.Hyphen;
        // Neither part is a word of the document, or at least one is not where line ends nearly always divide words.
        bool unknown = _joinsCompounds || (_dividesWords ? Count(before) == 0 || Count(after) == 0 : _dividesSomeWords && Count(before) == 0 && Count(after) == 0);
        return unknown && lowercase && before.Length > 1 && after.Length > 1
            ? PdfLineJoin.Word
            : PdfLineJoin.Hyphen;
    }

    /// <summary>Joins the words that line ends divided in text whose lines are joined by spaces already, such as a table cell.</summary>
    internal string JoinDividedWords(string text) {
        const int longestWord = 256;
        StringBuilder? joined = null;
        // Everything before this place is in the joined text already.
        int copied = 0;
        for (int index = text.IndexOf(' '); index >= 0 && index + 1 < text.Length; index = text.IndexOf(' ', index + 1)) {
            if (index == 0 || !IsHyphen(text[index - 1])) continue;
            joined ??= new StringBuilder(text.Length);
            joined.Append(text, copied, index - copied);
            copied = index;
            // Only the words beside the space decide.
            int start = joined.Length, end = index + 1;
            while (start > 0 && joined.Length - start < longestWord && !char.IsWhiteSpace(joined[start - 1])) start--;
            while (end < text.Length && end - index <= longestWord && !char.IsWhiteSpace(text[end])) end++;
            PdfLineJoin join = GetJoin(joined.ToString(start, joined.Length - start), text.Substring(index + 1, end - index - 1));
            if (join == PdfLineJoin.Space) continue;
            if (join == PdfLineJoin.Word) joined.Length--;
            copied++;
        }
        return joined is null ? text : joined.Append(text, copied, text.Length - copied).ToString();
    }

    private static bool HasDividedCell(IReadOnlyList<PdfUnderstandingTableCandidate>[] tables, PdfUnderstandingWorkBudget budget) {
        foreach (PdfUnderstandingTableCandidate table in tables.SelectMany(static page => page)) {
            foreach (string cell in table.Rows.SelectMany(static row => row)) {
                budget.Consume();
                for (int index = cell.IndexOf(' '); index > 0; index = cell.IndexOf(' ', index + 1)) {
                    if (index > 1 && IsHyphen(cell[index - 1]) && IsWordCharacter(cell[index - 2])) return true;
                }
            }
        }
        return false;
    }

    private int Count(string word) => _words.TryGetValue(word, out int count) ? count : 0;

    private void Add(string line, bool continues, bool divided) {
        string text = line.Trim();
        string? previous = null;
        int previousStart = 0;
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
                if (previous is not null) {
                    Increment(previous + HyphenKey + word);
                    // A soft hyphen only marks where a word can be divided.
                    bool hyphenated = text[index - 1] != SoftHyphen;
                    if (hyphenated && previous.Length >= PartLength && _hyphenated.Add(previous + HyphenKey + word) && !_firstParts.Add(previous)) _sharedFirstParts.Add(previous);
                    if (hyphenated && word.Length >= PartLength) _lastParts.Add(word);
                    if (hyphenated && previous.Length >= PartLength && word.Length >= PartLength && char.IsLower(text[previousStart]) && char.IsLower(text[index])) _compounds.Add(previous + HyphenKey + word);
                }
                if (!compound) Increment(word);
                previous = word;
                previousStart = index;
            }
            index = wordEnd;
        }
    }

    private void Increment(string word) => _words[word] = Count(word) + 1;

    private static void ForEachLine(IReadOnlyList<PdfUnderstandingSemanticElement>[] pages, PdfUnderstandingWorkBudget budget, Action<string, string?> read) {
        foreach (IReadOnlyList<PdfUnderstandingSemanticElement> elements in pages) {
            // A word can go on in the next element, at the top of the next column for example.
            string? line = null;
            foreach (PdfUnderstandingSemanticElement element in elements) {
                IReadOnlyList<PdfUnderstandingLine> lines = element.Region.Lines;
                budget.Consume(1 + lines.Count);
                for (int index = 0; index < lines.Count; index++) {
                    if (line is not null) read(line, lines[index].Text);
                    line = lines[index].Text;
                }
            }
            if (line is not null) read(line, null);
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
