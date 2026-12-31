using System.Text;

namespace OfficeIMO.Pdf;

/// <summary>
/// Decides how two source lines continue in reflowed text. A hyphen that only divides a word at the end of a line is
/// left out; the document's own words tell it from the hyphen of a compound such as "well-known".
/// </summary>
internal sealed class PdfLogicalLineJoiner {
    private readonly HashSet<string> _words = new(StringComparer.Ordinal);
    private readonly HashSet<string> _compounds = new(StringComparer.OrdinalIgnoreCase);

    internal PdfLogicalLineJoiner(IReadOnlyList<PdfLogicalPage> pages, CancellationToken cancellationToken) {
        foreach (PdfLogicalPage page in pages) {
            cancellationToken.ThrowIfCancellationRequested();
            foreach (PdfLogicalTextBlock line in page.TextBlocks) AddWords(line.Text);
        }
    }

    /// <summary>
    /// Returns how many characters at the end of <paramref name="line"/> are left out and whether a space follows it
    /// when <paramref name="next"/> continues the text.
    /// </summary>
    internal (int Dropped, bool Space) Join(string line, string next) {
        int end = line.Length;
        if (end < 2 || next.Length == 0 || !IsHyphen(line[end - 1]) || !char.IsLetterOrDigit(line[end - 2]) || !char.IsLetterOrDigit(next[0])) return (0, true);
        if (line[end - 1] == '\u00AD') return (1, false);
        int tokenStart = end - 1;
        while (tokenStart > 0 && !char.IsWhiteSpace(line[tokenStart - 1])) tokenStart--;
        if (char.IsUpper(next[0]) && char.IsLetter(line[end - 2])) {
            // A name with a capital inside, such as "OfficeSuite", that the document also writes in one piece.
            int nameStart = end - 1, nameEnd = 0;
            while (nameStart > tokenStart && char.IsLetter(line[nameStart - 1])) nameStart--;
            while (nameEnd < next.Length && char.IsLetter(next[nameEnd])) nameEnd++;
            string name = line.Substring(nameStart, end - 1 - nameStart), rest = next.Substring(0, nameEnd);
            if (_words.Contains(name + rest)) return (1, false);
        }
        // Addresses, numbers and names ("COVID-19", "Anglo-Saxon") keep their hyphen.
        if (!char.IsLower(next[0]) || !char.IsLetter(line[end - 2]) || line.IndexOfAny(AddressCharacters, tokenStart, end - 1 - tokenStart) >= 0) return (0, false);

        int nextEnd = 0;
        while (nextEnd < next.Length && char.IsLetter(next[nextEnd])) nextEnd++;
        string second = next.Substring(0, nextEnd);
        // "pre- and postwar": the hyphen stands for the rest of the word.
        if (SuspendedAfter.Contains(second)) return (0, true);
        int firstStart = end - 1;
        while (firstStart > tokenStart && char.IsLetter(line[firstStart - 1])) firstStart--;
        string first = line.Substring(firstStart, end - 1 - firstStart);
        if (HasWord(first + second)) return (1, false);
        // "state-of-the-" is a compound already; so are two words that the document also uses on their own.
        bool compound = firstStart > tokenStart && IsHyphen(line[firstStart - 1]) || _compounds.Contains(first + "-" + second) ||
            first.Length > 1 && second.Length > 1 && HasWord(first) && _words.Contains(second);
        return compound ? (0, false) : (1, false);
    }

    /// <summary>Joins the words that line ends divided in text whose lines are joined by spaces already, such as a table cell.</summary>
    internal string JoinDividedWords(string text) {
        const int LongestWord = 256;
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
            while (start > 0 && joined.Length - start < LongestWord && !char.IsWhiteSpace(joined[start - 1])) start--;
            while (end < text.Length && end - index <= LongestWord && !char.IsWhiteSpace(text[end])) end++;
            (int dropped, bool space) = Join(joined.ToString(start, joined.Length - start), text.Substring(index + 1, end - index - 1));
            if (space) continue;
            joined.Length -= dropped;
            copied++;
        }
        return joined == null ? text : joined.Append(text, copied, text.Length - copied).ToString();
    }

    /// <summary>The place in the joined text where the line after <paramref name="line"/> begins, counted from the start of this line.</summary>
    internal int GetJoinedLength(string line, string next) {
        (int dropped, bool space) = Join(line, next);
        return line.Length - dropped + (space ? 1 : 0);
    }

    private static readonly char[] AddressCharacters = { '/', '\\', '@', ':', '_', '=', '.' };

    private static readonly HashSet<string> SuspendedAfter = new(StringComparer.Ordinal) {
        "and", "or", "to", "und", "oder", "bzw", "bis", "et", "ou", "y", "o", "e", "en", "of", "i", "oraz", "lub", "och", "og"
    };

    private static bool IsHyphen(char value) => value is '-' or '\u2010' or '\u00AD';

    private bool HasWord(string word) => _words.Contains(word) ||
        char.IsUpper(word[0]) && _words.Contains(char.ToLowerInvariant(word[0]) + word.Substring(1));

    private void AddWords(string text) {
        for (int index = 0; index < text.Length;) {
            if (!char.IsLetter(text[index])) {
                index++;
                continue;
            }
            int start = index;
            while (index < text.Length && char.IsLetter(text[index])) index++;
            bool afterHyphen = start > 0 && IsHyphen(text[start - 1]);
            bool beforeHyphen = index < text.Length && IsHyphen(text[index]);
            if (beforeHyphen) {
                int second = index + 1, secondEnd = second;
                while (secondEnd < text.Length && char.IsLetter(text[secondEnd])) secondEnd++;
                if (secondEnd > second) _compounds.Add(text.Substring(start, secondEnd - start));
            }
            // The parts of a compound and the pieces at the edges of a line are not words of their own.
            if (!afterHyphen && !beforeHyphen && start > 0) _words.Add(text.Substring(start, index - start));
        }
    }
}
