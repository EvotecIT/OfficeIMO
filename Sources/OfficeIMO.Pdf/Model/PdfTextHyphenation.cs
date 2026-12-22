using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>Automatic hyphenation of imported text: the language's patterns and the document's limits on using them.</summary>
internal sealed class PdfTextHyphenation {
    // Imported text never leaves fewer letters than this to start the next line, whatever the language's patterns allow.
    private const int TrailingLetters = 3;

    internal PdfTextHyphenation(string language, double zone, int consecutiveLimit, bool skipCapitals) {
        Language = language;
        Zone = zone;
        ConsecutiveLimit = consecutiveLimit;
        SkipCapitals = skipCapitals;
    }

    internal string Language { get; }

    /// <summary>The space, in points, a line may leave at its end before the next word is hyphenated.</summary>
    internal double Zone { get; }

    /// <summary>The most lines in a row that may end with an automatic hyphen, or 0 for no limit.</summary>
    internal int ConsecutiveLimit { get; }

    internal bool SkipCapitals { get; }

    internal IReadOnlyList<int> GetBreakpoints(string token) {
        if (SkipCapitals && string.Equals(token, token.ToUpperInvariant(), StringComparison.Ordinal)) return Array.Empty<int>();
        int end = token.Length;
        while (end > 0 && char.IsPunctuation(token[end - 1])) end--;
        return OfficeTextHyphenationPatterns.GetBreakpoints(token, Language).Where(point => end - point >= TrailingLetters).ToArray();
    }
}
