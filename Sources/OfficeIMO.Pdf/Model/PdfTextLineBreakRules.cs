namespace OfficeIMO.Pdf;

/// <summary>Where imported text may end a line inside a word: after which dashes, and which characters may not start the next line.</summary>
internal sealed class PdfTextLineBreakRules {
    /// <summary>Hyphens, dashes, en, em and four-per-em spaces and zero-width spaces end a line whatever stands around them, as in Microsoft Word.</summary>
    internal static readonly PdfTextLineBreakRules Default = new("-\u2010\u2012\u2013\u2014", string.Empty);

    /// <summary>
    /// Hyphens and dashes end a line where the Unicode rules allow it, and hyphens also between a letter or digit and a
    /// digit. Text that does not follow Microsoft Word's line layout uses these.
    /// </summary>
    internal static readonly PdfTextLineBreakRules Unicode = new("-\u2010\u2013\u2014", string.Empty) { UsesContext = true };

    /// <summary>Hyphens alone end a line, whatever stands around them, as in a cell of Microsoft Excel.</summary>
    internal static readonly PdfTextLineBreakRules Hyphens = new("-", string.Empty) { OnlyDashes = true };

    internal PdfTextLineBreakRules(string dashes, string notAtLineStart) {
        Dashes = dashes;
        NotAtLineStart = notAtLineStart;
    }

    /// <summary>A line that ends after this character shows a hyphen; anywhere else it is invisible.</summary>
    internal const char OptionalHyphen = '\u00AD';

    /// <summary>Whether the Unicode line-break rules decide which of the dashes end a line.</summary>
    internal bool UsesContext { get; private set; }

    /// <summary>
    /// Whether nothing but the dashes ends a line, also in text that does not follow Microsoft Word's line layout. The dash can
    /// stand past the end of the line, so the text in front of it decides whether it fits.
    /// </summary>
    internal bool OnlyDashes { get; private set; }

    /// <summary>The dashes a line can end with.</summary>
    internal string Dashes { get; }

    /// <summary>Characters that stay on the line of the dash before them.</summary>
    internal string NotAtLineStart { get; }

    /// <summary>What a line does with its East Asian punctuation marks to end one character later.</summary>
    internal PdfPunctuationFit Punctuation { get; private set; }

    /// <summary>Whether East Asian text can end a line at any of its characters, so punctuation marks start and end lines too.</summary>
    internal bool BreaksAroundMarks { get; private set; }

    /// <summary>Which adjacent marks close up when the text is kerned.</summary>
    internal PdfMarkPairs MarkPairs { get; private set; }

    internal PdfTextLineBreakRules WithPunctuation(PdfPunctuationFit punctuation) =>
        new(Dashes, NotAtLineStart) { UsesContext = UsesContext, Punctuation = punctuation, BreaksAroundMarks = BreaksAroundMarks, MarkPairs = MarkPairs };

    internal PdfTextLineBreakRules WithMarks(PdfMarkPairs pairs, bool breaksAroundMarks) =>
        new(Dashes, NotAtLineStart) { UsesContext = UsesContext, Punctuation = Punctuation, BreaksAroundMarks = breaksAroundMarks, MarkPairs = pairs };

    private PdfTextLineBreakRules? endingWithGap;

    /// <summary>These rules for a run whose last character carries the space between East Asian and Latin text.</summary>
    internal PdfTextLineBreakRules EndingWithGap => endingWithGap ??= WithPunctuation(Punctuation | PdfPunctuationFit.EndsWithGap);

    /// <summary>Whether a line can end before a character of the text because of the one that precedes it.</summary>
    internal bool BreaksBetween(char before, string text, int index) => BreaksBetween(before, text, index, this);

    /// <summary>
    /// Whether a line can end after a dash that follows these rules and before a character that follows <paramref name="next"/>:
    /// the run of that character decides whether it may start a line.
    /// </summary>
    internal bool BreaksBetween(char before, string text, int index, PdfTextLineBreakRules next) =>
        (!OnlyDashes && (before is '\u200B' or OptionalHyphen || IsWideSpace(before) && !IsWideSpace(text[index])) || Dashes.Contains(before)) && !next.NotAtLineStart.Contains(text[index]) &&
        System.Globalization.CharUnicodeInfo.GetUnicodeCategory(text, index) is not (System.Globalization.UnicodeCategory.NonSpacingMark or
            System.Globalization.UnicodeCategory.EnclosingMark or System.Globalization.UnicodeCategory.SpacingCombiningMark);

    /// <summary>The spaces of a fixed width a line can end with. Word keeps text at any other one, such as a thin space, together.</summary>
    internal static bool IsWideSpace(char value) => value is '\u2002' or '\u2003' or '\u2005' or '\u3000';

    /// <summary>The text without the wide spaces at its end, which hang past the end of a line.</summary>
    internal static string WithoutEndingWideSpaces(string text) {
        int length = text.Length;
        while (length > 0 && IsWideSpace(text[length - 1])) length--;
        return length == text.Length ? text : text.Substring(0, length);
    }
}
