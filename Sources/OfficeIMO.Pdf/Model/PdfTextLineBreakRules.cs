namespace OfficeIMO.Pdf;

/// <summary>Where imported text may end a line inside a word: after which dashes, and which characters may not start the next line.</summary>
internal sealed class PdfTextLineBreakRules {
    /// <summary>Hyphens, dashes and zero-width spaces end a line whatever stands around them, as in Microsoft Word.</summary>
    internal static readonly PdfTextLineBreakRules Default = new("-\u2010\u2012\u2013\u2014", string.Empty);

    /// <summary>
    /// Hyphens and dashes end a line where the Unicode rules allow it, and hyphens also between a letter or digit and a
    /// digit. Text that does not follow Microsoft Word's line layout uses these.
    /// </summary>
    internal static readonly PdfTextLineBreakRules Unicode = new("-\u2010\u2013\u2014", string.Empty) { UsesContext = true };

    internal PdfTextLineBreakRules(string dashes, string notAtLineStart) {
        Dashes = dashes;
        NotAtLineStart = notAtLineStart;
    }

    /// <summary>Whether the Unicode line-break rules decide which of the dashes end a line.</summary>
    internal bool UsesContext { get; private set; }

    /// <summary>The dashes a line can end with.</summary>
    internal string Dashes { get; }

    /// <summary>Characters that stay on the line of the dash before them.</summary>
    internal string NotAtLineStart { get; }

    /// <summary>Whether a line can end before a character of the text because of the one that precedes it.</summary>
    internal bool BreaksBetween(char before, string text, int index) =>
        (before == '\u200B' || Dashes.Contains(before)) && !NotAtLineStart.Contains(text[index]) &&
        System.Globalization.CharUnicodeInfo.GetUnicodeCategory(text, index) is not (System.Globalization.UnicodeCategory.NonSpacingMark or
            System.Globalization.UnicodeCategory.EnclosingMark or System.Globalization.UnicodeCategory.SpacingCombiningMark);
}
