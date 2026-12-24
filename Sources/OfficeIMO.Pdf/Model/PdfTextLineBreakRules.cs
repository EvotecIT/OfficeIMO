namespace OfficeIMO.Pdf;

/// <summary>Where imported text may end a line inside a word: after which dashes, and which characters may not start the next line.</summary>
internal sealed class PdfTextLineBreakRules {
    /// <summary>Hyphens, dashes and zero-width spaces end a line whatever stands around them, as in Microsoft Word.</summary>
    internal static readonly PdfTextLineBreakRules Default = new("-\u2010\u2012\u2013\u2014", string.Empty);

    internal PdfTextLineBreakRules(string dashes, string notAtLineStart) {
        Dashes = dashes;
        NotAtLineStart = notAtLineStart;
    }

    /// <summary>The dashes a line can end with.</summary>
    internal string Dashes { get; }

    /// <summary>Characters that stay on the line of the dash before them.</summary>
    internal string NotAtLineStart { get; }

    /// <summary>Whether a line can end between two characters because of the first one.</summary>
    internal bool BreaksBetween(char before, char after) =>
        (before == '\u200B' || Dashes.Contains(before)) && !NotAtLineStart.Contains(after) &&
        System.Globalization.CharUnicodeInfo.GetUnicodeCategory(after) is not (System.Globalization.UnicodeCategory.NonSpacingMark or
            System.Globalization.UnicodeCategory.EnclosingMark or System.Globalization.UnicodeCategory.SpacingCombiningMark);
}
