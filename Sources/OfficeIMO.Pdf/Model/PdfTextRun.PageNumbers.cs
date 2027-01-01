namespace OfficeIMO.Pdf;

/// <summary>The page that a field shows a number of.</summary>
/// <param name="Number">The number of the page.</param>
/// <param name="Style">The style of the page numbers there, or null when it cannot be written.</param>
/// <param name="DocumentPages">The pages of the document.</param>
/// <param name="SectionPages">The pages of the section the page belongs to.</param>
/// <param name="HoldsField">Whether the field stands on that page too.</param>
internal readonly record struct PdfPageNumberContext(int Number, PdfPageNumberStyle? Style, int DocumentPages, int SectionPages, bool HoldsField = false);

/// <summary>The number of the page that holds a page mark, or a text that depends on that page. Runs show it as their text, and each layout pass brings it up to date.</summary>
internal sealed class PdfPageNumberText {
    private readonly int _mark;
    private readonly int _fieldMark;
    private readonly Func<PdfPageNumberContext, string?>? _format;
    private string _text;

    /// <param name="mark">The page mark to look for.</param>
    /// <param name="fieldMark">The page mark of the field itself when it shows whether it is on the same page, otherwise a negative number.</param>
    /// <param name="format">The text for a page, or null or nothing to keep the one before.</param>
    /// <param name="text">The text until the first pass is laid out, kept when no page holds the mark.</param>
    internal PdfPageNumberText(int mark, int fieldMark, Func<PdfPageNumberContext, string?>? format, string text) {
        _mark = mark;
        _fieldMark = fieldMark;
        _format = format;
        _text = text;
    }

    /// <summary>A number that depends on the page in a way its owner works out, such as one of notes that restart on every page.</summary>
    internal PdfPageNumberText(string text) : this(-1, -1, null, text) { }

    /// <summary>Shows another text; false when it is the same.</summary>
    internal bool Change(string text, bool keep) {
        if (text == _text) return false;
        if (!keep) _text = text;
        return true;
    }

    /// <summary>The number as it is written without the capitals of its run.</summary>
    internal string PlainText => _text;

    /// <summary>The number as its run shows it.</summary>
    internal string Text => InCapitals ? _text.ToUpperInvariant() : _text;

    /// <summary>Whether the letters of the number are capitals.</summary>
    internal bool InCapitals { get; set; }

    /// <summary>Brings the numbers up to date with the pages; false when a text changed and has to be laid out again.</summary>
    internal static bool Refresh(IReadOnlyList<PdfPageNumberText> numbers, IReadOnlyList<IReadOnlyList<int>> marks, Func<int, PdfPageNumberContext> getPage) {
        if (numbers.Count == 0) return true;
        var pages = new Dictionary<int, int>();
        // The first page of a mark counts.
        for (int page = marks.Count - 1; page >= 0; page--)
            foreach (int mark in marks[page]) pages[mark] = page;
        bool unchanged = true;
        foreach (PdfPageNumberText number in numbers) {
            int fieldPage = -1;
            if (number._format == null || !pages.TryGetValue(number._mark, out int page) ||
                number._fieldMark >= 0 && !pages.TryGetValue(number._fieldMark, out fieldPage)) continue;
            string? text = number._format(getPage(page) with { HoldsField = fieldPage == page });
            if (string.IsNullOrEmpty(text) || text == number._text) continue;
            number._text = text!;
            unchanged = false;
        }
        return unchanged;
    }
}

public sealed partial class PdfTextRun {
    /// <summary>The page number this run shows, or null for ordinary text.</summary>
    private PdfPageNumberText? PageNumber {
        get => _rare?.PageNumber;
        set { if (_rare != null || value != null) EditRare().PageNumber = value; }
    }

    /// <summary>Whether the text of this run holds a page number that the layout fills in.</summary>
    internal bool ShowsPageNumber => PageNumber != null;

    /// <summary>Returns a copy of this run that shows a page number in place of its own text.</summary>
    internal PdfTextRun WithPageNumber(PdfPageNumberText number) {
        var copy = (PdfTextRun)MemberwiseClone();
        copy.PageNumber = number;
        return copy;
    }

    /// <summary>
    /// Space after the last character of a page number, in points. Other text holds such a space in the character spacing of a run
    /// with that character alone, but which one is the last changes with the number.
    /// </summary>
    internal double EndSpacing {
        get => _rare?.EndSpacing ?? 0D;
        private set { if (_rare != null || value != 0D) EditRare().EndSpacing = value; }
    }

    internal PdfTextRun WithEndSpacing(double points) {
        var copy = (PdfTextRun)MemberwiseClone();
        copy.EndSpacing = points;
        return copy;
    }
}
