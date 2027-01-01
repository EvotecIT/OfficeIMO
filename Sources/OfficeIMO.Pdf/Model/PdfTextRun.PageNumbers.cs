namespace OfficeIMO.Pdf;

/// <summary>The number of the page that holds a page mark. Runs show it as their text, and each layout pass brings it up to date.</summary>
internal sealed class PdfPageNumberText {
    private readonly int _mark;
    private readonly PdfPageNumberStyle? _style;
    private string _text;

    /// <param name="mark">The page mark to look for.</param>
    /// <param name="style">The style of the number, or null for the one of the page that holds the mark.</param>
    /// <param name="text">The text until the first pass is laid out, kept when no page holds the mark.</param>
    internal PdfPageNumberText(int mark, PdfPageNumberStyle? style, string text) {
        _mark = mark;
        _style = style;
        _text = text;
    }

    /// <summary>A number that depends on the page in a way its owner works out, such as one of notes that restart on every page.</summary>
    internal PdfPageNumberText(string text) : this(-1, null, text) { }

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
    internal static bool Refresh(IReadOnlyList<PdfPageNumberText> numbers, IReadOnlyList<IReadOnlyList<int>> marks, Func<int, (int Number, PdfPageNumberStyle Style)> getPage) {
        if (numbers.Count == 0) return true;
        var pages = new Dictionary<int, int>();
        // The first page of a mark counts.
        for (int page = marks.Count - 1; page >= 0; page--)
            foreach (int mark in marks[page]) pages[mark] = page;
        bool unchanged = true;
        foreach (PdfPageNumberText number in numbers) {
            if (!pages.TryGetValue(number._mark, out int page)) continue;
            (int value, PdfPageNumberStyle style) = getPage(page);
            string text = PdfPageNumberFormatter.Format(value, number._style ?? style);
            if (text == number._text) continue;
            number._text = text;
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
