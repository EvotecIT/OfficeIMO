namespace OfficeIMO.Pdf;

/// <summary>When the count of numbered lines starts again.</summary>
internal enum PdfLineNumberRestart {
    Page,
    Section,
    Never
}

/// <summary>Numbers the lines of a page group's body text beside each column.</summary>
internal sealed class PdfLineNumbering {
    public int Start { get; init; } = 1;

    /// <summary>Shows every number that is a multiple of this one.</summary>
    public int CountBy { get; init; } = 1;

    /// <summary>Points between the numbers and the text, or null for a quarter inch, and half of that beside a column.</summary>
    public double? Distance { get; init; }
    public PdfLineNumberRestart Restart { get; init; }
    public Func<string, PdfTextRun> CreateRun { get; init; } = static text => new PdfTextRun(text);
}
