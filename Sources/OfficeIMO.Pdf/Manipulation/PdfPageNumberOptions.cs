namespace OfficeIMO.Pdf;

/// <summary>Page numbers written on the pages of an existing PDF by <see cref="PdfDocumentStamper.PageNumbers"/>.</summary>
/// <remarks>New documents number their pages with <see cref="PdfHeaderFooter"/> in the page setup instead.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class PdfPageNumberOptions {
    /// <summary>Smallest text written, in points.</summary>
    internal const double SmallestText = 6D;

    private PdfCreateOptions? _renderingOptions;

    /// <summary>Wording of each number. <c>{n}</c> is the page's number and <c>{total}</c> the last one.</summary>
    public string Text { get; set; } = "{n}";

    /// <summary>Number of the first page in the document. Later pages count on from it, also when only some pages are numbered.</summary>
    public int StartNumber { get; set; } = 1;

    /// <summary>Target pages; null selects every page.</summary>
    public OfficePageSelector? TargetPages { get; set; }

    /// <summary>Writes the numbers at the top of the page instead of the bottom.</summary>
    public bool AtTop { get; set; }

    /// <summary>Horizontal position on the page: left, center or right.</summary>
    public OfficeAlignment Alignment { get; set; } = OfficeAlignment.Center;

    /// <summary>Text size, at least 6 points. Defaults to 10 points. Wording that is too long for one line gets smaller, down to 6 points.</summary>
    public OfficeLength FontSize { get; set; } = OfficeLength.Points(10D);

    /// <summary>
    /// Optional rendering defaults used to write the numbers, for example embedded fonts for wording the standard fonts
    /// can't write. Page size and margins come from the page.
    /// </summary>
    public PdfCreateOptions? RenderingOptions {
        get => _renderingOptions?.Clone();
        set => _renderingOptions = value?.Clone();
    }

    /// <summary>Creates an independent copy.</summary>
    public PdfPageNumberOptions Clone() => (PdfPageNumberOptions)MemberwiseClone();

    internal void Validate() {
        if (Text is null || !Text.Contains("{n}", StringComparison.Ordinal))
            throw new ArgumentException("The wording of page numbers needs {n} where the number goes, for example \"Page {n} of {total}\".");
        if (Text.IndexOfAny(['\r', '\n']) >= 0) throw new ArgumentException("The wording of page numbers has to stay on one line.");
        if (StartNumber < 0) throw new ArgumentException("The first page number can't be negative.");
        double size = FontSize.ToPoints();
        if (double.IsNaN(size) || double.IsInfinity(size) || size < SmallestText) throw new ArgumentException("Choose a page number size of at least 6 points.");
        if (Alignment is not (OfficeAlignment.Left or OfficeAlignment.Center or OfficeAlignment.Right)) throw new ArgumentException("Page numbers go left, center or right.");
    }
}
