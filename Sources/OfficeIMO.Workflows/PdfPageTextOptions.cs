using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

/// <summary>Page numbers written by <see cref="OfficeWorkflowOperation.AddPageNumbers"/>.</summary>
public sealed class PdfPageNumberOptions {
    private PdfCreateOptions? _renderingOptions;

    /// <summary>Wording of each number. <c>{n}</c> is the page's number and <c>{total}</c> the last one.</summary>
    public string Text { get; set; } = "{n}";
    /// <summary>Number of the first page in the document. Later pages count on from it, also when only some pages are numbered.</summary>
    public int StartNumber { get; set; } = 1;
    /// <summary>Writes the numbers at the top of the page instead of the bottom.</summary>
    public bool AtTop { get; set; }
    /// <summary>Horizontal position on the page: left, center or right.</summary>
    public OfficeAlignment Alignment { get; set; } = OfficeAlignment.Center;
    /// <summary>Text size in points, from 6 to 36. Wording that is too long for one line gets smaller, down to 6 points.</summary>
    public double FontSize { get; set; } = 10D;
    /// <summary>Optional rendering defaults, for example embedded fonts for text the standard fonts can't write.</summary>
    public PdfCreateOptions? RenderingOptions {
        get => _renderingOptions?.Clone();
        set => _renderingOptions = value?.Clone();
    }

    internal PdfPageNumberOptions Snapshot() {
        if (Text is null || !Text.Contains("{n}", StringComparison.Ordinal))
            throw new ArgumentException("The wording of page numbers needs {n} where the number goes, for example \"Page {n} of {total}\".");
        if (StartNumber < 0) throw new ArgumentException("The first page number can't be negative.");
        if (double.IsNaN(FontSize) || FontSize is < PdfPageText.SmallestText or > 36D) throw new ArgumentException("Choose a page number size from 6 to 36 points.");
        if (Alignment is not (OfficeAlignment.Left or OfficeAlignment.Center or OfficeAlignment.Right)) throw new ArgumentException("Page numbers go left, center or right.");
        return (PdfPageNumberOptions)MemberwiseClone();
    }
}

/// <summary>Words written across pages by <see cref="OfficeWorkflowOperation.AddWatermark"/>.</summary>
public sealed class PdfTextWatermarkOptions {
    private PdfCreateOptions? _renderingOptions;

    /// <summary>Words to write on one line.</summary>
    public string Text { get; set; } = string.Empty;
    /// <summary>Largest share of the page the words take up, from 0.1 to 1. The text size follows from it, and words that would need less than 6 points are refused.</summary>
    public double PageShare { get; set; } = 0.65D;
    /// <summary>Writes the words upwards at 45 degrees instead of level.</summary>
    public bool Diagonal { get; set; } = true;
    /// <summary>Opacity above zero and up to one.</summary>
    public double Opacity { get; set; } = 0.25D;
    /// <summary>Draws the words beneath the page content instead of over it.</summary>
    public bool BehindContent { get; set; }
    /// <summary>Text color.</summary>
    public OfficeColor Color { get; set; } = OfficeColor.FromRgb(90, 98, 110);
    /// <summary>Optional rendering defaults, for example embedded fonts for text the standard fonts can't write.</summary>
    public PdfCreateOptions? RenderingOptions {
        get => _renderingOptions?.Clone();
        set => _renderingOptions = value?.Clone();
    }

    internal PdfTextWatermarkOptions Snapshot() {
        if (string.IsNullOrWhiteSpace(Text) || Text.IndexOfAny(['\r', '\n']) >= 0) throw new ArgumentException("A watermark needs words on one line.");
        if (double.IsNaN(PageShare) || PageShare is < 0.1D or > 1D) throw new ArgumentException("Choose a watermark page share from 0.1 to 1.");
        if (double.IsNaN(Opacity) || Opacity is <= 0D or > 1D) throw new ArgumentException("Choose a watermark opacity above 0 and up to 1.");
        return (PdfTextWatermarkOptions)MemberwiseClone();
    }
}
