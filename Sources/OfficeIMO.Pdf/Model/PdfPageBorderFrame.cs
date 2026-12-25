namespace OfficeIMO.Pdf;

/// <summary>Which pages of a page group carry a border.</summary>
internal enum PdfPageBorderPages {
    All,
    First,
    NotFirst
}

/// <summary>A page border whose sides have their own line and distance, measured from the page or from its text.</summary>
internal sealed class PdfPageBorderFrame {
    public PdfCellBorderSide? Top { get; init; }
    public PdfCellBorderSide? Right { get; init; }
    public PdfCellBorderSide? Bottom { get; init; }
    public PdfCellBorderSide? Left { get; init; }

    /// <summary>Distances in points: inwards from the page edge, or outwards from the text.</summary>
    public (double Top, double Right, double Bottom, double Left) Space { get; init; }
    public bool MeasuredFromText { get; init; }

    /// <summary>Where a border measured from the text finds the top and bottom of it when headers and footers belong to it.</summary>
    public double? HeaderDistance { get; init; }
    public double? FooterDistance { get; init; }
    public PdfPageBorderPages Pages { get; init; }

    /// <summary>The inner lines of a border of thick and thin lines, whose distances run to their own outside.</summary>
    public PdfPageBorderFrame? Inner { get; init; }

    public bool AppliesTo(int pageOfGroup) => Pages switch {
        PdfPageBorderPages.First => pageOfGroup == 1,
        PdfPageBorderPages.NotFirst => pageOfGroup != 1,
        _ => true
    };
}
