namespace OfficeIMO.Pdf;

/// <summary>Retains space around a document table's cell grid and an optional independent perimeter.</summary>
internal sealed class PdfTableBorderFrame {
    internal double Spacing { get; set; }
    internal PdfCellBorder? Border { get; set; }
    internal double HorizontalInset { get; set; }
    internal global::OfficeIMO.OfficeColor? Background { get; set; }
    /// <summary>Contains the outward paint of collapsed cell borders in ordinary table flow.</summary>
    internal bool ReserveCellBorderOutsets { get; set; }
    /// <summary>Marks a table that never continues on another page, such as one in a header, whose inner rows need no closing border space.</summary>
    internal bool StaysOnPage { get; set; }

    internal PdfTableBorderFrame Clone() => new() {
        Spacing = Spacing, Border = Border?.Clone(), HorizontalInset = HorizontalInset, Background = Background,
        ReserveCellBorderOutsets = ReserveCellBorderOutsets, StaysOnPage = StaysOnPage
    };
}

/// <summary>The space a table frame keeps above and below the rows of each page.</summary>
internal sealed record PdfTableFramePadding(IReadOnlyList<double> Tops, double Bottom, double LastBottom) {
    /// <summary>The space a page that starts with the row and ends with it loses to the frame.</summary>
    internal double Around(int row, int rowCount) =>
        (Tops.Count == 0 ? 0D : Tops[Math.Min(row, Tops.Count - 1)]) + (row == rowCount - 1 ? Math.Max(Bottom, LastBottom) : Bottom);
}
