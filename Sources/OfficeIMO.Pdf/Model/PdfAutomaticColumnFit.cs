namespace OfficeIMO.Pdf;

/// <summary>
/// The widths that an imported automatic table and its cells ask for. Layout combines them with the measured
/// content of every cell, so the source application's stored column grid isn't needed.
/// </summary>
internal sealed class PdfAutomaticColumnFit {
    /// <summary>
    /// The preferred width of one cell. A cell without <see cref="Points"/> or <see cref="Fraction"/> is automatic.
    /// A skipped one stands for columns that its row leaves out, without content or margins.
    /// </summary>
    internal readonly record struct CellWidth(int Row, int Column, int ColumnSpan, double? Points, double? Fraction, bool KeepsPoints,
        bool IsSkipped = false);

    /// <summary>Every source cell in reading order, vertically merged continuations included, and then the skipped columns.</summary>
    internal System.Collections.Generic.IReadOnlyList<CellWidth> Cells { get; set; } = Array.Empty<CellWidth>();

    /// <summary>The authored table width in points.</summary>
    internal double? TableWidth { get; set; }

    /// <summary>The authored table width as a share of the available width.</summary>
    internal double? TableWidthFraction { get; set; }

    /// <summary>The largest width that the caller's own table style allows, in points.</summary>
    internal double? MaximumWidth { get; set; }

    /// <summary>The column widths and width weights that the caller's own table style sets.</summary>
    internal System.Collections.Generic.IReadOnlyList<OfficeLength?>? ColumnWidths { get; set; }
    internal System.Collections.Generic.IReadOnlyList<double>? ColumnWidthWeights { get; set; }

    /// <summary>The smallest and largest column widths of the caller's own table style.</summary>
    internal System.Collections.Generic.IReadOnlyList<OfficeLength?>? MinimumColumnWidths { get; set; }
    internal System.Collections.Generic.IReadOnlyList<OfficeLength?>? MaximumColumnWidths { get; set; }

    /// <summary>The width that the page gives the table, or null to take it from the containing frame.</summary>
    internal double? AvailableWidth { get; set; }

    /// <summary>What the outer borders take from, or legacy cell margins add to, the containing frame.</summary>
    internal double AvailableWidthAdjustment { get; set; }

    /// <summary>The indent that narrows the room between the table and the end of the text.</summary>
    internal double AutomaticIndent { get; set; }

    /// <summary>The widest that the source application lays out a table that passes the text, in points, or null without such a limit.</summary>
    internal double? WidestWidth { get; set; }

    /// <summary>Whether content is measured with the paragraph indents that layouts before Word 2013 use for it.</summary>
    internal bool UsesEarlierLayoutIndents { get; set; }

    /// <summary>Whether the first column of the table is on the right.</summary>
    internal bool IsRightToLeft { get; private set; }

    /// <summary>The same widths for a table of <paramref name="columns"/> columns whose first column is on the right.</summary>
    internal PdfAutomaticColumnFit ToRightToLeft(int columns) {
        var fit = (PdfAutomaticColumnFit)MemberwiseClone();
        fit.IsRightToLeft = !IsRightToLeft;
        fit.Cells = Cells.Select(cell => cell with { Column = columns - cell.Column - cell.ColumnSpan }).ToList();
        fit.ColumnWidths = Mirror(ColumnWidths);
        fit.ColumnWidthWeights = Mirror(ColumnWidthWeights, 1D);
        fit.MinimumColumnWidths = Mirror(MinimumColumnWidths);
        fit.MaximumColumnWidths = Mirror(MaximumColumnWidths);
        return fit;

        System.Collections.Generic.List<T>? Mirror<T>(System.Collections.Generic.IReadOnlyList<T>? values, T missing = default!) => values is not { Count: > 0 } ? null
            : Enumerable.Range(0, columns).Select(column => columns - 1 - column < values.Count ? values[columns - 1 - column] : missing).ToList();
    }

    internal PdfAutomaticColumnFit WithAvailableWidth(double width) {
        var fit = (PdfAutomaticColumnFit)MemberwiseClone();
        fit.AvailableWidth = width;
        return fit;
    }
}
