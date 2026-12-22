namespace OfficeIMO.Excel;

public partial class ExcelSheet {
    /// <summary>Applies a border style to selected edges of a one-based cell, preserving other edges and style facets.
    /// <see cref="ExcelBorderStyle.None"/> explicitly clears the selected edges.</summary>
    /// <param name="row">One-based row.</param>
    /// <param name="column">One-based column.</param>
    /// <param name="borders">The rectangular edges to change.</param>
    /// <param name="style">The border style.</param>
    /// <param name="color">Optional literal or theme-based border color.</param>
    internal void CellBorder(int row, int column, ExcelCellBorders borders, ExcelBorderStyle style, OfficeColor? color = null) {
        if (BorderStyle(borders, style, color) is not { } operation) return;
        if (!TryDeferCellStyle(row, column, operation)) WriteCellStyle(row, column, operation);
    }

    /// <summary>The border change for selected edges, or null when no edge is selected.</summary>
    internal ExcelStyleOperation? BorderStyle(ExcelCellBorders borders, ExcelBorderStyle style, OfficeColor? color) {
        if ((borders & ~ExcelCellBorders.All) != 0) throw new ArgumentOutOfRangeException(nameof(borders));
        if (borders == ExcelCellBorders.None) return null;
        OfficeTheme theme = _excelDocument.EffectiveCreationTheme;
        var key = (borders, style, color);
        _borderStyles ??= new ExcelRecentStyleOperations<(ExcelCellBorders, ExcelBorderStyle, OfficeColor?)>();
        if (_borderStyles.TryGet(key, theme, out ExcelStyleOperation? known)) return known;
        ExcelStyleColor? nativeColor = color.HasValue ? ExcelStyleColor.From(color.Value, theme) : null;
        return _borderStyles.Keep(key, theme, ExcelStyleOperation.Border(borders, style, nativeColor, color));
    }

    private ExcelRecentStyleOperations<(ExcelCellBorders, ExcelBorderStyle, OfficeColor?)>? _borderStyles;
}
