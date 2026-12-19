namespace OfficeIMO.Excel;

public partial class ExcelSheet {
    /// <summary>Largest indent level Excel accepts.</summary>
    internal const int MaximumIndent = 250;

    /// <summary>Sets the indent level of a one-based cell.</summary>
    /// <param name="row">One-based row.</param>
    /// <param name="column">One-based column.</param>
    /// <param name="indent">Indent level from 0 to 250; zero removes the indent.</param>
    internal void CellIndent(int row, int column, int indent) {
        ExcelStyleOperation operation = IndentStyle(indent);
        if (!TryDeferCellStyle(row, column, operation)) WriteCellStyle(row, column, operation);
    }

    /// <summary>The indent change, validated as Excel accepts it.</summary>
    internal static ExcelStyleOperation IndentStyle(int indent) {
        if (indent < 0 || indent > MaximumIndent) {
            throw new ArgumentOutOfRangeException(nameof(indent), "Indent must be between 0 and 250.");
        }

        return ExcelStyleOperation.Indent(indent);
    }

    /// <summary>Locks or unlocks a one-based cell. Locking takes effect when the worksheet is protected.</summary>
    internal void CellLocked(int row, int column, bool locked) {
        ExcelStyleOperation operation = ExcelStyleOperation.Flagged(ExcelStyleOperationKind.Locked, locked);
        if (!TryDeferCellStyle(row, column, operation)) WriteCellStyle(row, column, operation);
    }

    /// <summary>Hides or shows the formula of a one-based cell while the worksheet is protected.</summary>
    internal void CellFormulaHidden(int row, int column, bool hidden) {
        ExcelStyleOperation operation = ExcelStyleOperation.Flagged(ExcelStyleOperationKind.FormulaHidden, hidden);
        if (!TryDeferCellStyle(row, column, operation)) WriteCellStyle(row, column, operation);
    }

    /// <summary>
    /// Applies a solid or patterned fill to a one-based cell. Solid fills take the recorded fill change; other
    /// patterns derive a fill with a pattern colour and a background colour.
    /// </summary>
    internal void CellFill(int row, int column, OfficeColor color, ExcelPatternType pattern, OfficeColor? patternColor) {
        if (pattern == ExcelPatternType.Solid) {
            CellBackground(row, column, color);
            return;
        }

        Func<ExcelStylesheet, uint, uint> derive = PatternFillStyle(color, pattern, patternColor);
        WriteCellStyle(row, column, cell => {
            uint baseStyle = cell.StyleIndex ?? 0U;
            cell.StyleIndex = _excelDocument.EditCellStyles(styles => derive(styles, baseStyle));
        });
    }

    /// <summary>Applies a solid or patterned fill to every cell of a range.</summary>
    internal void FillCells(ExcelRange range, OfficeColor color, ExcelPatternType pattern, OfficeColor? patternColor) {
        if (pattern == ExcelPatternType.Solid) StyleCells(range, FillStyle(color));
        else StyleCells(range, PatternFillStyle(color, pattern, patternColor));
    }

    /// <summary>Derives a style with a non-solid pattern fill from the style a cell has.</summary>
    private Func<ExcelStylesheet, uint, uint> PatternFillStyle(OfficeColor color, ExcelPatternType pattern, OfficeColor? patternColor) {
        ValidateFillPattern(pattern, nameof(pattern));
        OfficeTheme theme = _excelDocument.EffectiveCreationTheme;
        ExcelStyleColor background = ExcelStyleColor.From(color, theme);
        ExcelStyleColor? foreground = patternColor.HasValue ? ExcelStyleColor.From(patternColor.Value, theme) : null;
        string token = pattern.ToOpenXmlToken();
        return (styles, baseStyle) => styles.DeriveFill(baseStyle, styles.PatternFill(token, foreground, background));
    }

    /// <summary>Rejects undefined patterns and <see cref="ExcelPatternType.None"/>, which is not a fill.</summary>
    internal static void ValidateFillPattern(ExcelPatternType pattern, string name) {
        if (!Enum.IsDefined(typeof(ExcelPatternType), pattern) || pattern == ExcelPatternType.None) {
            throw new ArgumentOutOfRangeException(name, "Use Solid or one of the pattern types; clear formatting to remove a fill.");
        }
    }
}
