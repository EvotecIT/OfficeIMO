namespace OfficeIMO.Pdf;

public partial class PdfTableStyle {
    /// <summary>Sets or, with <see langword="null"/>, removes the background fill of one cell.</summary>
    /// <param name="row">Zero-based table row.</param>
    /// <param name="column">Zero-based table column.</param>
    /// <param name="fill">Fill color, or <see langword="null"/> to use the row fill.</param>
    public PdfTableStyle SetCellFill(int row, int column, global::OfficeIMO.OfficeColor? fill) {
        var key = CellKey(row, column, nameof(CellFills));
        if (fill is { } value) (_cellFills ??= new())[key] = value;
        else RemoveCell(_cellFills, key);
        return this;
    }

    /// <summary>Sets or, with <see langword="null"/>, removes the proportional bar drawn behind the text of one cell.</summary>
    /// <param name="row">Zero-based table row.</param>
    /// <param name="column">Zero-based table column.</param>
    /// <param name="dataBar">Data bar to keep for the cell. The style keeps this instance.</param>
    public PdfTableStyle SetCellDataBar(int row, int column, PdfCellDataBar? dataBar) {
        var key = CellKey(row, column, nameof(CellDataBars));
        if (dataBar != null) (_cellDataBars ??= new())[key] = dataBar;
        else RemoveCell(_cellDataBars, key);
        return this;
    }

    /// <summary>Sets or, with <see langword="null"/>, removes the icon drawn before the text of one cell.</summary>
    /// <param name="row">Zero-based table row.</param>
    /// <param name="column">Zero-based table column.</param>
    /// <param name="icon">Icon to keep for the cell. The style keeps this instance.</param>
    public PdfTableStyle SetCellIcon(int row, int column, PdfCellIcon? icon) {
        var key = CellKey(row, column, nameof(CellIcons));
        if (icon != null) (_cellIcons ??= new())[key] = icon;
        else RemoveCell(_cellIcons, key);
        return this;
    }

    /// <summary>Sets or, with <see langword="null"/>, removes the side-specific border override of one cell.</summary>
    /// <param name="row">Zero-based table row.</param>
    /// <param name="column">Zero-based table column.</param>
    /// <param name="border">Border to keep for the cell. The style keeps this instance.</param>
    public PdfTableStyle SetCellBorder(int row, int column, PdfCellBorder? border) {
        var key = CellKey(row, column, nameof(CellBorders));
        if (border != null) {
            ValidateCellBorder(border, nameof(border));
            (_cellBorders ??= new())[key] = border;
        } else {
            RemoveCell(_cellBorders, key);
        }
        return this;
    }

    /// <summary>Sets or, with <see langword="null"/>, removes the padding override of one cell.</summary>
    /// <param name="row">Zero-based table row.</param>
    /// <param name="column">Zero-based table column.</param>
    /// <param name="padding">Padding to keep for the cell. The style keeps this instance.</param>
    public PdfTableStyle SetCellPadding(int row, int column, PdfCellPadding? padding) {
        var key = CellKey(row, column, nameof(CellPaddings));
        if (padding != null) {
            ValidateCellPadding(padding, nameof(padding));
            (_cellPaddings ??= new())[key] = padding;
        } else {
            RemoveCell(_cellPaddings, key);
        }
        return this;
    }

    /// <summary>Sets or, with <see langword="null"/>, removes the horizontal alignment override of one cell.</summary>
    /// <param name="row">Zero-based table row.</param>
    /// <param name="column">Zero-based table column.</param>
    /// <param name="alignment">Alignment, or <see langword="null"/> to use the column alignment.</param>
    public PdfTableStyle SetCellAlignment(int row, int column, OfficeAlignment? alignment) {
        var key = CellKey(row, column, nameof(CellAlignments));
        if (alignment is { } value) {
            StoreCellAlignment(ref _logicalCellAlignments, _cellAlignments ??= new(), key, value, nameof(alignment));
        } else {
            RemoveCell(_logicalCellAlignments, key);
            RemoveCell(_cellAlignments, key);
        }
        return this;
    }

    /// <summary>
    /// The only place that adds a cell alignment, so the authored and the resolved value always change together.
    /// The authored values get a dictionary of their own only once one of them differs, as Start and End do.
    /// </summary>
    private static void StoreCellAlignment(ref System.Collections.Generic.Dictionary<(int Row, int Column), OfficeAlignment>? logical,
        System.Collections.Generic.Dictionary<(int Row, int Column), OfficeAlignment> resolved, (int Row, int Column) key, OfficeAlignment value, string paramName) {
        OfficeAlignment side = Guard.TableColumnAlign(value, paramName);
        if (logical == null && side != value) logical = new(resolved);
        resolved[key] = side;
        if (logical != null) logical[key] = value;
    }

    /// <summary>Sets or, with <see langword="null"/>, removes the vertical alignment override of one cell.</summary>
    /// <param name="row">Zero-based table row.</param>
    /// <param name="column">Zero-based table column.</param>
    /// <param name="alignment">Alignment, or <see langword="null"/> to use the column alignment.</param>
    public PdfTableStyle SetCellVerticalAlignment(int row, int column, OfficeTextVerticalAlignment? alignment) {
        var key = CellKey(row, column, nameof(CellVerticalAlignments));
        if (alignment is { } value) {
            Guard.TableCellVerticalAlign(value, nameof(alignment));
            (_cellVerticalAlignments ??= new())[key] = value;
        } else {
            RemoveCell(_cellVerticalAlignments, key);
        }
        return this;
    }

    /// <summary>Sets the tagged header scope of one cell or, with <see langword="null"/>, removes its override.</summary>
    /// <param name="row">Zero-based table row.</param>
    /// <param name="column">Zero-based table column.</param>
    /// <param name="scope">Header scope, or <see langword="null"/> to remove the override so the cell takes its row's default semantics again. Only an explicit scope keeps a header cell tagged as a header on the continuation of a header row split across pages.</param>
    public PdfTableStyle SetCellHeaderScope(int row, int column, PdfCanvasTableHeaderScope? scope) {
        var key = CellKey(row, column, nameof(CellHeaderScopes));
        if (scope is { } value) {
            if ((int)value < (int)PdfCanvasTableHeaderScope.Row || (int)value > (int)PdfCanvasTableHeaderScope.Both)
                throw new System.ArgumentOutOfRangeException(nameof(scope), "Unsupported table header scope.");
            (_cellHeaderScopes ??= new())[key] = value;
        } else {
            RemoveCell(_cellHeaderScopes, key);
        }
        return this;
    }

    private static (int Row, int Column) CellKey(int row, int column, string collection) {
        if (row < 0) throw new System.ArgumentOutOfRangeException(nameof(row), "Table cell coordinates cannot be negative (" + collection + ").");
        if (column < 0) throw new System.ArgumentOutOfRangeException(nameof(column), "Table cell coordinates cannot be negative (" + collection + ").");
        return (row, column);
    }

    private static void RemoveCell<TValue>(System.Collections.Generic.Dictionary<(int Row, int Column), TValue>? cells, (int Row, int Column) key) =>
        cells?.Remove(key);
}
