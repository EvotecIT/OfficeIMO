namespace OfficeIMO.Excel.Pdf;

/// <summary>Worksheet grids belonging to one positioned canvas in a composed conversion.</summary>
internal sealed class WorksheetCanvasGroup(string name, IReadOnlyList<WorksheetCanvasGrid> grids) {
    public string Name { get; } = name;
    public IReadOnlyList<WorksheetCanvasGrid> Grids { get; } = grids;
}

/// <summary>A worksheet grid with a source origin and a one-based physical size for each cell axis.</summary>
internal sealed class WorksheetCanvasGrid(string worksheet, double left, double top, int rowCount, int columnCount,
    Func<int, double?> rowHeight, Func<int, double?> columnWidth) {
    public string Worksheet { get; } = worksheet;
    public double Left { get; } = left;
    public double Top { get; } = top;
    public int RowCount { get; } = rowCount;
    public int ColumnCount { get; } = columnCount;
    public Func<int, double?> RowHeight { get; } = rowHeight;
    public Func<int, double?> ColumnWidth { get; } = columnWidth;
}
