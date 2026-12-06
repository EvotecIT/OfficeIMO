namespace OfficeIMO.Excel;

public sealed partial class ExcelRange {
    /// <summary>Writes a rectangular matrix whose dimensions exactly match this range.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal ExcelRange SetValues(object?[,] values) {
        ArgumentNullException.ThrowIfNull(values);
        SingleArea(nameof(SetValues));
        int rows = LastRow - FirstRow + 1, columns = LastColumn - FirstColumn + 1;
        if (values.GetLength(0) != rows || values.GetLength(1) != columns)
            throw new ArgumentException("Values array dimensions must match the range.", nameof(values));
        var cells = new (int Row, int Column, object Value)[checked(rows * columns)];
        for (int row = 0; row < rows; row++)
            for (int column = 0; column < columns; column++)
                cells[row * columns + column] = (FirstRow + row, FirstColumn + column, values[row, column]!);
        Sheet.SetValues(cells);
        return this;
    }

    /// <summary>Gets an editable cell using one-based offsets from this range's top-left cell.</summary>
    [PowerForge.Fluent.FluentScope]
    public ExcelCell Cell(int rowOffset, int columnOffset) {
        SingleArea(nameof(Cell));
        ArgumentOutOfRangeException.ThrowIfLessThan(rowOffset, 1);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(rowOffset, LastRow - FirstRow + 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(columnOffset, 1);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(columnOffset, LastColumn - FirstColumn + 1);
        return new ExcelCell(Sheet, FirstRow + rowOffset - 1, FirstColumn + columnOffset - 1);
    }
}
