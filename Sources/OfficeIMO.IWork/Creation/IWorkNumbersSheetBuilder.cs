using OfficeIMO.IWork.Internal;

namespace OfficeIMO.IWork;

/// <summary>Collects newly authored scalar tables on one Numbers sheet.</summary>
public sealed class IWorkNumbersSheetBuilder {
    private readonly List<IWorkNumbersTable> _tables = new();
    internal IWorkNumbersSheetBuilder(string name) { Name = name; Tables = _tables.AsReadOnly(); }

    /// <summary>Gets the sheet name.</summary>
    public string Name { get; }
    /// <summary>Gets tables in insertion order.</summary>
    public IReadOnlyList<IWorkNumbersTable> Tables { get; }

    /// <summary>Adds a snapshot of scalar data with equally sized rows and columns.</summary>
    /// <remarks>Tables on one sheet require distinct names compared without case.
    /// Cells share the specified font/color, white fill, black solid grid, wrapping and four-point padding. Unset lengths place the table at the sheet origin with 100 by 24 point cells and a 12-point font.</remarks>
    public IWorkNumbersTable AddTable(IWorkTableData data, string name = "Table 1", OfficeLength? left = null,
        OfficeLength? top = null, OfficeLength? columnWidth = null, OfficeLength? rowHeight = null,
        string fontFamily = "Arial", OfficeLength? fontSize = null, OfficeColor? color = null) {
        ArgumentNullException.ThrowIfNull(data);
        IWorkCreationValidation.ValidatePositive(IWorkUnits.ToPoints(columnWidth, 100f), nameof(columnWidth));
        IWorkCreationValidation.ValidatePositive(IWorkUnits.ToPoints(rowHeight, 24f), nameof(rowHeight));
        if (_tables.Any(table => string.Equals(table.Name, name, StringComparison.OrdinalIgnoreCase)))
            throw new ArgumentException("Table names on a sheet must be unique without regard to case.", nameof(name));
        var snapshot = new IWorkNativeTableData(data, IWorkUnits.ToPoints(left, 0f), IWorkUnits.ToPoints(top, 0f),
            IWorkUnits.ToPoints(columnWidth, 100f) * data.ColumnCount, IWorkUnits.ToPoints(rowHeight, 24f) * data.RowCount,
            name, fontFamily, IWorkUnits.ToPoints(fontSize, 12f), IWorkCreationValidation.ValidateColor(color, OfficeColor.Black, nameof(color)));
        var table = new IWorkNumbersTable(snapshot); _tables.Add(table); return table;
    }
}
