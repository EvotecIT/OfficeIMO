using System.Diagnostics.CodeAnalysis;

namespace OfficeIMO.Excel;

public partial class ExcelDocument {
    /// <summary>
    /// Creates a workbook associated with <paramref name="filePath"/> and composes its sheets with the scoped DSL.
    /// </summary>
    /// <param name="filePath">Destination associated with the workbook, written on <see cref="Save(ExcelSaveOptions?, System.Threading.CancellationToken)"/>.</param>
    /// <param name="compose">Builds the content through the workbook's scope: sheets, cells, ranges, tables and charts.</param>
    /// <param name="options">Creation and persistence options.</param>
    /// <returns>The composed workbook. Saving it stays a separate call, as with every other way of building a workbook.</returns>
    /// <example>
    /// <code>
    /// using ExcelDocument book = ExcelDocument.Create("Orders.xlsx", b => b
    ///     .Sheet("Orders", s => s
    ///         .Cell("A1", c => c.Value("Revenue").Bold())
    ///         .Table(orders, new OfficeTableOptions { Name = "Orders" }, row: 3)));
    /// book.Save();
    /// </code>
    /// </example>
#pragma warning disable RS0026 // Same optional options parameter as the other Create overloads; compose is required, so no call is ambiguous.
    public static ExcelDocument Create(string filePath, Action<ExcelDocumentScope> compose, ExcelCreateOptions? options = null) {
#pragma warning restore RS0026
        ArgumentNullException.ThrowIfNull(compose);
        ExcelDocument document = Create(filePath, options);
        try {
            compose(new ExcelDocumentScope(document));
        } catch {
            // The caller never receives the workbook, so release it here without writing the partial content.
            document.DiscardWithoutSaving();
            throw;
        }
        return document;
    }
}

// Hand-written keywords next to the ones generated from [FluentScope]: a cell written in one call, and the typed table
// keyword, which has to repeat the trimming annotation of the method it calls.
public sealed partial class ExcelSheetScope {
    /// <summary>Keeps the top rows, and optionally the left columns, visible while the sheet scrolls.</summary>
    /// <param name="rows">Number of rows at the top to freeze.</param>
    /// <param name="columns">Number of columns on the left to freeze.</param>
    /// <returns>The same scope.</returns>
    public ExcelSheetScope FreezeRows(int rows, int columns = 0) {
        Model.View.Freeze(rows, columns);
        return this;
    }

    /// <summary>Writes a value to the cell at <paramref name="reference"/>.</summary>
    /// <param name="reference">A1 reference of the cell.</param>
    /// <param name="value">Value to write; numbers, dates and booleans keep their type.</param>
    /// <returns>The same scope.</returns>
    public ExcelSheetScope Cell(string reference, object? value) {
        new ExcelCellScope(Model.Cell(reference)).Value(value);
        return this;
    }

    /// <summary>Writes a value to the cell at <paramref name="row"/> and <paramref name="column"/>.</summary>
    /// <param name="row">One-based row.</param>
    /// <param name="column">One-based column.</param>
    /// <param name="value">Value to write; numbers, dates and booleans keep their type.</param>
    /// <returns>The same scope.</returns>
    public ExcelSheetScope Cell(int row, int column, object? value) {
        new ExcelCellScope(Model.Cell(row, column)).Value(value);
        return this;
    }

    /// <summary>Adds an editable native table from typed rows, with columns from the public properties and fields of <typeparamref name="T"/>.</summary>
    /// <typeparam name="T">Row type.</typeparam>
    /// <param name="rows">Rows to write.</param>
    /// <param name="options">Column selection, ordering, header, formatting, name and style options.</param>
    /// <param name="row">One-based row of the table's top-left cell.</param>
    /// <param name="column">One-based column of the table's top-left cell.</param>
    /// <param name="configure">Edits the created table.</param>
    /// <returns>The same scope.</returns>
    public ExcelSheetScope Table<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicFields)] T>(
        IEnumerable<T> rows, OfficeTableOptions? options = null, int row = 1, int column = 1, Action<ExcelTableScope>? configure = null) {
        ExcelTable table = Model.AddTable(rows, options, row, column);
        configure?.Invoke(new ExcelTableScope(table));
        return this;
    }
}

// Value(bool) is written by hand on ExcelCellFluent, so the cell scope forwards it here, also without an argumentless form.
public sealed partial class ExcelCellScope {
    /// <summary>Sets the cell value to a boolean.</summary>
    /// <param name="value">The value.</param>
    /// <returns>The same scope.</returns>
    public ExcelCellScope Value(bool value) {
        Model.Value(value);
        return this;
    }
}
