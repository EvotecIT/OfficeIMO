using System.Data.Common;

namespace OfficeIMO.Data;

/// <summary>
/// Reads and writes the tables of a multi-table file format, such as a workbook, as data readers. Structured-data
/// conversion takes providers through its options, so a format is available only where its package is referenced.
/// </summary>
/// <remarks>
/// Formats are named by their usual file extension without the dot, in lower case: <c>xlsx</c>, <c>xlsb</c>,
/// <c>xls</c>, <c>ods</c>. Input streams passed to a provider can seek, and providers leave every stream open.
/// </remarks>
public abstract class OfficeTableFormat {
    /// <summary>Gets the formats this provider reads and writes.</summary>
    public abstract IReadOnlyList<string> Formats { get; }

    /// <summary>Gets the names of the tables in <paramref name="input"/>, in order, and leaves its position unchanged.</summary>
    public abstract IReadOnlyList<string> ReadTableNames(Stream input, string format, CancellationToken cancellationToken);

    /// <summary>
    /// Opens the rows of one table, or of every table as successive results when <see cref="OfficeTableReadRequest.Table"/>
    /// is <see langword="null"/>.
    /// </summary>
    public abstract DbDataReader OpenReader(Stream input, string format, OfficeTableReadRequest request, CancellationToken cancellationToken);

    /// <summary>Writes each table in turn and returns what the format could not hold.</summary>
    /// <param name="output">Receives the file.</param>
    /// <param name="format">The format to write.</param>
    /// <param name="tables">The tables to write. Each table's rows can be read only until the next table is taken.</param>
    /// <param name="cancellationToken">Cancels writing.</param>
    public abstract IReadOnlyList<OfficeDiagnostic> Write(Stream output, string format, IEnumerable<OfficeTable> tables, CancellationToken cancellationToken);

    /// <summary>
    /// Converts a whole file between two formats of this provider, keeping what both formats hold beyond cell values.
    /// Returns the findings, or <see langword="null"/> when this provider does not convert that pair; the conversion
    /// then copies cell values table by table.
    /// </summary>
    public virtual IReadOnlyList<OfficeDiagnostic>? Convert(Stream input, string source, Stream output, string target, CancellationToken cancellationToken) => null;
}

/// <summary>Selects the cells <see cref="OfficeTableFormat.OpenReader"/> reads.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeTableReadRequest {
    /// <summary>Gets or sets the table to read, matched without regard to case, or <see langword="null"/> for every table.</summary>
    public string? Table { get; set; }

    /// <summary>Gets or sets an A1 range within the table, or <see langword="null"/> for its used range.</summary>
    public string? Range { get; set; }

    /// <summary>Gets or sets whether the first row holds the field names. Defaults to <see langword="true"/>.</summary>
    public bool HasHeaderRow { get; set; } = true;

    /// <summary>
    /// Gets or sets whether column types are inferred from the cells, so a column of numbers reads as a number type
    /// rather than <see cref="object"/>. Defaults to <see langword="false"/>.
    /// </summary>
    public bool InferTypes { get; set; }
}

/// <summary>One table handed to <see cref="OfficeTableFormat.Write"/>.</summary>
public sealed class OfficeTable {
    /// <summary>Creates a table.</summary>
    public OfficeTable(string name, DbDataReader rows, bool includeHeaderRow = true) {
        Name = name ?? throw new ArgumentNullException(nameof(name));
        Rows = rows ?? throw new ArgumentNullException(nameof(rows));
        IncludeHeaderRow = includeHeaderRow;
    }

    /// <summary>Gets the table name. Providers adjust it to what the format allows.</summary>
    public string Name { get; }

    /// <summary>Gets the rows of this table, read to the end of the current result.</summary>
    public DbDataReader Rows { get; }

    /// <summary>Gets whether the field names are written as the first row.</summary>
    public bool IncludeHeaderRow { get; }
}
