using System.Data;
using System.Data.Common;

namespace OfficeIMO.Reporting;

/// <summary>Maps the report's table aliases to trusted relations and approves a read for each refresh.</summary>
/// <remarks>
/// The provider must support double-quoted SQL identifiers, named parameters starting with <c>@</c>,
/// and the declared column types. SQL Server, PostgreSQL, SQLite and MySQL with ANSI_QUOTES fit these rules.
/// Oracle, ODBC and OLE DB providers do not. Signed 16, 32 and 64 bit provider integers must fit the declared
/// signed field. A Number field also accepts decimal, single and integer columns.
/// The host chooses the database, schema, tables and joins.
/// Use a read-only account with access only to data that the caller may see.
/// </remarks>
public sealed partial class ReportDatabase {
    private readonly Dictionary<string, string> _tables = new(StringComparer.Ordinal);
    private readonly ReportDatabaseJoin[] _joins;
    private readonly string? _orderField;
    private readonly Func<ReportQuery, CancellationToken, Task<DbConnection?>> _approve;

    /// <summary>Creates a policy without opening a connection.</summary>
    /// <param name="tables">Exact aliases mapped to table or schema.table names. Identifiers use ASCII letters, digits and underscores.</param>
    /// <param name="approve">Review the complete query and its values. Return a fresh closed connection to approve
    /// that connection and command together, or null to decline. The engine disposes the returned connection.
    /// An exception from this callback reaches the caller unchanged.</param>
    /// <param name="joins">One join for each additional alias, in the order the aliases are brought in.</param>
    /// <param name="uniqueOrderField">An optional non-null integer field guaranteed unique in the joined result.
    /// This orders the source rows and permits equivalent database filters. Without it selection stays local.</param>
    public ReportDatabase(IReadOnlyDictionary<string, string> tables,
        Func<ReportQuery, CancellationToken, Task<DbConnection?>> approve,
        IReadOnlyList<ReportDatabaseJoin>? joins = null, string? uniqueOrderField = null) {
        ArgumentNullException.ThrowIfNull(tables);
        ArgumentNullException.ThrowIfNull(approve);
        if (tables.Count is < 1 or > 32 || (joins?.Count ?? 0) != tables.Count - 1) throw InvalidMapping();
        var aliases = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var pair in tables) {
            if (_tables.Count == 32 || !Identifier(pair.Key) || !aliases.Add(pair.Key)
                || pair.Value is not { Length: > 0 and <= 257 }) throw InvalidMapping();
            string[] name = pair.Value.Split('.');
            if (name.Length > 2 || !name.All(Identifier)) throw InvalidMapping();
            _tables.Add(pair.Key, string.Join(".", name.Select(Quote)));
        }
        if (_tables.Count != tables.Count) throw InvalidMapping();
        _joins = new ReportDatabaseJoin[_tables.Count - 1];
        for (int i = 0; i < _joins.Length; i++) _joins[i] = joins![i] ?? throw InvalidMapping();
        _orderField = uniqueOrderField;
        _approve = approve;
    }

    private static string Quote(string identifier) => "\"" + identifier + "\"";

    private static bool Identifier(string name) =>
        name is { Length: > 0 and <= 128 } && name[0] is not (>= '0' and <= '9')
            && name.All(c => c is >= 'a' and <= 'z' or >= 'A' and <= 'Z' or >= '0' and <= '9' or '_');

    private static ReportException InvalidMapping() => new("REPORT_DATABASE_MAPPING", "Database",
        "Supply an unambiguous table mapping, an integer order key if used, and one connected join per additional alias.");
}

/// <summary>Joins one more table to a report query on equal integer fields of the same type.</summary>
public sealed class ReportDatabaseJoin {
    /// <summary>Describes the join. Both fields use the alias.field form.</summary>
    /// <param name="leftField">A field of an alias that is already part of the query.</param>
    /// <param name="rightField">A field of the alias that this join brings in.</param>
    /// <param name="leftOuter">Keep left rows without a match and supply nulls for the right alias.</param>
    public ReportDatabaseJoin(string leftField, string rightField, bool leftOuter = false) {
        ArgumentNullException.ThrowIfNull(leftField);
        ArgumentNullException.ThrowIfNull(rightField);
        LeftField = leftField;
        RightField = rightField;
        LeftOuter = leftOuter;
    }

    /// <summary>Gets the field of an alias that is already part of the query.</summary>
    public string LeftField { get; }

    /// <summary>Gets the field of the alias that this join brings in.</summary>
    public string RightField { get; }

    /// <summary>Gets whether left rows without a match are kept.</summary>
    public bool LeftOuter { get; }
}

/// <summary>One input value of a proposed report query.</summary>
public sealed class ReportQueryParameter {
    internal ReportQueryParameter(string name, DbType type, object value) {
        Name = name;
        Type = type;
        Value = value;
    }

    /// <summary>Gets the placeholder name used in the command.</summary>
    public string Name { get; }

    /// <summary>Gets the database type.</summary>
    public DbType Type { get; }

    /// <summary>Gets the value. It can be sensitive.</summary>
    public object Value { get; }
}

/// <summary>The exact command proposed for one host-approved read. Parameter values can be sensitive.</summary>
public sealed class ReportQuery {
    internal ReportQuery(string dataset, string commandText, List<ReportQueryParameter> parameters) {
        Dataset = dataset;
        CommandText = commandText;
        Parameters = new ReportReadOnlyList<ReportQueryParameter>(parameters);
    }

    /// <summary>Gets the report dataset populated by this command.</summary>
    public string Dataset { get; }

    /// <summary>Gets the generated SELECT statement, with placeholders for filter values.</summary>
    public string CommandText { get; }

    /// <summary>Gets the input parameters in command order.</summary>
    public IReadOnlyList<ReportQueryParameter> Parameters { get; }
}
