#if NET10_0_OR_GREATER
using System.Data;
using System.Globalization;
using Microsoft.Data.Sqlite;

namespace OfficeIMO.Benchmarks;

/// <summary>
/// An in-memory SQLite database for moving a query result into a file and a file into a table. The Orders table holds
/// text, whole and floating-point numbers, dates and decimals as text (as Entity Framework Core stores them), binary
/// values and nulls. Every lane reads the same query and writes the same prepared INSERT statement.
/// </summary>
internal sealed class DatabaseTransferFixture : IDisposable {
    internal static readonly string[] Columns = ["Id", "Customer", "Amount", "Ratio", "Created", "Active", "Signature"];

    private const string Definition = "(Id INTEGER NOT NULL, Customer TEXT, Amount TEXT, Ratio REAL NOT NULL, Created TEXT, Active INTEGER NOT NULL, Signature BLOB)";
    private readonly SqliteConnection _connection = new("Data Source=:memory:");

    internal DatabaseTransferFixture(int rows) {
        Rows = rows;
        _connection.Open();
        Execute("CREATE TABLE Orders " + Definition);
        Execute("CREATE TABLE Imported " + Definition);
        using SqliteTransaction transaction = _connection.BeginTransaction();
        using var insert = new Inserter(_connection, transaction, "Orders");
        for (int row = 0; row < rows; row++) {
            insert.Add(
                row + 1,
                row % 7 == 6 ? null : (row % 5 == 4 ? "Müller, \"Sons\" " : "Customer ") + (row % 5000).ToString(CultureInfo.InvariantCulture),
                row % 11 == 10 ? null : ((row * 37L % 1_000_000) / 100m).ToString("0.00", CultureInfo.InvariantCulture),
                row / 8d,
                row % 13 == 12 ? null : new DateTime(2026, 1, 1).AddMinutes(row).ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture),
                row % 3 == 0 ? 1 : 0,
                row % 4 == 3 ? null : BitConverter.GetBytes(row * 2654435761L));
        }
        transaction.Commit();
    }

    internal int Rows { get; }

    /// <summary>Runs the query every export lane reads.</summary>
    internal SqliteDataReader OpenOrders() {
        SqliteCommand command = _connection.CreateCommand();
        command.CommandText = "SELECT " + string.Join(", ", Columns) + " FROM Orders ORDER BY Id";
        return command.ExecuteReader();
    }

    /// <summary>Replaces the imported rows with the reader's rows, which are positioned after the header, in one transaction.</summary>
    internal int Import(IDataReader reader) {
        // Parquet keeps whole numbers and bytes; Excel and CSV files hold doubles and Base64 text.
        bool typed = reader.GetFieldType(0) == typeof(long);
        Execute("DELETE FROM Imported");
        using SqliteTransaction transaction = _connection.BeginTransaction();
        using var insert = new Inserter(_connection, transaction, "Imported");
        int rows = 0;
        while (reader.Read()) {
            // Readers return empty cells as null or as empty text; both are stored as null.
            insert.Add(
                typed ? reader.GetInt64(0) : (long)reader.GetDouble(0),
                Text(reader, 1),
                Text(reader, 2),
                reader.GetDouble(3),
                Text(reader, 4),
                typed ? reader.GetInt64(5) : (long)reader.GetDouble(5),
                typed ? (reader.IsDBNull(6) ? null : (byte[])reader.GetValue(6))
                    : Text(reader, 6) is string signature ? Convert.FromBase64String(signature) : null);
            rows++;
        }
        transaction.Commit();
        return rows;
    }

    /// <summary>Checks that the last import holds exactly the rows of the query.</summary>
    internal void ValidateImport() {
        long imported = Count("SELECT COUNT(*) FROM Imported");
        long missing = Count("SELECT COUNT(*) FROM (SELECT * FROM Orders EXCEPT SELECT * FROM Imported)");
        if (imported != Rows || missing != 0) {
            throw new InvalidDataException($"{imported} rows were imported and {missing} of the {Rows} source rows are missing or changed.");
        }
    }

    public void Dispose() => _connection.Dispose();

    private static string? Text(IDataReader reader, int column) =>
        reader.IsDBNull(column) || reader.GetString(column) is not { Length: > 0 } text ? null : text;

    private long Count(string sql) {
        using SqliteCommand command = _connection.CreateCommand();
        command.CommandText = sql;
        return (long)command.ExecuteScalar()!;
    }

    private void Execute(string sql) {
        using SqliteCommand command = _connection.CreateCommand();
        command.CommandText = sql;
        command.ExecuteNonQuery();
    }

    private sealed class Inserter : IDisposable {
        private static readonly SqliteType[] Types =
            [SqliteType.Integer, SqliteType.Text, SqliteType.Text, SqliteType.Real, SqliteType.Text, SqliteType.Integer, SqliteType.Blob];

        private readonly SqliteCommand _command;

        internal Inserter(SqliteConnection connection, SqliteTransaction transaction, string table) {
            _command = connection.CreateCommand();
            _command.Transaction = transaction;
            _command.CommandText = "INSERT INTO " + table + " VALUES (" + string.Join(", ", Columns.Select(column => "$" + column)) + ")";
            for (int column = 0; column < Columns.Length; column++) _command.Parameters.Add("$" + Columns[column], Types[column]);
            _command.Prepare();
        }

        internal void Add(long id, string? customer, string? amount, double ratio, string? created, long active, byte[]? signature) {
            SqliteParameterCollection parameters = _command.Parameters;
            parameters[0].Value = id;
            parameters[1].Value = (object?)customer ?? DBNull.Value;
            parameters[2].Value = (object?)amount ?? DBNull.Value;
            parameters[3].Value = ratio;
            parameters[4].Value = (object?)created ?? DBNull.Value;
            parameters[5].Value = active;
            parameters[6].Value = (object?)signature ?? DBNull.Value;
            _command.ExecuteNonQuery();
        }

        public void Dispose() => _command.Dispose();
    }
}
#endif
