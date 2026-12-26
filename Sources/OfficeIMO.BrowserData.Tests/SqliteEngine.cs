using System.Globalization;
using Microsoft.Data.Sqlite;

namespace OfficeIMO.BrowserData.Tests;

/// <summary>The real SQLite, which makes databases for the tests and says what they hold.</summary>
internal sealed class SqliteEngine : IDisposable {
    private readonly SqliteConnection _connection;

    internal SqliteEngine(string path) {
        Path = path;
        _connection = new SqliteConnection(new SqliteConnectionStringBuilder { DataSource = path, Pooling = false, DefaultTimeout = 1 }.ToString());
        _connection.Open();
    }

    internal string Path { get; }

    internal SqliteEngine Run(string sql, params object?[] values) {
        using SqliteCommand command = Command(sql, values);
        command.ExecuteNonQuery();
        return this;
    }

    internal object? Scalar(string sql) {
        using SqliteCommand command = Command(sql);
        return command.ExecuteScalar();
    }

    /// <summary>One line per row, with the type of every value.</summary>
    internal string[] Read(string sql) {
        using SqliteCommand command = Command(sql);
        using SqliteDataReader reader = command.ExecuteReader();
        var rows = new List<string>();
        while (reader.Read()) rows.Add(Line(Enumerable.Range(0, reader.FieldCount).Select(index => reader.GetValue(index))));
        return rows.ToArray();
    }

    private SqliteCommand Command(string sql, params object?[] values) {
        SqliteCommand command = _connection.CreateCommand();
        command.CommandText = sql;
        for (int index = 0; index < values.Length; index++) command.Parameters.AddWithValue("$" + (index + 1), values[index] ?? DBNull.Value);
        return command;
    }

    internal static string Line(IEnumerable<object?> values) => string.Join(" | ", values.Select(value => value switch {
        null or DBNull => "null",
        long whole => "i" + whole.ToString(CultureInfo.InvariantCulture),
        double number => "r" + BitConverter.DoubleToInt64Bits(number).ToString("x", CultureInfo.InvariantCulture),
        byte[] bytes => "b" + Convert.ToBase64String(bytes),
        _ => "t" + value
    }));

    /// <summary>What the reader under test finds in a table, in the same form.</summary>
    internal static string[] Read(SqliteDatabase database, string table) {
        SqliteTable found = database.Find(table)!;
        return database.Rows(found, default).Select(row => Line(Enumerable.Range(0, found.Columns.Count).Where(column => found.Columns[column].Position >= 0).Select(row.Value))).ToArray();
    }

    internal static SqliteDatabase Open(byte[] file, byte[]? log = null) => new(new MemoryStream(file), log == null ? null : new MemoryStream(log), default);

    internal static byte[] Bytes(string path) {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        using var copy = new MemoryStream();
        stream.CopyTo(copy);
        return copy.ToArray();
    }

    public void Dispose() => _connection.Dispose();
}
