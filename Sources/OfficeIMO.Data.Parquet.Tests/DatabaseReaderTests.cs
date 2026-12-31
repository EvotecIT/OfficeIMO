#if NET10_0_OR_GREATER
using System.Collections;
using System.Data;
using System.Data.Common;
using System.Globalization;
using Microsoft.Data.Sqlite;
using OfficeIMO.Csv;
using OfficeIMO.Data.Arrow;
using OfficeIMO.Data.Parquet;
using OfficeIMO.Excel;

namespace OfficeIMO.Tests;

/// <summary>Query results that real database providers return, moved into files and back.</summary>
public sealed class DatabaseReaderTests {
    // The first row decides the types SQLite reports for the columns; the other rows hold other types.
    private const string MixedRows = """
        CREATE TABLE Orders (Id INTEGER, Amount DECIMAL(10,2), Note, Data BLOB);
        INSERT INTO Orders VALUES (1, 5, 'a', x'0102'), (2, 5.25, 7, NULL), (3, 'n/a', x'FF', x''), (4, NULL, NULL, x'03');
        """;

    [Fact]
    public void CsvAndExcelKeepValuesThatDifferFromTheirSqliteColumnsType() {
        using SqliteConnection database = Open(MixedRows);
        using var csv = new MemoryStream();
        using (DbDataReader rows = Query(database, "SELECT Id, Amount, Note, Data FROM Orders"))
        using (var writer = CsvDocument.CreateWriter(csv, new CsvWriterOptions { NewLine = "\n" })) writer.WriteDataReader(rows);
        // Without the binary column every value takes the writer's typed UTF-8 path.
        using var numbers = new MemoryStream();
        using (DbDataReader rows = Query(database, "SELECT Id, Amount FROM Orders"))
        using (var writer = CsvDocument.CreateWriter(numbers, new CsvWriterOptions { NewLine = "\n" })) writer.WriteDataReader(rows);
        using var xlsx = new MemoryStream();
        using (DbDataReader rows = Query(database, "SELECT Id, Amount, Note, Data FROM Orders"))
        using (var writer = ExcelDocument.CreateWriter(xlsx, new ExcelWriterOptions { LeaveOpen = true })) writer.WriteTable("Orders", rows);

        Assert.Equal("Id,Amount,Note,Data\n1,5,a,AQI=\n2,5.25,7,\n3,n/a,/w==,\n4,,,Aw==\n", Text(csv));
        Assert.Equal("Id,Amount\n1,5\n2,5.25\n3,n/a\n4,\n", Text(numbers));
        xlsx.Position = 0;
        using var sheet = ExcelDocument.OpenReader(xlsx);
        var cells = new List<object>();
        while (sheet.Read()) for (int column = 0; column < sheet.FieldCount; column++) cells.Add(sheet.GetValue(column));
        Assert.Equal(new object[] {
            1d, 5d, "a", "AQI=",
            2d, 5.25d, 7d, DBNull.Value,
            3d, "n/a", "/w==", "",
            4d, DBNull.Value, DBNull.Value, "Aw=="
        }, cells);
    }

    [Fact]
    public void ParquetAndArrowRefuseValuesTheirColumnWouldChange() {
        using SqliteConnection database = Open(MixedRows);
        Assert.Contains("'Amount'", Assert.Throws<InvalidDataException>(() => WriteParquet(database, "SELECT Amount FROM Orders")).Message);
        Assert.Throws<InvalidDataException>(() => WriteParquet(database, "SELECT Note FROM Orders"));
        using DbDataReader rows = Query(database, "SELECT Amount FROM Orders");
        Assert.Throws<InvalidDataException>(() => rows.ReadArrowBatches().ToList());

        // A cast, or a schema the values fit, gives the column one type.
        Assert.Equal(new object[] { 5d, 5.25d }, Column(WriteParquet(database, "SELECT CAST(Amount AS REAL) Amount FROM Orders WHERE Id < 3")));
        ParquetField amount = ParquetField.Primitive("Amount", ParquetType.Decimal, precision: 10, scale: 2);
        Assert.Equal(new object[] { 5m, 5.25m }, Column(WriteParquet(database, "SELECT Amount FROM Orders WHERE Id < 3", amount)));

        // A double holds 2^54 exactly, but not 2^53 + 1.
        Assert.Equal(new object[] { 0.5d, 18014398509481984d }, Column(WriteParquet(database, "SELECT 0.5 N UNION ALL SELECT 18014398509481984")));
        Assert.Throws<InvalidDataException>(() => WriteParquet(database, "SELECT 0.5 N UNION ALL SELECT 9007199254740993"));
    }

    [Fact]
    public void ParquetTimestampFieldsTakeStoredCountsAndDatesFromAQuery() {
        using SqliteConnection database = Open("SELECT 1;");
        ParquetField at = ParquetField.Primitive("At", ParquetType.TimestampMicros);
        Assert.Equal(new object[] { new DateTime(1970, 1, 1, 0, 0, 1), new DateTime(2026, 3, 4) },
            Column(WriteParquet(database, "SELECT 1000000 At UNION ALL SELECT '2026-03-04'", at)));
    }

    [Fact]
    public void WritesDecimalsWithThePrecisionTheDatabaseReports() {
        using var table = new DataTable();
        table.Columns.Add("Price", typeof(decimal));
        table.Rows.Add(12.5m);
        using var parquet = new MemoryStream();
        using (var rows = new PrecisionReader(table.CreateDataReader(), precision: 10, scale: 2)) ParquetFile.Write(parquet, rows);

        parquet.Position = 0;
        using ParquetReader reader = ParquetFile.Open(parquet);
        Assert.Equal((10, 2), (reader.Schema[0].Precision, reader.Schema[0].Scale));
        DataRow column = reader.GetSchemaTable().Rows[0];
        Assert.Equal(((short)10, (short)2), ((short)column[SchemaTableColumn.NumericPrecision], (short)column[SchemaTableColumn.NumericScale]));
        Assert.Equal(new object[] { 12.5m }, Column(reader));
    }

    [Fact]
    public void ReadsWideDecimalsAsDotNetDecimals() {
        ParquetField field = ParquetField.Primitive("Price", ParquetType.Decimal, precision: 38, scale: 18);
        var values = new object[] { -12.5m, 0m, 79228162514m, new ParquetDecimal(System.Numerics.BigInteger.Pow(10, 37) + 1, 18) };
        using var parquet = new MemoryStream();
        ParquetFile.Write(parquet, values, new[] { field }, value => new object?[] { value });

        parquet.Position = 0;
        using ParquetReader reader = ParquetFile.Open(parquet, new ParquetReaderOptions { WideDecimalAsDecimal = true });
        Assert.Equal(typeof(decimal), reader.GetFieldType(0));
        foreach (object value in values.Take(3)) {
            Assert.True(reader.Read());
            Assert.Equal(((decimal)value).ToString(CultureInfo.InvariantCulture), Assert.IsType<decimal>(reader.GetValue(0)).ToString(CultureInfo.InvariantCulture));
            Assert.Equal(value, reader.GetFieldValue<decimal>(0));
        }

        Assert.True(reader.Read());
        Assert.Throws<OverflowException>(() => reader.GetValue(0));
        Assert.Throws<OverflowException>(() => reader.GetDecimal(0));
    }

    private static SqliteConnection Open(string script) {
        var connection = new SqliteConnection("Data Source=:memory:");
        connection.Open();
        using SqliteCommand command = connection.CreateCommand();
        command.CommandText = script;
        command.ExecuteNonQuery();
        return connection;
    }

    private static DbDataReader Query(SqliteConnection connection, string sql) {
        // Disposing the command would close its reader; the connection releases it.
        SqliteCommand command = connection.CreateCommand();
        command.CommandText = sql;
        return command.ExecuteReader();
    }

    private static ParquetReader WriteParquet(SqliteConnection database, string sql, params ParquetField[] schema) {
        var parquet = new MemoryStream();
        using (DbDataReader rows = Query(database, sql)) ParquetFile.Write(parquet, rows, schema.Length == 0 ? null : schema);
        parquet.Position = 0;
        return ParquetFile.Open(parquet);
    }

    private static object[] Column(DbDataReader reader) {
        using (reader) {
            var values = new List<object>();
            while (reader.Read()) values.Add(reader.GetValue(0));
            return values.ToArray();
        }
    }

    private static string Text(MemoryStream stream) => System.Text.Encoding.UTF8.GetString(stream.ToArray());

    /// <summary>Reports a decimal column's precision and scale, as SQL Server, PostgreSQL and MySQL readers do.</summary>
    private sealed class PrecisionReader(DbDataReader inner, int precision, int scale) : DbDataReader {
        public override DataTable? GetSchemaTable() {
            DataTable schema = inner.GetSchemaTable()!;
            foreach (DataRow column in schema.Rows) {
                column[SchemaTableColumn.NumericPrecision] = precision;
                column[SchemaTableColumn.NumericScale] = scale;
            }
            return schema;
        }

        public override object this[int ordinal] => inner[ordinal];
        public override object this[string name] => inner[name];
        public override int Depth => inner.Depth;
        public override int FieldCount => inner.FieldCount;
        public override bool HasRows => inner.HasRows;
        public override bool IsClosed => inner.IsClosed;
        public override int RecordsAffected => inner.RecordsAffected;
        public override bool GetBoolean(int ordinal) => inner.GetBoolean(ordinal);
        public override byte GetByte(int ordinal) => inner.GetByte(ordinal);
        public override long GetBytes(int ordinal, long offset, byte[]? buffer, int start, int length) => inner.GetBytes(ordinal, offset, buffer, start, length);
        public override char GetChar(int ordinal) => inner.GetChar(ordinal);
        public override long GetChars(int ordinal, long offset, char[]? buffer, int start, int length) => inner.GetChars(ordinal, offset, buffer, start, length);
        public override string GetDataTypeName(int ordinal) => inner.GetDataTypeName(ordinal);
        public override DateTime GetDateTime(int ordinal) => inner.GetDateTime(ordinal);
        public override decimal GetDecimal(int ordinal) => inner.GetDecimal(ordinal);
        public override double GetDouble(int ordinal) => inner.GetDouble(ordinal);
        public override IEnumerator GetEnumerator() => inner.GetEnumerator();
        public override Type GetFieldType(int ordinal) => inner.GetFieldType(ordinal);
        public override float GetFloat(int ordinal) => inner.GetFloat(ordinal);
        public override Guid GetGuid(int ordinal) => inner.GetGuid(ordinal);
        public override short GetInt16(int ordinal) => inner.GetInt16(ordinal);
        public override int GetInt32(int ordinal) => inner.GetInt32(ordinal);
        public override long GetInt64(int ordinal) => inner.GetInt64(ordinal);
        public override string GetName(int ordinal) => inner.GetName(ordinal);
        public override int GetOrdinal(string name) => inner.GetOrdinal(name);
        public override string GetString(int ordinal) => inner.GetString(ordinal);
        public override object GetValue(int ordinal) => inner.GetValue(ordinal);
        public override int GetValues(object[] values) => inner.GetValues(values);
        public override bool IsDBNull(int ordinal) => inner.IsDBNull(ordinal);
        public override bool NextResult() => inner.NextResult();
        public override bool Read() => inner.Read();
    }
}
#endif
