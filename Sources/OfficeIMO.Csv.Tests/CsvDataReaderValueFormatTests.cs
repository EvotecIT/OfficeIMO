using System.Data;
using System.Globalization;
using System.Text;
using OfficeIMO.Csv;
using Xunit;

namespace OfficeIMO.Csv.Tests;

/// <summary>
/// Typed data-reader columns write dates, UTC conversion and the null marker exactly as the per-field path writes
/// the same values from object columns, to UTF-8 files and to text writers alike.
/// </summary>
public sealed class CsvDataReaderValueFormatTests {
    [Theory]
    [InlineData("yyyy-MM-dd HH:mm:ss.fffffff", false, null)]
    [InlineData("yyyy-MM-dd HH:mm:ss.fffffff", true, "NULL")]
    [InlineData(null, true, null)]
    [InlineData(null, false, "n,\"a\"")]
    [InlineData("dd MMM yyyy, HH:mm", false, "")]
    [InlineData("yyyy-MM-dd,HH:mm:ss", true, null)]
    [InlineData("yyyy'年'MM'月'dd zzz", true, "∅")]
    public void TypedColumnsMatchObjectColumns(string? dateTimeFormat, bool useUtc, string? nullValue) {
        DataTable table = CreateTable();
        var options = new CsvWriterOptions {
            IncludeHeaderRow = true,
            Culture = CultureInfo.InvariantCulture,
            DateTimeFormat = dateTimeFormat,
            ConvertToUtc = useUtc,
            NullValue = nullValue
        };

        string expected = WriteText(new ReportedTypeReader(table, objectColumns: true), options);
        byte[] expectedBytes = WriteFile(new ReportedTypeReader(table, objectColumns: true), options);
        Assert.Equal(expected, Encoding.UTF8.GetString(expectedBytes));

        Assert.Equal(expected, WriteText(table.CreateDataReader(), options));
        Assert.Equal(expected, WriteText(new ReportedTypeReader(table, objectColumns: false), options));
        Assert.Equal(expectedBytes, WriteFile(table.CreateDataReader(), options));
        Assert.Equal(expectedBytes, WriteFile(new ReportedTypeReader(table, objectColumns: false), options));
        if (nullValue is { Length: > 0 }) {
            Assert.Contains(nullValue.Contains(',') ? "\"n,\"\"a\"\"\"" : nullValue, expected);
        }
    }

    [Fact]
    public void NullMarkerTheEncodingRejectsIsUsedOnlyForNullFields() {
        var table = new DataTable();
        table.Columns.Add("Id", typeof(int));
        table.Rows.Add(1);
        table.Rows.Add(2);
        var options = new CsvWriterOptions {
            IncludeHeaderRow = false,
            Culture = CultureInfo.InvariantCulture,
            NullValue = "\uD800",
            Encoding = new UTF8Encoding(false, true)
        };

        Assert.Equal("1" + options.NewLine + "2" + options.NewLine, Encoding.UTF8.GetString(WriteFile(table.CreateDataReader(), options)));
    }

    private static DataTable CreateTable() {
        var table = new DataTable();
        table.Columns.Add("Id", typeof(int));
        table.Columns.Add("Name", typeof(string));
        table.Columns.Add("Score", typeof(decimal));
        table.Columns.Add("Ratio", typeof(double));
        table.Columns.Add("Active", typeof(bool));
        table.Columns.Add("Created", typeof(DateTime));
        table.Columns.Add("Offset", typeof(DateTimeOffset));
        table.Rows.Add(1, "plain", 12.50m, 0.1, true,
            new DateTime(2026, 7, 8, 9, 10, 11, 123, DateTimeKind.Unspecified).AddTicks(4567),
            new DateTimeOffset(2026, 7, 8, 9, 10, 11, TimeSpan.FromHours(2)));
        table.Rows.Add(2, "needs, \"quotes\"", -3m, double.NaN, false,
            new DateTime(2026, 1, 2, 3, 4, 5, DateTimeKind.Utc),
            new DateTimeOffset(2026, 1, 2, 3, 4, 5, TimeSpan.Zero));
        table.Rows.Add(3, "zażółć", 0m, 1e300, true,
            new DateTime(2025, 12, 31, 23, 59, 59, DateTimeKind.Local),
            new DateTimeOffset(2025, 12, 31, 23, 59, 59, TimeSpan.FromHours(-5)));
        table.Rows.Add(DBNull.Value, DBNull.Value, DBNull.Value, DBNull.Value, DBNull.Value, DBNull.Value, DBNull.Value);
        return table;
    }

    private static string WriteText(IDataReader reader, CsvWriterOptions options) {
        using var text = new StringWriter(CultureInfo.InvariantCulture);
        using (var writer = CsvDocument.CreateWriter(text, CsvTestWriters.Writer(options, leaveOpen: true))) {
            writer.WriteDataReader(reader);
        }

        reader.Dispose();
        return text.ToString();
    }

    private static byte[] WriteFile(IDataReader reader, CsvWriterOptions options) {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-csv-" + Guid.NewGuid().ToString("N") + ".csv");
        try {
            using (var writer = CsvDocument.CreateWriter(path, options)) {
                writer.WriteDataReader(reader);
            }

            reader.Dispose();
            return File.ReadAllBytes(path);
        } finally {
            File.Delete(path);
        }
    }

    /// <summary>Reads a table through its typed getters, reporting its column types or object for every column.</summary>
    private sealed class ReportedTypeReader(DataTable table, bool objectColumns) : IDataReader {
        private readonly DataTableReader _reader = table.CreateDataReader();

        public Type GetFieldType(int i) => objectColumns ? typeof(object) : _reader.GetFieldType(i);
        public object this[int i] => _reader[i];
        public object this[string name] => _reader[name];
        public int Depth => _reader.Depth;
        public bool IsClosed => _reader.IsClosed;
        public int RecordsAffected => _reader.RecordsAffected;
        public int FieldCount => _reader.FieldCount;
        public void Close() => _reader.Close();
        public void Dispose() => _reader.Dispose();
        public bool GetBoolean(int i) => _reader.GetBoolean(i);
        public byte GetByte(int i) => _reader.GetByte(i);
        public long GetBytes(int i, long fieldOffset, byte[]? buffer, int bufferOffset, int length) => _reader.GetBytes(i, fieldOffset, buffer, bufferOffset, length);
        public char GetChar(int i) => _reader.GetChar(i);
        public long GetChars(int i, long fieldOffset, char[]? buffer, int bufferOffset, int length) => _reader.GetChars(i, fieldOffset, buffer, bufferOffset, length);
        public IDataReader GetData(int i) => _reader.GetData(i);
        public string GetDataTypeName(int i) => _reader.GetDataTypeName(i);
        public DateTime GetDateTime(int i) => _reader.GetDateTime(i);
        public decimal GetDecimal(int i) => _reader.GetDecimal(i);
        public double GetDouble(int i) => _reader.GetDouble(i);
        public float GetFloat(int i) => _reader.GetFloat(i);
        public Guid GetGuid(int i) => _reader.GetGuid(i);
        public short GetInt16(int i) => _reader.GetInt16(i);
        public int GetInt32(int i) => _reader.GetInt32(i);
        public long GetInt64(int i) => _reader.GetInt64(i);
        public string GetName(int i) => _reader.GetName(i);
        public int GetOrdinal(string name) => _reader.GetOrdinal(name);
        public DataTable? GetSchemaTable() => _reader.GetSchemaTable();
        public string GetString(int i) => _reader.GetString(i);
        public object GetValue(int i) => _reader.GetValue(i);
        public int GetValues(object[] values) => _reader.GetValues(values);
        public bool IsDBNull(int i) => _reader.IsDBNull(i);
        public bool NextResult() => _reader.NextResult();
        public bool Read() => _reader.Read();
    }
}
