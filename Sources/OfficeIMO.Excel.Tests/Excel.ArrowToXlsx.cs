#if NET8_0_OR_GREATER
using System.Data.Common;
using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using Apache.Arrow;
using Apache.Arrow.Types;
using OfficeIMO.Data.Arrow;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Fact]
    public void ArrowBatches_WriteEveryValueTypeToXlsx() {
        var instant = new DateTimeOffset(2026, 3, 14, 9, 26, 53, TimeSpan.Zero);
        long seconds = instant.ToUnixTimeSeconds();
        (string Name, IArrowArray Array, string Expected)[] columns = [
            ("null text", new StringArray.Builder().AppendNull().Build(), "blank"),
            ("empty text", new StringArray.Builder().Append("").Build(), "text:"),
            ("text", new StringArray.Builder().Append("Łódź").Build(), "text:Łódź"),
            ("null column", new NullArray(1), "blank"),
            ("flag", new BooleanArray.Builder().Append(true).Build(), "b:1"),
            ("exact int64", new Int64Array.Builder().Append(999_999_999_999_999).Build(), "number:999999999999999"),
            ("wide int64", new Int64Array.Builder().Append(9_007_199_254_740_993).Build(), "text:9007199254740993"),
            ("wide uint64", new UInt64Array.Builder().Append(ulong.MaxValue).Build(), "text:18446744073709551615"),
            ("half", new HalfFloatArray.Builder().Append((Half)1.5).Build(), "number:1.5"),
            ("decimal", DecimalColumn(new Decimal128Type(10, 4), -12.5m), "number:-12.5"),
            ("wide decimal", DecimalColumn(new Decimal128Type(30, 4), 12345678901234567.8901m), "text:12345678901234567.8901"),
            ("date32", new Date32Array.Builder().Append(new DateOnly(2026, 3, 14)).Build(), "date:2026-03-14T00:00:00.000"),
            ("date64", new Date64Array.Builder().Append(new DateOnly(2026, 3, 14)).Build(), "date:2026-03-14T00:00:00.000"),
            ("timestamp s", Timestamps(TimeUnit.Second, null, seconds), "date:2026-03-14T09:26:53.000"),
            ("timestamp ms", Timestamps(TimeUnit.Millisecond, null, seconds * 1_000 + 589), "date:2026-03-14T09:26:53.589"),
            ("timestamp us", Timestamps(TimeUnit.Microsecond, null, seconds * 1_000_000 + 589_793), "date:2026-03-14T09:26:53.589"),
            ("timestamp ns", Timestamps(TimeUnit.Nanosecond, null, seconds * 1_000_000_000 + 589_793_238), "date:2026-03-14T09:26:53.589"),
            ("instant", Timestamps(TimeUnit.Second, "Europe/Warsaw", seconds), "text:2026-03-14T09:26:53.0000000+00:00"),
            ("time32", new Time32Array.Builder(TimeUnit.Millisecond).Append(43_200_000).Build(), "time:12:00:00"),
            ("time64", new Time64Array.Builder(TimeUnit.Nanosecond).Append(64_800_000_000_000).Build(), "time:18:00:00"),
            ("duration s", Durations(DurationType.Second, 129_600), "time:1.12:00:00"),
            ("duration ns", Durations(DurationType.Nanosecond, 129_600_000_000_000), "time:1.12:00:00")
        ];
        var schema = new Schema(columns.Select(column => new Field(column.Name, column.Array.Data.DataType, nullable: true)), null);
        using var batch = new RecordBatch(schema, columns.Select(column => column.Array), 1);

        using var output = new MemoryStream();
        using (ExcelWorkbookWriter writer = ExcelDocument.CreateWriter(output, new ExcelWriterOptions { LeaveOpen = true }))
        using (DbDataReader rows = new[] { batch }.OpenDataReader(schema)) {
            writer.WriteTable("Data", rows);
        }

        XElement[][] sheet = ArrowSheetRows(output);
        Assert.Equal(columns.Select(column => column.Name), sheet[0].Select(cell => cell.Value));
        Assert.Equal(columns.Length, sheet[1].Length);
        Assert.All(columns.Zip(sheet[1]), item => Assert.Equal(
            item.First.Name + "=" + item.First.Expected,
            item.First.Name + "=" + ArrowCellText(item.Second, item.First.Expected.Split(':')[0])));
    }

    [Fact]
    public void ArrowBatches_AreRequestedOneAtATimeAndStayTheCallers() {
        Schema schema = new Schema.Builder().Field(new Field("Id", Int32Type.Default, nullable: false)).Build();
        int open = 0, mostOpen = 0, written = 0;
        bool finished = false;

        using var output = new MemoryStream();
        using (ExcelWorkbookWriter writer = ExcelDocument.CreateWriter(output, new ExcelWriterOptions { LeaveOpen = true }))
        using (DbDataReader rows = Batches().OpenDataReader(schema)) {
            Assert.Equal(6, writer.WriteTable("Data", rows).RowCount);
            Assert.True(finished);
        }
        Assert.Equal((0, 1), (open, mostOpen));
        Assert.Equal(["Id", "0", "1", "2", "3", "4", "5"], ArrowSheetRows(output).Select(row => row.Single().Value));

        // Closing early runs the source's own clean-up, and a batch the source keeps can be read again.
        finished = false;
        using (DbDataReader rows = Batches().OpenDataReader(schema)) {
            Assert.True(rows.HasRows);
            Assert.True(rows.Read());
            Assert.Equal(6, rows.GetInt32(0));
        }
        Assert.True(finished);
        Assert.Equal(0, open);
        using RecordBatch kept = IntBatch(schema, 7);
        for (int pass = 0; pass < 2; pass++) {
            using DbDataReader rows = new[] { kept }.OpenDataReader(schema);
            Assert.True(rows.Read());
            Assert.Equal(7, rows.GetInt32(0));
            Assert.False(rows.Read());
        }

        IEnumerable<RecordBatch> Batches() {
            try {
                foreach (int size in new[] { 0, 2, 0, 3, 1 }) {
                    RecordBatch batch = IntBatch(schema, Enumerable.Range(written, size).ToArray());
                    written += size;
                    mostOpen = Math.Max(mostOpen, ++open);
                    try {
                        yield return batch;
                    } finally {
                        batch.Dispose();
                        open--;
                    }
                }
            } finally {
                finished = true;
            }
        }
    }

    [Fact]
    public void ArrowBatches_WithoutRowsWriteTheSchemaAsHeaders() {
        Schema schema = new Schema.Builder().Field(new Field("Id", Int32Type.Default, true)).Field(new Field("Name", StringType.Default, true)).Build();
        using var output = new MemoryStream();
        using (ExcelWorkbookWriter writer = ExcelDocument.CreateWriter(output, new ExcelWriterOptions { LeaveOpen = true }))
        using (DbDataReader rows = Enumerable.Empty<RecordBatch>().OpenDataReader(schema)) {
            Assert.False(rows.HasRows);
            Assert.Equal(0, writer.WriteTable("Data", rows).RowCount);
        }
        Assert.Equal(["Id", "Name"], Assert.Single(ArrowSheetRows(output)).Select(cell => cell.Value));
    }

    [Theory]
    [InlineData("schema")]
    [InlineData("rows")]
    public void ArrowBatches_ThatDoNotFitLeaveTheExistingFile(string problem) {
        Schema schema = new Schema.Builder().Field(new Field("Id", Int32Type.Default, true)).Build();
        Schema other = new Schema.Builder().Field(new Field("Id", Int64Type.Default, true)).Build();
        using RecordBatch first = IntBatch(schema, 1, 2);
        using RecordBatch second = problem == "rows" ? IntBatch(schema, 3)
            : new RecordBatch(other, [new Int64Array.Builder().Append(3).Build()], 1);
        string path = Path.Combine(_directoryWithFiles, "ArrowRejected-" + problem + ".xlsx");
        File.WriteAllText(path, "existing");

        // The header and two rows fill the sheet from A1048574; a third row has nowhere to go.
        var options = new ExcelWriterOptions { Address = "A1048574" };
        using (ExcelWorkbookWriter writer = ExcelDocument.CreateWriter(path, options))
        using (DbDataReader rows = new[] { first, second }.OpenDataReader(schema)) {
            Exception exception = Assert.ThrowsAny<Exception>(() => writer.WriteTable("Data", rows));
            if (problem == "schema") {
                Assert.IsType<InvalidDataException>(exception);
                Assert.Equal("Column 1 of Arrow batch 2 is 'Id' (int64), but the schema has 'Id' (int32).", exception.Message);
            } else {
                Assert.IsType<InvalidOperationException>(exception);
            }
        }
        Assert.Equal("existing", File.ReadAllText(path));
    }

    [Fact]
    public void ArrowBatches_WithUnsupportedColumnsAreRefusedBeforeReading() {
        Schema schema = new Schema.Builder()
            .Field(new Field("Id", Int32Type.Default, true))
            .Field(new Field("Tags", new ListType(StringType.Default), true))
            .Field(new Field("Place", new StructType([new Field("City", StringType.Default, true)]), true))
            .Build();
        var exception = Assert.Throws<NotSupportedException>(() => Unread().OpenDataReader(schema));
        Assert.Contains("'Tags' (list), 'Place' (struct)", exception.Message);

        static IEnumerable<RecordBatch> Unread() {
            Assert.Fail("No batch may be requested.");
            yield break;
        }
    }

    [Fact]
    public void ArrowBatches_ReadSlicedAndDictionaryColumns() {
        var dictionaryType = new DictionaryType(Int8Type.Default, StringType.Default, false);
        var decimalType = new Decimal256Type(40, 2);
        Schema schema = new Schema.Builder()
            .Field(new Field("City", dictionaryType, true)).Field(new Field("Amount", decimalType, true)).Build();
        using var batch = new RecordBatch(schema, [
            new DictionaryArray(dictionaryType, new Int8Array.Builder().Append(0).Append(1).AppendNull().Append(2).Append(0).Build(),
                new StringArray.Builder().Append("Gdynia").Append("Opole").AppendNull().Build()),
            new Decimal256Array.Builder(decimalType).Append(1m).Append(-2.25m).AppendNull().Append(4m).Append(5m).Build()
        ], 5);
        using RecordBatch slice = batch.Slice(1, 4);

        using DbDataReader rows = new[] { slice }.OpenDataReader(schema);
        var values = new List<(object, object)>();
        while (rows.Read()) {
            Assert.Equal(rows.GetValue(0) is DBNull, rows.IsDBNull(0));
            values.Add((rows.GetValue(0), rows.GetValue(1)));
        }
        Assert.Equal([("Opole", -2.25m), (DBNull.Value, DBNull.Value), (DBNull.Value, 4m), ("Gdynia", 5m)], values);
    }

    [Theory]
    [InlineData("1000000000000000000000000000000", 30, "1")]
    [InlineData("-79228162514264337593543950335", 0, "-79228162514264337593543950335")]
    [InlineData("79228162514264337593543950336", 0, null)]
    [InlineData("1", 29, null)]
    [InlineData("0", int.MaxValue, "0")]
    [InlineData("1", int.MaxValue, null)]
    [InlineData("0", int.MinValue, "0")]
    [InlineData("1", int.MinValue, null)]
    [InlineData("7", -28, "70000000000000000000000000000")]
    public void ArrowDecimals_AreExactOrRefused(string coefficient, int scale, string? expected) {
        var type = new Decimal128Type(38, scale);
        byte[] bytes = new byte[16];
        System.Buffers.Binary.BinaryPrimitives.WriteInt128LittleEndian(bytes, Int128.Parse(coefficient, CultureInfo.InvariantCulture));
        Schema schema = new Schema.Builder().Field(new Field("Amount", type, true)).Build();
        using var batch = new RecordBatch(schema, [new Decimal128Array(new ArrayData(type, 1, 0, 0, [ArrowBuffer.Empty, new ArrowBuffer(bytes)]))], 1);
        using DbDataReader rows = new[] { batch }.OpenDataReader(schema);
        Assert.True(rows.Read());
        if (expected != null) Assert.Equal(decimal.Parse(expected, CultureInfo.InvariantCulture), rows.GetDecimal(0));
        else Assert.Contains("'Amount'", Assert.Throws<InvalidDataException>(() => rows.GetDecimal(0)).Message);
    }

    [Theory]
    [InlineData(long.MinValue, -92_233_720_368_547_759)]
    [InlineData(-100, -1)]
    [InlineData(-1, -1)]
    [InlineData(199, 1)]
    public void ArrowNanoseconds_RoundToTheEarlierTick(long nanoseconds, long ticks) {
        DurationArray durations = Durations(DurationType.Nanosecond, nanoseconds);
        Schema schema = new Schema.Builder().Field(new Field("Elapsed", durations.Data.DataType, true)).Build();
        using var batch = new RecordBatch(schema, [durations], 1);
        using DbDataReader rows = new[] { batch }.OpenDataReader(schema);
        Assert.True(rows.Read());
        Assert.Equal(new TimeSpan(ticks), rows.GetValue(0));
    }

    [Fact]
    public void ArrowBatches_ReadTextAndBinaryCellsInChunks() {
        Schema schema = new Schema.Builder().Field(new Field("Text", StringType.Default, true))
            .Field(new Field("Other", StringType.Default, true)).Field(new Field("Data", BinaryType.Default, true)).Build();
        using var batch = new RecordBatch(schema, [
            new StringArray.Builder().Append("Łódź").Append("next").Build(),
            new StringArray.Builder().Append("other").AppendNull().Build(),
            new BinaryArray.Builder().Append(new byte[] { 1, 2, 3 }.AsSpan()).AppendNull().Build()
        ], 2);
        using DbDataReader rows = new[] { batch }.OpenDataReader(schema);
        var text = new char[2];
        var data = new byte[2];

        Assert.True(rows.Read());
        Assert.Equal(4, rows.GetChars(0, 0, null, 0, 0));
        Assert.Equal(2, rows.GetChars(0, 2, text, 0, 2));
        Assert.Equal("dź", new string(text));
        Assert.Equal(2, rows.GetChars(1, 0, text, 0, 2));
        Assert.Equal("ot", new string(text));
        Assert.Equal(3, rows.GetBytes(2, 0, null, 0, 0));
        Assert.Equal(1, rows.GetBytes(2, 2, data, 1, 1));
        Assert.Equal([0, 3], data);
        Assert.Throws<InvalidCastException>(() => rows.GetBytes(0, 0, data, 0, 2));

        Assert.True(rows.Read());
        Assert.Equal(2, rows.GetChars(0, 0, text, 0, 2));
        Assert.Equal("ne", new string(text));
        Assert.Throws<InvalidCastException>(() => rows.GetChars(1, 0, text, 0, 2));
        Assert.Throws<InvalidCastException>(() => rows.GetBytes(2, 0, data, 0, 2));
    }

    [Fact]
    public void ArrowBatches_LoadIntoADataTable() {
        Schema schema = new Schema.Builder().Field(new Field("Id", Int32Type.Default, false))
            .Field(new Field("Name", StringType.Default, true)).Field(new Field("Data", BinaryType.Default, true)).Build();
        using var batch = new RecordBatch(schema, [
            new Int32Array.Builder().Append(1).Append(2).Build(),
            new StringArray.Builder().Append("Łódź").AppendNull().Build(),
            new BinaryArray.Builder().Append(new byte[] { 1, 2 }.AsSpan()).AppendNull().Build()
        ], 2);
        using var table = new System.Data.DataTable();
        using (DbDataReader rows = new[] { batch }.OpenDataReader(schema)) table.Load(rows);

        Assert.Equal([1, "Łódź", new byte[] { 1, 2 }], table.Rows[0].ItemArray);
        Assert.Equal([2, DBNull.Value, DBNull.Value], table.Rows[1].ItemArray);
        Assert.Equal([false, true, true], table.Columns.Cast<System.Data.DataColumn>().Select(column => column.AllowDBNull));
    }

    private static RecordBatch IntBatch(Schema schema, params int[] values) =>
        new(schema, [new Int32Array.Builder().AppendRange(values).Build()], values.Length);

    private static Decimal128Array DecimalColumn(Decimal128Type type, decimal value) => new Decimal128Array.Builder(type).Append(value).Build();

    private static TimestampArray Timestamps(TimeUnit unit, string? timezone, long value) =>
        new(new TimestampType(unit, timezone!), new ArrowBuffer.Builder<long>().Append(value).Build(), ArrowBuffer.Empty, 1, 0, 0);

    private static DurationArray Durations(DurationType type, long value) =>
        new(type, new ArrowBuffer.Builder<long>().Append(value).Build(), ArrowBuffer.Empty, 1, 0, 0);

    /// <summary>Reads the cells of the first sheet, with each style index replaced by its number format.</summary>
    private static XElement[][] ArrowSheetRows(MemoryStream workbook) {
        using var archive = new ZipArchive(new MemoryStream(workbook.ToArray()), ZipArchiveMode.Read);
        XElement[] Elements(string part, string name) {
            using Stream stream = archive.GetEntry(part)!.Open();
            return XDocument.Load(stream).Descendants().Where(element => element.Name.LocalName == name).ToArray();
        }
        var formats = Elements("xl/styles.xml", "numFmt").ToDictionary(format => format.Attribute("numFmtId")!.Value, format => format.Attribute("formatCode")!.Value);
        XElement[] styles = Elements("xl/styles.xml", "cellXfs").Single().Elements().ToArray();
        XElement[][] rows = Elements("xl/worksheets/sheet1.xml", "row").Select(row => row.Elements().ToArray()).ToArray();
        foreach (XAttribute style in rows.SelectMany(row => row).Attributes("s")) {
            string id = styles[int.Parse(style.Value, CultureInfo.InvariantCulture)].Attribute("numFmtId")!.Value;
            style.Value = formats.GetValueOrDefault(id, id);
        }
        return rows;
    }

    private static string ArrowCellText(XElement cell, string kind) {
        string? type = cell.Attribute("t")?.Value;
        if (type == null && cell.Value.Length == 0) return "blank";
        if (type is "inlineStr") return "text:" + cell.Value;
        if (type != null) return type + ":" + cell.Value;
        double number = double.Parse(cell.Value, CultureInfo.InvariantCulture);
        return (kind, cell.Attribute("s")?.Value) switch {
            ("date", "yyyy-mm-dd hh:mm") => "date:" + ExcelDateSystemConverter.FromSerial(number, ExcelDateSystem.NineteenHundred)
                .ToString("yyyy-MM-ddTHH:mm:ss.fff", CultureInfo.InvariantCulture),
            ("time", "[h]:mm:ss") => "time:" + TimeSpan.FromDays(number).ToString("c", CultureInfo.InvariantCulture),
            _ => "number:" + number.ToString(CultureInfo.InvariantCulture)
        };
    }
}
#endif
