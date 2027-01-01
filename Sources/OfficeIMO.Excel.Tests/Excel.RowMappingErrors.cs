using System.Data.Common;
using System.Globalization;
using OfficeIMO.Csv;
using OfficeIMO.Data;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Row mapping gives the same rows, errors and dates for the same content in a CSV file and a workbook.</summary>
public sealed class ExcelRowMappingErrorTests : IDisposable {
    private readonly string _folder = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "officeimo-mapping-" + Guid.NewGuid().ToString("N"))).FullName;

    public void Dispose() => Directory.Delete(_folder, recursive: true);

    public sealed class Item {
        public int Id { get; set; }
        public DateTime When { get; set; }
        public decimal Amount { get; set; }
    }

    public sealed record PositiveItem {
        public PositiveItem(int id, decimal amount) {
            if (amount < 0) throw new ArgumentException("The amount is negative.");
            Id = id;
            Amount = amount;
        }
        public int Id { get; }
        public decimal Amount { get; }
    }

    private static readonly string[] IsoDay = { "yyyy-MM-dd" };

    private static readonly string[][] Rows = {
        new[] { "Id", "When", "Amount" },
        new[] { "1", "2026-03-05", "10" },
        new[] { "2", "3.2026", "abc" },
        new[] { "3", "2026-03-07", "12" },
        new[] { "4", "2026-03-08", "" },
        new[] { "five", "2026-03-09", "14" },
    };

    private DbDataReader Open(string kind, string[][] rows, string[]? formats = null, bool allowOther = false,
        DataMappingErrorCollection? errors = null, DataMappingErrorValuePolicy policy = DataMappingErrorValuePolicy.Include) {
        if (kind == "csv") {
            return CsvDocument.OpenReader(new StringReader(string.Join("\n", rows.Select(row => string.Join(",", row))) + "\n"), new CsvLoadOptions {
                DateTimeFormats = formats, AllowOtherDateTimeFormats = allowOther, MappingErrors = errors, MappingErrorValuePolicy = policy
            });
        }
        string path = Path.Combine(_folder, Guid.NewGuid().ToString("N") + "." + kind);
        using (var document = ExcelDocument.Create(path)) {
            ExcelSheet sheet = document.AddSheet("Data");
            for (int row = 0; row < rows.Length; row++) {
                for (int column = 0; column < rows[row].Length; column++) {
                    if (rows[row][column].Length != 0) sheet.Cell(row + 1, column + 1).Value(rows[row][column]);
                }
            }
            document.Save();
        }
        return ExcelDocument.OpenReader(path, new ExcelReaderOptions {
            DateTimeFormats = formats, AllowOtherDateTimeFormats = allowOther, MappingErrors = errors, MappingErrorValuePolicy = policy
        });
    }

    private static async Task<List<Item>> Read(DbDataReader reader, string route) {
        Action<RowMapper<Item>> columns = map => map
            .FromColumn<int>("Id", (item, value) => { item.Id = value; return item; })
            .FromColumn<DateTime>("When", (item, value) => { item.When = value; return item; })
            .FromColumn<decimal>("Amount", (item, value) => { item.Amount = value; return item; });
        if (route == "columns") return reader.RowsAs(columns).ToList();
        if (route == "parallel") return reader.RowsAsParallel<Item>(new ParallelRowMappingOptions { MaxDegreeOfParallelism = 2, BatchSize = 2 }).ToList();
#if NET8_0_OR_GREATER
        if (route == "async") {
            var rows = new List<Item>();
            await foreach (Item item in reader.RowsAsAsync<Item>()) rows.Add(item);
            return rows;
        }
#endif
        await Task.CompletedTask;
        return reader.RowsAs<Item>().ToList();
    }

    [Theory]
    [InlineData("csv", "properties")]
    [InlineData("csv", "columns")]
    [InlineData("csv", "parallel")]
    [InlineData("csv", "async")]
    [InlineData("xlsx", "properties")]
    [InlineData("xlsx", "columns")]
    [InlineData("xlsx", "parallel")]
    [InlineData("xlsx", "async")]
    [InlineData("xls", "properties")]
    [InlineData("xlsb", "properties")]
    public async Task EveryBadCellIsReportedAndGoodRowsAreReturned(string kind, string route) {
        var errors = new DataMappingErrorCollection();
        using (DbDataReader reader = Open(kind, Rows, IsoDay, errors: errors)) {
            Assert.Equal(new[] { 1, 3 }, (await Read(reader, route)).Select(item => item.Id));
        }
        Assert.Equal(new (long, string?, object?)[] { (2, "When", "3.2026"), (2, "Amount", "abc"), (4, "Amount", kind == "csv" ? "" : null), (5, "Id", "five") },
            errors.Select(error => (error.RowNumber, error.ColumnName, error.Value)));
        Assert.Equal(4, errors.TotalCount);

        // Without a collection the first bad cell still stops the read.
        using DbDataReader stopping = Open(kind, Rows, IsoDay);
        await Assert.ThrowsAsync<DataMappingException>(() => Read(stopping, route));
    }

    [Theory]
    [InlineData("csv")]
    [InlineData("xlsx")]
    public void OnlyTheFirstErrorsAreKeptAndRedactedValuesAreLeftOut(string kind) {
        var errors = new DataMappingErrorCollection(maximumCount: 2);
        using DbDataReader reader = Open(kind, Rows, IsoDay, errors: errors, policy: DataMappingErrorValuePolicy.Redact);

        Assert.Equal(2, reader.RowsAs<Item>().Count());
        Assert.Equal(2, errors.Count);
        Assert.Equal(4, errors.TotalCount);
        Assert.All(errors, error => Assert.Null(error.Value));
        Assert.DoesNotContain(errors, error => error.Message.Contains("3.2026") || error.Message.Contains("abc"));
    }

    [Fact]
    public void TheCallersOwnExceptionsAndCancellationStillStopTheRead() {
        var errors = new DataMappingErrorCollection();
        using (DbDataReader reader = Open("csv", Rows, errors: errors)) {
            Assert.Throws<DataMappingException>(() => reader.RowsAs<Item>(map => map
                .FromColumn<string>("When", (item, value) => throw new DataMappingException("Not today."))).ToList());
        }
        Assert.Empty(errors);

        using var stop = new CancellationTokenSource();
        string[][] rows = new[] { new[] { "Id", "Amount" }, new[] { "1", "1" }, new[] { "x", "1" }, new[] { "y", "1" } };
        using DbDataReader bad = Open("csv", rows, errors: errors);
        // The converter cancels while the first bad row is read; the next one must not be.
        using IEnumerator<Item> items = bad.RowsAsParallel<Item>(map => map.FromColumn<int>("Id", (item, value) => item,
            new RowMappingColumnOptions { TypeConverter = (value, _, _) => {
                if (Equals(value, "x")) stop.Cancel();
                return (false, null);
            } }), cancellationToken: stop.Token).GetEnumerator();
        Assert.True(items.MoveNext());
        Assert.ThrowsAny<OperationCanceledException>(() => items.MoveNext());
        Assert.Equal("x", Assert.Single(errors).Value);
    }

    [Theory]
    [InlineData("csv")]
    [InlineData("xlsx")]
    public void ARowRefusedByItsConstructorIsReportedAsAWhole(string kind) {
        var errors = new DataMappingErrorCollection();
        string[][] rows = { new[] { "Id", "Amount" }, new[] { "1", "5" }, new[] { "2", "-5" }, new[] { "x", "y" } };
        using DbDataReader reader = Open(kind, rows, errors: errors);

        Assert.Equal(1, Assert.Single(reader.RowsAs<PositiveItem>()).Id);
        Assert.Equal(new (long, string?)[] { (2, null), (3, "Id"), (3, "Amount") }, errors.Select(error => (error.RowNumber, error.ColumnName)));
        Assert.Contains("negative", errors[0].Message);
    }

    [Theory]
    [InlineData("csv")]
    [InlineData("xlsx")]
    [InlineData("xls")]
    [InlineData("xlsb")]
    public void ListedDateFormatsAreTheWholeRuleForTextUnlessOthersAreAllowed(string kind) {
        string[][] rows = { new[] { "When" }, new[] { "3.2026" } };
        using (DbDataReader strict = Open(kind, rows, IsoDay)) Assert.Throws<DataMappingException>(() => strict.RowsAs<Item>().ToList());
        using (DbDataReader strict = Open(kind, rows, IsoDay)) {
            Assert.True(strict.Read());
            Assert.ThrowsAny<Exception>(() => strict.GetDateTime(0));
        }
        using (DbDataReader lenient = Open(kind, rows, IsoDay, allowOther: true)) {
            Assert.Equal(new DateTime(2026, 3, 1), Assert.Single(lenient.RowsAs<Item>()).When);
        }

        // A column's own formats replace those of the file, and decide on their own about other text.
        foreach (RowMappingColumnOptions column in new[] {
            new RowMappingColumnOptions { DateTimeFormats = new[] { "M.yyyy" } },
            new RowMappingColumnOptions { DateTimeFormats = new[] { "yyyyMMdd" }, AllowOtherDateTimeFormats = true },
        }) {
            using DbDataReader reader = Open(kind, rows, IsoDay);
            Assert.Equal(new DateTime(2026, 3, 1), Assert.Single(reader.RowsAs<Item>(map => map
                .FromColumn<DateTime>("When", (item, value) => { item.When = value; return item; }, column))).When);
        }
    }

    [Theory]
    [InlineData("xlsx")]
    [InlineData("xls")]
    [InlineData("xlsb")]
    public void ListedDateFormatsLeaveDateCellsAlone(string extension) {
        string path = Path.Combine(_folder, "dates." + extension);
        var date = new DateTime(2026, 3, 5, 13, 30, 0);
        using (var document = ExcelDocument.Create(path)) {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("When");
            sheet.Cell(2, 1).Value(date);
            document.Save();
        }
        using DbDataReader reader = ExcelDocument.OpenReader(path, new ExcelReaderOptions { DateTimeFormats = IsoDay });
        Assert.Equal(date, Assert.Single(reader.RowsAs<Item>()).When);
    }

    [Fact]
    public void ACsvSchemaAndItsInferenceFollowTheListedFormats() {
        const string csv = "Id,When\n1,2026-03-05\n2,3.2026\n";
        var builder = new CsvSchemaBuilder();
        builder.Column("Id").AsInt32().Column("When").AsDateTime();
        var errors = new DataMappingErrorCollection();
        var options = new CsvLoadOptions { DateTimeFormats = IsoDay, Schema = builder.Build(), MappingErrors = errors,
            ParallelProcessing = new CsvDataReaderParallelOptions { MaxDegreeOfParallelism = 2 } };
        using (DbDataReader reader = CsvDocument.OpenReader(new StringReader(csv), options)) Assert.Single(reader.RowsAs<Item>());
        DataMappingError error = Assert.Single(errors);
        Assert.Equal((2L, "When", "3.2026"), (error.RowNumber, error.ColumnName, error.Value));

        using DbDataReader inferred = CsvDocument.OpenReader(new StringReader(csv), new CsvLoadOptions { DateTimeFormats = IsoDay, InferSchema = true });
        Assert.Equal(typeof(string), inferred.GetFieldType(1));
    }

#if NET6_0_OR_GREATER
    private sealed class Shift {
        public DateOnly Day { get; set; }
        public TimeOnly Start { get; set; }
    }

    [Theory]
    [InlineData("csv")]
    [InlineData("xlsx")]
    public void DateFormatsSayNothingAboutTimesOfDay(string kind) {
        string[][] rows = { new[] { "Day", "Start" }, new[] { "05.03.2026", "08:15" } };
        using (DbDataReader reader = Open(kind, rows, new[] { "dd.MM.yyyy" })) {
            Shift shift = Assert.Single(reader.RowsAs<Shift>());
            Assert.Equal((new DateOnly(2026, 3, 5), new TimeOnly(8, 15)), (shift.Day, shift.Start));
        }
        foreach (string time in new[] { "HH.mm", "O", "HH.mm 'day'" }) {
            using DbDataReader withTimes = Open(kind, rows, new[] { "dd.MM.yyyy", time });
            Assert.Throws<DataMappingException>(() => withTimes.RowsAs<Shift>().ToList());
        }
    }
#endif
}
