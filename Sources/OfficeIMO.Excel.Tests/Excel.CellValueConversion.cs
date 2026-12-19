using System.Data.Common;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelCellValueConversionTests {
    [Fact]
    public void ANumberWithAFractionIsNotReadAsAWholeNumber() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("Amount");
        sheet.Cell(2, 1).Value(12.5);
        sheet.Cell(3, 1).Value(0.1 + 0.2 + 2.7);
        sheet.Cell(4, 1).Value(4d);

        Assert.Throws<InvalidCastException>(() => sheet.Cell(2, 1).GetValue<int>());
        Assert.Throws<InvalidCastException>(() => sheet.Cell(2, 1).GetValue<long?>());
        Assert.Equal(12.5m, sheet.Cell(2, 1).GetValue<decimal>());
        Assert.Equal(3, sheet.Cell(3, 1).GetValue<int>());
        Assert.Equal((byte)4, sheet.Cell(4, 1).GetValue<byte>());

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(document.ToBytes()));
        using DbDataReader reader = reloaded["Data"].CreateDataReader();
        Assert.True(reader.Read());
        Assert.Throws<InvalidCastException>(() => reader.GetInt32(0));
        Assert.Throws<InvalidCastException>(() => reader.GetInt64(0));
        Assert.Throws<InvalidCastException>(() => reader.GetInt16(0));
        Assert.Equal(12.5, reader.GetDouble(0));
        Assert.True(reader.Read());
        Assert.Equal(3, reader.GetInt32(0));
        Assert.Equal(3L, reader.GetInt64(0));
    }

    [Theory]
    [InlineData("2024-05-01 22:30", DateTimeKind.Unspecified)]
    [InlineData("05/01/2024 10:30 PM", DateTimeKind.Unspecified)]
    [InlineData("2024-05-01T22:30:00Z", DateTimeKind.Utc)]
    [InlineData("Wed, 01 May 2024 22:30:00 GMT", DateTimeKind.Utc)]
    public void TextDatesKeepTheTimeTheyShow(string text, DateTimeKind kind) {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value(text);

        DateTime value = sheet.Cell(1, 1).GetValue<DateTime>();

        Assert.Equal(new DateTime(2024, 5, 1, 22, 30, 0), value);
        Assert.Equal(kind, value.Kind);
    }

    [Fact]
    public void ATextDateWithAnOffsetKeepsItsMoment() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("2024-05-01T22:30:00+05:00");

        Assert.Equal(new DateTime(2024, 5, 1, 17, 30, 0), sheet.Cell(1, 1).GetValue<DateTime>().ToUniversalTime());
    }
}
