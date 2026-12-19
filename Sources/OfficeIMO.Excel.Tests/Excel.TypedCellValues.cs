using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelTypedCellValueTests {
    [Theory]
    [InlineData(ExcelDateSystem.NineteenHundred)]
    [InlineData(ExcelDateSystem.NineteenFour)]
    public void WrittenDatesAndTimesReadBackAsTheirOwnTypes(ExcelDateSystem dateSystem) {
        var moment = new DateTime(2026, 4, 18, 12, 30, 0);
        using var document = ExcelDocument.Create();
        document.DateSystem = dateSystem;
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value(moment);
        sheet.Cell(2, 1).Value(TimeSpan.FromHours(30));
        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(document.ToBytes()));

        foreach (ExcelSheet source in new[] { sheet, loaded["Data"] }) {
            Assert.Equal(moment, source.Cell(1, 1).GetValue<DateTime>());
            Assert.Equal(moment, source.Cell(1, 1).GetValue<DateTime?>());
            Assert.Equal(moment, source.Cell(1, 1).GetValue<DateTimeOffset>().DateTime);
            Assert.True(source.Cell(1, 1).TryGetValue(out DateTime read));
            Assert.Equal(moment, read);
            Assert.Equal(TimeSpan.FromHours(30), source.Cell(2, 1).GetValue<TimeSpan>());
#if NET6_0_OR_GREATER
            Assert.Equal(DateOnly.FromDateTime(moment), source.Cell(1, 1).GetValue<DateOnly>());
#endif
        }
    }

    [Fact]
    public void NullableNumbersEnumsAndGuidsConvertAndBadTextIsReported() {
        Guid id = Guid.NewGuid();
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value(1.5);
        sheet.Cell(2, 1).Value("friday");
        sheet.Cell(3, 1).Value(id.ToString());

        Assert.Equal(1.5m, sheet.Cell(1, 1).GetValue<decimal?>());
        Assert.False(sheet.Cell(1, 1).TryGetValue(out int _));
        Assert.Null(sheet.Cell(4, 1).GetValue<int?>());
        Assert.Equal(DayOfWeek.Friday, sheet.Cell(2, 1).GetValue<DayOfWeek>());
        Assert.Equal(id, sheet.Cell(3, 1).GetValue<Guid>());
        Assert.False(sheet.Cell(2, 1).TryGetValue(out Guid _));
        Assert.False(sheet.Cell(3, 1).TryGetValue(out DayOfWeek _));
        Assert.False(sheet.Cell(2, 1).TryGetValue(out DateTime _));
    }

    [Fact]
    public void ADisposedWorkbookSaysSoInsteadOfReportingAMissingSheet() {
        var document = ExcelDocument.Create();
        document.AddSheet("Data");
        document.Dispose();

        Assert.Throws<ObjectDisposedException>(() => document["Data"]);
    }
}
