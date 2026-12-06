using Xunit;

namespace OfficeIMO.OpenDocument.Tests;

public class OdsCellFluentTests {
    [Fact]
    public void TypedValueMethodsWriteTheSameCellsAsTheCellModel() {
        var date = new DateTime(2026, 3, 14);
        var offset = new DateTimeOffset(2026, 3, 14, 9, 30, 0, TimeSpan.FromHours(1));

        OdsDocument expected = OdsDocument.Create();
        OdsSheet expectedSheet = expected.AddSheet("Data");
        expectedSheet.Cell(0, 0).SetString("Total");
        expectedSheet.Cell(0, 1).SetNumber(12.5);
        expectedSheet.Cell(0, 2).SetDecimal(0.1m);
        expectedSheet.Cell(0, 3).SetBoolean(true);
        expectedSheet.Cell(0, 4).SetDate(date);
        expectedSheet.Cell(0, 5).SetDateTime(offset);
        expectedSheet.Cell(0, 6).SetTime(TimeSpan.FromHours(9));
        expectedSheet.Cell(0, 7).SetDuration(TimeSpan.FromHours(30));
        expectedSheet.Cell(0, 8).SetPercentage(0.25m);
        expectedSheet.Cell(0, 9).SetCurrency(10m, "eur");
        expectedSheet.Cell(0, 10).SetHyperlink("Site", "https://example.com");

        OdsDocument actual = OdsDocument.Create();
        OdsSheet sheet = actual.AddSheet("Data");
        sheet.Cell(0, 0).Text("Total");
        sheet.Cell(0, 1).Number(12.5);
        sheet.Cell(0, 2).Decimal(0.1m);
        sheet.Cell(0, 3).Boolean();
        sheet.Cell(0, 4).Date(date);
        sheet.Cell(0, 5).DateTime(offset);
        sheet.Cell(0, 6).Time(TimeSpan.FromHours(9));
        sheet.Cell(0, 7).Duration(TimeSpan.FromHours(30));
        sheet.Cell(0, 8).Percentage(0.25m);
        sheet.Cell(0, 9).Currency(10m, "eur");
        sheet.Cell(0, 10).Hyperlink("Site", "https://example.com");

        Assert.Equal(expected.Package.GetXml("content.xml").ToString(), actual.Package.GetXml("content.xml").ToString());
    }
}
