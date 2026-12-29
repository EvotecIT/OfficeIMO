using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelPivotSavedRecordTests {
    // Excel repairs or refuses a cache whose records also hold grouped or calculated fields, and one whose slicer lists no values.
    [Fact]
    public void RecordsHoldSourceFieldsOnlyAndPointAtTheValuesASlicerLists() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        object[][] rows = {
            new object[] { "Date", "Port", "Cargo", "Tons" },
            new object[] { new DateTime(2025, 3, 1), "Alder", "Salt", 10d },
            new object[] { new DateTime(2026, 4, 2), "Birch", "Grain", 20d },
            new object[] { new DateTime(2026, 5, 3), "Alder", "Salt", 30d }
        };
        for (int row = 0; row < rows.Length; row++) {
            for (int column = 0; column < 4; column++) sheet.CellValue(row + 1, column + 1, rows[row][column]);
        }
        sheet.AddPivotTable("A1:D4", "G4", options: new ExcelPivotTableOptions {
            Name = "Loads", RowFields = { "Date" }, ColumnFields = { "Port" }, SaveSourceData = true, PivotStyleName = "PivotStyleMedium9",
            DataFields = { new ExcelPivotDataField("Tons") },
            Groupings = { ExcelPivotGrouping.DateHierarchy("Date", ExcelPivotGroupBy.Months, ExcelPivotGroupBy.Years) },
            CalculatedFields = { new ExcelPivotCalculatedField("Half", "Tons/2") }
        });
        document.AddSlicer("Loads", "Cargo", "Data");

        using var snapshot = SdkPackageSnapshot.Open(document);
        var pivot = snapshot.WorkbookPart.WorksheetParts.SelectMany(part => part.PivotTableParts).Single();
        var cachePart = pivot.PivotTableCacheDefinitionPart!;
        CacheField cargo = cachePart.PivotCacheDefinition!.CacheFields!.Elements<CacheField>().Single(field => field.Name == "Cargo");
        Assert.Equal(new[] { "Salt", "Grain" }, cargo.SharedItems!.Elements<StringItem>().Select(item => item.Val!.Value));
        PivotCacheRecord[] records = cachePart.PivotTableCacheRecordsPart!.PivotCacheRecords!.Elements<PivotCacheRecord>().ToArray();
        Assert.All(records, record => Assert.Equal(4, record.ChildElements.Count));
        Assert.Equal(new[] { 0U, 1U, 0U }, records.Select(record => ((FieldItem)record.ChildElements[2]).Val!.Value));

        // Years enclose months, and only the source date names a parent: Excel refuses a year group that names one.
        CacheField[] fields = cachePart.PivotCacheDefinition.CacheFields.Elements<CacheField>().ToArray();
        Assert.Equal(new[] { GroupByValues.Years, GroupByValues.Months }, pivot.PivotTableDefinition!.RowFields!.Elements<Field>()
            .Select(field => fields[field.Index!.Value].FieldGroup!.GetFirstChild<RangeProperties>()!.GroupBy!.Value));
        Assert.All(fields.Where(field => field.FieldGroup != null && field.Name != "Date"), field => Assert.Null(field.FieldGroup!.ParentId));

        // Year and month share one compact column; a title and a caption row lie above the first number.
        Location location = pivot.PivotTableDefinition.Location!;
        Assert.Equal("G4:H6", location.Reference!.Value);
        Assert.Equal(2U, location.FirstDataRow!.Value);
        Assert.Equal(1U, location.FirstDataColumn!.Value);
        Assert.Equal("PivotStyleMedium9", pivot.PivotTableDefinition.GetFirstChild<PivotTableStyle>()!.Name!.Value);
        Assert.Equal("PivotStyleMedium9", Assert.Single(document.GetPivotTables()).PivotStyle);
        Assert.Empty(document.ValidateDocument());
    }
}
