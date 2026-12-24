using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>GETPIVOTDATA over a view Excel saved with years and months, rearranged in the ways Excel also stores it.</summary>
public sealed class ExcelPivotLookupFieldTests {
    private const string Stored = "777";

    private static ExcelDocument Load(Action<PivotTablePart>? edit = null) {
        string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelPivotCorpus", "date-group-conformance.xlsx");
        byte[] package = File.ReadAllBytes(path);
        if (edit != null) package = SdkPackageSnapshot.Edit(package, document => edit(
            document.WorkbookPart!.WorksheetParts.SelectMany(sheet => sheet.PivotTableParts).Single()));
        return ExcelDocument.Load(new MemoryStream(package));
    }

    private static string? Evaluate(ExcelDocument document, string criteria) {
        ExcelSheet sheet = document.AddSheet("Calc");
        sheet.Cell(1, 1).Formula($"GETPIVOTDATA(\"Metric\",Grouped!$A$4{criteria})");
        ExcelGridCell cell = sheet.TryGetExistingCell(1, 1)!;
        cell.ValueText = Stored;
        cell.ValueType = ExcelCellValueType.Number;
        document.Calculate();
        return sheet.TryGetCachedFormulaValue(1, 1, out string? value) ? value : null;
    }

    private static CacheField Cache(PivotTablePart part, int index) =>
        part.PivotTableCacheDefinitionPart!.PivotCacheDefinition!.CacheFields!.Elements<CacheField>().ElementAt(index);

    // The saved labels are Polish. Excel numbers the months whatever their labels say.
    [Theory]
    [InlineData(",\"Years (OrderDate)\",2025,\"Months (OrderDate)\",1", "10")]
    [InlineData(",\"Years (OrderDate)\",2025,\"Months (OrderDate)\",3", "20")]
    [InlineData(",\"Years (OrderDate)\",2025,\"Months (OrderDate)\",2", "#REF!")]
    [InlineData(",\"Years (OrderDate)\",2025,\"Months (OrderDate)\",13", "#REF!")]
    public void Months_are_found_by_number(string criteria, string expected) {
        using ExcelDocument document = Load();
        Assert.Equal(expected, Evaluate(document, criteria));
    }

    [Theory]
    [InlineData(",\"Order date\",1,\"Year\",2026", "40")]
    [InlineData(",\"Order date\",\"mar\",\"Years (OrderDate)\",2025", "20")]
    public void A_date_field_grouped_in_place_and_a_renamed_field_are_found(string criteria, string expected) {
        using ExcelDocument document = Load(part => {
            CacheField months = Cache(part, 2);
            months.Name = "Order date";
            months.DatabaseField = null;
            months.FieldGroup!.Base = 2;
            months.FieldGroup.ParentId = 3;
            part.PivotTableDefinition!.PivotFields!.Elements<PivotField>().ElementAt(3).Name = "Year";
        });
        Assert.Equal(expected, Evaluate(document, criteria));
    }

    [Theory]
    [InlineData(",\"Half\",\"First\"", "150")]
    [InlineData(",\"Half\",\"First\",\"Years (OrderDate)\",2025", "60")]
    [InlineData(",\"Half\",\"Second\"", "#REF!")]
    public void A_grouped_filter_field_accepts_its_selected_item(string criteria, string expected) {
        using ExcelDocument document = Load(part => {
            CacheFields fields = part.PivotTableCacheDefinitionPart!.PivotCacheDefinition!.CacheFields!;
            fields.AppendChild(new CacheField(new FieldGroup(
                new DiscreteProperties(new FieldItem { Val = 0 }, new FieldItem { Val = 0 }, new FieldItem { Val = 0 }, new FieldItem { Val = 0 }, new FieldItem { Val = 1 }) { Count = 5 },
                new GroupItems(new StringItem { Val = "Group1" }, new StringItem { Val = "Second" }) { Count = 2 }) { Base = 0 }) { Name = "Half", DatabaseField = false });
            fields.Count = 5;
            PivotTableDefinition definition = part.PivotTableDefinition!;
            definition.PivotFields!.AppendChild(new PivotField(new Items(
                new Item { Index = 0, ItemName = "First" }, new Item { Index = 1 }, new Item { ItemType = ItemValues.Default }) { Count = 3 }) {
                Axis = PivotTableAxisValues.AxisPage, ShowAll = false
            });
            definition.PivotFields.Count = 5;
            definition.PageFields = new PageFields(new PageField { Field = 4, Item = 0 }) { Count = 1 };
        });
        Assert.Equal(expected, Evaluate(document, criteria));
    }

    [Theory]
    [InlineData(",\"[Orders].[Year]\",\"[Orders].[Year].&[2025]\"", "60")]
    [InlineData(",\"[Orders].[Year]\",\"[Orders].[Year].&[1999]\"", Stored)]
    public void A_data_model_field_is_found_by_its_hierarchy(string criteria, string expected) {
        using ExcelDocument document = Load(part => {
            CacheField years = Cache(part, 3);
            years.Name = "[Orders].[Year].[Year]";
            years.FieldGroup = null;
            years.SharedItems = new SharedItems(new[] { "2024", "2025", "2026", "2027" }.Select(year =>
                new StringItem { Val = $"[Orders].[Year].&[{year}]", Caption = year })) { Count = 4 };
            part.PivotTableCacheDefinitionPart!.PivotCacheDefinition!.AppendChild(new CacheHierarchies { Count = 0 });
        });
        Assert.Equal(expected, Evaluate(document, criteria));
    }
}
