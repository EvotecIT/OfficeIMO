using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Excel.Tests;

public sealed class ExcelPivotTablesAcrossSheets {
    [Fact]
    public void LoadedWorkbookListsPivotsOfEverySheetWithTheirOwnCacheAndCells() {
        using var stream = new MemoryStream();
        using (ExcelDocument created = ExcelDocument.Create()) {
            AddSales(created, "Plain", "Region", 10);
            AddSales(created, "Rendered", "Country", 20, "RenderedPivot").MaterializePivotTable("RenderedPivot");
            AddSales(created, "Between", "Region", 30);
            AddSales(created, "Missing", "City", 40, "MissingPivot");
            created.Save(stream);
        }

        stream.Position = 0;
        using ExcelDocument document = ExcelDocument.Load(stream);
        AssertPivots(document);
        Assert.Equal(new[] { ("Missing", "MissingPivot") }, Unrendered(document));

        // A cell written where the pivot prints counts as its output, before and after the sheets are loaded for editing.
        document["Missing"].Cell(1, 5).Value("City");
        Assert.Empty(Unrendered(document));
        document["Rendered"].Range("E1:F10").Clear(ExcelClearOptions.Values);
        Assert.Equal(new[] { ("Rendered", "RenderedPivot") }, Unrendered(document));
        AssertPivots(document);
    }

    private static (string Sheet, string Pivot)[] Unrendered(ExcelDocument document) =>
        ExcelSheet.GetPivotTablesWithoutRenderedCells(document, document.Sheets).Select(item => (item.Sheet.Name, item.Pivot)).ToArray();

    private static void AssertPivots(ExcelDocument document) {
        IReadOnlyList<ExcelPivotTableInfo> pivots = document.GetPivotTables();
        Assert.Equal(new[] { ("RenderedPivot", "Rendered", 1, "Country"), ("MissingPivot", "Missing", 3, "City") },
            pivots.Select(pivot => (pivot.Name, pivot.SheetName, pivot.SheetIndex, Assert.Single(pivot.RowFields))));
        Assert.Equal(pivots.Select(pivot => pivot.Name), document.Sheets.SelectMany(sheet => sheet.GetPivotTables()).Select(pivot => pivot.Name));
    }

    private static ExcelSheet AddSales(ExcelDocument document, string name, string field, double value, string? pivot = null) {
        ExcelSheet sheet = document.AddSheet(name);
        sheet.Cell(1, 1).Value(field);
        sheet.Cell(1, 2).Value("Revenue");
        for (int row = 2; row <= 4; row++) {
            sheet.Cell(row, 1).Value("Item " + row);
            sheet.Cell(row, 2).Value(value * row);
        }
        if (pivot != null) {
            sheet.AddPivotTable("A1:B4", "E1", new ExcelPivotTableOptions {
                Name = pivot, RowFields = new[] { field }, DataFields = new[] { new ExcelPivotDataField("Revenue", ExcelPivotDataFunction.Sum, "Total") }
            });
        }
        return sheet;
    }
}
