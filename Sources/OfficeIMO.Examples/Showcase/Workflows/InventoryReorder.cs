using OfficeIMO.Drawing;
using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Calculates a replenishment order from stock on hand, targets and unit costs.</summary>
internal static class InventoryReorder {
    internal static void Create(string folder) {
        var stock = new[] {
            new { Item = "USB-C dock",        OnHand = 8,  Target = 20, UnitCost = 115 },
            new { Item = "Wireless keyboard", OnHand = 24, Target = 20, UnitCost = 42 },
            new { Item = "Headset",           OnHand = 5,  Target = 15, UnitCost = 64 },
            new { Item = "Laptop stand",      OnHand = 12, Target = 12, UnitCost = 28 },
            new { Item = "Travel adapter",    OnHand = 3,  Target = 10, UnitCost = 19 }
        };

        using ExcelDocument document = ExcelDocument.Create(
            Path.Combine(folder, "example.xlsx"), new ExcelCreateOptions { Theme = OfficeTheme.Modern });
        ExcelSheet sheet = document.AddSheet("Reorder");
        sheet.View.ShowGridlines = false;
        sheet.Cell("A1").Value("Inventory replenishment plan").FontSize(OfficeLength.Points(20)).Bold();
        sheet.RowHeight(1, ExcelColumnWidth.Length(OfficeLength.Points(34)));
        sheet.Cell("A2").Value("Stock count of 14 September 2026, costs in EUR. Order quantity is the gap to target.");

        ExcelTable table = sheet.AddTable(stock, [
            ("Item", row => row.Item),
            ("On hand", row => row.OnHand),
            ("Target", row => row.Target),
            ("Order qty", row => 0),
            ("Unit cost", row => row.UnitCost),
            ("Order cost", row => 0)
        ], new ExcelTableOptions { Name = "Stock", Style = ExcelTableStyle.TableStyleMedium2, IncludeAutoFilter = true }, row: 4);
        table.CalculatedColumn("Order qty", "MAX([@Target]-[@[On hand]],0)");
        table.CalculatedColumn("Order cost", "[@[Order qty]]*[@[Unit cost]]");
        sheet.Range("E5:E9").NumberFormat("#,##0.00");
        sheet.Range("F5:F9").NumberFormat("#,##0.00");
        int[] widths = [22, 12, 12, 12, 12, 14];
        for (int column = 0; column < widths.Length; column++) sheet.ColumnWidth(column + 1, ExcelColumnWidth.Characters(widths[column]));
        sheet.Range("B4:F9").HorizontalAlignment(ExcelHorizontalAlignment.Right);

        sheet.Range("B5:C9").Validation().WholeNumber(ExcelDataValidationOperator.Between, 0, 10000);
        sheet.Range("D5:D9").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.GreaterThan, "0", fillColor: OfficeColor.Parse("FEF3C7"));
        sheet.Cell("A11").Value("Order total").Bold();
        sheet.Cell("F11").Formula("SUM(Stock[Order cost])").NumberFormat("#,##0.00").Bold();
        document.Calculate();

        sheet.Range("A1:F12").ToImage(new ExcelImageExportOptions { Gridlines = null })
            .Save(Path.Combine(folder, "preview.png"), OfficeFileConflictPolicy.Replace);
        document.Save();
    }
}
