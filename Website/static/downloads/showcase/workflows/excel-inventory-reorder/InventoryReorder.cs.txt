using OfficeIMO.Drawing;
using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Calculates a replenishment proposal from on-hand stock, targets and unit costs.</summary>
internal static class InventoryReorder {
    internal static void Create(string folder) {
        using ExcelDocument document = ExcelDocument.Create(Path.Combine(folder, "example.xlsx"));
        var sheet = document.AddSheet("Reorder");
        // Widths sized to the content so the whole plan prints on one page.
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(20));
        for (int column = 2; column <= 6; column++) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(10));
        sheet.ColumnWidth(7, ExcelColumnWidth.Characters(13));
        sheet.Range("A1:G1").Merge();
        sheet.Cell(1, 1).Value("Inventory replenishment plan");
        sheet.Cell(1, 1).FontSize(global::OfficeIMO.OfficeLength.Points(20)); sheet.Cell(1, 1).Bold(true); sheet.Cell(1, 1).Color(OfficeColor.Parse("17365D"));
        sheet.Range("A2:G2").Merge(); sheet.Cell(2, 1).Value("Illustrative stock snapshot / quantities and unit costs are editable");
        string[] headers = { "Item", "On hand", "Target", "Stock gap", "Order qty", "Unit cost", "Order cost" };
        for (int column = 1; column <= 7; column++) sheet.Cell(4, column).Value(headers[column - 1]);
        string[] items = { "USB-C dock", "Wireless keyboard", "Headset", "Laptop stand", "Travel adapter" };
        int[] onHand = { 8, 24, 5, 12, 3 }, targets = { 20, 20, 15, 12, 10 };
        double[] costs = { 115, 42, 64, 28, 19 };
        for (int index = 0; index < items.Length; index++) {
            int row = index + 5;
            sheet.Cell(row, 1).Value(items[index]); sheet.Cell(row, 2).Value(onHand[index]); sheet.Cell(row, 3).Value(targets[index]);
            sheet.Cell(row, 4).Formula($"C{row}-B{row}");
            sheet.Cell(row, 5).Formula($"IF(D{row}>0,D{row},0)");
            sheet.Cell(row, 6).Value(costs[index]).NumberFormat("#,##0.00");
            sheet.Cell(row, 7).Formula($"E{row}*F{row}"); sheet.Cell(row, 7).NumberFormat("#,##0.00");
        }
        sheet.AddTable("A4:G9", hasHeader: true, name: "Stock", style: ExcelTableStyle.TableStyleMedium2);
        sheet.Range("B5:C9").Validation().WholeNumber(ExcelDataValidationOperator.Between, 0, 10000);
        sheet.Cell(11, 1).Value("Proposed spend"); sheet.Cell(11, 7).Formula("SUM(G5:G9)"); sheet.Cell(11, 7).NumberFormat("#,##0.00");
        sheet.Cell(11, 7).Bold(true); sheet.Cell(11, 7).FillColor(OfficeColor.Parse("E7F6ED"));
        sheet.Range("A13:G13").Merge(); sheet.Cell(13, 1).Value("Proposal only: check lead times and committed orders before purchasing.");
        document.Calculate();
        sheet.Range("A1:G15").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png }).Save(Path.Combine(folder, "preview.png"), OfficeFileConflictPolicy.Replace);
        document.Save();
    }
}
