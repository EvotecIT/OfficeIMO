using OfficeIMO.Drawing;
using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Compares three budget scenarios using calculated cells and editable assumptions.</summary>
internal static class BudgetScenarios {
    internal static void Create(string folder) {
        using ExcelDocument document = ExcelDocument.Create(Path.Combine(folder, "example.xlsx"));
        ExcelSheet sheet = document.AddSheet("Scenarios");
        sheet.Range("A1:F1").Merge();
        sheet.Cell(1, 1).Value("Budget scenarios / next quarter");
        sheet.Cell(1, 1).FontSize(global::OfficeIMO.OfficeLength.Points(20));
        sheet.Cell(1, 1).Bold(true);
        sheet.Cell(1, 1).Color(OfficeColor.Parse("17365D"));
        sheet.Range("A2:F2").Merge();
        sheet.Cell(2, 1).Value("Blue cells are assumptions. Green cells are calculated.");

        string[] headings = { "Scenario", "Units", "Unit price", "Revenue", "Fixed cost", "Contribution" };
        for (int column = 0; column < headings.Length; column++) {
            sheet.Cell(4, column + 1).Value(headings[column]);
            sheet.Cell(4, column + 1).FillColor(OfficeColor.Parse("17365D"));
            sheet.Cell(4, column + 1).Color(OfficeColor.Parse("FFFFFF"));
            sheet.Cell(4, column + 1).Bold(true);
            sheet.ColumnWidth(column + 1, ExcelColumnWidth.Characters(column == 0 ? 25 : 20));
        }
        string[] labels = { "Conservative", "Expected", "Growth" };
        for (int index = 0; index < labels.Length; index++) {
            int row = index + 5;
            sheet.Cell(row, 1).Value(labels[index]);
            sheet.Cell(row, 2).Value(new[] { 800, 1100, 1500 }[index]).NumberFormat("#,##0");
            sheet.Cell(row, 3).Value(85).NumberFormat("#,##0.00");
            sheet.Cell(row, 4).Formula($"B{row}*C{row}");
            sheet.Cell(row, 5).Value(42000).NumberFormat("#,##0");
            sheet.Cell(row, 6).Formula($"D{row}-E{row}");
            sheet.Cell(row, 4).NumberFormat("#,##0");
            sheet.Cell(row, 6).NumberFormat("#,##0");
            foreach (int column in new[] { 2, 3, 5 }) sheet.Cell(row, column).FillColor(OfficeColor.Parse("EAF1FB"));
            foreach (int column in new[] { 4, 6 }) sheet.Cell(row, column).FillColor(OfficeColor.Parse("E7F6ED"));
        }
        sheet.Range("A10:F10").Merge();
        sheet.Cell(10, 1).Value("Change volume, price, or fixed cost to compare a different plan.");
        document.Calculate();
        sheet.Range("A1:F12").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png })
            .Save(Path.Combine(folder, "preview.png"), OfficeFileConflictPolicy.Replace);
        document.Save();
    }
}
