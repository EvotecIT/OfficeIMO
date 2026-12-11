using OfficeIMO.Drawing;
using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Uses named ranges to keep a small pricing model readable as the sheet evolves.</summary>
internal static class NamedRangePricing {
    internal static void Create(string folder) {
        using ExcelDocument document = ExcelDocument.Create(Path.Combine(folder, "example.xlsx"));
        ExcelSheet sheet = document.AddSheet("Quote");
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(32));
        sheet.ColumnWidth(2, ExcelColumnWidth.Characters(23));
        sheet.ColumnWidth(3, ExcelColumnWidth.Characters(42));
        sheet.Range("A1:C1").Merge();
        sheet.Cell(1, 1).Value("A quote with readable formulas");
        sheet.Cell(1, 1).FontSize(global::OfficeIMO.OfficeLength.Points(20));
        sheet.Cell(1, 1).Bold(true);
        sheet.Cell(1, 1).Color(OfficeColor.Parse("17365D"));

        string[] labels = { "Quantity", "Unit price", "Discount rate", "Gross total", "Discount amount", "Net total" };
        string[] names = { "Quantity", "UnitPrice", "DiscountRate", "GrossTotal", "DiscountAmount", "NetTotal" };
        for (int index = 0; index < labels.Length; index++) {
            int row = index + 4;
            sheet.Cell(row, 1).Value(labels[index]);
            sheet.Cell(row, 3).Value(names[index]);
            sheet.Cell(row, 3).Color(OfficeColor.Parse("526179"));
            document.SetNamedRange(names[index], $"'Quote'!B{row}", save: false);
        }
        sheet.Cell(4, 2).Value(24).NumberFormat("#,##0");
        sheet.Cell(5, 2).Value(125).NumberFormat("#,##0.00");
        sheet.Cell(6, 2).Value(0.10).NumberFormat("0%");
        sheet.Cell(7, 2).Formula("Quantity*UnitPrice");
        sheet.Cell(8, 2).Formula("GrossTotal*DiscountRate");
        sheet.Cell(9, 2).Formula("GrossTotal-DiscountAmount");
        for (int row = 7; row <= 9; row++) {
            sheet.Cell(row, 2).NumberFormat("#,##0.00");
            sheet.Cell(row, 2).FillColor(OfficeColor.Parse("E7F6ED"));
        }
        sheet.Cell(9, 2).Bold(true);
        sheet.Range("A12:C12").Merge();
        sheet.Cell(12, 1).Value("Gross total, discount, and net total each have a named result.");
        document.Calculate();
        sheet.Range("A1:C14").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png })
            .Save(Path.Combine(folder, "preview.png"), OfficeFileConflictPolicy.Replace);
        document.Save();
    }
}
