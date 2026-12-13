using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Uses named ranges so every formula in a quote reads like a sentence.</summary>
internal static class NamedRangePricing {
    internal static void Create(string folder) {
        using ExcelDocument document = ExcelDocument.Create(
            Path.Combine(folder, "example.xlsx"), new ExcelCreateOptions { Theme = OfficeTheme.Modern });
        ExcelSheet sheet = document.AddSheet("Quote");
        sheet.View.ShowGridlines = false;
        sheet.Cell("A1").Value("Quote Q-1184, workshop laptops").FontSize(OfficeLength.Points(20)).Bold();
        sheet.RowHeight(1, ExcelColumnWidth.Length(OfficeLength.Points(34)));
        sheet.Cell("A2").Value("Prices in EUR, excluding tax. Change a blue cell and the totals follow.");
        sheet.Cell("A4").Value("Line");
        sheet.Cell("B4").Value("Value");
        sheet.Cell("C4").Value("Formula");
        sheet.Range("A4:C4").Bold().FillColor(OfficeColor.Parse("DBE4FF"));

        // Inputs come first, then results that read like the sentence describing them.
        AddInput(5, "Quantity", "Quantity", 24, "#,##0");
        AddInput(6, "Unit price", "UnitPrice", 1250, "#,##0.00");
        AddInput(7, "Discount rate", "DiscountRate", 0.1, "0%");
        AddResult(8, "Gross total", "GrossTotal", "Quantity*UnitPrice");
        AddResult(9, "Discount amount", "DiscountAmount", "GrossTotal*DiscountRate");
        AddResult(10, "Net total", "NetTotal", "GrossTotal-DiscountAmount");
        sheet.Range("A10:C10").Bold();

        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(24));
        sheet.ColumnWidth(2, ExcelColumnWidth.Characters(18));
        sheet.ColumnWidth(3, ExcelColumnWidth.Characters(34));
        sheet.Range("B4:B10").HorizontalAlignment(ExcelHorizontalAlignment.Right);
        document.Calculate();

        sheet.Range("A1:C11").ToImage(new ExcelImageExportOptions { Gridlines = null })
            .Save(Path.Combine(folder, "preview.png"), OfficeFileConflictPolicy.Replace);
        document.Save();

        void AddInput(int row, string label, string name, double value, string format) {
            document.SetNamedRange(name, $"'Quote'!B{row}", save: false);
            sheet.Cell(row, 1).Value(label);
            sheet.Cell(row, 2).Value(value).NumberFormat(format).FillColor(OfficeColor.Parse("EEF2FF"));
        }

        void AddResult(int row, string label, string name, string formula) {
            document.SetNamedRange(name, $"'Quote'!B{row}", save: false);
            sheet.Cell(row, 1).Value(label);
            sheet.Cell(row, 2).Formula(formula).NumberFormat("#,##0.00");
            sheet.Cell(row, 3).Value("=" + formula);
        }
    }
}
