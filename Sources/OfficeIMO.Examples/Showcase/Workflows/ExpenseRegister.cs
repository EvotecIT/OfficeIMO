using OfficeIMO.Drawing;
using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Builds an expense register with real dates, list validation and a total that follows the table.</summary>
internal static class ExpenseRegister {
    internal static void Create(string folder) {
        var expenses = new[] {
            new { Date = new DateTime(2026, 9, 2),  Description = "Client workshop travel", Category = "Travel",    Amount = 184.5m, Status = "Approved" },
            new { Date = new DateTime(2026, 9, 4),  Description = "Training materials",     Category = "Training",  Amount = 62.0m,  Status = "Approved" },
            new { Date = new DateTime(2026, 9, 7),  Description = "Project meeting",        Category = "Meals",     Amount = 48.75m, Status = "Submitted" },
            new { Date = new DateTime(2026, 9, 9),  Description = "Replacement headset",    Category = "Equipment", Amount = 89.9m,  Status = "Submitted" },
            new { Date = new DateTime(2026, 9, 14), Description = "Hotel, Hamburg visit",   Category = "Travel",    Amount = 236.0m, Status = "Submitted" }
        };

        using ExcelDocument document = ExcelDocument.Create(
            Path.Combine(folder, "example.xlsx"), new ExcelCreateOptions { Theme = OfficeTheme.Modern });
        ExcelSheet sheet = document.AddSheet("Expenses");
        sheet.View.ShowGridlines = false;
        sheet.Cell("A1").Value("September expense register").FontSize(OfficeLength.Points(20)).Bold();
        sheet.RowHeight(1, ExcelColumnWidth.Length(OfficeLength.Points(34)));
        sheet.Cell("A2").Value("Pick a category and status from the list in each cell. The total follows the table.");

        ExcelTable table = sheet.AddTable(expenses, [
            ("Date", row => row.Date),
            ("Description", row => row.Description),
            ("Category", row => row.Category),
            ("Amount", row => row.Amount),
            ("Status", row => row.Status)
        ], new ExcelTableOptions { Name = "Expenses", Style = ExcelTableStyle.TableStyleMedium2, IncludeAutoFilter = true }, row: 4);
        sheet.Range("A5:A9").NumberFormat("d mmm yyyy");
        sheet.Range("D5:D9").NumberFormat("#,##0.00");
        int[] widths = [14, 30, 16, 14, 16];
        for (int column = 0; column < widths.Length; column++) sheet.ColumnWidth(column + 1, ExcelColumnWidth.Characters(widths[column]));
        sheet.Range("D4:D9").HorizontalAlignment(ExcelHorizontalAlignment.Right);

        sheet.Range("C5:C9").Validation().List(["Travel", "Training", "Meals", "Equipment"]);
        sheet.Range("E5:E9").Validation().List(["Submitted", "Approved", "Returned"]);
        sheet.Cell("C11").Value("Total (EUR)").Bold();
        sheet.Cell("D11").Formula("SUM(Expenses[Amount])").NumberFormat("#,##0.00").Bold();
        document.Calculate();

        sheet.Range("A1:E12").ToImage(new ExcelImageExportOptions { Gridlines = null })
            .Save(Path.Combine(folder, "preview.png"), OfficeFileConflictPolicy.Replace);
        document.Save();
    }
}
