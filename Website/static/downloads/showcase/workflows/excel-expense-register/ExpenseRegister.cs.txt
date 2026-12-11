using OfficeIMO.Drawing;
using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Builds an expense register with real date cells, currency formats, and list validation.</summary>
internal static class ExpenseRegister {
    internal static void Create(string folder) {
        using ExcelDocument document = ExcelDocument.Create(Path.Combine(folder, "example.xlsx"));
        ExcelSheet sheet = document.AddSheet("Expenses");
        sheet.Range("A1:E1").Merge();
        sheet.Cell(1, 1).Value("September expense register");
        sheet.Cell(1, 1).FontSize(global::OfficeIMO.OfficeLength.Points(20));
        sheet.Cell(1, 1).Bold(true);
        sheet.Cell(1, 1).Color(OfficeColor.Parse("17365D"));
        string[] headers = { "Date", "Description", "Category", "Amount (EUR)", "Status" };
        for (int column = 0; column < headers.Length; column++) {
            sheet.Cell(4, column + 1).Value(headers[column]);
            sheet.ColumnWidth(column + 1, ExcelColumnWidth.Characters(column == 1 ? 32 : 21));
        }
        var expenses = new[] {
            (Day: 2, Description: "Client workshop travel", Category: "Travel", Amount: 184.50),
            (Day: 4, Description: "Training materials", Category: "Training", Amount: 62.00),
            (Day: 7, Description: "Project meeting", Category: "Meals", Amount: 48.75),
            (Day: 9, Description: "Replacement headset", Category: "Equipment", Amount: 89.90)
        };
        for (int index = 0; index < expenses.Length; index++) {
            int row = index + 5;
            var expense = expenses[index];
            sheet.Cell(row, 1).Value(new DateTime(2026, 9, expense.Day)).NumberFormat("dd mmm yyyy");
            sheet.Cell(row, 2).Value(expense.Description);
            sheet.Cell(row, 3).Value(expense.Category);
            sheet.Cell(row, 4).Value(expense.Amount).NumberFormat("#,##0.00");
            sheet.Cell(row, 5).Value(index < 2 ? "Approved" : "Submitted");
        }
        sheet.AddTable("A4:E8", true, "Expenses", ExcelTableStyle.TableStyleMedium2);
        sheet.Range("C5:C8").Validation().List(new[] { "Travel", "Training", "Meals", "Equipment" });
        sheet.Range("E5:E8").Validation().List(new[] { "Submitted", "Approved", "Returned" });
        sheet.Cell(10, 3).Value("Total");
        sheet.Cell(10, 4).Formula("SUM(D5:D8)");
        sheet.Cell(10, 4).NumberFormat("#,##0.00");
        sheet.Cell(10, 4).Bold(true);
        sheet.View.Freeze(topRows: 4);
        document.Calculate();
        sheet.Range("A1:E12").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png })
            .Save(Path.Combine(folder, "preview.png"), OfficeFileConflictPolicy.Replace);
        document.Save();
    }
}
