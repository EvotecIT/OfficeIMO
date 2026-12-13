using OfficeIMO.Drawing;
using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Turns six weeks of support counts into a table and an editable line chart.</summary>
internal static class OperationalTrends {
    internal static void Create(string folder) {
        var weeks = new[] {
            new { Week = "Week 32", Received = 82,  Resolved = 79 },
            new { Week = "Week 33", Received = 95,  Resolved = 90 },
            new { Week = "Week 34", Received = 88,  Resolved = 94 },
            new { Week = "Week 35", Received = 105, Resolved = 98 },
            new { Week = "Week 36", Received = 97,  Resolved = 104 },
            new { Week = "Week 37", Received = 91,  Resolved = 100 }
        };

        using ExcelDocument document = ExcelDocument.Create(
            Path.Combine(folder, "example.xlsx"), new ExcelCreateOptions { Theme = OfficeTheme.Modern });
        ExcelSheet sheet = document.AddSheet("Weekly trend");
        sheet.View.ShowGridlines = false;
        sheet.Cell("A1").Value("Support workload over six weeks").FontSize(OfficeLength.Points(20)).Bold();
        sheet.RowHeight(1, ExcelColumnWidth.Length(OfficeLength.Points(34)));
        sheet.Cell("A2").Value("Requests received and resolved, August and September 2026.");

        ExcelTable table = sheet.AddTable(weeks, [
            ("Week", row => row.Week),
            ("Received", row => row.Received),
            ("Resolved", row => row.Resolved),
            ("Net change", row => 0)
        ], new ExcelTableOptions { Name = "Workload", Style = ExcelTableStyle.TableStyleMedium2, IncludeAutoFilter = true }, row: 4);
        table.CalculatedColumn("Net change", "[@Received]-[@Resolved]");
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(16));
        for (int column = 2; column <= 4; column++) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(16));
        sheet.Range("B4:D10").HorizontalAlignment(ExcelHorizontalAlignment.Right);
        sheet.AddChart(OfficeChartType.Line, "A4:C10", new ExcelChartOptions {
            Row = 13, Column = 1, Width = OfficeLength.Pixels(440), Height = OfficeLength.Pixels(280), Title = "Received and resolved requests"
        });
        document.Calculate();

        sheet.Range("A1:D28").ToImage(new ExcelImageExportOptions { Gridlines = null })
            .Save(Path.Combine(folder, "preview.png"), OfficeFileConflictPolicy.Replace);
        document.Save();
    }
}
