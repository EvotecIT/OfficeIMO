using OfficeIMO.Drawing;
using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Compares three budget scenarios with calculated columns and a chart.</summary>
internal static class BudgetScenarios {
    internal static void Create(string folder) {
        var scenarios = new[] {
            new { Scenario = "Conservative", Units = 800,  UnitPrice = 85, FixedCost = 42000 },
            new { Scenario = "Expected",     Units = 1100, UnitPrice = 85, FixedCost = 42000 },
            new { Scenario = "Growth",       Units = 1500, UnitPrice = 85, FixedCost = 42000 }
        };

        using ExcelDocument document = ExcelDocument.Create(
            Path.Combine(folder, "example.xlsx"), new ExcelCreateOptions { Theme = OfficeTheme.Modern });
        ExcelSheet sheet = document.AddSheet("Scenarios");
        sheet.View.ShowGridlines = false;
        sheet.Cell("A1").Value("Budget scenarios, next quarter").FontSize(OfficeLength.Points(20)).Bold();
        sheet.RowHeight(1, ExcelColumnWidth.Length(OfficeLength.Points(34)));
        sheet.Cell("A2").Value("Change units, price or fixed cost. Revenue and contribution follow.");

        ExcelTable table = sheet.AddTable(scenarios, [
            ("Scenario", row => row.Scenario),
            ("Units", row => row.Units),
            ("Unit price", row => row.UnitPrice),
            ("Revenue", row => 0),
            ("Fixed cost", row => row.FixedCost),
            ("Contribution", row => 0)
        ], new ExcelTableOptions { Name = "Scenarios", Style = ExcelTableStyle.TableStyleMedium2, IncludeAutoFilter = false }, row: 4);
        table.CalculatedColumn("Revenue", "[@Units]*[@[Unit price]]");
        table.CalculatedColumn("Contribution", "[@Revenue]-[@[Fixed cost]]");
        sheet.Range("B5:B7").NumberFormat("#,##0");
        sheet.Range("C5:C7").NumberFormat("#,##0.00");
        sheet.Range("D5:D7").NumberFormat("#,##0");
        sheet.Range("E5:E7").NumberFormat("#,##0");
        sheet.Range("F5:F7").NumberFormat("#,##0");
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(20));
        for (int column = 2; column <= 6; column++) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(14));
        sheet.Range("B4:F7").HorizontalAlignment(ExcelHorizontalAlignment.Right);

        // The chart follows the worksheet cells, so it changes with the assumptions.
        document.Calculate();
        sheet.AddChart(OfficeChartType.ColumnClustered,
            ExcelChartDataRange.From(new[] { new ExcelChartSeriesRange("Contribution", "A5:A7", "F5:F7") }),
            new ExcelChartOptions { Row = 10, Column = 1, Width = OfficeLength.Pixels(660), Height = OfficeLength.Pixels(260), Title = "Contribution by scenario (EUR)" });

        sheet.Range("A1:F24").ToImage(new ExcelImageExportOptions { Gridlines = null })
            .Save(Path.Combine(folder, "preview.png"), OfficeFileConflictPolicy.Replace);
        document.Save();
    }
}
