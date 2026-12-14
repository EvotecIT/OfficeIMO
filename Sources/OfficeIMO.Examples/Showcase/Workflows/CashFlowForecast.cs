using OfficeIMO.Drawing;
using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Rolls closing cash into the next month and charts the balance.</summary>
internal static class CashFlowForecast {
    internal static void Create(string folder) {
        var months = new[] {
            new { Month = "January",  Opening = 18000, Receipts = 24000, Payments = 21000 },
            new { Month = "February", Opening = 0,     Receipts = 26000, Payments = 28000 },
            new { Month = "March",    Opening = 0,     Receipts = 22000, Payments = 25000 },
            new { Month = "April",    Opening = 0,     Receipts = 29000, Payments = 24000 },
            new { Month = "May",      Opening = 0,     Receipts = 27000, Payments = 26000 },
            new { Month = "June",     Opening = 0,     Receipts = 31000, Payments = 27000 }
        };

        using ExcelDocument document = ExcelDocument.Create(
            Path.Combine(folder, "example.xlsx"), new ExcelCreateOptions { Theme = OfficeTheme.Modern });
        ExcelSheet sheet = document.AddSheet("Cash flow");
        sheet.View.ShowGridlines = false;
        sheet.Cell("A1").Value("Cash-flow forecast").FontSize(OfficeLength.Points(20)).Bold();
        sheet.RowHeight(1, ExcelColumnWidth.Length(OfficeLength.Points(34)));
        sheet.Cell("A2").Value("January to June 2027, amounts in EUR. Closing cash rolls into the next month.");

        ExcelTable table = sheet.AddTable(months, [
            ("Month", row => row.Month),
            ("Opening", row => row.Opening),
            ("Receipts", row => row.Receipts),
            ("Payments", row => row.Payments),
            ("Net flow", row => 0),
            ("Closing", row => 0)
        ], new ExcelTableOptions { Name = "CashFlow", Style = ExcelTableStyle.TableStyleMedium2, IncludeAutoFilter = false }, row: 4);
        table.CalculatedColumn("Net flow", "[@Receipts]-[@Payments]");
        table.CalculatedColumn("Closing", "[@Opening]+[@[Net flow]]");
        sheet.Range("B5:B10").NumberFormat("#,##0");
        sheet.Range("C5:C10").NumberFormat("#,##0");
        sheet.Range("D5:D10").NumberFormat("#,##0");
        sheet.Range("E5:E10").NumberFormat("#,##0");
        sheet.Range("F5:F10").NumberFormat("#,##0");
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(16));
        for (int column = 2; column <= 6; column++) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(14));
        sheet.Range("B4:F10").HorizontalAlignment(ExcelHorizontalAlignment.Right);

        // Each month opens with the closing balance above it.
        for (int row = 6; row <= 10; row++) sheet.Cell(row, 2).Formula($"F{row - 1}");
        sheet.Range("C5:D10").Validation().WholeNumber(ExcelDataValidationOperator.Between, 0, 1000000);

        // The chart follows the worksheet cells, so it changes with the assumptions.
        document.Calculate();
        sheet.AddChart(OfficeChartType.Line,
            ExcelChartDataRange.From(new[] { new ExcelChartSeriesRange("Closing", "A5:A10", "F5:F10") }),
            new ExcelChartOptions { Row = 13, Column = 1, Width = OfficeLength.Pixels(640), Height = OfficeLength.Pixels(260), Title = "Closing cash (EUR)" });

        sheet.Range("A1:F27").ToImage(new ExcelImageExportOptions { Gridlines = null })
            .Save(Path.Combine(folder, "preview.png"), OfficeFileConflictPolicy.Replace);
        document.Save();
    }
}
