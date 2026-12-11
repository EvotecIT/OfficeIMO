using OfficeIMO.Drawing;
using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Showcase;

internal static partial class DocumentFeatureShowcase {
    private static void CreateExcelExamples(string output) {
        CreateExcelForecast(output);
        CreateExcelInventory(output);
        CreateExcelChart(output);
        CreateExcelHeatmap(output);
        CreateExcelInputForm(output);
    }

    private static ExcelSheet PrepareSheet(ExcelDocument document, string title, string subtitle) {
        ExcelSheet sheet = document.AddSheet("Report");
        sheet.Range("A1:F1").Merge();
        sheet.Cell(1, 1).Value(title);
        sheet.Cell(1, 1).Bold(true);
        sheet.Cell(1, 1).FontSize(global::OfficeIMO.OfficeLength.Points(20));
        sheet.Cell(1, 1).Color(OfficeColor.Parse("17365D"));
        sheet.Range("A2:F2").Merge();
        sheet.Cell(2, 1).Value(subtitle);
        sheet.Cell(2, 1).Color(OfficeColor.Parse("526179"));
        for (int column = 1; column <= 6; column++) {
            sheet.ColumnWidth(column, ExcelColumnWidth.Characters(column == 1 ? 24 : 17));
        }
        return sheet;
    }

    private static void SetHeaders(ExcelSheet sheet, params string[] headers) {
        for (int column = 0; column < headers.Length; column++) {
            sheet.Cell(4, column + 1).Value(headers[column]);
            sheet.Cell(4, column + 1).Bold(true);
            sheet.Cell(4, column + 1).FillColor(OfficeColor.Parse("17365D"));
            sheet.Cell(4, column + 1).Color(OfficeColor.Parse("FFFFFF"));
        }
    }

    private static void SaveExcelExample(ExcelDocument document, ExcelSheet sheet, string folder, string range) {
        sheet.Range(range).ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png })
            .Save(Path.Combine(folder, "preview.png"), OfficeFileConflictPolicy.Replace);
        document.Save();
        if (document.ValidateDocument().Count > 0) {
            throw new InvalidOperationException("Showcase workbook failed validation: " + folder);
        }
    }

    private static void CreateExcelForecast(string output) {
        string folder = CreateExampleFolder(output, "excel-formulas");
        using ExcelDocument document = ExcelDocument.Create(Path.Combine(folder, "forecast.xlsx"));
        ExcelSheet sheet = PrepareSheet(document, "Six-month operating forecast", "Formula cells calculate profit and margin from revenue and cost.");
        SetHeaders(sheet, "Month", "Revenue", "Cost", "Profit", "Margin");
        string[] months = { "January", "February", "March", "April", "May", "June" };
        for (int index = 0; index < months.Length; index++) {
            int row = index + 5;
            sheet.Cell(row, 1).Value(months[index]);
            sheet.Cell(row, 2).Value(24000 + index * 3500).NumberFormat("#,##0");
            sheet.Cell(row, 3).Value(17500 + index * 1400).NumberFormat("#,##0");
            sheet.Cell(row, 4).Formula($"B{row}-C{row}");
            sheet.Cell(row, 5).Formula($"D{row}/B{row}");
            sheet.Cell(row, 4).FillColor(OfficeColor.Parse("E8F4EC"));
            sheet.Cell(row, 5).FillColor(OfficeColor.Parse("E8F4EC"));
            sheet.Cell(row, 4).NumberFormat("#,##0");
            sheet.Cell(row, 5).NumberFormat("0.0%");
        }
        document.Calculate();
        SaveExcelExample(document, sheet, folder, "A1:F13");
    }

    private static void CreateExcelInventory(string output) {
        string folder = CreateExampleFolder(output, "excel-tables");
        using ExcelDocument document = ExcelDocument.Create(Path.Combine(folder, "inventory.xlsx"));
        ExcelSheet sheet = PrepareSheet(document, "Inventory you can filter", "A styled Excel table with filter controls and frozen headings.");
        SetHeaders(sheet, "Item", "Category", "In stock", "Reorder at", "Location");
        string[] items = { "Docking station", "USB-C cable", "Monitor arm", "Keyboard", "Webcam", "Headset" };
        for (int index = 0; index < items.Length; index++) {
            int row = index + 5;
            sheet.Cell(row, 1).Value(items[index]);
            sheet.Cell(row, 2).Value(index < 3 ? "Workspace" : "Accessories");
            sheet.Cell(row, 3).Value(new[] { 32, 140, 18, 65, 23, 42 }[index]);
            sheet.Cell(row, 4).Value(20);
            sheet.Cell(row, 5).Value(index % 2 == 0 ? "Main store" : "Annex");
        }
        sheet.AddTable("A4:E10", hasHeader: true, name: "Inventory", style: ExcelTableStyle.TableStyleMedium2);
        sheet.View.Freeze(topRows: 4, leftColumns: 1);
        SaveExcelExample(document, sheet, folder, "A1:F13");
    }

    private static void CreateExcelChart(string output) {
        string folder = CreateExampleFolder(output, "excel-charts");
        using ExcelDocument document = ExcelDocument.Create(Path.Combine(folder, "quarterly-sales.xlsx"));
        ExcelSheet sheet = PrepareSheet(document, "Quarterly sales against target", "Editable chart series stay inside the workbook.");
        SetHeaders(sheet, "Quarter", "Actual", "Target");
        for (int index = 0; index < 4; index++) {
            sheet.Cell(index + 5, 1).Value("Q" + (index + 1));
            sheet.Cell(index + 5, 2).Value(new[] { 42, 58, 67, 81 }[index]);
            sheet.Cell(index + 5, 3).Value(new[] { 45, 55, 65, 75 }[index]);
        }
        sheet.AddChart(OfficeChartType.ColumnClustered, "A4:C8", new OfficeIMO.Excel.ExcelChartOptions { Row = 10, Column = 1, Width = OfficeLength.Pixels(620), Height = OfficeLength.Pixels(300), Title = "Actual vs target" });
        SaveExcelExample(document, sheet, folder, "A1:F27");
    }

    private static void CreateExcelHeatmap(string output) {
        string folder = CreateExampleFolder(output, "excel-conditional-formatting");
        using ExcelDocument document = ExcelDocument.Create(Path.Combine(folder, "capacity.xlsx"));
        ExcelSheet sheet = PrepareSheet(document, "Team capacity at a glance", "Conditional formatting applies a color scale to the numeric cells.");
        SetHeaders(sheet, "Team", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday");
        string[] teams = { "Engineering", "Operations", "Support", "Design", "Delivery" };
        for (int team = 0; team < teams.Length; team++) {
            sheet.Cell(team + 5, 1).Value(teams[team]);
            for (int day = 0; day < 5; day++) {
                sheet.Cell(team + 5, day + 2).Value(25 + ((team * 17 + day * 23) % 76));
            }
        }
        sheet.Range("B5:F9").ConditionalFormat().ColorScale(OfficeColor.Parse("#FDE8E7"), OfficeColor.Parse("#16A34A"));
        SaveExcelExample(document, sheet, folder, "A1:F12");
    }

    private static void CreateExcelInputForm(string output) {
        string folder = CreateExampleFolder(output, "excel-validation");
        using ExcelDocument document = ExcelDocument.Create(Path.Combine(folder, "request-register.xlsx"));
        ExcelSheet sheet = PrepareSheet(document, "A request register with guardrails", "The workbook validates priority, status, and whole-number estimates.");
        SetHeaders(sheet, "Request", "Owner", "Priority", "Status", "Estimate");
        string[] requests = { "Refresh runbook", "Review access", "Update dashboard", "Test recovery", "Triage backlog", "Plan workshop" };
        for (int index = 0; index < requests.Length; index++) {
            int row = index + 5;
            sheet.Cell(row, 1).Value(requests[index]);
            sheet.Cell(row, 2).Value(index % 2 == 0 ? "Operations" : "Engineering");
            sheet.Cell(row, 3).Value(index % 3 == 0 ? "High" : "Normal");
            sheet.Cell(row, 4).Value(index < 2 ? "Complete" : "Planned");
            sheet.Cell(row, 5).Value(index + 1);
        }
        sheet.Range("C5:C10").Validation().List(new[] { "Low", "Normal", "High" });
        sheet.Range("D5:D10").Validation().List(new[] { "Planned", "In progress", "Complete" });
        sheet.Range("E5:E10").Validation().WholeNumber(ExcelDataValidationOperator.Between, 1, 20);
        sheet.AddTable("A4:E10", hasHeader: true, name: "Requests", style: ExcelTableStyle.TableStyleMedium2);
        SaveExcelExample(document, sheet, folder, "A1:F13");
    }
}
