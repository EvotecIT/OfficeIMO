using OfficeIMO.Drawing;
using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Combines validated completion states with per-person and team training counts.</summary>
internal static class TrainingMatrix {
    internal static void Create(string folder) {
        using ExcelDocument document = ExcelDocument.Create(Path.Combine(folder, "example.xlsx"));
        var sheet = document.AddSheet("Training");
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(26));
        for (int column = 2; column <= 5; column++) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(21));
        sheet.Range("A1:E1").Merge(); sheet.Cell(1, 1).Value("Team training coverage");
        sheet.Cell(1, 1).FontSize(global::OfficeIMO.OfficeLength.Points(20)); sheet.Cell(1, 1).Bold(true); sheet.Cell(1, 1).Color(OfficeColor.Parse("17365D"));
        sheet.Range("A2:E2").Merge(); sheet.Cell(2, 1).Value("Three required modules / sample completion record");
        string[,] values = {
            { "Colleague", "Service basics", "Data handling", "Recovery", "Completed" },
            { "Maya Ellis", "Complete", "Complete", "Complete", "" },
            { "Leon Brooks", "Complete", "Scheduled", "Not started", "" },
            { "Sofia Chen", "Complete", "Complete", "Scheduled", "" },
            { "Amir Patel", "Scheduled", "Not started", "Not started", "" },
            { "Eva Morgan", "Complete", "Complete", "Complete", "" }
        };
        for (int row = 0; row < 6; row++) for (int column = 0; column < 5; column++) sheet.Cell(row + 4, column + 1).Value(values[row, column]);
        for (int row = 5; row <= 9; row++) sheet.Cell(row, 5).Formula($"COUNTIF(B{row}:D{row},\"Complete\")");
        sheet.AddTable("A4:E9", hasHeader: true, name: "Training", style: ExcelTableStyle.TableStyleMedium2);
        sheet.Range("B5:D9").Validation().List(new[] { "Not started", "Scheduled", "Complete" });
        sheet.Cell(11, 1).Value("Completed modules"); sheet.Cell(11, 5).Formula("SUM(E5:E9)");
        sheet.Cell(12, 1).Value("Required modules"); sheet.Cell(12, 5).Value(15);
        sheet.Cell(13, 1).Value("Completion rate"); sheet.Cell(13, 5).Formula("E11/E12"); sheet.Cell(13, 5).NumberFormat("0%");
        sheet.Cell(13, 5).FillColor(OfficeColor.Parse("E7F6ED")); sheet.Cell(13, 5).Bold(true);
        document.Calculate();
        sheet.Range("A1:E15").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png }).Save(Path.Combine(folder, "preview.png"), OfficeFileConflictPolicy.Replace);
        document.Save();
    }
}
