using OfficeIMO.Drawing;
using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Separates delivery detail from a summary with cross-sheet formulas.</summary>
internal static class ProjectWorkbook {
    internal static void Create(string folder) {
        using ExcelDocument document = ExcelDocument.Create(Path.Combine(folder, "example.xlsx"));
        ExcelSheet summary = document.AddSheet("Summary");
        ExcelSheet delivery = document.AddSheet("Delivery");
        summary.Range("A1:D1").Merge();
        summary.Cell(1, 1).Value("Project workbook / weekly delivery");
        summary.Cell(1, 1).FontSize(global::OfficeIMO.OfficeLength.Points(20));
        summary.Cell(1, 1).Bold(true);
        summary.Cell(1, 1).Color(OfficeColor.Parse("17365D"));
        string[] labels = { "Discovery", "Build", "Pilot", "Handover" };
        string[] headers = { "Workstream", "Planned days", "Used days", "Remaining" };
        for (int column = 0; column < headers.Length; column++) {
            delivery.Cell(1, column + 1).Value(headers[column]);
            summary.Cell(4, column + 1).Value(headers[column]);
            summary.Cell(4, column + 1).FillColor(OfficeColor.Parse("17365D"));
            summary.Cell(4, column + 1).Color(OfficeColor.Parse("FFFFFF"));
            summary.ColumnWidth(column + 1, ExcelColumnWidth.Characters(column == 0 ? 30 : 22));
            delivery.ColumnWidth(column + 1, ExcelColumnWidth.Characters(column == 0 ? 30 : 22));
        }
        for (int index = 0; index < labels.Length; index++) {
            int row = index + 2;
            delivery.Cell(row, 1).Value(labels[index]);
            delivery.Cell(row, 2).Value(new[] { 12, 30, 10, 8 }[index]);
            delivery.Cell(row, 3).Value(new[] { 12, 18, 3, 0 }[index]);
            delivery.Cell(row, 4).Formula($"B{row}-C{row}");
            summary.Cell(index + 5, 1).Value(labels[index]);
            for (int column = 2; column <= 4; column++) {
                string letter = ((char)('A' + column - 1)).ToString();
                summary.Cell(index + 5, column).Formula($"'Delivery'!{letter}{row}");
            }
            summary.Cell(index + 5, 4).FillColor(OfficeColor.Parse("E7F6ED"));
        }
        delivery.AddTable("A1:D5", true, "DeliveryPlan", ExcelTableStyle.TableStyleMedium2);
        delivery.View.Freeze(topRows: 1);
        summary.Range("A11:D11").Merge();
        summary.Cell(11, 1).Value("Edit the Delivery sheet; Summary references the same values.");
        document.Calculate();
        summary.Range("A1:D13").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png })
            .Save(Path.Combine(folder, "preview.png"), OfficeFileConflictPolicy.Replace);
        document.Save();
    }
}
