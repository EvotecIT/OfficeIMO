using OfficeIMO.Drawing;
using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Combines validated training states with counts per person and for the team.</summary>
internal static class TrainingMatrix {
    internal static void Create(string folder) {
        var training = new[] {
            new { Colleague = "Maya Ellis",  ServiceBasics = "Complete",  DataHandling = "Complete",    Recovery = "Complete" },
            new { Colleague = "Leon Brooks", ServiceBasics = "Complete",  DataHandling = "Scheduled",   Recovery = "Not started" },
            new { Colleague = "Sofia Chen",  ServiceBasics = "Complete",  DataHandling = "Complete",    Recovery = "Scheduled" },
            new { Colleague = "Amir Patel",  ServiceBasics = "Scheduled", DataHandling = "Not started", Recovery = "Not started" },
            new { Colleague = "Eva Morgan",  ServiceBasics = "Complete",  DataHandling = "Complete",    Recovery = "Complete" }
        };

        using ExcelDocument document = ExcelDocument.Create(
            Path.Combine(folder, "example.xlsx"), new ExcelCreateOptions { Theme = OfficeTheme.Modern });
        ExcelSheet sheet = document.AddSheet("Training");
        sheet.View.ShowGridlines = false;
        sheet.Cell("A1").Value("Team training coverage").FontSize(OfficeLength.Points(20)).Bold();
        sheet.RowHeight(1, ExcelColumnWidth.Length(OfficeLength.Points(34)));
        sheet.Cell("A2").Value("Three required modules. Change a status and the counts follow.");

        ExcelTable table = sheet.AddTable(training, [
            ("Colleague", row => row.Colleague),
            ("Service basics", row => row.ServiceBasics),
            ("Data handling", row => row.DataHandling),
            ("Recovery", row => row.Recovery),
            ("Completed", row => 0)
        ], new ExcelTableOptions { Name = "Training", Style = ExcelTableStyle.TableStyleMedium2, IncludeAutoFilter = true }, row: 4);
        table.CalculatedColumn("Completed", "COUNTIF(Training[@[Service basics]:[Recovery]],\"Complete\")");
        int[] widths = [20, 17, 17, 17, 13];
        for (int column = 0; column < widths.Length; column++) sheet.ColumnWidth(column + 1, ExcelColumnWidth.Characters(widths[column]));
        sheet.Range("E4:E9").HorizontalAlignment(ExcelHorizontalAlignment.Right);

        sheet.Range("B5:D9").Validation().List(["Not started", "Scheduled", "Complete"]);
        sheet.Range("B5:D9").ConditionalFormat().Text(ExcelConditionalFormatType.ContainsText, "Complete", OfficeColor.Parse("DCFCE7"));
        sheet.Range("B5:D9").ConditionalFormat().Text(ExcelConditionalFormatType.ContainsText, "Not started", OfficeColor.Parse("FEE2E2"));
        sheet.Cell("A11").Value("Team completion").Bold();
        sheet.Cell("E11").Formula("SUM(Training[Completed])/(ROWS(Training[Colleague])*3)").NumberFormat("0%").Bold();
        document.Calculate();

        sheet.Range("A1:E12").ToImage(new ExcelImageExportOptions { Gridlines = null })
            .Save(Path.Combine(folder, "preview.png"), OfficeFileConflictPolicy.Replace);
        document.Save();
    }
}
