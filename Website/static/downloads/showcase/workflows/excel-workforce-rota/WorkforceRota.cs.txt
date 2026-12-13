using OfficeIMO.Drawing;
using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Builds a weekly rota whose colours and desk counts follow each shift.</summary>
internal static class WorkforceRota {
    internal static void Create(string folder) {
        var rota = new[] {
            new { TeamMember = "Maya",  Mon = "D", Tue = "D", Wed = "R", Thu = "-", Fri = "R" },
            new { TeamMember = "Leon",  Mon = "R", Tue = "-", Wed = "D", Thu = "D", Fri = "R" },
            new { TeamMember = "Sofia", Mon = "D", Tue = "R", Wed = "-", Thu = "R", Fri = "D" },
            new { TeamMember = "Amir",  Mon = "-", Tue = "D", Wed = "R", Thu = "D", Fri = "D" }
        };

        using ExcelDocument document = ExcelDocument.Create(
            Path.Combine(folder, "example.xlsx"), new ExcelCreateOptions { Theme = OfficeTheme.Modern });
        ExcelSheet sheet = document.AddSheet("Rota");
        sheet.View.ShowGridlines = false;
        sheet.Cell("A1").Value("Weekly support rota").FontSize(OfficeLength.Points(20)).Bold();
        sheet.RowHeight(1, ExcelColumnWidth.Length(OfficeLength.Points(34)));
        sheet.Cell("A2").Value("Week of 21 September 2026. D is desk, R is remote, a dash is a day off.");

        ExcelTable table = sheet.AddTable(rota, [
            ("Team member", row => row.TeamMember),
            ("Mon", row => row.Mon),
            ("Tue", row => row.Tue),
            ("Wed", row => row.Wed),
            ("Thu", row => row.Thu),
            ("Fri", row => row.Fri),
            ("Desk days", row => 0)
        ], new ExcelTableOptions { Name = "Rota", Style = ExcelTableStyle.TableStyleMedium2, IncludeAutoFilter = false }, row: 4);
        table.CalculatedColumn("Desk days", "COUNTIF(Rota[@[Mon]:[Fri]],\"D\")");
        int[] widths = [18, 9, 9, 9, 9, 9, 13];
        for (int column = 0; column < widths.Length; column++) sheet.ColumnWidth(column + 1, ExcelColumnWidth.Characters(widths[column]));
        sheet.Range("B4:G10").HorizontalAlignment(ExcelHorizontalAlignment.Center);

        sheet.Range("B5:F8").Validation().List(["D", "R", "-"], allowBlank: false);
        sheet.Range("B5:F8").ConditionalFormat().Text(ExcelConditionalFormatType.ContainsText, "D", OfficeColor.Parse("DCFCE7"));
        sheet.Range("B5:F8").ConditionalFormat().Text(ExcelConditionalFormatType.ContainsText, "R", OfficeColor.Parse("DBEAFE"));
        sheet.Cell("A10").Value("On the desk").Bold();
        foreach (string day in new[] { "B", "C", "D", "E", "F" })
            sheet.Cell(day + "10").Formula($"COUNTIF({day}5:{day}8,\"D\")").Bold();
        document.Calculate();

        sheet.Range("A1:G11").ToImage(new ExcelImageExportOptions { Gridlines = null })
            .Save(Path.Combine(folder, "preview.png"), OfficeFileConflictPolicy.Replace);
        document.Save();
    }
}
