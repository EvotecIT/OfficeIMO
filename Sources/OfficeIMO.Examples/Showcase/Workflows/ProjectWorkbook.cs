using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Keeps delivery detail in a table with a chart and summarises it on a second sheet.</summary>
internal static class ProjectWorkbook {
    internal static void Create(string folder) {
        var workstreams = new[] {
            new { Workstream = "Discovery", Planned = 12, Used = 12 },
            new { Workstream = "Build",     Planned = 30, Used = 18 },
            new { Workstream = "Pilot",     Planned = 10, Used = 3 },
            new { Workstream = "Handover",  Planned = 8,  Used = 0 }
        };

        using ExcelDocument document = ExcelDocument.Create(
            Path.Combine(folder, "example.xlsx"), new ExcelCreateOptions { Theme = OfficeTheme.Modern });
        ExcelSheet delivery = document.AddSheet("Delivery");
        delivery.View.ShowGridlines = false;
        delivery.Cell("A1").Value("Customer portal, weekly delivery").FontSize(OfficeLength.Points(20)).Bold();
        delivery.RowHeight(1, ExcelColumnWidth.Length(OfficeLength.Points(34)));
        delivery.Cell("A2").Value("Days planned and used by workstream. The Summary sheet reads this table.");

        ExcelTable table = delivery.AddTable(workstreams, [
            ("Workstream", row => row.Workstream),
            ("Planned", row => row.Planned),
            ("Used", row => row.Used),
            ("Remaining", row => 0)
        ], new ExcelTableOptions { Name = "Delivery", Style = ExcelTableStyle.TableStyleMedium2, IncludeAutoFilter = true }, row: 4);
        table.CalculatedColumn("Remaining", "[@Planned]-[@Used]");
        delivery.ColumnWidth(1, ExcelColumnWidth.Characters(22));
        for (int column = 2; column <= 4; column++) delivery.ColumnWidth(column, ExcelColumnWidth.Characters(15));
        delivery.Range("B4:D8").HorizontalAlignment(ExcelHorizontalAlignment.Right);
        delivery.AddChart(OfficeChartType.BarClustered, "A4:C8", new ExcelChartOptions {
            Row = 11, Column = 1, Width = OfficeLength.Pixels(460), Height = OfficeLength.Pixels(260), Title = "Planned and used days"
        });

        ExcelSheet summary = document.AddSheet("Summary");
        summary.Cell("A1").Value("Planned days");
        summary.Cell("B1").Formula("SUM(Delivery[Planned])");
        summary.Cell("A2").Value("Used days");
        summary.Cell("B2").Formula("SUM(Delivery[Used])");
        summary.Cell("A3").Value("Progress").Bold();
        summary.Cell("B3").Formula("IF(B1=0,0,B2/B1)").NumberFormat("0%").Bold();
        summary.ColumnWidth(1, ExcelColumnWidth.Characters(18));
        document.Calculate();

        delivery.Range("A1:D24").ToImage(new ExcelImageExportOptions { Gridlines = null })
            .Save(Path.Combine(folder, "preview.png"), OfficeFileConflictPolicy.Replace);
        document.Save();
    }
}
