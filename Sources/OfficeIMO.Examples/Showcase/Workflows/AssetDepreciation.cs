using OfficeIMO.Drawing;
using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Calculates a straight-line depreciation schedule for four asset groups.</summary>
internal static class AssetDepreciation {
    internal static void Create(string folder) {
        var assets = new[] {
            new { Asset = "Workshop laptops",     Cost = 7200, Residual = 600, LifeYears = 3 },
            new { Asset = "Meeting-room screens", Cost = 3600, Residual = 300, LifeYears = 4 },
            new { Asset = "Storage equipment",    Cost = 9200, Residual = 800, LifeYears = 5 },
            new { Asset = "Lab instruments",      Cost = 4800, Residual = 400, LifeYears = 4 }
        };

        using ExcelDocument document = ExcelDocument.Create(
            Path.Combine(folder, "example.xlsx"), new ExcelCreateOptions { Theme = OfficeTheme.Modern });
        ExcelSheet sheet = document.AddSheet("Assets");
        sheet.View.ShowGridlines = false;
        sheet.Cell("A1").Value("Asset depreciation register").FontSize(OfficeLength.Points(20)).Bold();
        sheet.RowHeight(1, ExcelColumnWidth.Length(OfficeLength.Points(34)));
        sheet.Cell("A2").Value("Straight-line schedule in EUR. Cost above residual value, spread over the useful life.");

        ExcelTable table = sheet.AddTable(assets, [
            ("Asset", row => row.Asset),
            ("Cost", row => row.Cost),
            ("Residual", row => row.Residual),
            ("Life (years)", row => row.LifeYears),
            ("Annual charge", row => 0),
            ("Book value, year 1", row => 0)
        ], new ExcelTableOptions { Name = "Assets", Style = ExcelTableStyle.TableStyleMedium2, IncludeAutoFilter = true }, row: 4);
        table.CalculatedColumn("Annual charge", "([@Cost]-[@Residual])/[@[Life (years)]]");
        table.CalculatedColumn("Book value, year 1", "[@Cost]-[@[Annual charge]]");
        sheet.Range("B5:B8").NumberFormat("#,##0.00");
        sheet.Range("C5:C8").NumberFormat("#,##0.00");
        sheet.Range("E5:E8").NumberFormat("#,##0.00");
        sheet.Range("F5:F8").NumberFormat("#,##0.00");
        int[] widths = [24, 13, 13, 13, 15, 20];
        for (int column = 0; column < widths.Length; column++) sheet.ColumnWidth(column + 1, ExcelColumnWidth.Characters(widths[column]));
        sheet.Range("B4:F8").HorizontalAlignment(ExcelHorizontalAlignment.Right);

        sheet.Range("D5:D8").Validation().WholeNumber(ExcelDataValidationOperator.Between, 1, 50);
        sheet.Cell("A10").Value("Total annual charge").Bold();
        sheet.Cell("E10").Formula("SUM(Assets[Annual charge])").NumberFormat("#,##0.00").Bold();
        document.Calculate();

        sheet.Range("A1:F11").ToImage(new ExcelImageExportOptions { Gridlines = null })
            .Save(Path.Combine(folder, "preview.png"), OfficeFileConflictPolicy.Replace);
        document.Save();
    }
}
