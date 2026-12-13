using OfficeIMO.Drawing;
using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Scores three vendors with weighted criteria and highlights the leader.</summary>
internal static class VendorComparison {
    internal static void Create(string folder) {
        var vendors = new[] {
            new { Vendor = "Cedar Services",   Quality50 = 4, Delivery30 = 3, Support20 = 5 },
            new { Vendor = "Harbour Systems",  Quality50 = 3, Delivery30 = 5, Support20 = 4 },
            new { Vendor = "Juniper Partners", Quality50 = 5, Delivery30 = 4, Support20 = 3 }
        };

        using ExcelDocument document = ExcelDocument.Create(
            Path.Combine(folder, "example.xlsx"), new ExcelCreateOptions { Theme = OfficeTheme.Modern });
        ExcelSheet sheet = document.AddSheet("Evaluation");
        sheet.View.ShowGridlines = false;
        sheet.Cell("A1").Value("Vendor evaluation scorecard").FontSize(OfficeLength.Points(20)).Bold();
        sheet.RowHeight(1, ExcelColumnWidth.Length(OfficeLength.Points(34)));
        sheet.Cell("A2").Value("Scores run from 1 (limited evidence) to 5 (strong evidence).");

        ExcelTable table = sheet.AddTable(vendors, [
            ("Vendor", row => row.Vendor),
            ("Quality (50%)", row => row.Quality50),
            ("Delivery (30%)", row => row.Delivery30),
            ("Support (20%)", row => row.Support20),
            ("Weighted score", row => 0)
        ], new ExcelTableOptions { Name = "VendorScores", Style = ExcelTableStyle.TableStyleMedium2, IncludeAutoFilter = true }, row: 4);
        table.CalculatedColumn("Weighted score", "[@[Quality (50%)]]*0.5+[@[Delivery (30%)]]*0.3+[@[Support (20%)]]*0.2");
        sheet.Range("E5:E7").NumberFormat("0.00");
        int[] widths = [22, 16, 16, 16, 18];
        for (int column = 0; column < widths.Length; column++) sheet.ColumnWidth(column + 1, ExcelColumnWidth.Characters(widths[column]));
        sheet.Range("B4:E7").HorizontalAlignment(ExcelHorizontalAlignment.Right);

        sheet.Range("B5:D7").Validation().WholeNumber(ExcelDataValidationOperator.Between, 1, 5);
        sheet.Range("E5:E7").ConditionalFormat().TopBottom(1, fillColor: OfficeColor.Parse("DCFCE7"));
        sheet.Cell("A9").Value("Keep the evidence behind each score with the review record.");
        document.Calculate();

        sheet.Range("A1:E10").ToImage(new ExcelImageExportOptions { Gridlines = null })
            .Save(Path.Combine(folder, "preview.png"), OfficeFileConflictPolicy.Replace);
        document.Save();
    }
}
