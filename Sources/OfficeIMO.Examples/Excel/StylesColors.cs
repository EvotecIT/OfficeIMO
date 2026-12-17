using OfficeIMO.Excel;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Excel
{
    internal static class StylesColors
    {
        public static void Example(string folderPath, bool openExcel)
        {
            Console.WriteLine("[*] Excel - Styles & Colors (cells, headers)");
            string filePath = Path.Combine(folderPath, "Excel-StylesColors.xlsx");

            using (var doc = ExcelDocument.Create(filePath, new ExcelCreateOptions { FirstSheetName = "Data" }))
            {
                var s = doc[0];
                // Headers
                s.Cell(1, 1).Value("Name");
                s.Cell(1, 2).Value("Value");
                s.Cell(1, 3).Value("Status");
                // Data
                s.Cell(2, 1).Value("Alpha");
                s.Cell(2, 2).Value(10);
                s.Cell(2, 3).Value("New");

                s.Cell(3, 1).Value("Beta");
                s.Cell(3, 2).Value(120.5);
                s.Cell(3, 3).Value("Hold");

                // Header styling via builder (background + bold)
                s.ColumnStyleByHeader("Name", includeHeaderRow: true)
                 .FillColor(Color.Parse("#E6EEF8"))
                 .Bold();
                s.ColumnStyleByHeader("Value", includeHeaderRow: true)
                 .Number(decimals: 2)
                 .FillColor(OfficeColor.Parse("#FFF3CD"))
                 .Bold();
                s.ColumnStyleByHeader("Status", includeHeaderRow: true)
                 .FillColor(Color.Parse("#E7FFE7"))
                 .Bold();

                // Cell-level background using OfficeIMO color
                s.Cell(2, 3).FillColor(Color.Parse("#FFFBE6"));
                // Cell-level background using hex string
                s.Cell(3, 3).FillColor(OfficeColor.Parse("#FFE7E7"));

                // Auto-fit for nice layout
                s.AutoFitColumns();
                s.AutoFitRows();

                doc.Save();
                if (openExcel) doc.OpenInApplication();
            }
        }
    }
}

