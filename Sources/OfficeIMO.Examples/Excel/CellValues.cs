using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Excel {
    /// <summary>
    /// Demonstrates setting various cell values.
    /// </summary>
    public static class CellValues {
        public static void Example(string folderPath, bool openExcel) {
            Console.WriteLine("[*] Excel - Setting cell values");
            string filePath = System.IO.Path.Combine(folderPath, "Cell Values.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");

                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(1, 2).Value("Value");
                sheet.Cell(2, 1).Value("Pi");
                sheet.Cell(2, 2).Value(Math.PI);
                sheet.Cell(3, 1).Value("Today");
                sheet.Cell(3, 2).Value(DateTime.Today);
                sheet.Cell(3, 2).NumberFormat("yyyy-mm-dd");
                sheet.Cell(4, 1).Value("IsCool");
                sheet.Cell(4, 2).Value(true);
                sheet.Cell(5, 1).Value("Offset");
                sheet.Cell(5, 2).Value(DateTimeOffset.Now);
                sheet.Cell(5, 2).NumberFormat("yyyy-mm-dd hh:mm");
                sheet.Cell(6, 1).Value("Duration");
                sheet.Cell(6, 2).Value(TimeSpan.FromHours(1.5));
                sheet.Cell(6, 2).NumberFormat("hh:mm:ss");
                sheet.Cell(7, 1).Value("Unsigned");
                sheet.Cell(7, 2).Value((uint)123);
                sheet.Cell(7, 2).NumberFormat("000000");
                sheet.Cell(8, 1).Value("Nullable");
                int? optional = 42;
                sheet.Cell(8, 2).SetValue(optional);
                sheet.Cell(8, 2).NumberFormat("0");
                sheet.Cell(9, 2).Formula("SUM(B2)");
                sheet.Cell(10, 1).Value("Combined");
                sheet.Cell(10, 2).Value(1.23).Formula("B2+1").NumberFormat("0.00");
#if NET6_0_OR_GREATER
                sheet.Cell(11, 1).Value("DateOnly");
                sheet.Cell(11, 2).Value(DateOnly.FromDateTime(DateTime.Today));
                sheet.Cell(11, 2).NumberFormat("yyyy-mm-dd");
                sheet.Cell(12, 1).Value("TimeOnly");
                sheet.Cell(12, 2).Value(new TimeOnly(1, 2, 3));
                sheet.Cell(12, 2).NumberFormat("hh:mm:ss");
#endif

                document.Save();
                if (openExcel) document.OpenInApplication();
            }
        }
    }
}
