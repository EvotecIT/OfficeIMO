using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Excel {
    /// <summary>
    /// Demonstrates adding an autofilter to a worksheet.
    /// </summary>
    public static class AutoFilter {
        public static void Example(string folderPath, bool openExcel) {
            Console.WriteLine("[*] Excel - AutoFilter example");
            string filePath = System.IO.Path.Combine(folderPath, "AutoFilter.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(1, 2).Value("Value");
                sheet.Cell(2, 1).Value("A");
                sheet.Cell(2, 2).Value(10d);
                sheet.Cell(3, 1).Value("B");
                sheet.Cell(3, 2).Value(20d);

                Dictionary<uint, IEnumerable<string>> criteria = new Dictionary<uint, IEnumerable<string>> {
                    { 0, new[] { "A" } }
                };

                sheet.Range("A1:B3").AutoFilter();
                foreach (var criterion in criteria) sheet.Range("A1:B3").AutoFilter().Column(criterion.Key).Equals(criterion.Value);
                document.Save();
                if (openExcel) document.OpenInApplication();
            }
        }
    }
}
