using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Excel {
    public static class NamedRanges {
        public static void Example(string folderPath, bool openExcel) {
            Console.WriteLine("[*] Excel - Named ranges");
            string filePath = System.IO.Path.Combine(folderPath, "NamedRanges.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Value1");
                sheet.Cell(2, 1).Value("Value2");

                document.SetNamedRange("GlobalRange", "'Data'!A1:A2", save: false);
                sheet.SetNamedRange("LocalRange", "A1", save: false);

                foreach (var name in document.GetNamedRanges()) {
                    Console.WriteLine($"Named range {name.Name} ({name.SheetName ?? "workbook"}): {name.Reference}");
                }

                document.Save();
                if (openExcel) document.OpenInApplication();
            }
        }
    }
}

