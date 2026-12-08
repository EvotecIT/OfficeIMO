using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Excel {
    /// <summary>
    /// Demonstrates validating a spreadsheet document.
    /// </summary>
    public static class ValidateDocument {
        public static void Example(string folderPath, bool openExcel) {
            Console.WriteLine("[*] Excel - Validate document");
            string filePath = System.IO.Path.Combine(folderPath, "ValidateDocument.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Test");

                IReadOnlyList<OfficeOpenXmlValidationError> errors = document.ValidateDocument();
                Console.WriteLine(errors.Count == 0);
                foreach (OfficeOpenXmlValidationError error in errors) Console.WriteLine(error.Description);
                document.Save();
                if (openExcel) document.OpenInApplication();
            }
        }
    }
}

