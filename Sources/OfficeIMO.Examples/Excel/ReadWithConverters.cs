using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Excel
{
    internal static class ReadWithConverters
    {
        private sealed class Sale
        {
            public bool Active { get; set; }
            public decimal Amount { get; set; }
            public DateTime Date { get; set; }
            public int Qty { get; set; }
            public string Note { get; set; } = string.Empty;
        }

        public static void Example(string folderPath, bool openExcel)
        {
            string filePath = Path.Combine(folderPath, "Read-With-Converters.xlsx");

            // 1) Create a small workbook to read back
            using (var doc = ExcelDocument.Create(filePath, new ExcelCreateOptions { FirstSheetName = "Data" }))
            {
                var sheet = doc.Sheets[0];
                sheet.Cell(1, 1).Value("Active");
                sheet.Cell(1, 2).Value("Amount");
                sheet.Cell(1, 3).Value("Date");
                sheet.Cell(1, 4).Value("Qty");
                sheet.Cell(1, 5).Value("Note");

                // Data rows
                sheet.Cell(2, 1).Value(true);
                sheet.Cell(2, 2).Value(1234.56m);
                sheet.Cell(2, 3).Value(DateTime.Today);
                sheet.Cell(2, 4).Value(3);
                sheet.Cell(2, 5).Value("First order");

                sheet.Cell(3, 1).Value(false);
                sheet.Cell(3, 2).Value(2345.67m);
                sheet.Cell(3, 3).Value(DateTime.Today.AddDays(-1));
                sheet.Cell(3, 4).Value(7);
                sheet.Cell(3, 5).Value("Second order");

                doc.Save();
                if (openExcel) doc.OpenInApplication();
            }

            // 2) Read the workbook through the package-owned XLSX/XLSB data-reader API.
            using var reader = ExcelDocument.OpenReader(
                filePath,
                new ExcelReaderOptions { NumericAsDecimal = true });
            while (reader.Read()) {
                var sale = new Sale {
                    Active = reader.GetBoolean(reader.GetOrdinal("Active")),
                    Amount = reader.GetDecimal(reader.GetOrdinal("Amount")),
                    Date = reader.GetDateTime(reader.GetOrdinal("Date")),
                    Qty = reader.GetInt32(reader.GetOrdinal("Qty")),
                    Note = reader.GetString(reader.GetOrdinal("Note"))
                };
                Console.WriteLine($"Active={sale.Active}, Amount={sale.Amount}, Date={sale.Date:d}, Qty={sale.Qty}, Note={sale.Note}");
            }
        }
    }
}
