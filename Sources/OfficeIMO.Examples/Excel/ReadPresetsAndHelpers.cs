using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Excel
{
    /// <summary>
    /// Demonstrates the canonical OfficeIMO.Excel data reader.
    /// </summary>
    internal static class ReadPresetsAndHelpers
    {
        private sealed class SimpleSale
        {
            public bool Active { get; set; }
            public decimal Amount { get; set; }
            public DateTime Date { get; set; }
            public int Qty { get; set; }
            public string Note { get; set; } = string.Empty;
        }

        public static void Example(string folderPath, bool openExcel)
        {
            Console.WriteLine("[*] Excel - Read presets and helpers");
            string filePath = Path.Combine(folderPath, "Read-Presets.xlsx");

            // 1) Create a tiny workbook to read back
            using (var doc = ExcelDocument.Create(filePath, new ExcelCreateOptions { FirstSheetName = "Data" }))
            {
                var sheet = doc.Sheets[0];
                sheet.Cell(1, 1).Value("Active");
                sheet.Cell(1, 2).Value("Amount");
                sheet.Cell(1, 3).Value("Date");
                sheet.Cell(1, 4).Value("Qty");
                sheet.Cell(1, 5).Value("Note");

                sheet.Cell(2, 1).Value(true);
                sheet.Cell(2, 2).Value(999.95m);
                sheet.Cell(2, 3).Value(DateTime.Today);
                sheet.Cell(2, 4).Value(2);
                sheet.Cell(2, 5).Value("Preset demo");

                sheet.Cell(3, 1).Value(false);
                sheet.Cell(3, 2).Value(1234.56m);
                sheet.Cell(3, 3).Value(DateTime.Today.AddDays(-2));
                sheet.Cell(3, 4).Value(5);
                sheet.Cell(3, 5).Value("Helpers demo");

                doc.Save();
                if (openExcel) doc.OpenInApplication();
            }

            // 2) One reader shape, automatic used range, and typed getters.
            using var reader = ExcelDocument.OpenReader(filePath, new ExcelReaderOptions {
                NumericAsDecimal = true
            });
            while (reader.Read()) {
                var item = new SimpleSale {
                    Active = reader.GetBoolean(reader.GetOrdinal("Active")),
                    Amount = reader.GetDecimal(reader.GetOrdinal("Amount")),
                    Date = reader.GetDateTime(reader.GetOrdinal("Date")),
                    Qty = reader.GetInt32(reader.GetOrdinal("Qty")),
                    Note = reader.GetString(reader.GetOrdinal("Note"))
                };
                Console.WriteLine($"Active={item.Active}, Amount={item.Amount}, Date={item.Date:d}, Qty={item.Qty}, Note={item.Note}");
            }
        }
    }
}
