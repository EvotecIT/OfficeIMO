using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void EnsureValidUniqueTableName_HandlesSpaces() {
            string filePath = Path.Combine(_directoryWithFiles, "Table.Names.Spaces.xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Col1");
                sheet.Cell(1, 2).Value("Col2");
                sheet.Cell(2, 1).Value("A");
                sheet.Cell(2, 2).Value(1);
                sheet.AddTable("A1:B2", hasHeaderRow: true, name: "My Table", ExcelTableStyle.TableStyleMedium9);
                document.Save();
            }
            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var tbl = wsPart.TableDefinitionParts.First().Table;
                Assert.Equal("My_Table", tbl!.Name!.Value);
            }
        }

        [Fact]
        public void EnsureValidUniqueTableName_HandlesSpecialCharacters() {
            string filePath = Path.Combine(_directoryWithFiles, "Table.Names.Special.xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("X");
                sheet.Cell(1, 2).Value("Y");
                sheet.AddTable("A1:B1", hasHeaderRow: true, name: "Table#1!", ExcelTableStyle.TableStyleMedium9);
                document.Save();
            }
            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var tbl = wsPart.TableDefinitionParts.First().Table;
                Assert.Equal("Table_1_", tbl!.Name!.Value);
            }
        }

        [Fact]
        public void EnsureValidUniqueTableName_EnsuresUniqueness() {
            string filePath = Path.Combine(_directoryWithFiles, "Table.Names.Unique.xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("A");
                sheet.AddTable("A1:A1", hasHeaderRow: true, name: "Table", ExcelTableStyle.TableStyleMedium9);
                sheet.Cell(2, 1).Value("B");
                sheet.AddTable("A3:A3", hasHeaderRow: true, name: "Table", ExcelTableStyle.TableStyleMedium9);
                document.Save();
            }
            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var names = wsPart.TableDefinitionParts.Select(t => t.Table!.Name!.Value).ToArray();
                Assert.Contains("Table", names);
                Assert.Contains("Table2", names);
            }
        }

        [Fact]
        public void EnsureValidUniqueTableName_HandlesDigitPrefix() {
            string filePath = Path.Combine(_directoryWithFiles, "Table.Names.Digit.xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("X");
                sheet.AddTable("A1:A1", hasHeaderRow: true, name: "123Report", ExcelTableStyle.TableStyleMedium9);
                document.Save();
            }
            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var tbl = wsPart.TableDefinitionParts.First().Table;
                Assert.Equal("_123Report", tbl!.Name!.Value);
            }
        }

        [Fact]
        public void EnsureValidUniqueTableName_EmptyName_DefaultsToTableWithId() {
            string filePath = Path.Combine(_directoryWithFiles, "Table.Names.Empty.xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("X");
                sheet.AddTable("A1:A1", hasHeaderRow: true, name: string.Empty, ExcelTableStyle.TableStyleMedium9);
                document.Save();
            }
            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var name = wsPart.TableDefinitionParts.First().Table!.Name!.Value!;
                Assert.StartsWith("Table", name);
                Assert.True(name.Length > 0);
            }
        }

        [Fact]
        public void EnsureValidUniqueTableName_VeryLongName_IsTrimmed() {
            string filePath = Path.Combine(_directoryWithFiles, "Table.Names.Long.xlsx");
            string longName = new string('A', 300);
            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("X");
                sheet.AddTable("A1:A1", hasHeaderRow: true, name: longName, ExcelTableStyle.TableStyleMedium9);
                document.Save();
            }
            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var name = wsPart.TableDefinitionParts.First().Table!.Name!.Value!;
                Assert.True(name.Length <= 255);
            }
        }

        [Fact]
        public void EnsureValidUniqueTableName_UnicodeCharacters_ArePreserved() {
            string filePath = Path.Combine(_directoryWithFiles, "Table.Names.Unicode.xlsx");
            string unicodeName = "Nazwa テーブル Имя";
            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("X");
                sheet.AddTable("A1:A1", hasHeaderRow: true, name: unicodeName, ExcelTableStyle.TableStyleMedium9);
                document.Save();
            }
            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var name = wsPart.TableDefinitionParts.First().Table!.Name!.Value!;
                Assert.Contains("Nazwa", name);
                Assert.Contains("テーブル", name);
                Assert.Contains("Имя", name);
                Assert.Contains('_', name); // spaces become underscores
            }
        }

        [Fact]
        public void AddTable_StrictValidation_InvalidCharacters_Throws() {
            string filePath = Path.Combine(_directoryWithFiles, "Table.Names.Strict.Invalid.xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("X");
                Assert.Throws<ArgumentException>(() =>
                    sheet.AddTable("A1:A1", hasHeaderRow: true, name: "Bad Name!", ExcelTableStyle.TableStyleMedium9, includeAutoFilter: true, validationMode: ExcelTableNameValidationMode.Strict));
            }
        }

        [Fact]
        public void AddTable_StrictValidation_DigitPrefix_Throws() {
            string filePath = Path.Combine(_directoryWithFiles, "Table.Names.Strict.Digit.xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("X");
                Assert.Throws<ArgumentException>(() =>
                    sheet.AddTable("A1:A1", hasHeaderRow: true, name: "1Hello", ExcelTableStyle.TableStyleMedium9, includeAutoFilter: true, validationMode: ExcelTableNameValidationMode.Strict));
            }
        }

        [Fact]
        public async Task TableId_Generation_IsThreadSafe_AcrossMultipleWorkbooks() {
            string dir = _directoryWithFiles;
            async Task<string> CreateOneAsync(int idx) {
                await Task.Yield();
                string fp = Path.Combine(dir, $"Table.Concurrent.WB{idx}.xlsx");
                using (var doc = ExcelDocument.Create(fp)) {
                    var s = doc.AddSheet($"S{idx}");
                    s.Cell(1, 1).Value("A");
                    s.Cell(1, 2).Value("B");
                    s.AddTable("A1:B1", hasHeaderRow: true, name: $"T{idx}", ExcelTableStyle.TableStyleMedium9);
                    doc.Save();
                }
                return fp;
            }

            var tasks = Enumerable.Range(0, 6).Select(CreateOneAsync).ToArray();
            var files = await Task.WhenAll(tasks);

            foreach (var file in files) {
                using var ss = SpreadsheetDocument.Open(file, false);
                var ws = ss.WorkbookPart!.WorksheetParts.First();
                Assert.Single(ws.TableDefinitionParts);
            }
        }
    }
}

