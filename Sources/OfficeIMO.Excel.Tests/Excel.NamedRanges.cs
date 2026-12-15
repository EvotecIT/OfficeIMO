using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public class ExcelNamedRangesTests {
        [Fact]
        public void DefinedNamesReachThePackageBeforeDirectReaders() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Formula("Rate*2");
            document.SetNamedRange("Rate", "'Data'!B1");
            document.SetNamedRange("Other", "'Data'!C1");

            using var package = document.SdkSnapshot();
            var formula = Assert.Single(ExcelWorksheetScan.CellFormulas(sheet.GetOrCreateSheetData()));
            Assert.True(formula.CalculateCell);
            string workbookXml;
            using (var reader = new StreamReader(package.WorkbookPart!.GetStream(FileMode.Open, FileAccess.Read))) workbookXml = reader.ReadToEnd();
            Assert.Contains("name=\"Rate\"", workbookXml);
            Assert.Contains("name=\"Other\"", workbookXml);
        }

        [Fact]
        public void CanCreateAndReadNamedRanges() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                document.SetNamedRange("GlobalRange", "'Data'!A1:A2", save: false);
                sheet.SetNamedRange("LocalRange", "A1", save: false);
                document.Save();
            }

            using (var document = ExcelDocument.Load(filePath)) {
                Assert.Equal("'Data'!$A$1:$A$2", document.GetNamedRangeText("GlobalRange"));
                var sheet = document.Sheets.First(s => s.Name == "Data");
                Assert.Equal("$A$1", sheet.GetNamedRangeText("LocalRange"));
            }
            File.Delete(filePath);
        }

        [Fact]
        public void CanDeleteNamedRange() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.SetNamedRange("TempRange", "A1:B2", save: false);
                document.Save();
            }

            using (var document = ExcelDocument.Load(filePath)) {
                var sheet = document.Sheets.First(s => s.Name == "Data");
                Assert.True(sheet.RemoveNamedRange("TempRange", save: false));
                Assert.Null(sheet.GetNamedRange("TempRange"));
                document.Save();
            }
            File.Delete(filePath);
        }

        [Fact]
        public void InvalidA1RangeThrows() {
            using var document = ExcelDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx"));
            document.AddSheet("Data");
            Assert.Throws<ArgumentException>(() => document.SetNamedRange("Bad", "'Data'!A1:A"));
        }

        [Fact]
        public void CanListNamedRanges() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                document.SetNamedRange("GlobalRange", "'Data'!A1:A2", save: false);
                sheet.SetNamedRange("LocalRange", "A1:B2", save: false);
                document.Save();
            }

            using (var document = ExcelDocument.Load(filePath)) {
                var globals = document.GetNamedRanges().Where(range => range.SheetName == null).ToList();
                Assert.Single(globals);
                Assert.Equal("'Data'!$A$1:$A$2", globals.Single(range => range.Name == "GlobalRange").Reference);
                var sheet = document.Sheets.First(s => s.Name == "Data");
                var locals = sheet.GetNamedRanges();
                Assert.Single(locals);
                Assert.Equal("'Data'!$A$1:$B$2", locals.Single(range => range.Name == "LocalRange").Reference);
            }
            File.Delete(filePath);
        }

        [Fact]
        public void SheetLookupFallsBackToWorkbookGlobalNamedRange() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                document.AddSheet("Data");
                document.SetNamedRange("GlobalRange", "'Data'!A1:A2", save: false);
                document.Save();
            }

            using (var document = ExcelDocument.Load(filePath)) {
                var sheet = document.Sheets.First(s => s.Name == "Data");
                Assert.Equal("'Data'!$A$1:$A$2", document.GetNamedRangeText("GlobalRange"));
                Assert.Equal("'Data'!$A$1:$A$2", sheet.GetNamedRangeText("GlobalRange"));
            }
            File.Delete(filePath);
        }

        [Fact]
        public void SheetLookupPrefersLocalNamedRangeOverWorkbookGlobal() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                document.SetNamedRange("SharedRange", "'Data'!A1:A2", save: false);
                sheet.SetNamedRange("SharedRange", "B1:B2", save: false);
                document.Save();
            }

            using (var document = ExcelDocument.Load(filePath)) {
                var sheet = document.Sheets.First(s => s.Name == "Data");
                Assert.Equal("'Data'!$A$1:$A$2", document.GetNamedRangeText("SharedRange"));
                Assert.Equal("$B$1:$B$2", sheet.GetNamedRangeText("SharedRange"));
            }
            File.Delete(filePath);
        }

        [Fact]
        public void RenameNamedRange_StrictValidationFailureKeepsOriginalName() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                document.AddSheet("Data");
                document.SetNamedRange("OriginalName", "'Data'!A1:A2", save: false);

                Assert.Throws<ArgumentException>(() => document.RenameNamedRange("OriginalName", "A1", validationMode: ExcelDefinedNameValidationMode.Strict, save: false));
                Assert.Equal("'Data'!$A$1:$A$2", document.GetNamedRangeText("OriginalName"));
                Assert.Null(document.GetNamedRange("A1"));
            }
            File.Delete(filePath);
        }
    }
}

