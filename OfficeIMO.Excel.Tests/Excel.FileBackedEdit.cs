using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_FileBackedEdit_PersistsExplicitlyWithoutChangingLoadFastPath() {
            string path = Path.Combine(_directoryWithFiles, "FileBackedEdit.xlsx");
            using (var created = ExcelDocument.Create()) {
                created.AddSheet("Data").Cell(1, 1).SetValue("before");
                created.Save(path);
            }

            using (ExcelDocument document = ExcelDocument.OpenFileBacked(path)) {
                Assert.True(document.UsesFileBackedPackage);
                document.Sheets[0].Cell(1, 1).SetValue("after");
                document.Save();
                Assert.True(document.UsesFileBackedPackage);
            }

            using ExcelDocument loaded = ExcelDocument.Load(path);
            Assert.False(loaded.UsesFileBackedPackage);
            Assert.True(loaded.Sheets[0].TryGetCellValueSnapshot(1, 1, out ExcelNativeCellValueInfo? value));
            Assert.Equal("after", value!.Text);
        }

        [Fact]
        public void Test_FileBackedEdit_EnforcesBudgetAndCancellationBeforeOpen() {
            string path = Path.Combine(_directoryWithFiles, "FileBackedBudget.xlsx");
            using (var created = ExcelDocument.Create()) {
                created.AddSheet("Data").Cell(1, 1).SetValue("value");
                created.Save(path);
            }

            Assert.Throws<InvalidDataException>(() => ExcelDocument.OpenFileBacked(path,
                new ExcelLoadOptions { MaxInputBytes = 1 }));

            using var cancellation = new CancellationTokenSource();
            cancellation.Cancel();
            Assert.Throws<OperationCanceledException>(() =>
                ExcelDocument.OpenFileBacked(path, cancellationToken: cancellation.Token));
        }

        [Fact]
        public void Test_FileBackedEdit_SaveOnDisposeUsesAssociatedPath() {
            string path = Path.Combine(_directoryWithFiles, "FileBackedSaveOnDispose.xlsx");
            using (var created = ExcelDocument.Create()) {
                created.AddSheet("Data").Cell(1, 1).SetValue(1);
                created.Save(path);
            }

            using (ExcelDocument document = ExcelDocument.OpenFileBacked(path, new ExcelLoadOptions {
                PersistenceMode = DocumentPersistenceMode.SaveOnDispose
            })) {
                document.Sheets[0].Cell(1, 1).SetValue(2);
            }

            using ExcelDocument loaded = ExcelDocument.Load(path);
            Assert.True(loaded.Sheets[0].TryGetCellValueSnapshot(1, 1, out ExcelNativeCellValueInfo? value));
            Assert.Equal("2", value!.Text);
        }

        [Fact]
        public void Test_FileBackedEdit_SaveUsesTemporaryBudgetWithoutManagedPackageLimit() {
            string path = Path.Combine(_directoryWithFiles, "FileBackedSaveBudget.xlsx");
            using (var created = ExcelDocument.Create()) {
                created.AddSheet("Data").Cell(1, 1).SetValue("before");
                created.Save(path);
            }

            using (ExcelDocument document = ExcelDocument.OpenFileBacked(path)) {
                document.Sheets[0].Cell(1, 1).SetValue("after");
                Assert.Throws<IOException>(() => document.Save(new ExcelSaveOptions {
                    MaxInMemoryPackageBytes = null,
                    MaxTemporaryPackageBytes = 1
                }));

                document.Save(new ExcelSaveOptions {
                    MaxInMemoryPackageBytes = 1,
                    MaxTemporaryPackageBytes = null,
                    ValidateOpenXml = true
                });
                Assert.True(document.UsesFileBackedPackage);
            }

            using ExcelDocument loaded = ExcelDocument.Load(path);
            Assert.Equal("after", loaded.Sheets[0].Cell(1, 1).GetValue<string>());
        }

        [Fact]
        public void Test_FileBackedEdit_PreservesCarriageReturnsInLoadedWorksheet() {
            const string value = "First\r\nSecond\rThird\nFourth";
            string path = Path.Combine(_directoryWithFiles, "FileBackedCarriageReturns.xlsx");
            using (var created = ExcelDocument.Create()) {
                var sheet = created.AddSheet("Text");
                sheet.Cell(1, 1).SetValue(value);
                sheet.Cell(1, 2).SetValue("inline");
                sheet.Cell(1, 3).SetValue("plain");
                var cells = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                    .ToDictionary(cell => cell.Reference!);
                cells["B1"].ValueText = null;
                cells["B1"].ValueType = ExcelCellValueType.InlineString;
                var inline = cells["B1"].GetOrCreateInlineString();
                inline.Append(inline.CreateElement(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.SpreadsheetML, "t")).SetInnerText(value);
                cells["C1"].ValueType = ExcelCellValueType.String;
                cells["C1"].ValueText = value;
                sheet.MarkRequiresSavePreparation();
                created.Save(path, new ExcelSaveOptions { DisableFastPackageWriter = true });
            }

            using (ExcelDocument document = ExcelDocument.OpenFileBacked(path)) {
                document.Sheets[0].Cell(2, 1).SetValue("edited");
                document.Save(new ExcelSaveOptions { ValidateOpenXml = true });
            }

            using (var package = SpreadsheetDocument.Open(path, false)) {
                WorkbookPart workbook = package.WorkbookPart!;
                var writtenCells = workbook.WorksheetParts.Single().Worksheet
                    .Descendants<Cell>()
                    .ToDictionary(cell => cell.CellReference!.Value!);
                int sharedStringIndex = int.Parse(
                    writtenCells["A1"].CellValue!.Text,
                    CultureInfo.InvariantCulture);
                Assert.Equal(value, workbook.SharedStringTablePart!.SharedStringTable!
                    .Elements<SharedStringItem>().ElementAt(sharedStringIndex).InnerText);
                Assert.Equal(value, writtenCells["B1"].InlineString!.InnerText);
                Assert.Equal(value, writtenCells["C1"].CellValue!.Text);
            }

            using var reopened = ExcelDocument.Load(path);
            for (int column = 1; column <= 3; column++) {
                Assert.True(reopened["Text"].TryGetCellText(1, column, out string actual));
                Assert.Equal(value, actual);
            }
        }
    }
}
