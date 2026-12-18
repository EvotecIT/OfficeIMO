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
                created.AddSheet("Data").Cell(1, 1).Value("before");
                created.Save(path);
            }

            using (ExcelDocument document = ExcelDocument.OpenFileBacked(path)) {
                Assert.True(document.UsesFileBackedPackage);
                document.Sheets[0].Cell(1, 1).Value("after");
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
                created.AddSheet("Data").Cell(1, 1).Value("value");
                created.Save(path);
            }

            Assert.Equal("MaxInputBytes", Assert.Throws<OfficeLimitExceededException>(() => ExcelDocument.OpenFileBacked(path,
                new ExcelLoadOptions { MaxInputBytes = 1 })).LimitName);

            using var cancellation = new CancellationTokenSource();
            cancellation.Cancel();
            Assert.Throws<OperationCanceledException>(() =>
                ExcelDocument.OpenFileBacked(path, cancellationToken: cancellation.Token));
        }

        [Fact]
        public void Test_FileBackedEdit_SaveOnDisposeUsesAssociatedPath() {
            string path = Path.Combine(_directoryWithFiles, "FileBackedSaveOnDispose.xlsx");
            using (var created = ExcelDocument.Create()) {
                created.AddSheet("Data").Cell(1, 1).Value(1);
                created.Save(path);
            }

            using (ExcelDocument document = ExcelDocument.OpenFileBacked(path, new ExcelLoadOptions {
                PersistenceMode = OfficeDocumentPersistenceMode.SaveOnDispose
            })) {
                document.Sheets[0].Cell(1, 1).Value(2);
            }

            using ExcelDocument loaded = ExcelDocument.Load(path);
            Assert.True(loaded.Sheets[0].TryGetCellValueSnapshot(1, 1, out ExcelNativeCellValueInfo? value));
            Assert.Equal("2", value!.Text);
        }

        [Fact]
        public void Test_FileBackedEdit_SaveUsesTemporaryBudgetWithoutManagedPackageLimit() {
            string path = Path.Combine(_directoryWithFiles, "FileBackedSaveBudget.xlsx");
            using (var created = ExcelDocument.Create()) {
                created.AddSheet("Data").Cell(1, 1).Value("before");
                created.Save(path);
            }

            using (ExcelDocument document = ExcelDocument.OpenFileBacked(path)) {
                document.Sheets[0].Cell(1, 1).Value("after");
                Assert.Equal("MaxTemporaryPackageBytes", Assert.Throws<OfficeLimitExceededException>(() => document.Save(new ExcelSaveOptions {
                    MaxInMemoryPackageBytes = null,
                    MaxTemporaryPackageBytes = 1
                })).LimitName);

                document.Save(new ExcelSaveOptions {
                    MaxInMemoryPackageBytes = 1,
                    MaxTemporaryPackageBytes = null,
                    ValidatePackage = true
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
                sheet.Cell(1, 1).Value(value);
                sheet.Cell(1, 2).Value("inline");
                sheet.Cell(1, 3).Value("plain");
                var cells = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                    .ToDictionary(cell => cell.Reference!);
                cells["B1"].ValueText = null;
                cells["B1"].ValueType = ExcelCellValueType.InlineString;
                var inline = cells["B1"].GetOrCreateInlineString();
                inline.Append(inline.CreateElement(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.SpreadsheetML, "t")).SetInnerText(value);
                cells["C1"].ValueType = ExcelCellValueType.String;
                cells["C1"].ValueText = value;
                sheet.MarkRequiresSavePreparation();
                created.Save(path, new ExcelSaveOptions { FastPackageWriter = false });
            }

            using (ExcelDocument document = ExcelDocument.OpenFileBacked(path)) {
                document.Sheets[0].Cell(2, 1).Value("edited");
                document.Save(new ExcelSaveOptions { ValidatePackage = true });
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
