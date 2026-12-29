using System.Data;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests
{
    public partial class Excel
    {
        [Fact]
        public void Reader_RejectsWorkbookBufferBeyondConfiguredInputLimit() {
            using var stream = new MemoryStream(new byte[32], writable: false);

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                ExcelDocumentReader.Open(stream, new ExcelReaderOptions { MaxInputBytes = 16 }));

            Assert.Equal("excel", exception.Owner);
            Assert.Equal(nameof(ExcelReaderOptions.MaxInputBytes), exception.LimitName);
            Assert.Equal(16, exception.Limit);
            Assert.Contains("configured maximum size", exception.InnerException!.Message, StringComparison.Ordinal);
        }

        [Fact]
        public void PivotTable_RejectsSharedItemDiscoveryOverAnAlmostEmptyRange()
        {
            using var stream = new MemoryStream();
            using ExcelDocument document = ExcelDocument.Create(stream);
            ExcelSheet sheet = document.AddSheet("Data");
            string[] rowFields = Enumerable.Range(1, 11).Select(field => "Field " + field).ToArray();
            for (int field = 0; field < rowFields.Length; field++) sheet.Cell(1, field + 1).Value(rowFields[field]);
            sheet.Cell(1, 12).Value("Value");
            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() => sheet.AddPivotTable("A1:L1048576", "N2", options: new ExcelPivotTableOptions { RowFields = rowFields, DataFields = new[] { new ExcelPivotDataField("Value", ExcelPivotDataFunction.Sum) } }));
            Assert.Contains("without the empty rows and columns", exception.Message, StringComparison.Ordinal);
        }

        [Fact]
        public void AppendDataTable_ScansOutOfOrderRowsAndRejectsStyleOnlyTargetCells() {
            using var stream = new MemoryStream();
            using ExcelDocument document = ExcelDocument.Create(stream);
            ExcelSheet sheet = document.AddSheet("Sales");
            sheet.AddTable(CreateSalesTable(), new OfficeIMO.Excel.ExcelTableOptions { Name = "SalesTable" }, row: 1, column: 1);

            ExcelWorksheetGrid grid = sheet.GetWorksheetGridIncludingPendingCells();
            grid.AppendRow().RowIndex = uint.MaxValue;
            ExcelGridRow target = grid.AppendRow();
            target.RowIndex = 3U;
            target.Append(new ExcelGridCell { Reference = "A3", StyleIndex = 0U });

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                sheet.AppendDataTableToTable(CreateAppendTable(), "SalesTable"));

            Assert.Contains("A3", exception.Message, StringComparison.Ordinal);
        }

        [Fact]
        public void AppendDataTable_UsesExplicitCellReferencesWhenRowMetadataIsHostile() {
            AssertAppendRejectsExplicitTargetCell(null);
            AssertAppendRejectsExplicitTargetCell(uint.MaxValue);
            AssertAppendRejectsExplicitTargetCell(99U);
        }

        [Fact]
        public void AppendDataTable_RejectsTargetRangeMetadataWithoutMaterializedCells() {
            using var stream = new MemoryStream();
            using ExcelDocument source = ExcelDocument.Create(stream);
            source.AddSheet("Sales").AddTable(CreateSalesTable(), new OfficeIMO.Excel.ExcelTableOptions { Name = "SalesTable" }, row: 1, column: 1);
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package =>
                package.WorkbookPart!.WorksheetParts.Single().Worksheet.AppendChild(new Hyperlinks(new Hyperlink { Reference = "A3" })));
            ExcelSheet sheet = document["Sales"];

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                sheet.AppendDataTableToTable(CreateAppendTable(), "SalesTable"));

            Assert.Contains("hyperlink", exception.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Save_IgnoresOutOfRangeDeclaredRowsWhenRebuildingWorksheetDimension() {
            string filePath = Path.Combine(_directoryWithFiles, "SecurityBatch11.InvalidDimensionRow.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("safe");
                ExcelGridRow invalidRow = sheet.GetOrCreateSheetData().AppendRow();
                invalidRow.RowIndex = uint.MaxValue;
                invalidRow.Append(new ExcelGridCell { ValueText = "attacker" });
                document.Save();
            }

            using SpreadsheetDocument package = SpreadsheetDocument.Open(filePath, false);
            Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet;
            Assert.Equal("A1", worksheet.GetFirstChild<SheetDimension>()!.Reference!.Value);
            Assert.Contains(worksheet.GetFirstChild<SheetData>()!.Elements<Row>(), row => row.RowIndex?.Value == uint.MaxValue);
        }

        [Fact]
        public void SharedStringCleanup_ConvertsOutOfRangeIndexesWithoutExpandingTheTable() {
            using var stream = new MemoryStream();
            using ExcelDocument document = ExcelDocument.Create(stream);
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("safe");
            ExcelGridCell cell = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()).Single();
            cell.ValueType = ExcelCellValueType.SharedString;
            cell.ValueText = int.MaxValue.ToString(System.Globalization.CultureInfo.InvariantCulture);

            document.CleanupStyleAndSharedStringArtifacts(save: false);

            Assert.Equal(ExcelCellValueType.InlineString, cell.ValueType!.Value);
            SharedStringTable sharedStrings = document.SdkWorkbookPart().SharedStringTablePart!.SharedStringTable!;
            Assert.Single(sharedStrings.Elements<SharedStringItem>());
            Assert.Equal("safe", sharedStrings.Elements<SharedStringItem>().Single().InnerText);
        }

        private static DataTable CreateSalesTable() {
            var table = new DataTable();
            table.Columns.Add("Region", typeof(string));
            table.Columns.Add("Revenue", typeof(int));
            table.Rows.Add("NA", 100);
            return table;
        }

        private static DataTable CreateAppendTable() {
            var table = new DataTable();
            table.Columns.Add("Region", typeof(string));
            table.Columns.Add("Revenue", typeof(int));
            table.Rows.Add("EU", 200);
            return table;
        }

        private static void AssertAppendRejectsExplicitTargetCell(uint? declaredRowIndex) {
            using var stream = new MemoryStream();
            using ExcelDocument document = ExcelDocument.Create(stream);
            ExcelSheet sheet = document.AddSheet("Sales");
            sheet.AddTable(CreateSalesTable(), new OfficeIMO.Excel.ExcelTableOptions { Name = "SalesTable" }, row: 1, column: 1);

            ExcelGridRow hostileRow = sheet.GetWorksheetGridIncludingPendingCells().AppendRow();
            hostileRow.RowIndex = declaredRowIndex;
            hostileRow.Append(new ExcelGridCell {
                Reference = "A3",
                CellFormula = new ExcelGridFormula("1+1")
            });

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                sheet.AppendDataTableToTable(CreateAppendTable(), "SalesTable"));

            Assert.Contains("A3", exception.Message, StringComparison.Ordinal);
        }
    }
}
