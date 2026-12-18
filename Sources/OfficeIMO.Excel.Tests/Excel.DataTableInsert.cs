using System.Data;
using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>
    /// Tests for inserting DataTable content with mixed null values.
    /// </summary>
    public partial class Excel {
        [Fact]
        public void Test_InsertDataTable_CellReadsMaterializeADeferredInsertion() {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Data");
            using (var table = new DataTable()) {
                table.Columns.Add("Code", typeof(string));
                table.Rows.Add("00127");
                sheet.WriteData(table, includeHeaderRow: false);
            }

            Assert.Equal("00127", sheet.Cell(1, 1).GetFormattedText());
            Assert.Equal("00127", sheet.Cell(1, 1).GetValue<string>());
        }

        [Fact]
        public void Test_InsertDataTable_BlanksMaintainNumericAndDateTypes() {
            string filePath = Path.Combine(_directoryWithFiles, "DataTableNulls.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");

                var table = new DataTable();
                table.Columns.Add("Id", typeof(int));
                table.Columns.Add("Amount", typeof(double));
                table.Columns.Add("Date", typeof(DateTime));

                table.Rows.Add(1, 10.5, new DateTime(2024, 1, 1));

                var second = table.NewRow();
                second["Id"] = 2;
                second["Amount"] = DBNull.Value;
                second["Date"] = new DateTime(2024, 1, 2);
                table.Rows.Add(second);

                var third = table.NewRow();
                third["Id"] = 3;
                third["Amount"] = 5.75;
                third["Date"] = DBNull.Value;
                table.Rows.Add(third);

                sheet.WriteData(table, includeHeaderRow: true);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var cells = worksheetPart.Worksheet.Descendants<Cell>().ToList();

                Cell GetCell(string reference) {
                    return cells.First(c => c.CellReference == reference);
                }

                void AssertNumericCell(Cell cell) {
                    Assert.True(cell.DataType == null || cell.DataType.Value == CellValues.Number);
                }

                var amountRow2 = GetCell("B2");
                AssertNumericCell(amountRow2);
                Assert.Equal(10.5.ToString(CultureInfo.InvariantCulture), amountRow2.CellValue!.Text);

                var dateRow2 = GetCell("C2");
                AssertNumericCell(dateRow2);
                AssertRoundTripNumericText(new DateTime(2024, 1, 1).ToOADate(), dateRow2.CellValue!.Text);

                var amountRow3 = cells.SingleOrDefault(cell => cell.CellReference == "B3");
                Assert.Null(amountRow3?.DataType);
                Assert.Null(amountRow3?.CellValue);

                var dateRow3 = GetCell("C3");
                AssertNumericCell(dateRow3);
                AssertRoundTripNumericText(new DateTime(2024, 1, 2).ToOADate(), dateRow3.CellValue!.Text);

                var amountRow4 = GetCell("B4");
                AssertNumericCell(amountRow4);
                Assert.Equal(5.75.ToString(CultureInfo.InvariantCulture), amountRow4.CellValue!.Text);

                var dateRow4 = cells.SingleOrDefault(cell => cell.CellReference == "C4");
                Assert.Null(dateRow4?.DataType);
                Assert.Null(dateRow4?.CellValue);
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_InsertDataTable_TimeSpanColumnGetsDurationFormat() {
            string filePath = Path.Combine(_directoryWithFiles, "DataTableDurations.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Durations");

                var table = new DataTable();
                table.Columns.Add("Task", typeof(string));
                table.Columns.Add("Elapsed", typeof(TimeSpan));

                table.Rows.Add("Build", TimeSpan.FromMinutes(90));
                table.Rows.Add("QA", new TimeSpan(2, 15, 30));

                sheet.WriteData(table, includeHeaderRow: true);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var workbookPart = spreadsheet.WorkbookPart!;
                var worksheetPart = workbookPart.WorksheetParts.First();

                Cell GetCell(string reference) => worksheetPart.Worksheet.Descendants<Cell>()
                    .First(c => c.CellReference == reference);

                var durationCell = GetCell("B2");
                Assert.True(durationCell.DataType == null || durationCell.DataType.Value == CellValues.Number);
                AssertRoundTripNumericText(TimeSpan.FromMinutes(90).TotalDays, durationCell.CellValue!.Text);

                var stylesPart = workbookPart.WorkbookStylesPart;
                Assert.NotNull(stylesPart);

                var numberingFormats = stylesPart!.Stylesheet?.NumberingFormats?.Elements<NumberingFormat>()
                    .Where(n => n.FormatCode != null)
                    .ToList();
                Assert.NotNull(numberingFormats);

                var durationFormat = numberingFormats!.FirstOrDefault(n => string.Equals(n.FormatCode!.Value, "[h]:mm:ss", StringComparison.Ordinal));
                Assert.NotNull(durationFormat);

                uint numFmtId = durationFormat!.NumberFormatId!.Value;

                var cellFormats = stylesPart.Stylesheet!.CellFormats!.Elements<CellFormat>().ToList();
                int formatIndex = cellFormats.FindIndex(cf => cf.NumberFormatId != null && cf.NumberFormatId.Value == numFmtId && cf.ApplyNumberFormat?.Value == true);
                Assert.True(formatIndex >= 0, "Duration cell format should be registered.");

                Assert.NotNull(durationCell.StyleIndex);
                Assert.Equal((uint)formatIndex, durationCell.StyleIndex!.Value);

                var secondDuration = GetCell("B3");
                Assert.True(secondDuration.DataType == null || secondDuration.DataType.Value == CellValues.Number);
                AssertRoundTripNumericText(new TimeSpan(2, 15, 30).TotalDays, secondDuration.CellValue!.Text);
                Assert.Equal(durationCell.StyleIndex!.Value, secondDuration.StyleIndex!.Value);
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_InsertDataTable_WritesCellsImmediately() {
            string filePath = Path.Combine(_directoryWithFiles, "DataTableImmediateCells.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");

                var table = new DataTable();
                table.Columns.Add("Name", typeof(string));
                table.Columns.Add("Amount", typeof(int));
                table.Rows.Add("Alpha", 10);

                sheet.WriteData(table, includeHeaderRow: true);

                Assert.True(sheet.TryGetCellText(1, 1, out var header));
                Assert.Equal("Name", header);
                Assert.True(sheet.TryGetCellText(2, 1, out var value));
                Assert.Equal("Alpha", value);
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_InsertTabularRowSourceForDeferredMaterialization_FailedSourceDoesNotMutateWorksheet() {
            string filePath = Path.Combine(_directoryWithFiles, "TabularSourceFailedImportAtomic.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Existing");

                var source = new ThrowingTabularRowSource();
                var exception = Assert.Throws<InvalidOperationException>(() =>
                    sheet.TryInsertTabularRowSourceForDeferredMaterialization(source, startRow: 2, startColumn: 1, includeHeaderRow: true));

                Assert.Equal("Synthetic row failure.", exception.Message);
                Assert.True(sheet.TryGetCellText(1, 1, out var existing));
                Assert.Equal("Existing", existing);
                Assert.False(sheet.TryGetCellText(2, 1, out _));
                Assert.False(sheet.TryGetCellText(3, 1, out _));
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_InsertTabularRowSourceAsTable_FallbackPreservesRuntimeCellTypes() {
            string filePath = Path.Combine(_directoryWithFiles, "TabularSourceFallbackTypes.xlsx");
            var recorded = new DateTime(2026, 8, 12, 14, 30, 0, DateTimeKind.Unspecified);
            var duration = new TimeSpan(2, 15, 30);

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(10, 1).Value("Existing");

                string range = sheet.InsertTabularRowSourceAsTable(
                    new TypedTabularRowSource(recorded, duration),
                    tableName: "TypedFallback");

                Assert.Equal("A1:D2", range);
                Assert.True(sheet.TryGetCellText(10, 1, out string? existing));
                Assert.Equal("Existing", existing);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var cells = worksheetPart.Worksheet.Descendants<Cell>().ToList();

                Cell GetCell(string reference) => cells.First(cell => cell.CellReference == reference);

                Cell recordedCell = GetCell("B2");
                Assert.True(recordedCell.DataType == null || recordedCell.DataType.Value == CellValues.Number);
                AssertRoundTripNumericText(recorded.ToOADate(), recordedCell.CellValue!.Text);
                Assert.NotNull(recordedCell.StyleIndex);

                Cell durationCell = GetCell("C2");
                Assert.True(durationCell.DataType == null || durationCell.DataType.Value == CellValues.Number);
                AssertRoundTripNumericText(duration.TotalDays, durationCell.CellValue!.Text);
                Assert.NotNull(durationCell.StyleIndex);

                Cell amountCell = GetCell("D2");
                Assert.True(amountCell.DataType == null || amountCell.DataType.Value == CellValues.Number);
                Assert.Equal("42", amountCell.CellValue!.Text);
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_InsertDataSet_CreatesWorksheetPerTableWithSafeNames() {
            string filePath = Path.Combine(_directoryWithFiles, "DataSetImport.xlsx");

            var dataSet = new DataSet("HtmlTables");
            var sales = new DataTable("Sales:2026");
            sales.Columns.Add("Region", typeof(string));
            sales.Columns.Add("Revenue", typeof(decimal));
            sales.Rows.Add("North", 12.5m);
            dataSet.Tables.Add(sales);

            var details = new DataTable("Details");
            details.Columns.Add("Name", typeof(string));
            details.Rows.Add("A");
            dataSet.Tables.Add(details);

            using (var document = ExcelDocument.Create(filePath)) {
                var results = document.InsertDataSet(dataSet, autoFit: true);

                Assert.Equal(2, results.Count);
                Assert.Equal("Sales_2026", results[0].SheetName);
                Assert.Equal("Sales_2026", results[0].TableName);
                Assert.Equal("A1:B2", results[0].Range);
                Assert.Equal(1, results[0].RowCount);
                Assert.Equal(2, results[0].ColumnCount);
                Assert.Equal("Details", results[1].SheetName);
                Assert.Equal("Details", results[1].TableName);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var sheets = spreadsheet.WorkbookPart!.Workbook.Sheets!.Elements<Sheet>().ToList();
                Assert.Contains(sheets, sheet => sheet.Name?.Value == "Sales_2026");
                Assert.Contains(sheets, sheet => sheet.Name?.Value == "Details");

                var tableReferences = spreadsheet.WorkbookPart.WorksheetParts
                    .SelectMany(part => part.TableDefinitionParts)
                    .Select(part => part.Table?.Reference?.Value)
                    .ToList();
                Assert.Contains("A1:B2", tableReferences);
                Assert.Contains("A1:A2", tableReferences);
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_InsertDataSet_ReturnsActualUniqueTableNames() {
            string filePath = Path.Combine(_directoryWithFiles, "DataSetImportUniqueTables.xlsx");

            var dataSet = new DataSet("DuplicateTables");
            var first = new DataTable("Sales:2026");
            first.Columns.Add("Region", typeof(string));
            first.Rows.Add("North");
            dataSet.Tables.Add(first);

            var second = new DataTable("Sales/2026");
            second.Columns.Add("Region", typeof(string));
            second.Rows.Add("South");
            dataSet.Tables.Add(second);

            using (var document = ExcelDocument.Create(filePath)) {
                var results = document.InsertDataSet(dataSet);

                Assert.Equal("Sales_2026", results[0].SheetName);
                Assert.Equal("Sales_2026", results[0].TableName);
                Assert.Equal("Sales_2026 (2)", results[1].SheetName);
                Assert.Equal("Sales_20262", results[1].TableName);
                document.Save();
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                var tables = document.GetTables().OrderBy(table => table.SheetIndex).ToList();
                Assert.Equal(new[] { "Sales_2026", "Sales_20262" }, tables.Select(table => table.Name).ToArray());
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_InsertDataSet_CanImportPlainRangesWithoutTables() {
            string filePath = Path.Combine(_directoryWithFiles, "DataSetImportPlainRanges.xlsx");

            var dataSet = new DataSet("PlainRanges");
            var first = new DataTable("One");
            first.Columns.Add("Name", typeof(string));
            first.Rows.Add("Alpha");
            dataSet.Tables.Add(first);

            var second = new DataTable();
            second.Columns.Add("Amount", typeof(int));
            second.Rows.Add(5);
            dataSet.Tables.Add(second);

            using (var document = ExcelDocument.Create(filePath)) {
                var results = document.InsertDataSet(dataSet, createTables: false, includeHeaderRow: false);

                Assert.Equal(2, results.Count);
                Assert.Equal("One", results[0].SheetName);
                Assert.Null(results[0].TableName);
                Assert.Equal("A1:A1", results[0].Range);
                Assert.Equal("Table1", results[1].SheetName);
                Assert.Null(results[1].TableName);
                document.Save();
                Assert.Equal(ExcelSavePackageWriter.DirectDataSetPackage, document.LastSaveDiagnostics.Writer);
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                Assert.Empty(spreadsheet.WorkbookPart!.WorksheetParts.SelectMany(part => part.TableDefinitionParts));

                var sheets = spreadsheet.WorkbookPart.Workbook.Sheets!.Elements<Sheet>().ToList();
                Assert.Contains(sheets, sheet => sheet.Name?.Value == "One");
                Assert.Contains(sheets, sheet => sheet.Name?.Value == "Table1");
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_InsertDataSet_HeaderlessEmptyTable_DoesNotCreateTableOrFakeRange() {
            string filePath = Path.Combine(_directoryWithFiles, "DataSetImportHeaderlessEmpty.xlsx");

            var dataSet = new DataSet("Empty");
            var empty = new DataTable("EmptyTable");
            empty.Columns.Add("Name", typeof(string));
            dataSet.Tables.Add(empty);

            using (var document = ExcelDocument.Create(filePath)) {
                var result = Assert.Single(document.InsertDataSet(dataSet, includeHeaderRow: false));

                Assert.Equal("EmptyTable", result.SheetName);
                Assert.Null(result.TableName);
                Assert.Equal(string.Empty, result.Range);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.Single();
                Assert.Empty(worksheetPart.TableDefinitionParts);
                Assert.Empty(worksheetPart.Worksheet.Descendants<Cell>());
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_InsertDataSet_ZeroColumnPlainRange_ReturnsEmptyRange() {
            string filePath = Path.Combine(_directoryWithFiles, "DataSetImportZeroColumn.xlsx");

            var dataSet = new DataSet("ZeroColumn");
            var empty = new DataTable("NoColumns");
            empty.Rows.Add(empty.NewRow());
            dataSet.Tables.Add(empty);

            using (var document = ExcelDocument.Create(filePath)) {
                var result = Assert.Single(document.InsertDataSet(dataSet, createTables: false));

                Assert.Equal("NoColumns", result.SheetName);
                Assert.Null(result.TableName);
                Assert.Equal(string.Empty, result.Range);
                Assert.Equal(1, result.RowCount);
                Assert.Equal(0, result.ColumnCount);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.Single();
                Assert.Empty(worksheetPart.TableDefinitionParts);
                Assert.Empty(worksheetPart.Worksheet.Descendants<Cell>());
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_InsertDataSet_HeaderlessNoRowsPlainRange_ReturnsEmptyRange() {
            string filePath = Path.Combine(_directoryWithFiles, "DataSetImportHeaderlessNoRows.xlsx");

            var dataSet = new DataSet("Headerless");
            var empty = new DataTable("EmptyRange");
            empty.Columns.Add("Name", typeof(string));
            dataSet.Tables.Add(empty);

            using (var document = ExcelDocument.Create(filePath)) {
                var result = Assert.Single(document.InsertDataSet(dataSet, createTables: false, includeHeaderRow: false));

                Assert.Equal(string.Empty, result.Range);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.Single();
                Assert.Empty(worksheetPart.Worksheet.Descendants<Cell>());
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_InsertDataReader_StreamsRowsAndCreatesTable() {
            string filePath = Path.Combine(_directoryWithFiles, "DataReaderImport.xlsx");

            var source = new DataTable("ReaderData");
            source.Columns.Add("Name", typeof(string));
            source.Columns.Add("Amount", typeof(decimal));
            source.Columns.Add("When", typeof(DateTime));
            source.Rows.Add("Alpha", 10.25m, new DateTime(2026, 1, 2, 3, 4, 0));
            source.Rows.Add("Beta", 20.50m, new DateTime(2026, 1, 3, 4, 5, 0));

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Reader");
                using IDataReader reader = source.CreateDataReader();
                string range = sheet.InsertDataReader(reader, tableName: "ReaderTable", autoFit: true).Range;

                Assert.Equal("A1:C3", range);
                Assert.True(sheet.TryGetCellText(2, 1, out var name));
                Assert.Equal("Alpha", name);
                Assert.Equal("A1:C3", sheet.GetTableRange("ReaderTable"));
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var table = worksheetPart.TableDefinitionParts.Single().Table!;
                Assert.Equal("A1:C3", table.Reference?.Value);
                Assert.Equal("ReaderTable", table.Name?.Value);

                Cell dateCell = worksheetPart.Worksheet.Descendants<Cell>().First(cell => cell.CellReference == "C2");
                Assert.True(dateCell.DataType == null || dateCell.DataType.Value == CellValues.Number);
                AssertRoundTripNumericText(new DateTime(2026, 1, 2, 3, 4, 0).ToOADate(), dateCell.CellValue!.Text);
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_InsertDataReader_HeaderlessEmptyReader_ReturnsEmptyRangeAndNoTable() {
            string filePath = Path.Combine(_directoryWithFiles, "DataReaderImportHeaderlessEmpty.xlsx");

            var source = new DataTable("ReaderData");
            source.Columns.Add("Name", typeof(string));
            source.Columns.Add("Amount", typeof(decimal));

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Reader");
                using IDataReader reader = source.CreateDataReader();
                string range = sheet.InsertDataReader(reader, includeHeaderRow: false, tableName: "ReaderTable").Range;

                Assert.Equal(string.Empty, range);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.Single();
                Assert.Empty(worksheetPart.TableDefinitionParts);
                Assert.Empty(worksheetPart.Worksheet.Descendants<Cell>());
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_AppendDataTableToTable_ExtendsTableAndMapsColumnsByHeader() {
            string filePath = Path.Combine(_directoryWithFiles, "DataTableAppendTable.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Sales");

                var table = new DataTable();
                table.Columns.Add("Region", typeof(string));
                table.Columns.Add("Revenue", typeof(int));
                table.Rows.Add("NA", 100);
                table.Rows.Add("EMEA", 120);

                Assert.Equal("A1:B3", sheet.AddTable(table, new OfficeIMO.Excel.ExcelTableOptions { Name = "SalesTable" }, row: 1, column: 1).Range!);

                var append = new DataTable();
                append.Columns.Add("Revenue", typeof(int));
                append.Columns.Add("Region", typeof(string));
                append.Rows.Add(150, "APAC");
                append.Rows.Add(175, "LATAM");

                Assert.Equal("A1:B5", sheet.AppendDataTableToTable(append, "SalesTable"));
                Assert.Equal("A1:B5", sheet.GetTableRange("SalesTable"));
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                TableDefinitionPart tablePart = worksheetPart.TableDefinitionParts.First();
                Assert.Equal("A1:B5", tablePart.Table.Reference!.Value);
                Assert.Equal("A1:B5", tablePart.Table.GetFirstChild<AutoFilter>()!.Reference!.Value);

                Assert.Equal("APAC", GetCellText(spreadsheet, worksheetPart, "A4"));
                Assert.Equal("150", GetCellText(spreadsheet, worksheetPart, "B4"));
                Assert.Equal("LATAM", GetCellText(spreadsheet, worksheetPart, "A5"));
                Assert.Equal("175", GetCellText(spreadsheet, worksheetPart, "B5"));
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
                Assert.Equal("A1:B5", document.Sheets[0].GetTableRange("SalesTable"));
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_AppendDataTableToTable_ThrowsWhenColumnIsMissing() {
            string filePath = Path.Combine(_directoryWithFiles, "DataTableAppendTableMissingColumn.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Sales");

                var table = new DataTable();
                table.Columns.Add("Region", typeof(string));
                table.Columns.Add("Revenue", typeof(int));
                table.Rows.Add("NA", 100);
                sheet.AddTable(table, new OfficeIMO.Excel.ExcelTableOptions { Name = "SalesTable" }, row: 1, column: 1);

                var append = new DataTable();
                append.Columns.Add("Region", typeof(string));
                append.Columns.Add("Amount", typeof(int));
                append.Rows.Add("APAC", 150);

                var exception = Assert.Throws<ArgumentException>(() => sheet.AppendDataTableToTable(append, "SalesTable"));
                Assert.Contains("Revenue", exception.Message);
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_AppendDataTableToTable_ThrowsWhenColumnCountDoesNotMatch() {
            string filePath = Path.Combine(_directoryWithFiles, "DataTableAppendTableColumnCountMismatch.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Sales");

                var table = new DataTable();
                table.Columns.Add("Region", typeof(string));
                table.Columns.Add("Revenue", typeof(int));
                table.Rows.Add("NA", 100);
                sheet.AddTable(table, new OfficeIMO.Excel.ExcelTableOptions { Name = "SalesTable" }, row: 1, column: 1);

                var append = new DataTable();
                append.Columns.Add("Region", typeof(string));
                append.Rows.Add("APAC");

                var exception = Assert.Throws<ArgumentException>(() => sheet.AppendDataTableToTable(append, "SalesTable"));
                Assert.Contains("1 columns", exception.Message);
                Assert.Contains("2 columns", exception.Message);
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_AppendDataTableToTable_HeaderlessTableUsesPositionalMapping() {
            string filePath = Path.Combine(_directoryWithFiles, "DataTableAppendTableHeaderless.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Sales");

                var table = new DataTable();
                table.Columns.Add("Region", typeof(string));
                table.Columns.Add("Revenue", typeof(int));
                table.Rows.Add("NA", 100);

                Assert.Equal("A1:B1", sheet.AddTable(table, new OfficeIMO.Excel.ExcelTableOptions { IncludeHeaderRow = false, Name = "HeaderlessSales" }, row: 1, column: 1).Range!);

                var append = new DataTable();
                append.Columns.Add("Region", typeof(string));
                append.Columns.Add("Revenue", typeof(int));
                append.Rows.Add("APAC", 150);
                append.Rows.Add("EMEA", 200);

                Assert.Equal("A1:B3", sheet.AppendDataTableToTable(append, "HeaderlessSales"));
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                TableDefinitionPart tablePart = worksheetPart.TableDefinitionParts.First();
                Assert.Equal((uint)0, tablePart.Table.HeaderRowCount!.Value);
                Assert.Equal("A1:B3", tablePart.Table.Reference!.Value);

                Assert.Equal("APAC", GetCellText(spreadsheet, worksheetPart, "A2"));
                Assert.Equal("150", GetCellText(spreadsheet, worksheetPart, "B2"));
                Assert.Equal("EMEA", GetCellText(spreadsheet, worksheetPart, "A3"));
                Assert.Equal("200", GetCellText(spreadsheet, worksheetPart, "B3"));
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_AppendDataTableToTable_HeaderlessDefaultColumnsRemainPositional() {
            string filePath = Path.Combine(_directoryWithFiles, "DataTableAppendTableHeaderlessDefaultColumns.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Sales");

                var table = new DataTable();
                table.Columns.Add("Region", typeof(string));
                table.Columns.Add("Revenue", typeof(int));
                table.Rows.Add("NA", 100);
                sheet.InsertDataTableAsTable(table, startRow: 1, startColumn: 1, includeHeaderRow: false, tableName: "HeaderlessSales");

                var append = new DataTable();
                append.Columns.Add("Column2", typeof(string));
                append.Columns.Add("Column1", typeof(string));
                append.Rows.Add("first-position", "second-position");

                Assert.Equal("A1:B2", sheet.AppendDataTableToTable(append, "HeaderlessSales"));
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                Assert.Equal("first-position", GetCellText(spreadsheet, worksheetPart, "A2"));
                Assert.Equal("second-position", GetCellText(spreadsheet, worksheetPart, "B2"));
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_AppendDataTableToTable_HiddenHeadersUseMatchingColumnNames() {
            string filePath = Path.Combine(_directoryWithFiles, "DataTableAppendTableHiddenHeaders.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Sales");

                var table = new DataTable();
                table.Columns.Add("Region", typeof(string));
                table.Columns.Add("Revenue", typeof(int));
                table.Rows.Add("NA", 100);
                sheet.AddTable(table, new OfficeIMO.Excel.ExcelTableOptions { Name = "HiddenHeaderSales" }, row: 1, column: 1);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true)) {
                Table table = spreadsheet.WorkbookPart!.WorksheetParts.First().TableDefinitionParts.First().Table;
                table.HeaderRowCount = 0U;
                table.Save();
            }

            using (var document = ExcelDocument.Load(filePath)) {
                var append = new DataTable();
                append.Columns.Add("Revenue", typeof(int));
                append.Columns.Add("Region", typeof(string));
                append.Rows.Add(150, "APAC");

                Assert.Equal("A1:B3", document.Sheets[0].AppendDataTableToTable(append, "HiddenHeaderSales"));
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                TableDefinitionPart tablePart = worksheetPart.TableDefinitionParts.First();
                Assert.Equal((uint)0, tablePart.Table.HeaderRowCount!.Value);
                Assert.Equal("A1:B3", tablePart.Table.Reference!.Value);
                Assert.Equal("APAC", GetCellText(spreadsheet, worksheetPart, "A3"));
                Assert.Equal("150", GetCellText(spreadsheet, worksheetPart, "B3"));
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_AppendDataTableToTable_HiddenHeadersRejectMissingNamedColumn() {
            string filePath = Path.Combine(_directoryWithFiles, "DataTableAppendTableHiddenHeadersMissingColumn.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Sales");

                var table = new DataTable();
                table.Columns.Add("Region", typeof(string));
                table.Columns.Add("Revenue", typeof(int));
                table.Rows.Add("NA", 100);
                sheet.AddTable(table, new OfficeIMO.Excel.ExcelTableOptions { Name = "HiddenHeaderSales" }, row: 1, column: 1);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true)) {
                Table table = spreadsheet.WorkbookPart!.WorksheetParts.First().TableDefinitionParts.First().Table;
                table.HeaderRowCount = 0U;
                table.Save();
            }

            using (var document = ExcelDocument.Load(filePath)) {
                var append = new DataTable();
                append.Columns.Add("Revenue", typeof(int));
                append.Columns.Add("Foo", typeof(string));
                append.Rows.Add(150, "misrouted");

                var exception = Assert.Throws<ArgumentException>(() =>
                    document.Sheets[0].AppendDataTableToTable(append, "HiddenHeaderSales"));
                Assert.Contains("Region", exception.Message);
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_AppendDataTableToTable_ColumnLikeHeadersUseHeaderMapping() {
            string filePath = Path.Combine(_directoryWithFiles, "DataTableAppendTableColumnLikeHeaders.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Sales");
                sheet.Cell(1, 1).Value("Column1");
                sheet.Cell(1, 2).Value("Column2");
                sheet.Cell(2, 1).Value("first");
                sheet.Cell(2, 2).Value("second");
                sheet.AddTable("A1:B2", true, "ColumnNamedSales", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium9);

                var append = new DataTable();
                append.Columns.Add("Column2", typeof(string));
                append.Columns.Add("Column1", typeof(string));
                append.Rows.Add("fourth", "third");

                Assert.Equal("A1:B3", sheet.AppendDataTableToTable(append, "ColumnNamedSales"));
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                TableDefinitionPart tablePart = worksheetPart.TableDefinitionParts.First();
                Assert.Equal("A1:B3", tablePart.Table.Reference!.Value);
                Assert.Equal("third", GetCellText(spreadsheet, worksheetPart, "A3"));
                Assert.Equal("fourth", GetCellText(spreadsheet, worksheetPart, "B3"));
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_AppendDataTableToTable_EmptyTableKeepsExistingRange() {
            string filePath = Path.Combine(_directoryWithFiles, "DataTableAppendTableEmpty.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Sales");

                var table = new DataTable();
                table.Columns.Add("Region", typeof(string));
                table.Columns.Add("Revenue", typeof(int));
                table.Rows.Add("NA", 100);

                sheet.AddTable(table, new OfficeIMO.Excel.ExcelTableOptions { Name = "SalesTable" }, row: 1, column: 1);

                var append = new DataTable();
                append.Columns.Add("Revenue", typeof(int));
                append.Columns.Add("Region", typeof(string));

                Assert.Equal("A1:B2", sheet.AppendDataTableToTable(append, "SalesTable"));
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                TableDefinitionPart tablePart = worksheetPart.TableDefinitionParts.First();
                Assert.Equal("A1:B2", tablePart.Table.Reference!.Value);
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_AppendDataTableToTable_ThrowsWhenFormulaExistsBelowTable() {
            string filePath = Path.Combine(_directoryWithFiles, "DataTableAppendTableFormulaBelow.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Sales");

                var table = new DataTable();
                table.Columns.Add("Region", typeof(string));
                table.Columns.Add("Revenue", typeof(int));
                table.Rows.Add("NA", 100);
                sheet.AddTable(table, new OfficeIMO.Excel.ExcelTableOptions { Name = "SalesTable" }, row: 1, column: 1);

                sheet.Cell(3, 2).Formula("SUM(B2:B2)");

                var append = new DataTable();
                append.Columns.Add("Region", typeof(string));
                append.Columns.Add("Revenue", typeof(int));
                append.Rows.Add("APAC", 150);

                var exception = Assert.Throws<InvalidOperationException>(() => sheet.AppendDataTableToTable(append, "SalesTable"));
                Assert.Contains("B3", exception.Message);
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_AppendDataTableToTable_AllowsHistoricalTotalsRowShownFlag() {
            string filePath = Path.Combine(_directoryWithFiles, "DataTableAppendTableHistoricalTotals.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Sales");

                var table = new DataTable();
                table.Columns.Add("Region", typeof(string));
                table.Columns.Add("Revenue", typeof(int));
                table.Rows.Add("NA", 100);
                sheet.AddTable(table, new OfficeIMO.Excel.ExcelTableOptions { Name = "SalesTable" }, row: 1, column: 1);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true)) {
                Table table = spreadsheet.WorkbookPart!.WorksheetParts.First().TableDefinitionParts.First().Table;
                table.TotalsRowShown = true;
                table.TotalsRowCount = 0U;
                table.Save();
            }

            using (var document = ExcelDocument.Load(filePath)) {
                var append = new DataTable();
                append.Columns.Add("Region", typeof(string));
                append.Columns.Add("Revenue", typeof(int));
                append.Rows.Add("APAC", 150);

                Assert.Equal("A1:B3", document.Sheets[0].AppendDataTableToTable(append, "SalesTable"));
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                TableDefinitionPart tablePart = worksheetPart.TableDefinitionParts.First();
                Assert.Equal("A1:B3", tablePart.Table.Reference!.Value);
                Assert.Equal("APAC", GetCellText(spreadsheet, worksheetPart, "A3"));
                Assert.Equal("150", GetCellText(spreadsheet, worksheetPart, "B3"));
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_AppendDataTableToTable_ThrowsWhenTotalsRowIsActive() {
            string filePath = Path.Combine(_directoryWithFiles, "DataTableAppendTableActiveTotals.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Sales");

                var table = new DataTable();
                table.Columns.Add("Region", typeof(string));
                table.Columns.Add("Revenue", typeof(int));
                table.Rows.Add("NA", 100);
                sheet.AddTable(table, new OfficeIMO.Excel.ExcelTableOptions { Name = "SalesTable" }, row: 1, column: 1);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true)) {
                Table table = spreadsheet.WorkbookPart!.WorksheetParts.First().TableDefinitionParts.First().Table;
                table.TotalsRowShown = true;
                table.TotalsRowCount = 1U;
                table.Save();
            }

            using (var document = ExcelDocument.Load(filePath)) {
                var append = new DataTable();
                append.Columns.Add("Region", typeof(string));
                append.Columns.Add("Revenue", typeof(int));
                append.Rows.Add("APAC", 150);

                var exception = Assert.Throws<InvalidOperationException>(() => document.Sheets[0].AppendDataTableToTable(append, "SalesTable"));
                Assert.Contains("totals row", exception.Message);
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_AppendDataTableToTable_ThrowsWhenTotalsRowShownWithoutCount() {
            string filePath = Path.Combine(_directoryWithFiles, "DataTableAppendTableTotalsShownNoCount.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Sales");

                var table = new DataTable();
                table.Columns.Add("Region", typeof(string));
                table.Columns.Add("Revenue", typeof(int));
                table.Rows.Add("NA", 100);
                sheet.AddTable(table, new OfficeIMO.Excel.ExcelTableOptions { Name = "SalesTable" }, row: 1, column: 1);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true)) {
                Table table = spreadsheet.WorkbookPart!.WorksheetParts.First().TableDefinitionParts.First().Table;
                table.TotalsRowShown = true;
                table.TotalsRowCount = null;
                table.Save();
            }

            using (var document = ExcelDocument.Load(filePath)) {
                var append = new DataTable();
                append.Columns.Add("Region", typeof(string));
                append.Columns.Add("Revenue", typeof(int));
                append.Rows.Add("APAC", 150);

                var exception = Assert.Throws<InvalidOperationException>(() => document.Sheets[0].AppendDataTableToTable(append, "SalesTable"));
                Assert.Contains("totals row", exception.Message);
            }

            File.Delete(filePath);
        }

        [Fact]
        public void Test_AppendDataTableToTable_ThrowsWhenCellsBelowTableContainData() {
            string filePath = Path.Combine(_directoryWithFiles, "DataTableAppendTableOccupiedCells.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Sales");

                var table = new DataTable();
                table.Columns.Add("Region", typeof(string));
                table.Columns.Add("Revenue", typeof(int));
                table.Rows.Add("NA", 100);
                sheet.AddTable(table, new OfficeIMO.Excel.ExcelTableOptions { Name = "SalesTable" }, row: 1, column: 1);

                sheet.Cell(3, 1).Value("Existing");

                var append = new DataTable();
                append.Columns.Add("Region", typeof(string));
                append.Columns.Add("Revenue", typeof(int));
                append.Rows.Add("APAC", 150);

                var exception = Assert.Throws<InvalidOperationException>(() => sheet.AppendDataTableToTable(append, "SalesTable"));
                Assert.Contains("A3", exception.Message);
            }

            File.Delete(filePath);
        }

        private sealed class ThrowingTabularRowSource : IExcelSheetTabularRowSource {
            public int ColumnCount => 2;

            public int RowCount => 3;

            public string GetColumnName(int index) => index == 0 ? "Name" : "Amount";

            public Type GetColumnType(int index) => index == 0 ? typeof(string) : typeof(int);

            public object? GetValue(int rowIndex, int columnIndex) {
                return columnIndex == 0 ? "Alpha" : 10;
            }

            public bool TryGetBufferedRow(int rowIndex, out object?[]? values) {
                if (rowIndex == 1) {
                    throw new InvalidOperationException("Synthetic row failure.");
                }

                values = new object?[] { "Alpha", 10 };
                return true;
            }

            public bool TryGetFlatValues(out object?[] values, out int columnCount) {
                values = Array.Empty<object?>();
                columnCount = 0;
                return false;
            }
        }

        private sealed class TypedTabularRowSource : IExcelSheetTabularRowSource {
            private readonly DateTime _recorded;
            private readonly TimeSpan _duration;

            internal TypedTabularRowSource(DateTime recorded, TimeSpan duration) {
                _recorded = recorded;
                _duration = duration;
            }

            public int ColumnCount => 4;

            public int RowCount => 1;

            public string GetColumnName(int index) => index switch {
                0 => "Name",
                1 => "Recorded",
                2 => "Duration",
                _ => "Amount"
            };

            public Type GetColumnType(int index) => index switch {
                0 => typeof(string),
                1 => typeof(DateTime),
                2 => typeof(TimeSpan),
                _ => typeof(int)
            };

            public object? GetValue(int rowIndex, int columnIndex) => columnIndex switch {
                0 => "Alpha",
                1 => _recorded,
                2 => _duration,
                _ => 42
            };

            public bool TryGetBufferedRow(int rowIndex, out object?[]? values) {
                values = null;
                return false;
            }

            public bool TryGetFlatValues(out object?[] values, out int columnCount) {
                values = Array.Empty<object?>();
                columnCount = 0;
                return false;
            }
        }
    }
}
