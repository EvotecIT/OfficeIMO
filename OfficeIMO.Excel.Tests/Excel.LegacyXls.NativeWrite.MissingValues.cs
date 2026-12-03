using System.Data;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Model;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData(ExcelFileFormat.Xls, false, false)]
        [InlineData(ExcelFileFormat.Xls, false, true)]
        [InlineData(ExcelFileFormat.Xls, true, false)]
        [InlineData(ExcelFileFormat.Xls, true, true)]
        [InlineData(ExcelFileFormat.Xlsb, false, false)]
        [InlineData(ExcelFileFormat.Xlsb, false, true)]
        [InlineData(ExcelFileFormat.Xlsb, true, false)]
        [InlineData(ExcelFileFormat.Xlsb, true, true)]
        public void NativeBinarySave_ClearedTrailingCellsRetainOnlyIntentionalBlanks(ExcelFileFormat format, bool styled, bool clearAll) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Keep");
            sheet.Cell(5, 4).SetValue(42);
            if (styled) sheet.Range("D5:D5").SetNumberFormat("0.0000");
            sheet.Range("D5:D5").Clear(clearAll ? ExcelClearOptions.All : ExcelClearOptions.Values);

            ExcelGridCell cleared = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()).Single(cell => cell.Reference == "D5");
            Assert.Null(cleared.ValueText);
            Assert.Null(cleared.ValueType);
            bool retainStyle = styled && !clearAll;
            byte[] bytes = document.ToBytes(format);
            if (format == ExcelFileFormat.Xlsb) {
                using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(bytes, writable: false));
                ExcelSheet result = Assert.Single(reopened.Sheets);
                ExcelGridCell[] cells = ExcelWorksheetScan.Cells(result.GetOrCreateSheetData()).ToArray();
                Assert.Equal(retainStyle ? 2 : 1, cells.Length);
                Assert.True(result.TryGetCellText(1, 1, out string kept));
                Assert.Equal("Keep", kept);
                if (retainStyle) {
                    ExcelGridCell blank = cells.Single(cell => cell.Reference == "D5");
                    Assert.Null(blank.ValueText);
                    Assert.Null(blank.ValueType);
                    Assert.Equal("0.0000", result.Cell(5, 4).GetStyle().NumberFormatCode);
                }
                // XLSB retains authored worksheet geometry independently of cells.
                Assert.Equal("A1:D5", result.SdkWorksheetPart().Worksheet.GetFirstChild<SheetDimension>()!.Reference!.Value);
                using ExcelWorkbookDataReader reader = ExcelDocument.OpenReader(bytes, new ExcelReaderOptions { HasHeaderRow = false });
                Assert.Equal(retainStyle ? 4 : 1, reader.FieldCount);
                Assert.True(reader.Read());
                Assert.Equal("Keep", reader.GetString(0));
                int rowCount = 1;
                while (reader.Read()) {
                    Assert.All(Enumerable.Range(0, reader.FieldCount), ordinal => Assert.True(reader.IsDBNull(ordinal)));
                    rowCount++;
                }
                Assert.Equal(retainStyle ? 5 : 1, rowCount);
                return;
            }
            using MemoryStream stream = new MemoryStream(bytes, writable: false);
            using LegacyXlsLoadResult loaded = ExcelDocument.LoadLegacyXlsWithReport(stream);
            loaded.EnsureNoImportErrors();
            Assert.False(loaded.HasUnsupportedFeatures);
            LegacyXlsWorksheet worksheet = Assert.Single(loaded.Workbook.Worksheets);
            Assert.Equal(retainStyle ? "A1:D5" : "A1:A1", worksheet.DeclaredUsedRange!.UsedRangeA1);
            Assert.Equal(retainStyle ? 2 : 1, worksheet.Cells.Count);
            Assert.Equal("Keep", worksheet.Cells.Single(cell => cell.Row == 1 && cell.Column == 1).Value);
            if (retainStyle) {
                LegacyXlsCell blank = worksheet.Cells.Single(cell => cell.Row == 5 && cell.Column == 4);
                Assert.Equal(LegacyXlsCellValueKind.Blank, blank.Kind);
                Assert.NotEqual((ushort)0, loaded.Workbook.CellFormats[blank.StyleIndex].NumberFormatId);
            }
        }

        [Theory]
        [InlineData("String")]
        [InlineData("InlineString")]
        [InlineData("SharedString")]
        public void LegacyXls_NativeSave_PresentEmptyTextExtendsUsedRangeWithoutStyle(string storage) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Keep");
            sheet.Cell(5, 4).SetValue(string.Empty);
            using ExcelDocument? sharedStringDocument = storage == "SharedString"
                ? SdkPackageSnapshot.EditAndLoad(document, package => {
                    WorkbookPart workbookPart = package.WorkbookPart!;
                    SharedStringTablePart part = workbookPart.SharedStringTablePart
                        ?? workbookPart.AddNewPart<SharedStringTablePart>();
                    part.SharedStringTable ??= new SharedStringTable();
                    int index = part.SharedStringTable.Elements<SharedStringItem>().Count();
                    part.SharedStringTable.Append(new SharedStringItem(new Text(string.Empty)));
                    part.SharedStringTable.Save();
                    Worksheet worksheet = workbookPart.WorksheetParts.Single().Worksheet;
                    Cell cell = worksheet.Descendants<Cell>().Single(item => item.CellReference?.Value == "D5");
                    cell.RemoveAllChildren();
                    cell.DataType = CellValues.SharedString;
                    cell.CellValue = new CellValue(index.ToString(System.Globalization.CultureInfo.InvariantCulture));
                    worksheet.Save();
                })
                : null;
            if (sharedStringDocument == null) {
                ExcelGridCell source = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()).Single(cell => cell.Reference == "D5");
                ExcelGridMarkup.ClearChildren(source.Markup);
                source.ValueType = storage == "InlineString" ? ExcelCellValueType.InlineString : ExcelCellValueType.String;
                if (storage == "InlineString") {
                    source.InlineString = ExcelGridMarkup.Parse(new InlineString(new Text(string.Empty)).OuterXml);
                } else {
                    source.ValueText = string.Empty;
                }
            }
            byte[] xls = (sharedStringDocument ?? document).ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
            using LegacyXlsLoadResult loaded = ExcelDocument.LoadLegacyXlsWithReport(new MemoryStream(xls, writable: false));
            loaded.EnsureNoImportErrors();
            LegacyXlsWorksheet worksheet = Assert.Single(loaded.Workbook.Worksheets);
            Assert.Equal("A1:D5", worksheet.DeclaredUsedRange!.UsedRangeA1);
            LegacyXlsCell emptyText = worksheet.Cells.Single(cell => cell.Row == 5 && cell.Column == 4);
            Assert.Equal(LegacyXlsCellValueKind.Text, emptyText.Kind);
            Assert.Equal(string.Empty, emptyText.Value);
        }

        [Theory]
        [InlineData(ExcelFileFormat.Xls, false)]
        [InlineData(ExcelFileFormat.Xls, true)]
        [InlineData(ExcelFileFormat.Xlsb, false)]
        [InlineData(ExcelFileFormat.Xlsb, true)]
        public void NativeBinarySave_ImportedMissingValuesRemainDistinctFromEmptyText(ExcelFileFormat format, bool standardWriter) {
            DataTable table = new DataTable("Data");
            table.Columns.Add("Id", typeof(int));
            table.Columns.Add("Amount", typeof(double));
            table.Columns.Add("Text", typeof(string));
            table.Rows.Add(1, DBNull.Value, string.Empty);
            table.Rows.Add(2, DBNull.Value, "Next");
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.WriteData(table);
            sheet.ColumnStyleByHeader("Amount").SetNumberFormat("0.0000");
            byte[] bytes = document.ToBytes(format, new ExcelSaveOptions { DisableFastPackageWriter = standardWriter });
            using ExcelWorkbookDataReader reader = ExcelDocument.OpenReader(bytes);
            Assert.Equal(3, reader.FieldCount);
            Assert.True(reader.Read());
            Assert.Equal(1, reader.GetInt32(0));
            Assert.True(reader.IsDBNull(1));
            Assert.False(reader.IsDBNull(2));
            Assert.Equal(string.Empty, reader.GetString(2));
            Assert.True(reader.Read());
            Assert.Equal(2, reader.GetInt32(0));
            Assert.True(reader.IsDBNull(1));
            Assert.Equal("Next", reader.GetString(2));
            Assert.False(reader.Read());
            using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(bytes, writable: false));
            Assert.Equal("0.0000", loaded.Sheets[0].Cell(2, 2).GetStyle().NumberFormatCode);
            Assert.Equal("0.0000", loaded.Sheets[0].Cell(3, 2).GetStyle().NumberFormatCode);
        }

        [Theory]
        [InlineData(false, ExcelFileFormat.Xls, false)]
        [InlineData(false, ExcelFileFormat.Xls, true)]
        [InlineData(true, ExcelFileFormat.Xls, false)]
        [InlineData(true, ExcelFileFormat.Xls, true)]
        [InlineData(false, ExcelFileFormat.Xlsb, false)]
        [InlineData(false, ExcelFileFormat.Xlsb, true)]
        [InlineData(true, ExcelFileFormat.Xlsb, false)]
        [InlineData(true, ExcelFileFormat.Xlsb, true)]
        public void NativeBinarySave_HeaderlessAllMissingImportsPreserveRowsAndColumns(bool dataSet, ExcelFileFormat format, bool standardWriter) {
            DataTable table = new DataTable("Data");
            table.Columns.Add("A", typeof(string));
            table.Columns.Add("B", typeof(string));
            table.Columns.Add("C", typeof(string));
            for (int row = 0; row < 65; row++) table.Rows.Add(DBNull.Value, DBNull.Value, DBNull.Value);
            using ExcelDocument document = ExcelDocument.Create();
            if (dataSet) {
                DataSet set = new DataSet();
                set.Tables.Add(table);
                document.InsertDataSet(set, createTables: false, includeHeaders: false, includeAutoFilter: false);
            } else {
                document.AddSheet("Data").WriteData(table, includeHeaders: false);
            }
            byte[] bytes = document.ToBytes(format, new ExcelSaveOptions { DisableFastPackageWriter = standardWriter });
            using ExcelWorkbookDataReader reader = ExcelDocument.OpenReader(bytes, new ExcelReaderOptions { HasHeaderRow = false });
            Assert.Equal(3, reader.FieldCount);
            for (int row = 0; row < 65; row++) {
                Assert.True(reader.Read());
                Assert.All(Enumerable.Range(0, 3), ordinal => Assert.True(reader.IsDBNull(ordinal)));
            }
            Assert.False(reader.Read());
        }

        [Fact]
        public void LegacyXls_NativeSave_MissingReplacementKeepsDefaultPresenceUntilStylesAreCleared() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Replace");
            DataTable table = new DataTable();
            table.Columns.Add("A", typeof(string));
            table.Columns.Add("B", typeof(string));
            table.Columns.Add("C", typeof(string));
            table.Rows.Add(DBNull.Value, DBNull.Value, DBNull.Value);
            sheet.WriteData(table, includeHeaders: false, mode: ExcelExecutionMode.Parallel);
            sheet.Range("A1:C1").Clear(ExcelClearOptions.Values);
            byte[] missing = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls,  DisableFastPackageWriter = true });
            using (ExcelWorkbookDataReader reader = ExcelDocument.OpenReader(missing, new ExcelReaderOptions { HasHeaderRow = false })) {
                Assert.Equal(3, reader.FieldCount);
                Assert.True(reader.Read());
                Assert.All(Enumerable.Range(0, 3), ordinal => Assert.True(reader.IsDBNull(ordinal)));
                Assert.False(reader.Read());
            }
            sheet.Range("A1:C1").Clear(ExcelClearOptions.All);
            byte[] cleared = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls,  DisableFastPackageWriter = true });
            using ExcelWorkbookDataReader empty = ExcelDocument.OpenReader(cleared, new ExcelReaderOptions { HasHeaderRow = false });
            Assert.Equal(0, empty.FieldCount);
            Assert.False(empty.Read());
        }
    }
}
