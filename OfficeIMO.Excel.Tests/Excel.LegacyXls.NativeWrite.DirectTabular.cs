using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Read;
using OfficeIMO.Excel.LegacyXls.Write;
using System.Buffers;
using System.Data;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void LegacyXls_DirectTabularSave_WritesSupportedScalarValuesThroughPublicApi(bool captureTimings) {
            var timings = new List<string>();
            using ExcelDocument document = ExcelDocument.Create();
            if (captureTimings) document.Execution.OnTiming = (operation, _) => timings.Add(operation);
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Text");
            sheet.Cell(1, 2).SetValue("Integer");
            sheet.Cell(1, 3).SetValue("Decimal");
            sheet.Cell(1, 4).SetValue("Boolean");
            sheet.Cell(2, 1).SetValue("Zażółć gęślą");
            sheet.Cell(2, 2).SetValue(42);
            sheet.Cell(2, 3).SetValue(12.5m);
            sheet.Cell(2, 4).SetValue(true);
            for (int row = 3; row <= 256; row++) {
                sheet.Cell(row, 1).SetValue("Row " + row);
                sheet.Cell(row, 2).SetValue(row);
                sheet.Cell(row, 3).SetValue(row + 0.5m);
                sheet.Cell(row, 4).SetValue((row & 1) == 0);
            }

            using var destination = new MemoryStream();
            destination.SetLength(100_000);
            destination.Position = 100;
            document.Save(destination, new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
            byte[] workbook = destination.ToArray();

            Assert.Equal(0, destination.Position);
            Assert.True(destination.Length < 100_000);
            if (captureTimings) Assert.Contains("Save.Xls.Direct.ExtractCells", timings);
            Assert.Equal(ExcelSavePackageWriter.NativeBinaryDirectPackage, document.LastSaveDiagnostics.Writer);
            var readOptions = new ExcelReaderOptions();
            using (LegacyXlsTabularWorkbook indexedWorkbook = LegacyXlsTabularWorkbook.Open(workbook, readOptions))
            using (var indexedReader = Assert.IsType<LegacyXlsTabularDataReader>(
                       indexedWorkbook.OpenTable("Data", hasHeaderRow: true, readOptions))) {
                Assert.True(indexedReader.UsedIndexedDiscovery);
            }
            using ExcelWorkbookDataReader reader = ExcelDocument.OpenReader(workbook);
            Assert.Equal(4, reader.FieldCount);
            Assert.Equal("Text", reader.GetName(0));
            Assert.Equal("Integer", reader.GetName(1));
            Assert.Equal("Decimal", reader.GetName(2));
            Assert.Equal("Boolean", reader.GetName(3));
            Assert.True(reader.Read());
            Assert.Equal("Zażółć gęślą", reader.GetString(0));
            Assert.Equal(42, reader.GetInt32(1));
            Assert.Equal(12.5m, reader.GetDecimal(2));
            Assert.True(reader.GetBoolean(3));
            int rowCount = 1;
            while (reader.Read()) {
                rowCount++;
            }
            Assert.Equal(255, rowCount);
            Assert.False(reader.NextResult());
        }

        [Fact]
        public void LegacyXls_DirectTabularSave_FallsBackForDateValuesWithoutChangingSemantics() {
            DateTime expected = new DateTime(2026, 8, 10, 14, 30, 0, DateTimeKind.Unspecified);
            var messages = new List<string>();
            using ExcelDocument document = ExcelDocument.Create();
            document.Execution.OnInfo = messages.Add;
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("When");
            sheet.Cell(2, 1).SetValue(expected);

            byte[] workbook = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });

            Assert.Contains(messages, message => message.Contains("requires materialization or preflight", StringComparison.Ordinal));
            using ExcelWorkbookDataReader reader = ExcelDocument.OpenReader(workbook);
            Assert.True(reader.Read());
            Assert.Equal(expected, reader.GetDateTime(0));
            Assert.False(reader.Read());
        }

        [Fact]
        public void LegacyXls_DirectTabularSave_DoesNotBypassUnsupportedPackagePartPreflight() {
            using ExcelDocument original = ExcelDocument.Create();
            ExcelSheet sheet = original.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Value");
            sheet.Cell(2, 1).SetValue(42);
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(original, package => {
                CustomXmlPart customXmlPart = package.WorkbookPart!.AddCustomXmlPart(CustomXmlPartType.CustomXml);
                using var stream = new MemoryStream(Encoding.UTF8.GetBytes("<metadata />"));
                customXmlPart.FeedData(stream);
            });

            NotSupportedException exception = Assert.Throws<NotSupportedException>(
                () => document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls }));

            Assert.Contains("custom XML parts", exception.Message, StringComparison.Ordinal);
            Assert.NotEqual(ExcelSavePackageWriter.NativeBinaryDirectPackage, document.LastSaveDiagnostics.Writer);
        }

        [Fact]
        public async Task LegacyXls_DirectTabularSave_CoversSyncAndAsyncFilePathsAndRemainsMutable() {
            string syncPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");
            string asyncPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");
            try {
                var timings = new List<string>();
                using ExcelDocument document = ExcelDocument.Create();
                document.Execution.OnTiming = (operation, _) => timings.Add(operation);
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).SetValue("Value");
                for (int row = 2; row <= 256; row++) {
                    sheet.Cell(row, 1).SetValue(row - 1);
                }

                document.Save(syncPath);
                Assert.Contains("Save.Xls.Direct.ExtractCells", timings);
                Assert.Equal(ExcelSavePackageWriter.NativeBinaryDirectPackage, document.LastSaveDiagnostics.Writer);
                AssertSingleValue(syncPath, 1);
                AssertWorkbookOpensViaExcelComWhenAvailable(
                    syncPath,
                    "The directly generated XLS workbook failed to open in desktop Excel.");

                timings.Clear();
                sheet.Cell(2, 1).SetValue(2);
                await document.SaveAsync(asyncPath);
                AssertSingleValue(asyncPath, 2);
            } finally {
                TryDelete(syncPath);
                TryDelete(asyncPath);
            }
        }

        [Fact]
        public void LegacyXls_DirectTabularSave_PreservesHeaderlessAllNullShape() {
            var table = new DataTable("Data");
            table.Columns.Add("A", typeof(string));
            table.Columns.Add("B", typeof(string));
            table.Columns.Add("C", typeof(string));
            for (int row = 0; row < 65; row++) {
                table.Rows.Add(DBNull.Value, DBNull.Value, DBNull.Value);
            }
            var dataSet = new DataSet();
            dataSet.Tables.Add(table);
            using ExcelDocument document = ExcelDocument.Create();
            document.InsertDataSet(
                dataSet,
                createTables: false,
                includeHeaders: false,
                includeAutoFilter: false);
            Assert.True(document.HasDeferredDirectDataSetImport);

            byte[] workbook = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });

            Assert.Equal(ExcelSavePackageWriter.NativeBinaryDirectPackage, document.LastSaveDiagnostics.Writer);
            Assert.True(document.HasDeferredDirectDataSetImport);
            AssertBiffIndexMatchesDimensions(
                workbook,
                expectedDataFirstRow: 0,
                expectedDataRowAfterLast: 0,
                expectedDimensionFirstRow: 0,
                expectedDimensionRowAfterLast: 65);
            using ExcelWorkbookDataReader reader = ExcelDocument.OpenReader(
                workbook,
                new ExcelReaderOptions { HasHeaderRow = false });
            Assert.Equal(3, reader.FieldCount);
            int rowCount = 0;
            while (reader.Read()) {
                Assert.True(reader.IsDBNull(0));
                Assert.True(reader.IsDBNull(1));
                Assert.True(reader.IsDBNull(2));
                rowCount++;
            }
            Assert.Equal(65, rowCount);

            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");
            try {
                File.WriteAllBytes(path, workbook);
                AssertWorkbookOpensViaExcelComWhenAvailable(
                    path,
                    "The direct BIFF8 workbook with empty coordinate bands failed to open in desktop Excel.");
            } finally {
                TryDelete(path);
            }
        }

        [Fact]
        public void LegacyXls_DirectTabularSave_BoundsCellCacheForWideSparseExtent() {
            const int rowCount = 4097;
            const int columnCount = 256;
            var table = new DataTable("Sparse");
            for (int column = 0; column < columnCount; column++) {
                table.Columns.Add("Column" + column, column == columnCount / 2 + 1 ? typeof(DateTime) : typeof(string));
            }
            for (int row = 0; row < rowCount; row++) {
                table.Rows.Add(table.NewRow());
            }
            table.Rows[0][0] = "First";
            table.Rows[rowCount / 2][columnCount / 2] = "Middle";
            DateTime expectedDate = new DateTime(2024, 3, 2, 6, 30, 0);
            table.Rows[rowCount / 2][columnCount / 2 + 1] = expectedDate;
            table.Rows[rowCount - 1][columnCount - 1] = "Last";

            var dataSet = new DataSet();
            dataSet.Tables.Add(table);
            using ExcelDocument document = ExcelDocument.Create();
            document.InsertDataSet(
                dataSet,
                createTables: false,
                includeHeaders: false,
                includeAutoFilter: false);

            byte[] workbook = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });

            Assert.Equal(ExcelSavePackageWriter.NativeBinaryDirectPackage, document.LastSaveDiagnostics.Writer);
            using ExcelWorkbookDataReader reader = ExcelDocument.OpenReader(
                workbook,
                new ExcelReaderOptions { HasHeaderRow = false });
            Assert.Equal(columnCount, reader.FieldCount);
            int actualRows = 0;
            while (reader.Read()) {
                if (actualRows == 0) Assert.Equal("First", reader.GetString(0));
                if (actualRows == rowCount / 2) {
                    Assert.Equal("Middle", reader.GetString(columnCount / 2));
                    Assert.Equal(expectedDate, reader.GetDateTime(columnCount / 2 + 1));
                }
                if (actualRows == rowCount - 1) Assert.Equal("Last", reader.GetString(columnCount - 1));
                actualRows++;
            }
            Assert.Equal(rowCount, actualRows);
        }

        [Fact]
        public void LegacyXls_DirectTabularSave_RejectsNewCellsInPreviouslyEmptyUncachedRows() {
            const int rowCount = 4097;
            const int columnCount = 256;
            var table = new DataTable("MutableSparse");
            for (int column = 0; column < columnCount; column++) {
                table.Columns.Add("Column" + column, typeof(string));
            }
            for (int row = 0; row < rowCount; row++) {
                table.Rows.Add(table.NewRow());
            }

            var dataSet = new DataSet();
            dataSet.Tables.Add(table);
            using ExcelDocument document = ExcelDocument.Create();
            document.InsertDataSet(
                dataSet,
                createTables: false,
                includeHeaders: false,
                includeAutoFilter: false);
            var source = new ExcelDirectTabularSource(
                table.TableName,
                new EmptyRowMutationSource(rowCount, columnCount),
                includeHeaders: false,
                preserveMissingValues: true);

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => LegacyXlsWriter.TryWriteDirectTabularWorkbook(
                    document,
                    source,
                    CancellationToken.None,
                    out _));

            Assert.Contains("changed after validation", exception.Message, StringComparison.Ordinal);
        }

        [Fact]
        public void LegacyXls_DirectTabularSave_PreservesTrailingBlankRowAndColumn() {
            var table = new DataTable("Data");
            table.Columns.Add("Id", typeof(int));
            table.Columns.Add("Name", typeof(string));
            table.Columns.Add("Unused", typeof(string));
            table.Rows.Add(1, "Alpha", DBNull.Value);
            table.Rows.Add(DBNull.Value, DBNull.Value, DBNull.Value);
            var dataSet = new DataSet();
            dataSet.Tables.Add(table);
            using ExcelDocument document = ExcelDocument.Create();
            document.InsertDataSet(
                dataSet,
                createTables: false,
                includeAutoFilter: false);

            byte[] workbook = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });

            using ExcelWorkbookDataReader reader = ExcelDocument.OpenReader(workbook);
            Assert.Equal(3, reader.FieldCount);
            Assert.True(reader.Read());
            Assert.Equal(1, reader.GetInt32(0));
            Assert.Equal("Alpha", reader.GetString(1));
            Assert.True(reader.IsDBNull(2));
            Assert.True(reader.Read());
            Assert.True(reader.IsDBNull(0));
            Assert.True(reader.IsDBNull(1));
            Assert.True(reader.IsDBNull(2));
            Assert.False(reader.Read());
        }

        [Fact]
        public async Task LegacyXls_DirectTabularSave_HonorsPreCanceledAsyncStreamWrite() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Value");
            sheet.Cell(2, 1).SetValue(1);
            using var destination = new MemoryStream();
            using var cancellation = new CancellationTokenSource();
            cancellation.Cancel();

            await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
                document.SaveAsync(destination, ExcelFileFormat.Xls, cancellationToken: cancellation.Token));
            Assert.Equal(0, destination.Length);
        }

        [Fact]
        public async Task LegacyXls_DirectTabularSave_ObservesCancellationBeforeSharedStringSerialization() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Value");
            for (int row = 2; row <= 4096; row++) {
                sheet.Cell(row, 1).SetValue("Unique value " + row);
            }

            using var cancellation = new CancellationTokenSource();
            document.Execution.OnTiming = (operation, _) => {
                if (operation == "Save.Xls.Direct.ExtractCells") cancellation.Cancel();
            };
            using var destination = new MemoryStream();

            await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
                document.SaveAsync(destination, ExcelFileFormat.Xls, cancellationToken: cancellation.Token));
            Assert.Equal(0, destination.Length);
        }

        /// <summary>Saves a smaller workbook with blanks after a larger one; reused cell caches must not carry values over.</summary>
        [Fact]
        public void LegacyXls_DirectTabularSave_DoesNotCarryCellsIntoTheNextSave() {
            byte[] Save(int rows, Func<int, int, object?> value) {
                using var document = ExcelDocument.Create();
                document.AddSheet("Data").WriteData(Enumerable.Range(0, rows),
                    ("A", row => value(row, 0)), ("B", row => value(row, 1)), ("C", row => value(row, 2)));
                using var output = new MemoryStream();
                document.Save(output, new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
                return output.ToArray();
            }

            Save(5_000, (row, column) => "earlier " + row + "," + column);
            byte[] later = Save(3, (row, column) => (row + column) % 2 == 0 ? null : row * 10 + column);

            using var reader = ExcelDocument.OpenReader(later);
            for (int row = 0; row < 3; row++) {
                Assert.True(reader.Read());
                for (int column = 0; column < 3; column++) {
                    if ((row + column) % 2 == 0) Assert.True(reader.IsDBNull(column), $"R{row}C{column}");
                    else Assert.Equal(row * 10 + column, reader.GetDouble(column));
                }
            }
            Assert.False(reader.Read());
        }

        [Fact]
        public void LegacyXls_DirectTabularSave_ClearsReservedWritesBeyondLogicalLength() {
            var pool = new RetainingArrayPool<byte>();
            var stream = new LegacyXlsWriter.DirectTabularWorkbookStream(64, pool);
            byte[] firstBuffer = stream.Buffer;
            stream.WriteByte(0x11);
            firstBuffer[32] = 0xa5;
            stream.RegisterDirectWriteUpperBound(33);

            stream.EnsureCapacity(128);
            Assert.Equal((byte)0xa5, stream.Buffer[32]);
            byte[] expandedBuffer = stream.Buffer;
            stream.Dispose();

            Assert.Equal((byte)0, firstBuffer[32]);
            Assert.Equal((byte)0, expandedBuffer[32]);
            Assert.Contains(firstBuffer, pool.Returned);
            Assert.Contains(expandedBuffer, pool.Returned);
        }

        [Fact]
        public void LegacyXls_GeneralWriter_OpensInDesktopExcelAndRoundTripsValues() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");
            try {
                using ExcelDocument document = ExcelDocument.Create();
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).SetValue("Value");
                for (int row = 2; row <= 256; row++) {
                    sheet.Cell(row, 1).SetValue(row - 1);
                }

                document.Save(path, new ExcelSaveOptions { DisableFastPackageWriter = true });

                Assert.NotEqual(ExcelSavePackageWriter.NativeBinaryDirectPackage, document.LastSaveDiagnostics.Writer);
                AssertWorkbookOpensViaExcelComWhenAvailable(
                    path,
                    "The general BIFF8 workbook failed to open in desktop Excel.");
                using (LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(path)) {
                    Assert.False(result.Workbook.HasRefreshAllMarker);
                }
                using ExcelWorkbookDataReader reader = ExcelDocument.OpenReader(path);
                Assert.Equal("Value", reader.GetName(0));
                Assert.True(reader.Read());
                Assert.Equal(1, reader.GetInt32(0));
            } finally {
                TryDelete(path);
            }
        }

        [Fact]
        public void LegacyXls_GeneralWriter_IndexesSparseCoordinateBandsAndFormattingOnlyRows() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Sparse");
            sheet.Cell(10, 1).SetValue("First");
            sheet.SetRowHeight(65, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(21d)));
            sheet.Cell(100, 1).SetValue("Last");

            byte[] workbook = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls,  DisableFastPackageWriter = true });

            AssertBiffIndexMatchesDimensions(
                workbook,
                expectedDataFirstRow: 9,
                expectedDataRowAfterLast: 100,
                expectedDimensionFirstRow: 9,
                expectedDimensionRowAfterLast: 100);
            using ExcelWorkbookDataReader reader = ExcelDocument.OpenReader(
                workbook,
                new ExcelReaderOptions { HasHeaderRow = false });
            Assert.True(reader.Read());
            Assert.Equal("First", reader.GetString(0));
            int rowCount = 1;
            while (reader.Read()) {
                rowCount++;
            }
            Assert.Equal(91, rowCount);
        }

        [Fact]
        public void LegacyXls_GeneralWriter_LeavesIndexDataBoundsEmptyForFormattingOnlySheet() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("FormattingOnly");
            sheet.SetColumnWidth(1, ExcelColumnWidth.Characters(18d));
            sheet.SetRowHeight(65, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(21d)));

            byte[] workbook = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls,  DisableFastPackageWriter = true });

            AssertBiffIndexMatchesDimensions(
                workbook,
                expectedDataFirstRow: 0,
                expectedDataRowAfterLast: 0,
                expectedDimensionFirstRow: 0,
                expectedDimensionRowAfterLast: 65);
        }

        private static void AssertSingleValue(string path, int expected) {
            using ExcelWorkbookDataReader reader = ExcelDocument.OpenReader(path);
            Assert.Equal("Value", reader.GetName(0));
            Assert.True(reader.Read());
            Assert.Equal(expected, reader.GetInt32(0));
            int rowCount = 1;
            while (reader.Read()) {
                rowCount++;
            }
            Assert.Equal(255, rowCount);
        }

        private sealed class EmptyRowMutationSource : IExcelSheetTabularRowSource {
            private readonly int _targetRow;
            private readonly int _targetColumn;
            private int _targetReads;

            internal EmptyRowMutationSource(int rowCount, int columnCount) {
                RowCount = rowCount;
                ColumnCount = columnCount;
                _targetRow = rowCount / 2;
                _targetColumn = columnCount / 2;
            }

            public int ColumnCount { get; }

            public int RowCount { get; }

            public string GetColumnName(int index) => "Column" + index;

            public Type GetColumnType(int index) => typeof(string);

            public object? GetValue(int rowIndex, int columnIndex) {
                if (rowIndex != _targetRow || columnIndex != _targetColumn) return null;
                return Interlocked.Increment(ref _targetReads) == 1 ? null : "Late mutation";
            }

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

        private sealed class RetainingArrayPool<T> : ArrayPool<T> {
            internal List<T[]> Returned { get; } = new();

            public override T[] Rent(int minimumLength) => new T[minimumLength];

            public override void Return(T[] array, bool clearArray = false) {
                if (clearArray) Array.Clear(array, 0, array.Length);
                Returned.Add(array);
            }
        }
    }
}
