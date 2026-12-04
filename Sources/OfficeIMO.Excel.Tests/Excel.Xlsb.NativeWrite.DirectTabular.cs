using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Write;
using System.Data;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData(false, null)]
        [InlineData(true, null)]
        [InlineData(true, 3L * 1024 * 1024 * 1024)]
        public void Xlsb_NewTabularWorkbookWritesNativeBytesWithoutOpeningTheSdk(bool sharedStrings, long? packageLimit) {
            var options = new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, XlsbUseSharedStrings = sharedStrings };
            if (packageLimit.HasValue) options.MaxInMemoryPackageBytes = packageLimit.Value;
            using ExcelDocument owned = CreateTabularWorkbook();
            using ExcelDocument standard = CreateTabularWorkbook();
            standard.OpenDeferredPackage("Test the standard native tabular writer");

            byte[] actual = owned.ToBytes(options);
            Assert.Empty(owned.DeferredPackageOpenings);
            Assert.Equal(standard.ToBytes(options), actual);

            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(actual));
            ExcelSheet data = Assert.Single(reloaded.Sheets);
            Assert.Equal(3.5D, data.Cell(1, 1).GetValue<double>());
            Assert.Equal("row 64", data.Cell(64, 2).GetValue<string>());
            Assert.True(data.Cell(64, 3).GetValue<bool>());

            static ExcelDocument CreateTabularWorkbook() {
                ExcelDocument document = ExcelDocument.Create();
                ExcelSheet data = document.AddSheet("Data");
                for (int row = 1; row <= 64; row++) {
                    data.Cell(row, 1).SetValue(row + 2.5D);
                    data.Cell(row, 2).SetValue("row " + row);
                    data.Cell(row, 3).SetValue(row % 2 == 0);
                }
                return document;
            }
        }

        [Theory]
        [InlineData(false, false)]
        [InlineData(true, false)]
        [InlineData(true, true)]
        public void Xlsb_DirectTabularSave_BoundsSharedStringMaterialization(bool openSdk, bool existingDestination) {
            const int limit = 16 * 1024;
            var options = new ExcelSaveOptions {
                Format = ExcelFileFormat.Xlsb,
                XlsbUseSharedStrings = true,
                MaxInMemoryPackageBytes = limit,
            };
            string text = new string('A', 32_767);
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            for (int row = 1; row <= 192; row++) sheet.Cell(row, 1).SetValue(text);
            if (openSdk) document.OpenDeferredPackage("Test the standard native tabular writer");

            using var destination = new MemoryStream();
            byte[] marker = existingDestination ? new byte[] { 1, 2, 3 } : Array.Empty<byte>();
            destination.Write(marker, 0, marker.Length);

            InvalidDataException error = Assert.Throws<InvalidDataException>(() => document.Save(destination, options));
            Assert.True(OfficeIMO.Core.Internal.OfficeOutputLimit.Is(error));
            Assert.Equal(marker, destination.ToArray());

            options.MaxInMemoryPackageBytes = 256 * 1024;
            document.Save(destination, options);
            Assert.Equal(ExcelSavePackageWriter.NativeBinaryDirectPackage, document.LastSaveDiagnostics.Writer);
            if (!openSdk) Assert.Empty(document.DeferredPackageOpenings);
            Assert.InRange(destination.Length, 1, limit - 1);
            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(destination.ToArray()));
            Assert.Equal(text, reloaded["Data"].Cell(192, 1).GetValue<string>());
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Xlsb_DirectTabularSave_WritesSupportedScalarValuesThroughPublicApi(bool sharedStrings) {
            using ExcelDocument document = ExcelDocument.Create();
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

            byte[] workbook = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb,  XlsbUseSharedStrings = sharedStrings });

            Assert.Equal(ExcelSavePackageWriter.NativeBinaryDirectPackage, document.LastSaveDiagnostics.Writer);
            Assert.True(document.LastSaveDiagnostics.UsedFastPackageWriter);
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
            for (int row = 3; row <= 256; row++) {
                Assert.True(reader.Read());
                Assert.Equal("Row " + row, reader.GetString(0));
                Assert.Equal(row, reader.GetInt32(1));
                Assert.Equal(row + 0.5m, reader.GetDecimal(2));
                Assert.Equal((row & 1) == 0, reader.GetBoolean(3));
            }
            Assert.False(reader.Read());
            Assert.False(reader.NextResult());
        }

        [Fact]
        public void Xlsb_DirectTabularSave_WritesRowSpansAcrossMultipleColumnSegments() {
            const int columnCount = 1_025;
            var table = new DataTable("Wide");
            var values = new object[columnCount];
            for (int column = 0; column < columnCount; column++) {
                table.Columns.Add("C" + (column + 1), typeof(int));
                values[column] = column + 1;
            }
            table.Rows.Add(values);
            var dataSet = new DataSet();
            dataSet.Tables.Add(table);
            using ExcelDocument document = ExcelDocument.Create();
            document.InsertDataSet(dataSet, createTables: false, includeAutoFilter: false);
            Assert.True(document.HasDeferredDirectDataSetImport);

            byte[] workbook = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

            Assert.Equal(ExcelSavePackageWriter.NativeBinaryDirectPackage, document.LastSaveDiagnostics.Writer);
            Assert.True(document.HasDeferredDirectDataSetImport);
            using ExcelWorkbookDataReader reader = ExcelDocument.OpenReader(workbook);
            Assert.Equal(columnCount, reader.FieldCount);
            Assert.Equal("C1", reader.GetName(0));
            Assert.Equal("C1025", reader.GetName(columnCount - 1));
            Assert.True(reader.Read());
            Assert.Equal(1, reader.GetInt32(0));
            Assert.Equal(columnCount, reader.GetInt32(columnCount - 1));
            Assert.False(reader.Read());
        }

        [Fact]
        public void Xlsb_DirectTabularSave_PreservesCellValueDateSemantics() {
            DateTime expected = new DateTime(2026, 8, 10, 14, 30, 0, DateTimeKind.Unspecified);
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("When");
            sheet.Cell(2, 1).SetValue(expected);

            byte[] workbook = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

            using ExcelWorkbookDataReader reader = ExcelDocument.OpenReader(workbook);
            Assert.True(reader.Read());
            Assert.Equal(expected, reader.GetDateTime(0));
            Assert.False(reader.Read());
        }

        [Fact]
        public async Task Xlsb_DirectTabularSave_CoversSyncAndAsyncStreamsAndMutableFileState() {
            static ExcelDocument CreateDocument() {
                ExcelDocument document = ExcelDocument.Create();
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).SetValue("Value");
                for (int row = 2; row <= 256; row++) sheet.Cell(row, 1).SetValue(row - 1);
                return document;
            }

            using (ExcelDocument syncDocument = CreateDocument()) {
                using var syncDestination = new MemoryStream();
                syncDocument.Save(syncDestination, ExcelFileFormat.Xlsb);
                Assert.Equal(ExcelSavePackageWriter.NativeBinaryDirectPackage, syncDocument.LastSaveDiagnostics.Writer);
                AssertSingleValue(syncDestination.ToArray(), 1);
            }

            using (ExcelDocument asyncDocument = CreateDocument()) {
                using var asyncDestination = new MemoryStream();
                await asyncDocument.SaveAsync(asyncDestination, ExcelFileFormat.Xlsb);
                Assert.Equal(ExcelSavePackageWriter.NativeBinaryDirectPackage, asyncDocument.LastSaveDiagnostics.Writer);
                AssertSingleValue(asyncDestination.ToArray(), 1);
            }

            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsb");
            try {
                using ExcelDocument fileDocument = CreateDocument();
                fileDocument.Save(path);
                Assert.Equal(ExcelSavePackageWriter.NativeBinaryDirectPackage, fileDocument.LastSaveDiagnostics.Writer);
                AssertWorkbookOpensViaExcelComWhenAvailable(
                    path,
                    "The directly generated XLSB workbook failed to open in desktop Excel.");
                fileDocument.Sheets[0].Cell(2, 1).SetValue(2);
                fileDocument.Save();
                AssertSingleValue(File.ReadAllBytes(path), 2);
            } finally {
                TryDelete(path);
            }
        }

        [Fact]
        public async Task Xlsb_DirectTabularSave_HonorsPreCanceledAsyncStreamWrite() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Value");
            sheet.Cell(2, 1).SetValue(1);
            using var destination = new MemoryStream();
            using var cancellation = new CancellationTokenSource();
            cancellation.Cancel();

            await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
                document.SaveAsync(destination, ExcelFileFormat.Xlsb, cancellationToken: cancellation.Token));
            Assert.Equal(0, destination.Length);
        }

        [Fact]
        public async Task Xlsb_DirectTabularSave_RejectsOverlongHeadersAndValuesBeforeWriting() {
            static ExcelDocument CreateDocument(string columnName, string value) {
                var table = new DataTable("Data");
                table.Columns.Add(columnName, typeof(string));
                table.Rows.Add(value);
                var dataSet = new DataSet();
                dataSet.Tables.Add(table);
                ExcelDocument document = ExcelDocument.Create();
                document.InsertDataSet(dataSet, createTables: false, includeAutoFilter: false);
                return document;
            }

            byte[] sentinel = Enumerable.Range(0, 64).Select(index => (byte)index).ToArray();
            using (ExcelDocument longHeader = CreateDocument(new string('H', 32_768), "Value")) {
                using var destination = new MemoryStream();
                destination.Write(sentinel, 0, sentinel.Length);
                ArgumentException exception = Assert.Throws<ArgumentException>(() =>
                    longHeader.Save(destination, ExcelFileFormat.Xlsb));
                Assert.Contains("32,767", exception.Message, StringComparison.Ordinal);
                Assert.Equal(sentinel, destination.ToArray());
                Assert.Equal(sentinel.Length, destination.Position);
            }

            using (ExcelDocument longValue = CreateDocument("Value", new string('V', 32_768))) {
                using var destination = new MemoryStream();
                destination.Write(sentinel, 0, sentinel.Length);
                ArgumentException exception = await Assert.ThrowsAsync<ArgumentException>(() =>
                    longValue.SaveAsync(destination, ExcelFileFormat.Xlsb));
                Assert.Contains("32,767", exception.Message, StringComparison.Ordinal);
                Assert.Equal(sentinel, destination.ToArray());
                Assert.Equal(sentinel.Length, destination.Position);
            }
        }

        [Fact]
        public void Xlsb_DirectTabularSave_PreservesMaximumLengthUtf16AcrossBufferBoundaries() {
            string expected = new string('A', 2_047)
                + char.ConvertFromUtf32(0x1F680)
                + new string('Z', 32_767 - 2_049);
            Assert.Equal(32_767, expected.Length);

            var table = new DataTable("Data");
            table.Columns.Add("Value", typeof(string));
            table.Rows.Add(expected);
            var dataSet = new DataSet();
            dataSet.Tables.Add(table);
            using ExcelDocument document = ExcelDocument.Create();
            document.InsertDataSet(dataSet, createTables: false, includeAutoFilter: false);

            byte[] workbook = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

            Assert.Equal(ExcelSavePackageWriter.NativeBinaryDirectPackage, document.LastSaveDiagnostics.Writer);
            using ExcelWorkbookDataReader reader = ExcelDocument.OpenReader(workbook);
            Assert.True(reader.Read());
            Assert.Equal(expected, reader.GetString(0));
            Assert.False(reader.Read());
        }

        [Theory]
        [InlineData(false, 0)]
        [InlineData(true, 0)]
        [InlineData(false, 32_758)]
        [InlineData(true, 32_758)]
        public void Xlsb_DirectRecordWriter_PreservesRawUtf16CodeUnits(bool cellRecord, int paddingLength) {
            string value = "\0A\uD800B\uDC00C\uD83D\uDE80\uFFFF" + new string('X', paddingLength);
            byte[] prefix = { 0, 0, 0x41, 0, 0, 0xD8, 0x42, 0, 0, 0xDC, 0x43, 0, 0x3D, 0xD8, 0x80, 0xDE, 0xFF, 0xFF };
            using var expected = new MemoryStream();
            if (cellRecord) XlsbRecordWriter.WriteHeader(expected, 6, checked(12 + value.Length * 2));
            using (var primitives = new BinaryWriter(expected, System.Text.Encoding.UTF8, leaveOpen: true)) {
                if (cellRecord) {
                    primitives.Write(3U);
                    primitives.Write(0U);
                }
                primitives.Write(checked((uint)value.Length));
                primitives.Write(prefix);
                for (int index = 0; index < paddingLength; index++) primitives.Write((ushort)'X');
            }

            using var actual = new MemoryStream();
            using (var writer = new XlsbDirectRecordWriter(actual)) {
                if (cellRecord) writer.WriteTextCell(6, 3, value);
                else writer.WriteWideString(value);
            }

            Assert.Equal(expected.ToArray(), actual.ToArray());
        }

        [Fact]
        public void Xlsb_DirectRecordWriter_UsesCanonicalHeadersAcrossVariableLengthBoundaries() {
            (int RecordType, int PayloadLength)[] cases = [
                (0, 0),
                (0x7F, 0x7F),
                (0x80, 0x80),
                (0x3FFF, 0x3FFF),
                (6, 65_546),
                (0x3FFF, 0x0FFFFFFF)
            ];

            foreach ((int recordType, int payloadLength) in cases) {
                using var expected = new MemoryStream();
                XlsbRecordWriter.WriteHeader(expected, recordType, payloadLength);
                using var actual = new MemoryStream();
                using (var writer = new XlsbDirectRecordWriter(actual)) {
                    writer.WriteHeader(recordType, payloadLength);
                }

                Assert.Equal(expected.ToArray(), actual.ToArray());
            }
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Xlsb_DirectTabularSave_PreservesValuesThroughUnsupportedValueFallback(bool capturedSnapshot) {
            Guid expected = new("3cd8c138-9492-4934-9529-a1f89f586f32");
            int rowCount = capturedSnapshot ? 4096 : 1;
            object Value(int row) => row == rowCount - 1 ? expected : "Row " + row + new string('x', 40);
            using ExcelDocument document = ExcelDocument.Create();
            int selectorCalls = 0;
            if (capturedSnapshot) {
                document.AddSheet("Data").WriteData(Enumerable.Range(0, rowCount),
                    ("Id", row => { selectorCalls++; return Value(row); }));
                Assert.Equal(rowCount, selectorCalls);
            } else {
                var table = new DataTable("Data");
                table.Columns.Add("Id", typeof(Guid));
                table.Rows.Add(expected);
                var dataSet = new DataSet();
                dataSet.Tables.Add(table);
                document.InsertDataSet(dataSet, createTables: false, includeAutoFilter: false);
            }
            using var destination = new MemoryStream();

            document.Save(destination, ExcelFileFormat.Xlsb);

            Assert.Equal(capturedSnapshot ? rowCount : 0, selectorCalls);
            Assert.NotEqual(ExcelSavePackageWriter.NativeBinaryDirectPackage, document.LastSaveDiagnostics.Writer);
            using ExcelWorkbookDataReader reader = ExcelDocument.OpenReader(destination.ToArray());
            Assert.Equal("Id", reader.GetName(0));
            for (int row = 0; row < rowCount; row++) {
                Assert.True(reader.Read());
                Assert.Equal(Value(row).ToString(), reader.GetString(0));
            }
            Assert.False(reader.Read());
            Assert.False(reader.NextResult());
        }

        private static void AssertSingleValue(byte[] workbook, int expected) {
            using ExcelWorkbookDataReader reader = ExcelDocument.OpenReader(workbook);
            Assert.Equal("Value", reader.GetName(0));
            Assert.True(reader.Read());
            Assert.Equal(expected, reader.GetInt32(0));
            int rowCount = 1;
            while (reader.Read()) rowCount++;
            Assert.Equal(255, rowCount);
        }
    }
}
