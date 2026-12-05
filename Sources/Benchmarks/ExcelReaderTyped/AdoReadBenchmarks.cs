extern alias ExcelDataReaderPackage;
using BenchmarkDotNet.Attributes;
using ExcelReader.Core.Reader;
using OfficeIMO.Data;
using Sylvan.Data.Excel;
using System.Data;
using System.Globalization;
using System.Text;
using ExcelReaderApi = ExcelReader.Core.Reader.Excel;
using PeerDataReader = ExcelReader.Core.Reader.SheetDataReader;

namespace OfficeIMO.Excel.ReaderComparison.Benchmarks {
    public enum AdoAccess {
        GetValue,
        TypedGetters,
#if OFFICEIMO_BENCHMARK_NEW_APIS
        Utf8TextCopy,
#endif
    }

    /// <summary>Consumes the original typed worksheet through IDataReader interface dispatch.</summary>
    [MemoryDiagnoser]
    [BenchmarkCategory("Ado")]
    public class AdoReadBenchmarks {
        private byte[] _workbook = [];
        private readonly byte[] _buffer = new byte[256];
        private long _expected;
        internal byte[] WorkbookBytes => _workbook;

        [ParamsSource(nameof(RowCounts))]
        public int RowCount { get; set; } = 50_000;

        [ParamsSource(nameof(AccessModes))]
        public AdoAccess Access { get; set; }

        public IEnumerable<int> RowCounts() => new TypedReadBenchmarks().RowCounts();
        public IEnumerable<AdoAccess> AccessModes() => Enum.GetValues<AdoAccess>();

        [GlobalSetup]
        public async Task SetupAsync() {
            // ExcelDataReader resolves the legacy code page table even for .xlsx input.
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            BenchmarkInput.WriteDescription();
            _workbook = await TypedWorkbookFixture.CreateAsync(RowCount, "Original");
            TypedWorkbookFixture.ValidateShape(_workbook, RowCount, "Original");
            _expected = Access switch {
                AdoAccess.GetValue => (long)RowCount * 4,
#if OFFICEIMO_BENCHMARK_NEW_APIS
                AdoAccess.Utf8TextCopy => Enumerable.Range(1, RowCount).Sum(index => (long)Encoding.UTF8.GetByteCount(TypedWorkbookFixture.ExpectedRecord(index).Name!)),
#endif
                _ => Enumerable.Range(1, RowCount).Sum(index => TypedAccumulator(TypedWorkbookFixture.ExpectedRecord(index)))
            };
            using (IExcelWorkbook workbook = OpenPeer()) {
                using IDataReader reader = new PeerDataReader(workbook.FirstSheet);
                ValidateReader(reader, peerTextBytes: true);
            }
            using (MemoryStream stream = new MemoryStream(_workbook, writable: false))
            using (IDataReader reader = ExcelDocument.OpenReader(stream)) ValidateReader(reader, peerTextBytes: false);
            using (MemoryStream stream = new MemoryStream(_workbook, writable: false))
            using (IDataReader reader = global::Sylvan.Data.Excel.ExcelDataReader.Create(stream, ExcelWorkbookType.ExcelXml))
                ValidateReader(reader, peerTextBytes: false);
#if !OFFICEIMO_BENCHMARK_NEW_APIS
            using (MemoryStream stream = new MemoryStream(_workbook, writable: false))
            using (IDataReader reader = OpenExcelDataReader(stream)) ValidateReader(reader, peerTextBytes: false);
#endif
            Check(ExcelReader());
            Check(OfficeIMO());
            Check(Sylvan());
#if !OFFICEIMO_BENCHMARK_NEW_APIS
            Check(ExcelDataReader());
#endif
        }

        [Benchmark(Baseline = true)]
        public long ExcelReader() {
            using IExcelWorkbook workbook = OpenPeer();
            using IDataReader reader = new PeerDataReader(workbook.FirstSheet);
            return Scan(reader, peerTextBytes: true);
        }

        [Benchmark]
        public long OfficeIMO() {
            using MemoryStream stream = new MemoryStream(_workbook, writable: false);
            using IDataReader reader = ExcelDocument.OpenReader(stream);
            return Scan(reader, peerTextBytes: false);
        }

        [Benchmark]
        public long Sylvan() {
            using MemoryStream stream = new MemoryStream(_workbook, writable: false);
            using IDataReader reader = global::Sylvan.Data.Excel.ExcelDataReader.Create(stream, ExcelWorkbookType.ExcelXml);
            return Scan(reader, peerTextBytes: false);
        }

#if !OFFICEIMO_BENCHMARK_NEW_APIS
        /// <summary>
        /// ExcelDataReader returns the header as its first record and keeps numbers as doubles, so the
        /// typed scan reads the integer column with <c>GetDouble</c>; GetValue and the header check match the other lanes.
        /// </summary>
        [Benchmark]
        public long ExcelDataReader() {
            using MemoryStream stream = new MemoryStream(_workbook, writable: false);
            using IDataReader reader = OpenExcelDataReader(stream);
            return Scan(reader, peerTextBytes: false);
        }
#endif

        private static IDataReader OpenExcelDataReader(Stream stream) {
            ExcelDataReaderPackage::ExcelDataReader.IExcelDataReader reader = ExcelDataReaderPackage::ExcelDataReader.ExcelReaderFactory.CreateOpenXmlReader(stream);
            if (!reader.Read() || reader.FieldCount != 4) throw new InvalidDataException("ExcelDataReader header row is missing.");
            for (int column = 0; column < 4; column++)
                if (reader.GetString(column) != TypedWorkbookFixture.Headers[column]) throw new InvalidDataException("ExcelDataReader header differs.");
            return new HeaderSkippedReader(reader);
        }

        private IExcelWorkbook OpenPeer() => ExcelReaderApi.FromXlsx(new MemoryStream(_workbook, writable: false), leaveOpen: false);

        private long Scan(IDataReader reader, bool peerTextBytes) {
            long accumulator = 0;
            int count = 0;
            while (reader.Read()) {
                if (Access == AdoAccess.GetValue) {
                    for (int column = 0; column < reader.FieldCount; column++)
                        accumulator += reader.GetValue(column) is null ? 0 : 1;
                }
#if OFFICEIMO_BENCHMARK_NEW_APIS
                else if (Access == AdoAccess.Utf8TextCopy) {
                    // ExcelReader defines text copying on GetBytes. OfficeIMO keeps the
                    // provider's binary GetBytes contract and exposes text copying explicitly.
                    accumulator += peerTextBytes
                        ? reader.GetBytes(0, 0, _buffer, 0, _buffer.Length)
                        : reader.GetUtf8Bytes(0, 0, _buffer, 0, _buffer.Length);
                }
#endif
                else {
                    accumulator = unchecked(accumulator + reader.GetString(0).Length + GetInt32(reader, 1)
                        + reader.GetDateTime(2).Day + (long)reader.GetDouble(3));
                }
                count++;
            }
            if (count != RowCount) throw new InvalidDataException("ADO scan returned an incorrect row count.");
            return Check(accumulator);
        }

        private void ValidateReader(IDataReader reader, bool peerTextBytes) {
            if (reader.FieldCount != 4) throw new InvalidDataException("ADO input width differs.");
            for (int column = 0; column < 4; column++)
                if (reader.GetName(column) != TypedWorkbookFixture.Headers[column]) throw new InvalidDataException("ADO header differs.");
            int index = 0;
            while (reader.Read()) {
                TypedWorkbookFixture.ValidateRecord(new TypedRecord {
                    Name = reader.GetString(0), Id = GetInt32(reader, 1),
                    Date = reader.GetDateTime(2), Value = reader.GetDouble(3)
                }, ++index);
                TypedRecord expected = TypedWorkbookFixture.ExpectedRecord(index);
                object rawDate = reader.GetValue(2);
                DateTime date = rawDate is DateTime nativeDate ? nativeDate
                    : rawDate is string text ? DateTime.Parse(text, CultureInfo.InvariantCulture)
                    : DateTime.FromOADate(Convert.ToDouble(rawDate, CultureInfo.InvariantCulture));
                if (!Equals(reader.GetValue(0), expected.Name) || Convert.ToInt32(reader.GetValue(1), CultureInfo.InvariantCulture) != expected.Id
                    || date != expected.Date || Convert.ToDouble(reader.GetValue(3), CultureInfo.InvariantCulture) != expected.Value)
                    throw new InvalidDataException("ADO GetValue fields differ.");
#if OFFICEIMO_BENCHMARK_NEW_APIS
                if (Access == AdoAccess.Utf8TextCopy) {
                    byte[] expectedUtf8 = Encoding.UTF8.GetBytes(expected.Name!);
                    _buffer.AsSpan().Fill(0xA5);
                    long copied = peerTextBytes
                        ? reader.GetBytes(0, 0, _buffer, 0, _buffer.Length)
                        : reader.GetUtf8Bytes(0, 0, _buffer, 0, _buffer.Length);
                    if (copied != expectedUtf8.Length || !_buffer.AsSpan(0, expectedUtf8.Length).SequenceEqual(expectedUtf8))
                        throw new InvalidDataException($"ADO UTF8 copy bytes/count differ at row {index}.");
                }
#endif
            }
            if (index != RowCount || reader.NextResult()) throw new InvalidDataException("ADO shape differs.");
        }

        private static int GetInt32(IDataReader reader, int ordinal) =>
            reader is HeaderSkippedReader ? checked((int)reader.GetDouble(ordinal)) : reader.GetInt32(ordinal);

        private static long TypedAccumulator(TypedRecord record) => record.Name!.Length + record.Id + record.Date.Day + (long)record.Value;
        private long Check(long result) => result == _expected ? result : throw new InvalidDataException("ADO accumulator differs.");
    }

    /// <summary>Presents ExcelDataReader's rows after its header record, with the header as column names.</summary>
    internal sealed class HeaderSkippedReader(ExcelDataReaderPackage::ExcelDataReader.IExcelDataReader inner) : IDataReader {
        public object this[int i] => inner[i];
        public object this[string name] => inner[GetOrdinal(name)];
        public int Depth => inner.Depth;
        public bool IsClosed => inner.IsClosed;
        public int RecordsAffected => inner.RecordsAffected;
        public int FieldCount => inner.FieldCount;
        public void Close() => inner.Close();
        public void Dispose() => inner.Dispose();
        public bool GetBoolean(int i) => inner.GetBoolean(i);
        public byte GetByte(int i) => inner.GetByte(i);
        public long GetBytes(int i, long fieldOffset, byte[]? buffer, int bufferoffset, int length) => inner.GetBytes(i, fieldOffset, buffer, bufferoffset, length);
        public char GetChar(int i) => inner.GetChar(i);
        public long GetChars(int i, long fieldoffset, char[]? buffer, int bufferoffset, int length) => inner.GetChars(i, fieldoffset, buffer, bufferoffset, length);
        public IDataReader GetData(int i) => inner.GetData(i);
        public string GetDataTypeName(int i) => inner.GetDataTypeName(i);
        public DateTime GetDateTime(int i) => inner.GetDateTime(i);
        public decimal GetDecimal(int i) => inner.GetDecimal(i);
        public double GetDouble(int i) => inner.GetDouble(i);
        public Type GetFieldType(int i) => inner.GetFieldType(i);
        public float GetFloat(int i) => inner.GetFloat(i);
        public Guid GetGuid(int i) => inner.GetGuid(i);
        public short GetInt16(int i) => inner.GetInt16(i);
        public int GetInt32(int i) => inner.GetInt32(i);
        public long GetInt64(int i) => inner.GetInt64(i);
        public string GetName(int i) => TypedWorkbookFixture.Headers[i];
        public int GetOrdinal(string name) => Array.IndexOf(TypedWorkbookFixture.Headers, name);
        public DataTable? GetSchemaTable() => inner.GetSchemaTable();
        public string GetString(int i) => inner.GetString(i);
        public object GetValue(int i) => inner.GetValue(i);
        public int GetValues(object[] values) => inner.GetValues(values);
        public bool IsDBNull(int i) => inner.IsDBNull(i);
        public bool NextResult() => inner.NextResult();
        public bool Read() => inner.Read();
    }
}
