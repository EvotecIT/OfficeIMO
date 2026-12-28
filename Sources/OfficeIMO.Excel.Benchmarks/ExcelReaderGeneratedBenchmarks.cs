#if NET10_0_OR_GREATER
using System.Data;
using System.Data.Common;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text;
using BenchmarkDotNet.Attributes;
using BenchmarkDotNet.Configs;
using ExcelReader.Core.Parser;
using OfficeIMO.Data;
using ExcelReaderApi = ExcelReader.Core.Reader.Excel;

namespace OfficeIMO.Excel.Benchmarks;

/// <summary>Matched, materialized four-column scans and object mapping of the same generated workbook.</summary>
[MemoryDiagnoser]
[CategoriesColumn]
[GroupBenchmarksBy(BenchmarkLogicalGroupRule.ByCategory)]
public partial class ExcelReaderGeneratedBenchmarks {
    internal static readonly string[] Headers = ["Name", "Id", "CreatedOn", "Amount"];
    private string _path = string.Empty;
    private long _expected;
    private bool _validate;
    private bool _ownsInput;
    internal string InputPath => _path;
    private static readonly ExcelParser<GeneratedRecord> Parser = ExcelParser.FromAttributes<GeneratedRecord>();

    [Params(ExcelFileFormat.Xlsx, ExcelFileFormat.Xlsb, ExcelFileFormat.Xls)]
    public ExcelFileFormat Format { get; set; }

    [Params(50_000)]
    public int RowCount { get; set; }

    [Params(false, true)]
    public bool EscapedNames { get; set; }

    private bool _recordValidation;

    /// <summary>The benchmark's own setup records each lane's validation; workloads that reuse <see cref="Setup"/> do not.</summary>
    [GlobalSetup]
    public void BenchmarkSetup() {
        _recordValidation = true;
        Setup();
    }

    public void Setup() {
        OfficeIMO.Benchmarks.BenchmarkProcessPriority.ApplyConfiguredPriority();
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        string root = Environment.GetEnvironmentVariable("OFFICEIMO_BENCHMARK_DATA") ?? Path.GetTempPath();
        Directory.CreateDirectory(root);
        string? pinnedRoot = Environment.GetEnvironmentVariable("OFFICEIMO_EXCEL_GENERATED_INPUT");
        _ownsInput = string.IsNullOrEmpty(pinnedRoot);
        _path = _ownsInput
            ? Path.Combine(root, $"generated-four-columns-{Guid.NewGuid():N}.{Format.ToString().ToLowerInvariant()}")
            : Path.Combine(pinnedRoot!, $"generated-four-columns-{(EscapedNames ? "escaped-" : string.Empty)}{RowCount}.{Format.ToString().ToLowerInvariant()}");
        if (_ownsInput) File.WriteAllBytes(_path, WriteOfficeIMO(Format, RowCount, EscapedNames));
        else if (!File.Exists(_path)) throw new FileNotFoundException("Pinned benchmark input is missing.", _path);
        _expected = 0;
        for (int index = 0; index < RowCount; index++) _expected = Add(_expected, CreateRecord(index, EscapedNames));
        _validate = true;
        try {
            // Each lane checks every row's name, id, date and amount against the generated records, then the count and checksum.
            RecordLane("OfficeIMO", "Read", () => OfficeIMO_Read());
            RecordLane("ExcelReader.NET", "Read", () => ExcelReaderNet_Read());
            if (Format is ExcelFileFormat.Xlsx or ExcelFileFormat.Xlsb) RecordLane("ExcelReader.NET", "ReadPrefetch", () => ExcelReaderNet_ReadPrefetch());
            RecordLane("Sylvan.Data.Excel", "Read", () => Sylvan_Read());
            RecordLane("ExcelDataReader", "Read", () => ExcelDataReader_Read());
            RecordLane("OfficeIMO", "Parse", () => OfficeIMO_Parse());
            RecordLane("ExcelReader.NET", "Parse", () => ExcelReaderNet_Parse());
        } catch { Cleanup(); throw; }
        finally { _validate = false; }
    }

    private void RecordLane(string library, string caseName, Action lane) {
        if (!_recordValidation) {
            lane();
            return;
        }
        ExcelOutputValidation.Check(library, caseName,
            $"Format={Format}; RowCount={RowCount}; EscapedNames={EscapedNames}; every row's name, id, date and amount checked", lane);
    }

    [GlobalCleanup]
    public void Cleanup() { if (_ownsInput && _path.Length > 0) File.Delete(_path); }

    [Benchmark(Baseline = true), BenchmarkCategory("Read", "case:Read")]
    public long OfficeIMO_Read() {
        using var reader = ExcelDocument.OpenReader(_path);
        return ReadLane<OfficeIMOReadLane>(reader);
    }

    [Benchmark, BenchmarkCategory("Read", "case:Read")]
    public long Sylvan_Read() {
        using var reader = global::Sylvan.Data.Excel.ExcelDataReader.Create(_path);
        return ReadLane<SylvanReadLane>(reader);
    }

    [Benchmark, BenchmarkCategory("Read", "case:Read")]
    public long ExcelDataReader_Read() {
        using var stream = File.OpenRead(_path);
        using var reader = global::ExcelDataReader.ExcelReaderFactory.CreateReader(stream);
        if (!reader.Read()) throw new InvalidDataException("Missing header.");
        ValidateHeaders(reader);
        return ReadLane<ExcelDataReaderReadLane>(reader);
    }

    internal long Read(IDataReader reader) => ReadLane<OfficeIMOReadLane>(reader);

    // Value-type tags keep one JIT profile per participant. One library's
    // preflight and timed calls must not specialize another library's loop.
    private readonly struct OfficeIMOReadLane { }
    private readonly struct SylvanReadLane { }
    private readonly struct ExcelDataReaderReadLane { }
    private readonly struct OfficeIMOParseLane { }
    private readonly struct ExcelReaderParseLane { }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private long ReadLane<TLane>(IDataReader reader) where TLane : struct {
        ValidateHeaders(reader, reader is DbDataReader);
        long checksum = 0;
        int count = 0;
        while (reader.Read()) {
            string name = reader.GetString(0);
            int id = reader is DbDataReader ? reader.GetInt32(1) : checked((int)reader.GetDouble(1));
            DateTime date = reader.GetDateTime(2);
            double amount = reader.GetDouble(3);
            if (_validate) Validate(count, name, id, date, amount, EscapedNames);
            checksum = Add(checksum, name, id, date, amount);
            count++;
        }
        return Check(checksum, count);
    }

    [Benchmark(Baseline = true), BenchmarkCategory("Parse", "case:Parse")]
    public long OfficeIMO_Parse() {
        using var reader = ExcelDocument.OpenReader(_path);
        return ObserveLane<OfficeIMOParseLane>(reader.RowsAs<GeneratedRecord>());
    }

    [Benchmark, BenchmarkCategory("Parse", "case:Parse")]
    public long ExcelReaderNet_Parse() {
        switch (Format) {
            case ExcelFileFormat.Xlsx:
                using (var reader = ExcelReaderApi.FromXlsxFile(_path)) return ObserveLane<ExcelReaderParseLane>(Parser.Parse(reader.FirstSheet));
            case ExcelFileFormat.Xlsb:
                using (var reader = ExcelReaderApi.FromXlsbFile(_path)) return ObserveLane<ExcelReaderParseLane>(Parser.Parse(reader.FirstSheet));
            case ExcelFileFormat.Xls:
                using (var reader = ExcelReaderApi.FromXlsFile(_path)) return ObserveLane<ExcelReaderParseLane>(Parser.Parse(reader.FirstSheet));
            default: throw new ArgumentOutOfRangeException();
        }
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private long ObserveLane<TLane>(IEnumerable<GeneratedRecord> rows) where TLane : struct {
        long checksum = 0;
        int count = 0;
        foreach (var row in rows) {
            if (_validate) Validate(count, row.Name, row.Id, row.CreatedOn, row.Amount, EscapedNames);
            checksum = Add(checksum, row);
            count++;
        }
        return Check(checksum, count);
    }

    private long Check(long checksum, int count) {
        if (count != RowCount || checksum != _expected) throw new InvalidDataException($"{Format}: unexpected row count or checksum: {count}, {checksum}.");
        return checksum;
    }

    internal static void ValidateHeaders(IDataRecord reader, bool useNames = false) {
        if (reader.FieldCount != Headers.Length) throw new InvalidDataException("Incorrect field count.");
        for (int i = 0; i < Headers.Length; i++) {
            if ((useNames ? reader.GetName(i) : reader.GetString(i)) != Headers[i]) throw new InvalidDataException("Incorrect header.");
        }
    }

    internal static GeneratedRecord CreateRecord(int index, bool escapedNames = false) => new() {
        Name = escapedNames
            ? "Name <" + index.ToString(CultureInfo.InvariantCulture) + "> & \"quoted\" 'apostrophe'"
            : "Name " + index.ToString(CultureInfo.InvariantCulture), Id = index + 1,
        CreatedOn = new DateTime(2024, 1, 1).AddDays(index % 365), Amount = index * 1.25
    };

    internal static void Validate(int index, string name, int id, DateTime date, double amount, bool escapedNames = false) {
        var expected = CreateRecord(index, escapedNames);
        if (name != expected.Name || id != expected.Id || date != expected.CreatedOn || amount != expected.Amount)
            throw new InvalidDataException($"Incorrect row {index}.");
    }

    internal static long Add(long checksum, GeneratedRecord row) => Add(checksum, row.Name, row.Id, row.CreatedOn, row.Amount);
    private static long Add(long checksum, string name, int id, DateTime date, double amount) {
        unchecked {
            // Observe every decoded character and typed value, identically for all engines.
            foreach (char c in name) checksum = checksum * 31 + c;
            return ((checksum * 31 + id) * 31 + date.Ticks) * 31 + BitConverter.DoubleToInt64Bits(amount);
        }
    }

    public sealed class GeneratedRecord {
        public string Name { get; set; } = string.Empty;
        public int Id { get; set; }
        public DateTime CreatedOn { get; set; }
        public double Amount { get; set; }
    }
}
#endif
