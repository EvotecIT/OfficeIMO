#if NET10_0_OR_GREATER
using SpreadCheetah;
using BenchmarkDotNet.Attributes;
using OfficeIMO.Benchmarks;

namespace OfficeIMO.Excel.Benchmarks;

/// <summary>Complete in-memory packages from the same generated typed rows, with independent output validation.</summary>
[MemoryDiagnoser]
public class ExcelReaderGeneratedWriteBenchmarks {
    [Params(ExcelFileFormat.Xlsx, ExcelFileFormat.Xlsb, ExcelFileFormat.Xls)]
    public ExcelFileFormat Format { get; set; }

    [Params(50_000)]
    public int RowCount { get; set; }

    [GlobalSetup(Target = nameof(OfficeIMO))]
    public void SetupOfficeIMO() {
        ApplyPriorityOverride();
        Record("OfficeIMO", "Default", () => Validate(OfficeIMO()));
    }

    [GlobalSetup(Target = nameof(ExcelReaderNet))]
    public void SetupExcelReader() {
        ApplyPriorityOverride();
        Record("ExcelReader.NET", "Default", () => Validate(ExcelReaderNet()));
    }

    [GlobalSetup(Target = nameof(OfficeIMO_WriteData))]
    public void SetupOfficeIMOBuffered() {
        ApplyPriorityOverride();
        Record("OfficeIMO", "WriteData", () => Validate(OfficeIMO_WriteData()));
    }

    [GlobalSetup(Target = nameof(OfficeIMO_MatchingWriteData))]
    public void SetupOfficeIMOMatching() {
        ApplyPriorityOverride();
        Record("OfficeIMO", "MatchingWriteData", () => Validate(OfficeIMO_MatchingWriteData()));
    }

    [GlobalSetup(Targets = [nameof(ExcelReaderNet_Prefetch), nameof(ExcelReaderNet_Parallel1), nameof(ExcelReaderNet_Parallel8)])]
    public void SetupExcelReaderOptions() {
        ApplyPriorityOverride();
        Record("ExcelReader.NET", "Prefetch", () => Validate(ExcelReaderNet_Prefetch()));
        Record("ExcelReader.NET", "Parallel1", () => Validate(ExcelReaderNet_Parallel1()));
        Record("ExcelReader.NET", "Parallel8", () => Validate(ExcelReaderNet_Parallel8()));
    }

    [GlobalSetup(Target = nameof(SpreadCheetah))]
    public void SetupSpreadCheetah() {
        ApplyPriorityOverride();
        Record("SpreadCheetah", "Default", () => Validate(SpreadCheetah()));
    }

    [Benchmark]
    [BenchmarkCategory("case:WriteData")]
    public byte[] OfficeIMO_WriteData() => ExcelReaderGeneratedBenchmarks.WriteOfficeIMOBuffered(Format, RowCount);

    /// <summary>The typed writer producing the same cells, references and string storage as <see cref="OfficeIMO_WriteData"/>.</summary>
    [Benchmark]
    [BenchmarkCategory("case:MatchingWriteData")]
    public byte[] OfficeIMO_MatchingWriteData() => ExcelReaderGeneratedBenchmarks.WriteOfficeIMOMatchingBuffered(Format, RowCount);

    [Benchmark(Baseline = true)]
    [BenchmarkCategory("case:Default")]
    public byte[] OfficeIMO() => ExcelReaderGeneratedBenchmarks.WriteOfficeIMO(Format, RowCount);

    [Benchmark]
    [BenchmarkCategory("case:Default")]
    public byte[] ExcelReaderNet() => ExcelReaderGeneratedBenchmarks.WriteExcelReader(Format, RowCount);

    /// <summary>Validates one lane's output and records the result; ExcelDataReader rereads every row of the package.</summary>
    // ExcelReader.NET's own faster options, for XLSX and XLSB only.
    [Benchmark]
    [BenchmarkCategory("case:Prefetch")]
    public byte[] ExcelReaderNet_Prefetch() => ExcelReaderGeneratedBenchmarks.WriteExcelReader(Format, RowCount, prefetch: true);

    [Benchmark]
    [BenchmarkCategory("case:Parallel1")]
    public byte[] ExcelReaderNet_Parallel1() => ExcelReaderGeneratedBenchmarks.WriteExcelReader(Format, RowCount, parallelism: 1);

    [Benchmark]
    [BenchmarkCategory("case:Parallel8")]
    public byte[] ExcelReaderNet_Parallel8() => ExcelReaderGeneratedBenchmarks.WriteExcelReader(Format, RowCount, parallelism: 8);

    /// <summary>SpreadCheetah writes XLSX only.</summary>
    [Benchmark]
    [BenchmarkCategory("case:Default")]
    public byte[] SpreadCheetah() => WriteSpreadCheetah().GetAwaiter().GetResult();

    private async Task<byte[]> WriteSpreadCheetah() {
        using var output = new MemoryStream();
        await using var writer = await global::SpreadCheetah.Spreadsheet.CreateNewAsync(output);
        await writer.StartWorksheetAsync("Data");
        var cells = new DataCell[4];
        for (int column = 0; column < cells.Length; column++) cells[column] = new DataCell(ExcelReaderGeneratedBenchmarks.Headers[column]);
        await writer.AddRowAsync(cells);
        for (int index = 0; index < RowCount; index++) {
            var value = ExcelReaderGeneratedBenchmarks.CreateRecord(index);
            cells[0] = new DataCell(value.Name);
            cells[1] = new DataCell(value.Id);
            cells[2] = new DataCell(value.CreatedOn);
            cells[3] = new DataCell(value.Amount);
            await writer.AddRowAsync(cells);
        }
        await writer.FinishAsync();
        return output.ToArray();
    }

    internal void Record(string library, string caseName, Action validate) =>
        ExcelOutputValidation.Check(library, caseName,
            $"Format={Format}; RowCount={RowCount}; ExcelDataReader reread every row's name, id, date and amount", validate);

    // In-process execution may raise priority after the command-line override.
    private static void ApplyPriorityOverride() {
        string? priority = Environment.GetEnvironmentVariable("OFFICEIMO_BENCHMARK_PROCESS_PRIORITY");
        if (!string.IsNullOrEmpty(priority))
            Console.WriteLine($"Benchmark process priority: {BenchmarkProcessorAffinity.ApplyPriority(priority)}.");
    }

    internal void Validate(byte[] output) {
        if (Format == ExcelFileFormat.Xls) {
            var blocks = ExcelNativeBinaryWriteBenchmarks.InspectLegacyXlsDbCellBlocks(output, RowCount);
            if (blocks.Actual != blocks.Expected)
                throw new InvalidDataException($"XLS Index/DBCell structure missing or incomplete ({blocks.Actual} of {blocks.Expected} blocks). Timing withheld.");
        }
        using (var strict = ExcelDocument.OpenReader(output)) {
            while (strict.Read()) { }
        }
        // ExcelDataReader is independent of both writers and accepts all three formats.
        System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
        using var stream = new MemoryStream(output);
        using var reader = global::ExcelDataReader.ExcelReaderFactory.CreateReader(stream);
        if (!reader.Read()) throw new InvalidDataException("Missing header.");
        ExcelReaderGeneratedBenchmarks.ValidateHeaders(reader);
        int count = 0;
        while (reader.Read()) {
            ExcelReaderGeneratedBenchmarks.Validate(count++, reader.GetString(0), checked((int)reader.GetDouble(1)), reader.GetDateTime(2), reader.GetDouble(3));
        }
        if (count != RowCount || reader.NextResult()) throw new InvalidDataException("Incorrect row or sheet count.");
        if (Format == ExcelFileFormat.Xlsb) {
            using var zip = new System.IO.Compression.ZipArchive(new MemoryStream(output), System.IO.Compression.ZipArchiveMode.Read);
            var worksheet = zip.GetEntry("xl/worksheets/sheet1.bin") ?? throw new InvalidDataException("Missing worksheet.");
            using var part = worksheet.Open();
            string hash = Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(part));
            Console.WriteLine($"ValidatedXlsb: package={output.Length}; worksheet={worksheet.Length}; compressed={worksheet.CompressedLength}; sha256={hash}");
        }
    }
}
#endif
