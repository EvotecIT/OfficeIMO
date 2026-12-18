using System.Globalization;
using System.Text;
using BenchmarkDotNet.Attributes;
using nietras.SeparatedValues;
using CsvHelperConfiguration = CsvHelper.Configuration.CsvConfiguration;
using CsvHelperReader = CsvHelper.CsvReader;
using CsvHelperWriter = CsvHelper.CsvWriter;
using DataplatCsvDataReader = Dataplat.Dbatools.Csv.Reader.CsvDataReader;
using DataplatCsvReaderOptions = Dataplat.Dbatools.Csv.Reader.CsvReaderOptions;
using DataplatCsvWriter = Dataplat.Dbatools.Csv.Writer.CsvWriter;
using DataplatCsvWriterOptions = Dataplat.Dbatools.Csv.Writer.CsvWriterOptions;
using SepLib = nietras.SeparatedValues.Sep;
using SepReaderOptions = nietras.SeparatedValues.SepReaderOptions;
using SepWriterOptions = nietras.SeparatedValues.SepWriterOptions;
using SylvanCsvDataReader = Sylvan.Data.Csv.CsvDataReader;
using SylvanCsvDataWriter = Sylvan.Data.Csv.CsvDataWriter;
using SylvanCsvDataWriterOptions = Sylvan.Data.Csv.CsvDataWriterOptions;
using ExcelReaderApi = ExcelReader.Core.Reader.Excel;

namespace OfficeIMO.Csv.Benchmarks;

[MemoryDiagnoser]
public class CsvWideBenchmarks
{
    private static readonly string[] Headers = CreateHeaders();
    private static readonly DataplatCsvReaderOptions DataplatReaderOptions = new() { HasHeaderRow = true };
    private static readonly DataplatCsvWriterOptions DataplatWriterOptions = new() { NewLine = "\n" };
    private static readonly CsvHelperConfiguration CsvHelperWriteConfiguration = new(CultureInfo.InvariantCulture) { NewLine = "\n" };
    private static readonly SepReaderOptions SepReadOptions = SepLib.New(',').Reader(options => options with { Unescape = true });
    private static readonly SepWriterOptions SepWriteOptions = SepLib.New(',').Writer(options => options with { WriteHeader = true, Escape = true });
    private static readonly SylvanCsvDataWriterOptions SylvanWriterOptions = new() { NewLine = "\n" };

    private object?[][] _rows = [];
    private string?[][] _textRows = [];
    private string _csvText = string.Empty;
    private byte[] _csvUtf8 = [];
    private bool _captureWriteOutput;
    private string? _capturedWriteOutput;
    private string _csvPath = string.Empty;
    private CsvSchema _wideSchema = new CsvSchemaBuilder().Build();

    [ParamsSource(nameof(RowCounts))]
    public int RowCount { get; set; }

    public IEnumerable<int> RowCounts()
    {
        string? selected = Environment.GetEnvironmentVariable("OFFICEIMO_CSV_WIDE_ROW_COUNT");
        if (string.IsNullOrWhiteSpace(selected)) return [1000, 10000, 25000];
        if (!int.TryParse(selected, NumberStyles.None, CultureInfo.InvariantCulture, out int rowCount) || rowCount <= 0)
            throw new ArgumentException("OFFICEIMO_CSV_WIDE_ROW_COUNT must be a positive integer.");
        return [rowCount];
    }

    [GlobalSetup]
    public void Setup()
    {
        _rows = CsvWideBenchmarkData.Create(RowCount);
        _textRows = _rows.Select(ProjectTextRow).ToArray();

        using var writer = new StringWriter(CultureInfo.InvariantCulture);
        using var csv = CsvDocument.CreateWriter(writer, new CsvWriterOptions { NewLine = "\n", LeaveOpen = true });
        csv.WriteRows(Headers, _rows);

        _csvText = writer.ToString();
        _csvUtf8 = Encoding.UTF8.GetBytes(_csvText);
        _csvPath = Path.Combine(Path.GetTempPath(), $"OfficeIMO.Csv.Benchmarks.{Guid.NewGuid():N}.csv");
        File.WriteAllText(_csvPath, _csvText, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));

        var schema = new CsvSchemaBuilder();
        schema.Column(Headers[0]).AsInt32();
        schema.Column(Headers[1]).AsString();
        schema.Column(Headers[2]).AsDateTime();
        schema.Column(Headers[3]).AsBoolean();
        for (var i = 4; i < Headers.Length; i++)
        {
            schema.Column(Headers[i]).AsType(typeof(decimal));
        }

        _wideSchema = schema.Build();
        ValidateWriteBenchmarkOutputs();
        ValidateReadBenchmarkOutputs();
    }

    private void ValidateWriteBenchmarkOutputs()
    {
        ValidateWriteOutput(nameof(OfficeIMO_WriteProjectedRows), OfficeIMO_WriteProjectedRows, expectedObjectRows: _rows);
        ValidateWriteOutput(nameof(OfficeIMO_WriteIncrementalProjectedRows), OfficeIMO_WriteIncrementalProjectedRows, expectedObjectRows: _rows);
        ValidateWriteOutput(nameof(OfficeIMO_WriteDataReader), OfficeIMO_WriteDataReader, expectedObjectRows: _rows);
        ValidateWriteOutput(nameof(CsvHelper_WriteProjectedRows), CsvHelper_WriteProjectedRows, expectedObjectRows: _rows);
        ValidateWriteOutput(nameof(Sylvan_WriteProjectedRows), Sylvan_WriteProjectedRows, expectedObjectRows: _rows);
        ValidateWriteOutput(nameof(Dataplat_WriteProjectedRows), Dataplat_WriteProjectedRows, expectedObjectRows: _rows);
        ValidateWriteOutput(nameof(Dataplat_WriteFromReader), Dataplat_WriteFromReader, expectedObjectRows: _rows);
        ValidateWriteOutput(nameof(OfficeIMO_WriteProjectedRowsUtf8Stream), OfficeIMO_WriteProjectedRowsUtf8Stream, expectedObjectRows: _rows, reportsUtf8Bytes: true);
        ValidateWriteOutput(nameof(ExcelReaderNet_WriteProjectedRowsUtf8Stream), ExcelReaderNet_WriteProjectedRowsUtf8Stream, expectedObjectRows: _rows, reportsUtf8Bytes: true);

        ValidateWriteOutput(nameof(OfficeIMO_WriteValidatedTextRows), OfficeIMO_WriteValidatedTextRows, _textRows);
        ValidateWriteOutput(nameof(OfficeIMO_WriteTextRows), OfficeIMO_WriteTextRows, _textRows);
        ValidateWriteOutput(nameof(CsvHelper_WriteTextRows), CsvHelper_WriteTextRows, _textRows);
        ValidateWriteOutput(nameof(Sylvan_WriteTextRows), Sylvan_WriteTextRows, _textRows);
        ValidateWriteOutput(nameof(Dataplat_WriteTextRows), Dataplat_WriteTextRows, _textRows);
        ValidateWriteOutput(nameof(Sep_WriteTextRows), Sep_WriteTextRows, _textRows);
    }

    private void ValidateWriteOutput(
        string method,
        Func<int> write,
        string?[][]? expectedTextRows = null,
        object?[][]? expectedObjectRows = null,
        bool reportsUtf8Bytes = false)
    {
        _captureWriteOutput = true;
        _capturedWriteOutput = null;
        try
        {
            var reportedLength = write();
            var output = _capturedWriteOutput
                ?? throw new InvalidOperationException($"{method} did not expose its output to benchmark preflight.");
            int expectedLength = reportsUtf8Bytes ? Encoding.UTF8.GetByteCount(output) : output.Length;
            if (reportedLength != expectedLength)
            {
                string unit = reportsUtf8Bytes ? "UTF-8 bytes" : "characters";
                throw new InvalidOperationException($"{method} reported {reportedLength} {unit} but produced {expectedLength}.");
            }

            CsvBenchmarkOutputValidator.Validate(method, output, Headers, RowCount, expectedTextRows, expectedObjectRows);
        }
        finally
        {
            _captureWriteOutput = false;
            _capturedWriteOutput = null;
        }
    }

    private void ValidateReadBenchmarkOutputs()
    {
        var dataChecksum = 0;
        foreach (var row in _textRows)
        {
            for (var i = 0; i < row.Length; i++)
            {
                dataChecksum += 1 + (row[i]?.Length ?? 0);
            }
        }

        ValidateReadOutput(nameof(OfficeIMO_ReadRowsReusableCallback), OfficeIMO_ReadRowsReusableCallback, dataChecksum);
        ValidateReadOutput(nameof(OfficeIMO_ReadRowFieldSpansMaterialized), OfficeIMO_ReadRowFieldSpansMaterialized, dataChecksum);
        ValidateReadOutput(nameof(OfficeIMO_ReadTextRowFieldSpansMaterialized), OfficeIMO_ReadTextRowFieldSpansMaterialized, dataChecksum);

        ValidateReadOutput(nameof(OfficeIMO_ReadRecordsReusableSkipHeader), OfficeIMO_ReadRecordsReusableSkipHeader, dataChecksum);
        ValidateReadOutput(nameof(OfficeIMO_ReadFieldSpansSkipHeader), OfficeIMO_ReadFieldSpansSkipHeader, dataChecksum);
        ValidateReadOutput(nameof(OfficeIMO_ReadFieldSpanVisitorSkipHeader), OfficeIMO_ReadFieldSpanVisitorSkipHeader, dataChecksum);
        ValidateReadOutput(nameof(OfficeIMO_ReadTextFieldSpanVisitorSkipHeader), OfficeIMO_ReadTextFieldSpanVisitorSkipHeader, dataChecksum);
        ValidateReadOutput(nameof(OfficeIMO_ReadDataTableStrings), OfficeIMO_ReadDataTableStrings, dataChecksum);
        ValidateReadOutput(nameof(OfficeIMO_ReadDataTableInferredSchema), OfficeIMO_ReadDataTableInferredSchema, dataChecksum);
        ValidateReadOutput(nameof(OfficeIMO_ReadDataTableLoadDataReaderStrings), OfficeIMO_ReadDataTableLoadDataReaderStrings, dataChecksum);
        ValidateReadOutput(nameof(OfficeIMO_ReadDataTableLoadDataReaderInferredSchema), OfficeIMO_ReadDataTableLoadDataReaderInferredSchema, dataChecksum);
        ValidateReadOutput(nameof(OfficeIMO_ReadDataReaderStrings), OfficeIMO_ReadDataReaderStrings, dataChecksum);
        ValidateReadOutput(nameof(OfficeIMO_ReadDataReaderGetStrings), OfficeIMO_ReadDataReaderGetStrings, dataChecksum);
        ValidateReadOutput(nameof(OfficeIMO_ReadDataReaderInferredSchema), OfficeIMO_ReadDataReaderInferredSchema, dataChecksum);
        ValidateReadOutput(nameof(OfficeIMO_ReadDataReaderExplicitSchema), OfficeIMO_ReadDataReaderExplicitSchema, dataChecksum);
        ValidateReadOutput(nameof(OfficeIMO_ReadFileDataReaderExplicitSchema), OfficeIMO_ReadFileDataReaderExplicitSchema, dataChecksum);
        ValidateReadOutput(nameof(OfficeIMO_ReadFieldSpansMaterializedSkipHeader), OfficeIMO_ReadFieldSpansMaterializedSkipHeader, dataChecksum);
        ValidateReadOutput(nameof(CsvHelper_ReadFields), CsvHelper_ReadFields, dataChecksum);
        ValidateReadOutput(nameof(Sylvan_ReadFields), Sylvan_ReadFields, dataChecksum);
        ValidateReadOutput(nameof(Sylvan_ReadDataTableLoad), Sylvan_ReadDataTableLoad, dataChecksum);
        ValidateReadOutput(nameof(Sylvan_ReadFieldSpans), Sylvan_ReadFieldSpans, dataChecksum);
        ValidateReadOutput(nameof(Dataplat_ReadFields), Dataplat_ReadFields, dataChecksum);
        ValidateReadOutput(nameof(Dataplat_ReadDataTableLoad), Dataplat_ReadDataTableLoad, dataChecksum);
        ValidateReadOutput(nameof(Sep_ReadFields), Sep_ReadFields, dataChecksum);
        ValidateReadOutput(nameof(Sep_ReadFieldSpans), Sep_ReadFieldSpans, dataChecksum);
        CsvWideReadObservation expectedUtf8Observation = ObserveRows(_textRows);
        ValidateUtf8ReadOutput(nameof(OfficeIMO_ReadUtf8Fields), OfficeIMO_ReadUtf8Fields, expectedUtf8Observation);
        ValidateUtf8ReadOutput(nameof(ExcelReaderNet_ReadUtf8Fields), ExcelReaderNet_ReadUtf8Fields, expectedUtf8Observation);
    }

    private static void ValidateReadOutput(string method, Func<int> read, int expectedChecksum)
    {
        var actualChecksum = read();
        if (actualChecksum != expectedChecksum)
        {
            throw new InvalidOperationException(
                $"{method} returned checksum {actualChecksum}; expected {expectedChecksum}. The benchmark lane did not read the equivalent CSV payload.");
        }
    }

    private int CompleteWrite(StringWriter writer)
    {
        var buffer = writer.GetStringBuilder();
        if (_captureWriteOutput)
        {
            _capturedWriteOutput = buffer.ToString();
        }

        return buffer.Length;
    }

    private int CompleteWrite(string output)
    {
        if (_captureWriteOutput)
        {
            _capturedWriteOutput = output;
        }

        return output.Length;
    }

    private static void ValidateUtf8ReadOutput(
        string method,
        Func<CsvWideReadObservation> read,
        CsvWideReadObservation expected)
    {
        CsvWideReadObservation actual = read();
        if (actual != expected)
        {
            throw new InvalidOperationException(
                $"{method} returned {actual}; expected {expected}. The benchmark lane did not read the exact ordered UTF-8 CSV payload.");
        }
    }

    private int CompleteUtf8Write(MemoryStream stream)
    {
        if (_captureWriteOutput)
        {
            string output = Encoding.UTF8.GetString(stream.GetBuffer(), 0, checked((int)stream.Length));
            _capturedWriteOutput = output;
        }

        return checked((int)stream.Length);
    }

    [GlobalCleanup]
    public void Cleanup()
    {
        if (_csvPath.Length > 0 && File.Exists(_csvPath))
        {
            File.Delete(_csvPath);
        }
    }

    [Benchmark(Baseline = true)]
    [BenchmarkCategory("library:OfficeIMO", "case:WriteProjectedRows")]
    public int OfficeIMO_WriteProjectedRows()
    {
        using var writer = new StringWriter(CultureInfo.InvariantCulture);
        using var csv = CsvDocument.CreateWriter(writer, new CsvWriterOptions { NewLine = "\n", LeaveOpen = true });
        csv.WriteRows(Headers, _rows);

        return CompleteWrite(writer);
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:WriteIncrementalProjectedRows")]
    public int OfficeIMO_WriteIncrementalProjectedRows()
    {
        using var writer = new StringWriter(CultureInfo.InvariantCulture);
        using var csv = CsvDocument.CreateWriter(writer, new CsvWriterOptions { NewLine = "\n", LeaveOpen = true });
        if (_rows.Length == 0)
        {
            return 0;
        }

        csv.WriteRow(Headers, _rows[0]);
        for (var i = 1; i < _rows.Length; i++)
        {
            csv.WriteRow(_rows[i]);
        }

        return CompleteWrite(writer);
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:WriteValidatedTextRows")]
    public int OfficeIMO_WriteValidatedTextRows()
    {
        using var writer = new StringWriter(CultureInfo.InvariantCulture);
        using var csv = CsvDocument.CreateWriter(writer, new CsvWriterOptions { NewLine = "\n", LeaveOpen = true });
        csv.WriteTextRows(Headers, _textRows);

        return CompleteWrite(writer);
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:WriteTextRows")]
    public int OfficeIMO_WriteTextRows()
    {
        using var writer = new StringWriter(CultureInfo.InvariantCulture);
        using var csv = CsvDocument.CreateWriter(writer, new CsvWriterOptions { NewLine = "\n", LeaveOpen = true });
        if (_textRows.Length == 0)
        {
            return 0;
        }

        csv.WriteRow(Headers, _textRows[0]);
        for (var i = 1; i < _textRows.Length; i++)
        {
            csv.WriteTextRow(_textRows[i]);
        }

        return CompleteWrite(writer);
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:WriteDataReader")]
    public int OfficeIMO_WriteDataReader()
    {
        using var writer = new StringWriter(CultureInfo.InvariantCulture);
        using var reader = new BenchmarkArrayDataReader(Headers, _rows);
        CsvDocument.WriteDataReader(writer, reader, new CsvSaveOptions { NewLine = "\n" });
        return CompleteWrite(writer);
    }

    [Benchmark]
    [BenchmarkCategory("library:CsvHelper", "case:WriteProjectedRows")]
    public int CsvHelper_WriteProjectedRows()
    {
        using var writer = new StringWriter(CultureInfo.InvariantCulture);
        using var csv = new CsvHelperWriter(writer, CsvHelperWriteConfiguration);
        foreach (var header in Headers)
        {
            csv.WriteField(header);
        }

        csv.NextRecord();
        foreach (var row in _rows)
        {
            foreach (var value in row)
            {
                csv.WriteField(value);
            }

            csv.NextRecord();
        }

        return CompleteWrite(writer);
    }

    [Benchmark]
    [BenchmarkCategory("library:CsvHelper", "case:WriteTextRows")]
    public int CsvHelper_WriteTextRows()
    {
        using var writer = new StringWriter(CultureInfo.InvariantCulture);
        using var csv = new CsvHelperWriter(writer, CsvHelperWriteConfiguration);
        foreach (var header in Headers)
        {
            csv.WriteField(header);
        }

        csv.NextRecord();
        foreach (string?[] row in _textRows)
        {
            foreach (string? value in row)
            {
                csv.WriteField(value);
            }

            csv.NextRecord();
        }

        return CompleteWrite(writer);
    }

    [Benchmark]
    [BenchmarkCategory("library:Sylvan.Data.Csv", "case:WriteProjectedRows")]
    public int Sylvan_WriteProjectedRows()
    {
        using var writer = new StringWriter(CultureInfo.InvariantCulture);
        using var reader = new BenchmarkArrayDataReader(Headers, _rows);
        using var csv = SylvanCsvDataWriter.Create(writer, SylvanWriterOptions);
        csv.Write(reader);
        return CompleteWrite(writer);
    }

    [Benchmark]
    [BenchmarkCategory("library:Sylvan.Data.Csv", "case:WriteTextRows")]
    public int Sylvan_WriteTextRows()
    {
        using var writer = new StringWriter(CultureInfo.InvariantCulture);
        using var reader = new BenchmarkArrayDataReader(Headers, _textRows);
        using var csv = SylvanCsvDataWriter.Create(writer, SylvanWriterOptions);
        csv.Write(reader);
        return CompleteWrite(writer);
    }

    [Benchmark]
    [BenchmarkCategory("library:Dataplat.Dbatools.Csv", "case:WriteProjectedRows")]
    public int Dataplat_WriteProjectedRows()
    {
        using var writer = new StringWriter(CultureInfo.InvariantCulture);
        using var csv = new DataplatCsvWriter(writer, DataplatWriterOptions);
        csv.WriteHeader(Headers);
        foreach (var row in _rows)
        {
            csv.WriteRow(row);
        }

        return CompleteWrite(writer);
    }

    [Benchmark]
    [BenchmarkCategory("library:Dataplat.Dbatools.Csv", "case:WriteTextRows")]
    public int Dataplat_WriteTextRows()
    {
        using var writer = new StringWriter(CultureInfo.InvariantCulture);
        using var csv = new DataplatCsvWriter(writer, DataplatWriterOptions);
        csv.WriteHeader(Headers);
        foreach (string?[] row in _textRows)
        {
            csv.WriteRow(row);
        }

        return CompleteWrite(writer);
    }

    [Benchmark]
    [BenchmarkCategory("library:Dataplat.Dbatools.Csv", "case:WriteFromReader")]
    public int Dataplat_WriteFromReader()
    {
        using var writer = new StringWriter(CultureInfo.InvariantCulture);
        using var reader = new BenchmarkArrayDataReader(Headers, _rows);
        using var csv = new DataplatCsvWriter(writer, DataplatWriterOptions);
        csv.WriteFromReader(reader);
        return CompleteWrite(writer);
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:WriteProjectedRowsUtf8Stream")]
    public int OfficeIMO_WriteProjectedRowsUtf8Stream()
    {
        using var stream = new MemoryStream();
        using (var writer = new StreamWriter(
            stream,
            new UTF8Encoding(encoderShouldEmitUTF8Identifier: false),
            bufferSize: 16 * 1024,
            leaveOpen: true))
        {
            using var csv = CsvDocument.CreateWriter(writer, new CsvWriterOptions { NewLine = "\n", LeaveOpen = true });
            csv.WriteRows(Headers, _rows);
            writer.Flush();
        }

        return CompleteUtf8Write(stream);
    }

    [Benchmark]
    [BenchmarkCategory("library:ExcelReader.NET", "case:WriteProjectedRowsUtf8Stream")]
    public int ExcelReaderNet_WriteProjectedRowsUtf8Stream()
    {
        using var stream = new MemoryStream();
#if NET10_0_OR_GREATER
        using (ExcelReaderNetCsvWriter workbook = ExcelReaderNetCsvWriter.Create(stream, leaveOpen: true))
        using (var csv = workbook.AddSheet("Data"))
#else
        using (ExcelReaderNetCsvWriter csv = ExcelReaderNetCsvWriter.Create(stream, leaveOpen: true))
#endif
        {
            using (ExcelReaderNetCsvRowWriter header = csv.StartRow())
            {
                foreach (string value in Headers)
                {
                    header.Write(value);
                }
            }

            foreach (object?[] values in _rows)
            {
                using ExcelReaderNetCsvRowWriter row = csv.StartRow();
                row.Write((int)values[0]!);
                row.Write((string?)values[1]);
                row.Write((DateTime)values[2]!);
                row.Write((bool)values[3]!);
                for (int column = 4; column < values.Length; column++)
                {
                    row.Write((decimal)values[column]!);
                }
            }
        }

        return CompleteUtf8Write(stream);
    }

    [Benchmark]
    [BenchmarkCategory("library:Sep", "case:WriteTextRows")]
    public int Sep_WriteTextRows()
    {
        var options = SepWriteOptions;
        using var csv = options.ToText();
        foreach (string?[] row in _textRows)
        {
            using var csvRow = csv.NewRow();
            for (var i = 0; i < Headers.Length; i++)
            {
                csvRow[Headers[i]].Set(row[i].AsSpan());
            }
        }

        return CompleteWrite(csv.ToString());
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:ReadRowsReusableCallback")]
    public int OfficeIMO_ReadRowsReusableCallback()
    {
        using var reader = new StringReader(_csvText);
        var checksum = 0;
        CsvDocument.ReadRowsReusable(reader, (_, values) =>
        {
            checksum += MeasureValues(values);
        });

        return checksum;
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:ReadRowFieldSpansMaterialized")]
    public int OfficeIMO_ReadRowFieldSpansMaterialized()
    {
        using var reader = new StringReader(_csvText);
        var visitor = new CsvMaterializingRowFieldSpanVisitor();
        CsvDocument.ReadRowFieldSpans(reader, ref visitor);
        return visitor.FieldCount + visitor.TextLength;
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:ReadTextRowFieldSpansMaterialized")]
    public int OfficeIMO_ReadTextRowFieldSpansMaterialized()
    {
        var visitor = new CsvMaterializingRowFieldSpanVisitor();
        CsvDocument.ReadRowFieldSpansFromText(_csvText, ref visitor);
        return visitor.FieldCount + visitor.TextLength;
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:ReadRecordsReusableSkipHeader")]
    public int OfficeIMO_ReadRecordsReusableSkipHeader()
    {
        using var reader = new StringReader(_csvText);
        var checksum = 0;
        CsvDocument.ReadRecordsReusable(
            reader,
            values =>
            {
                checksum += MeasureValues(values);
            },
            new CsvLoadOptions { SkipInitialRecords = 1 });

        return checksum;
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:ReadFieldSpansSkipHeader")]
    public int OfficeIMO_ReadFieldSpansSkipHeader()
    {
        using var reader = new StringReader(_csvText);
        var checksum = 0;
        CsvDocument.ReadFieldSpans(
            reader,
            (_, _, value) =>
            {
                checksum += 1 + value.Length;
            },
            new CsvLoadOptions { SkipInitialRecords = 1 });

        return checksum;
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:ReadFieldSpanVisitorSkipHeader")]
    public int OfficeIMO_ReadFieldSpanVisitorSkipHeader()
    {
        using var reader = new StringReader(_csvText);
        var visitor = new CountingFieldSpanVisitor();
        CsvDocument.ReadFieldSpans(
            reader,
            ref visitor,
            new CsvLoadOptions { SkipInitialRecords = 1 });

        return visitor.FieldCount + visitor.TextLength;
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:ReadTextFieldSpanVisitorSkipHeader")]
    public int OfficeIMO_ReadTextFieldSpanVisitorSkipHeader()
    {
        var visitor = new CountingFieldSpanVisitor();
        CsvDocument.ReadFieldSpansFromText(
            _csvText,
            ref visitor,
            new CsvLoadOptions { SkipInitialRecords = 1 });

        return visitor.FieldCount + visitor.TextLength;
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:ReadDataTableStrings")]
    public int OfficeIMO_ReadDataTableStrings()
    {
        var document = CsvDocument.Parse(_csvText, new CsvLoadOptions { Mode = CsvLoadMode.InMemory });
        var table = document.ToDataTable();
        return DataTableBenchmarkUtilities.Measure(table);
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:ReadDataTableInferredSchema")]
    public int OfficeIMO_ReadDataTableInferredSchema()
    {
        var document = CsvDocument.Parse(_csvText, new CsvLoadOptions { Mode = CsvLoadMode.Stream });
        var table = document.ToDataTable(new CsvDataTableOptions { InferSchema = true, SchemaSampleRows = RowCount });
        return DataTableBenchmarkUtilities.Measure(table);
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:ReadDataTableLoadDataReaderStrings")]
    public int OfficeIMO_ReadDataTableLoadDataReaderStrings()
    {
        var document = CsvDocument.Parse(_csvText, new CsvLoadOptions { Mode = CsvLoadMode.Stream });
        using var csv = document.CreateDataReader();
        var table = new System.Data.DataTable();
        table.Load(csv);
        return DataTableBenchmarkUtilities.Measure(table);
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:ReadDataTableLoadDataReaderInferredSchema")]
    public int OfficeIMO_ReadDataTableLoadDataReaderInferredSchema()
    {
        var document = CsvDocument.Parse(_csvText, new CsvLoadOptions { Mode = CsvLoadMode.Stream });
        using var csv = document.CreateDataReader(new CsvLoadOptions { InferSchema = true, SchemaSampleRows = RowCount });
        var table = new System.Data.DataTable();
        table.Load(csv);
        return DataTableBenchmarkUtilities.Measure(table);
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:ReadDataReaderStrings")]
    public int OfficeIMO_ReadDataReaderStrings()
    {
        var document = CsvDocument.Parse(_csvText, new CsvLoadOptions { Mode = CsvLoadMode.Stream });
        using var csv = document.CreateDataReader();
        return DataTableBenchmarkUtilities.Measure(csv);
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:ReadDataReaderGetStrings")]
    public int OfficeIMO_ReadDataReaderGetStrings()
    {
        var document = CsvDocument.Parse(_csvText, new CsvLoadOptions { Mode = CsvLoadMode.Stream });
        using var csv = document.CreateDataReader();
        var fieldCount = 0;
        while (csv.Read())
        {
            for (var i = 0; i < csv.FieldCount; i++)
            {
                fieldCount += 1 + csv.GetString(i).Length;
            }
        }

        return fieldCount;
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:ReadDataReaderInferredSchema")]
    public int OfficeIMO_ReadDataReaderInferredSchema()
    {
        var document = CsvDocument.Parse(_csvText, new CsvLoadOptions { Mode = CsvLoadMode.Stream });
        using var csv = document.CreateDataReader(new CsvLoadOptions { InferSchema = true, SchemaSampleRows = RowCount });
        return DataTableBenchmarkUtilities.Measure(csv);
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:ReadDataReaderExplicitSchema")]
    public int OfficeIMO_ReadDataReaderExplicitSchema()
    {
        var document = CsvDocument.Parse(_csvText, new CsvLoadOptions { Mode = CsvLoadMode.Stream });
        using var csv = document.CreateDataReader(new CsvLoadOptions { Schema = _wideSchema });
        return DataTableBenchmarkUtilities.Measure(csv);
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:ReadFileDataReaderExplicitSchema")]
    public int OfficeIMO_ReadFileDataReaderExplicitSchema()
    {
        using var csv = CsvDocument.OpenReader(_csvPath,
            options: new CsvLoadOptions { Schema = _wideSchema });
        return DataTableBenchmarkUtilities.Measure(csv);
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:ReadFieldSpansMaterializedSkipHeader")]
    public int OfficeIMO_ReadFieldSpansMaterializedSkipHeader()
    {
        using var reader = new StringReader(_csvText);
        var visitor = new CsvMaterializingFieldSpanVisitor();
        CsvDocument.ReadFieldSpans(
            reader,
            ref visitor,
            new CsvLoadOptions { SkipInitialRecords = 1 });
        visitor.Complete();
        return visitor.FieldCount + visitor.TextLength;
    }

    [Benchmark]
    [BenchmarkCategory("library:CsvHelper", "case:ReadFields")]
    public int CsvHelper_ReadFields()
    {
        using var reader = new StringReader(_csvText);
        using var csv = new CsvHelperReader(reader, CultureInfo.InvariantCulture);
        var fieldCount = 0;
        if (!csv.Read())
        {
            return fieldCount;
        }

        csv.ReadHeader();
        while (csv.Read())
        {
            for (var i = 0; i < Headers.Length; i++)
            {
                string? value = csv.GetField(i);
                fieldCount += 1 + (value?.Length ?? 0);
            }
        }

        return fieldCount;
    }

    [Benchmark]
    [BenchmarkCategory("library:Sylvan.Data.Csv", "case:ReadFields")]
    public int Sylvan_ReadFields()
    {
        using var reader = new StringReader(_csvText);
        using var csv = SylvanCsvDataReader.Create(reader);
        var fieldCount = 0;
        while (csv.Read())
        {
            for (var i = 0; i < csv.FieldCount; i++)
            {
                fieldCount += 1 + csv.GetString(i).Length;
            }
        }

        return fieldCount;
    }

    [Benchmark]
    [BenchmarkCategory("library:Sylvan.Data.Csv", "case:ReadDataTableLoad")]
    public int Sylvan_ReadDataTableLoad()
    {
        using var reader = new StringReader(_csvText);
        using var csv = SylvanCsvDataReader.Create(reader);
        var table = new System.Data.DataTable();
        table.Load(csv);
        return DataTableBenchmarkUtilities.Measure(table);
    }

    [Benchmark]
    [BenchmarkCategory("library:Sylvan.Data.Csv", "case:ReadFieldSpans")]
    public int Sylvan_ReadFieldSpans()
    {
        using var reader = new StringReader(_csvText);
        using var csv = SylvanCsvDataReader.Create(reader);
        var fieldCount = 0;
        while (csv.Read())
        {
            for (var i = 0; i < csv.FieldCount; i++)
            {
                fieldCount += 1 + csv.GetFieldSpan(i).Length;
            }
        }

        return fieldCount;
    }

    [Benchmark]
    [BenchmarkCategory("library:Dataplat.Dbatools.Csv", "case:ReadFields")]
    public int Dataplat_ReadFields()
    {
        using var reader = new StringReader(_csvText);
        using var csv = new DataplatCsvDataReader(reader, DataplatReaderOptions);
        var fieldCount = 0;
        while (csv.Read())
        {
            for (var i = 0; i < csv.FieldCount; i++)
            {
                fieldCount += 1 + csv.GetString(i).Length;
            }
        }

        return fieldCount;
    }

    [Benchmark]
    [BenchmarkCategory("library:Dataplat.Dbatools.Csv", "case:ReadDataTableLoad")]
    public int Dataplat_ReadDataTableLoad()
    {
        using var reader = new StringReader(_csvText);
        using var csv = new DataplatCsvDataReader(reader, DataplatReaderOptions);
        var table = new System.Data.DataTable();
        table.Load(csv);
        return DataTableBenchmarkUtilities.Measure(table);
    }

    [Benchmark]
    [BenchmarkCategory("library:Sep", "case:ReadFields")]
    public int Sep_ReadFields()
    {
        var options = SepReadOptions;
        using var csv = options.FromText(_csvText);
        var fieldCount = 0;
        foreach (var row in csv)
        {
            for (var i = 0; i < row.ColCount; i++)
            {
                fieldCount += 1 + row[i].ToString().Length;
            }
        }

        return fieldCount;
    }

    [Benchmark]
    [BenchmarkCategory("library:Sep", "case:ReadFieldSpans")]
    public int Sep_ReadFieldSpans()
    {
        var options = SepReadOptions;
        using var csv = options.FromText(_csvText);
        var fieldCount = 0;
        foreach (var row in csv)
        {
            for (var i = 0; i < row.ColCount; i++)
            {
                fieldCount += 1 + row[i].Span.Length;
            }
        }

        return fieldCount;
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:ReadUtf8Fields")]
    public CsvWideReadObservation OfficeIMO_ReadUtf8Fields()
    {
        using var stream = new MemoryStream(_csvUtf8, writable: false);
        using var reader = CsvDocument.OpenReader(stream);
        var observation = CsvWideReadObservation.Empty;
        while (reader.Read())
        {
            observation = observation.StartRow();
            for (int column = 0; column < reader.FieldCount; column++)
            {
                observation = observation.Append(reader.GetString(column));
            }
        }

        return observation;
    }

    [Benchmark]
    [BenchmarkCategory("library:ExcelReader.NET", "case:ReadUtf8Fields")]
    public CsvWideReadObservation ExcelReaderNet_ReadUtf8Fields()
    {
        using ExcelReaderNetCsvReader reader = ExcelReaderApi.FromCsv(_csvUtf8);
        var observation = CsvWideReadObservation.Empty;
        bool header = true;
#if NET10_0_OR_GREATER
        var rows = reader.FirstSheet;
#else
        var rows = reader;
#endif
        foreach (var row in rows)
        {
            if (header)
            {
                header = false;
                continue;
            }

            observation = observation.StartRow();
            for (int column = 0; column < Headers.Length; column++)
            {
                observation = observation.Append(row[column].GetString());
            }
        }

        return observation;
    }

    private static CsvWideReadObservation ObserveRows(IEnumerable<string?[]> rows)
    {
        var observation = CsvWideReadObservation.Empty;
        foreach (string?[] row in rows)
        {
            observation = observation.StartRow();
            foreach (string? value in row)
            {
                observation = observation.Append(value ?? string.Empty);
            }
        }

        return observation;
    }

    private static string[] CreateHeaders()
    {
        var headers = new string[40];
        headers[0] = "Id";
        headers[1] = "Name";
        headers[2] = "Created";
        headers[3] = "Enabled";
        for (var i = 4; i < headers.Length; i++)
        {
            headers[i] = string.Create(CultureInfo.InvariantCulture, $"Metric{i - 3}");
        }

        return headers;
    }

    private static string?[] ProjectTextRow(object?[] row)
    {
        var values = new string?[row.Length];
        for (var i = 0; i < row.Length; i++)
        {
            values[i] = Convert.ToString(row[i], CultureInfo.InvariantCulture);
        }

        return values;
    }

    private static int MeasureValues(IReadOnlyList<string> values)
    {
        var checksum = 0;
        for (var i = 0; i < values.Count; i++)
        {
            checksum += 1 + values[i].Length;
        }

        return checksum;
    }

    private struct CountingFieldSpanVisitor : ICsvFieldSpanVisitor
    {
        public int FieldCount { get; private set; }

        public int TextLength { get; private set; }

        public void VisitField(int recordIndex, int fieldIndex, ReadOnlySpan<char> value)
        {
            FieldCount++;
            TextLength += value.Length;
        }

        public bool TryVisitEscapedField(int recordIndex, int fieldIndex, ReadOnlySpan<char> escapedValue, int unescapedLength)
        {
            FieldCount++;
            TextLength += unescapedLength;
            return true;
        }
    }
}

public readonly record struct CsvWideReadObservation(int RowCount, int CellCount, ulong PayloadHash)
{
    private const ulong OffsetBasis = 14695981039346656037UL;
    private const ulong Prime = 1099511628211UL;

    internal static CsvWideReadObservation Empty => new(0, 0, OffsetBasis);

    internal CsvWideReadObservation StartRow() =>
        new(RowCount + 1, CellCount, Mix(PayloadHash, 0xFFFF));

    internal CsvWideReadObservation Append(string value)
    {
        ulong hash = Mix(PayloadHash, 0xFFFE);
        foreach (char character in value)
        {
            hash = Mix(hash, character);
        }

        return new CsvWideReadObservation(RowCount, CellCount + 1, hash);
    }

    private static ulong Mix(ulong hash, int value) =>
        unchecked((hash ^ (uint)value) * Prime);
}

internal static class CsvWideBenchmarkData
{
    public static object?[][] Create(int count)
    {
        var rows = new object?[count][];
        for (var i = 1; i <= count; i++)
        {
            var row = new object?[40];
            row[0] = i;
            row[1] = string.Create(CultureInfo.InvariantCulture, $"Wide-{i:000000}");
            row[2] = new DateTime(2024, 1, 1, 0, 0, 0, DateTimeKind.Utc).AddSeconds(i);
            row[3] = i % 2 == 0;
            for (var column = 4; column < row.Length; column++)
            {
                row[column] = Math.Round((decimal)(((i + column - 3) * 1.017) % 10000), 4);
            }

            rows[i - 1] = row;
        }

        return rows;
    }
}
