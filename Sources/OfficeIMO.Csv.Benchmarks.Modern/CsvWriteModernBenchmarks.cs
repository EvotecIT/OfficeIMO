using System.Data;
using System.Globalization;
using BenchmarkDotNet.Attributes;
using CsvHelper;
using CsvHelperWriter = CsvHelper.CsvWriter;
using CsvHelperWriterOptions = CsvHelper.CsvWriterOptions;
using MeziantouUtf8Writer = Meziantou.Framework.Csv.Utf8CsvWriter;
using MeziantouWriter = Meziantou.Framework.Csv.CsvWriter;
using MeziantouWriterOptions = Meziantou.Framework.Csv.CsvWriterOptions;

namespace OfficeIMO.Csv.Benchmarks;

/// <summary>CsvHelper 34 source-generated record writers for the shared write records.</summary>
[CsvRecordMap(typeof(QuotedTextRecord))] internal partial class QuotedTextRecordMap { }
[CsvRecordMap(typeof(NumberRecord))] internal partial class NumberRecordMap { }
[CsvRecordMap(typeof(WideRecord))] internal partial class WideRecordMap { }

/// <summary>
/// The CSV write comparison against CsvHelper 34 and Meziantou.Framework.Csv: the same shapes, sources, sinks and byte-identity validation
/// as <c>CsvWriteComparisonBenchmarks</c>, which compares CsvHelper 33, Sep, Sylvan and ExcelReader.NET.
/// CsvHelper 34 writes records through its object mapping and readers through typed fields.
/// </summary>
[MemoryDiagnoser]
public class CsvWriteModernBenchmarks : CsvWriteBenchmarkBase {
    private static readonly CsvHelperWriterOptions CsvHelperOptions = new() {
        NewLine = NewLine,
        FormatProvider = CultureInfo.InvariantCulture,
        WriteByteOrderMark = false
    };
    private static readonly MeziantouWriterOptions MeziantouOptions = new() { NewLine = NewLine };
    private DateRecordWithFormat[] _dateRecords = [];

    protected override void PrepareCompetitors() =>
        _dateRecords = Shape == CsvWriteShape.Dates
            ? Source.Records.Cast<DateRecord>().Select(DateRecordWithFormat.From).ToArray()
            : [];

    protected override IEnumerable<(string Name, Func<int> Write)> CompetitorLanes() => [
        (nameof(CsvHelper_ObjectsUtf8), CsvHelper_ObjectsUtf8), (nameof(CsvHelper_ObjectsText), CsvHelper_ObjectsText),
        (nameof(CsvHelper_DataTableUtf8), CsvHelper_DataTableUtf8), (nameof(CsvHelper_DataTableText), CsvHelper_DataTableText),
        (nameof(CsvHelper_DataReaderUtf8), CsvHelper_DataReaderUtf8), (nameof(CsvHelper_DataReaderText), CsvHelper_DataReaderText),
        (nameof(Meziantou_ObjectsUtf8), Meziantou_ObjectsUtf8), (nameof(Meziantou_ObjectsText), Meziantou_ObjectsText),
        (nameof(Meziantou_DataTableUtf8), Meziantou_DataTableUtf8), (nameof(Meziantou_DataTableText), Meziantou_DataTableText),
        (nameof(Meziantou_DataReaderUtf8), Meziantou_DataReaderUtf8), (nameof(Meziantou_DataReaderText), Meziantou_DataReaderText)];

    [Benchmark]
    public int CsvHelper_ObjectsUtf8() {
        using (CsvHelperWriter csv = CsvHelperWriter.Create(ResetStream(), CsvHelperOptions, leaveOpen: true)) WriteRecords(csv);
        return CompleteUtf8();
    }

    [Benchmark]
    public int CsvHelper_ObjectsText() {
        StringWriter writer = NewTextWriter();
        using (CsvHelperWriter csv = CsvHelperWriter.Create(writer, CsvHelperOptions, leaveOpen: true)) WriteRecords(csv);
        return CompleteText(writer);
    }

    [Benchmark]
    public int CsvHelper_DataTableUtf8() {
        using DataTableReader reader = Source.Table.CreateDataReader();
        using (CsvHelperWriter csv = CsvHelperWriter.Create(ResetStream(), CsvHelperOptions, leaveOpen: true)) WriteReader(csv, reader);
        return CompleteUtf8();
    }

    [Benchmark]
    public int CsvHelper_DataTableText() {
        StringWriter writer = NewTextWriter();
        using DataTableReader reader = Source.Table.CreateDataReader();
        using (CsvHelperWriter csv = CsvHelperWriter.Create(writer, CsvHelperOptions, leaveOpen: true)) WriteReader(csv, reader);
        return CompleteText(writer);
    }

    [Benchmark]
    public int CsvHelper_DataReaderUtf8() {
        using BenchmarkArrayDataReader reader = NewDataReader();
        using (CsvHelperWriter csv = CsvHelperWriter.Create(ResetStream(), CsvHelperOptions, leaveOpen: true)) WriteReader(csv, reader);
        return CompleteUtf8();
    }

    [Benchmark]
    public int CsvHelper_DataReaderText() {
        StringWriter writer = NewTextWriter();
        using BenchmarkArrayDataReader reader = NewDataReader();
        using (CsvHelperWriter csv = CsvHelperWriter.Create(writer, CsvHelperOptions, leaveOpen: true)) WriteReader(csv, reader);
        return CompleteText(writer);
    }

    // Meziantou.Framework.Csv: typed fields for every source, through its UTF-8 writer or its text writer.

    [Benchmark]
    public int Meziantou_ObjectsUtf8() {
        using (var csv = MeziantouUtf8Writer.Create(ResetStream(), MeziantouOptions, leaveOpen: true)) WriteRecords(new MeziantouUtf8Sink(csv));
        return CompleteUtf8();
    }

    [Benchmark]
    public int Meziantou_ObjectsText() {
        StringWriter writer = NewTextWriter();
        using (var csv = MeziantouWriter.Create(writer, MeziantouOptions, leaveOpen: true)) WriteRecords(new MeziantouTextSink(csv));
        return CompleteText(writer);
    }

    [Benchmark]
    public int Meziantou_DataTableUtf8() {
        using DataTableReader reader = Source.Table.CreateDataReader();
        using (var csv = MeziantouUtf8Writer.Create(ResetStream(), MeziantouOptions, leaveOpen: true)) WriteReader(new MeziantouUtf8Sink(csv), reader);
        return CompleteUtf8();
    }

    [Benchmark]
    public int Meziantou_DataTableText() {
        StringWriter writer = NewTextWriter();
        using DataTableReader reader = Source.Table.CreateDataReader();
        using (var csv = MeziantouWriter.Create(writer, MeziantouOptions, leaveOpen: true)) WriteReader(new MeziantouTextSink(csv), reader);
        return CompleteText(writer);
    }

    [Benchmark]
    public int Meziantou_DataReaderUtf8() {
        using BenchmarkArrayDataReader reader = NewDataReader();
        using (var csv = MeziantouUtf8Writer.Create(ResetStream(), MeziantouOptions, leaveOpen: true)) WriteReader(new MeziantouUtf8Sink(csv), reader);
        return CompleteUtf8();
    }

    [Benchmark]
    public int Meziantou_DataReaderText() {
        StringWriter writer = NewTextWriter();
        using BenchmarkArrayDataReader reader = NewDataReader();
        using (var csv = MeziantouWriter.Create(writer, MeziantouOptions, leaveOpen: true)) WriteReader(new MeziantouTextSink(csv), reader);
        return CompleteText(writer);
    }

    private void WriteRecords<TSink>(TSink sink) where TSink : struct, IMeziantouSink {
        sink.Row(Source.Headers);
        foreach (ICsvWriteRecord record in Source.Records) {
            record.Write(ref sink);
            sink.EndRow();
        }
    }

    private void WriteReader<TSink>(TSink sink, IDataReader reader) where TSink : struct, IMeziantouSink {
        sink.Row(Source.Headers);
        CsvWriteFieldKind[] kinds = Source.Kinds;
        while (reader.Read()) {
            for (int column = 0; column < kinds.Length; column++) {
                switch (kinds[column]) {
                    case CsvWriteFieldKind.Int: sink.Int(reader.GetInt32(column)); break;
                    case CsvWriteFieldKind.Long: sink.Long(reader.GetInt64(column)); break;
                    case CsvWriteFieldKind.Double: sink.Double(reader.GetDouble(column)); break;
                    case CsvWriteFieldKind.Decimal: sink.Decimal(reader.GetDecimal(column)); break;
                    case CsvWriteFieldKind.Date: sink.Date(reader.GetDateTime(column)); break;
                    default: sink.Text(reader.GetString(column)); break;
                }
            }
            sink.EndRow();
        }
    }

    private interface IMeziantouSink : ICsvWriteFieldSink {
        void Row(string[] values);
        void EndRow();
    }

    private readonly struct MeziantouUtf8Sink(MeziantouUtf8Writer csv) : IMeziantouSink {
        public void Row(string[] values) => csv.WriteRow(values);
        public void EndRow() => csv.EndRow();
        public void Int(int value) => csv.WriteField(value);
        public void Long(long value) => csv.WriteField(value);
        public void Double(double value) => csv.WriteField(value);
        public void Decimal(decimal value) => csv.WriteField(value);
        public void Date(DateTime value) => csv.WriteField(value, DateFormat);
        public void Text(string value) => csv.WriteField(value);
    }

    private readonly struct MeziantouTextSink(MeziantouWriter csv) : IMeziantouSink {
        public void Row(string[] values) => csv.WriteRow(values);
        public void EndRow() => csv.EndRow();
        public void Int(int value) => csv.WriteField(value);
        public void Long(long value) => csv.WriteField(value);
        public void Double(double value) => csv.WriteField(value);
        public void Decimal(decimal value) => csv.WriteField(value);
        public void Date(DateTime value) => csv.WriteField(value, DateFormat);
        public void Text(string value) => csv.WriteField(value);
    }

    private void WriteRecords(CsvHelperWriter csv) {
        switch (Shape) {
            case CsvWriteShape.QuotedText: csv.WriteRecords(Source.Records.Cast<QuotedTextRecord>()); break;
            case CsvWriteShape.Numbers: csv.WriteRecords(Source.Records.Cast<NumberRecord>()); break;
            case CsvWriteShape.Dates: csv.WriteRecords(_dateRecords); break;
            default: csv.WriteRecords(Source.Records.Cast<WideRecord>()); break;
        }
    }

    private void WriteReader(CsvHelperWriter csv, IDataReader reader) {
        csv.WriteHeader(Source.Headers);
        CsvWriteFieldKind[] kinds = Source.Kinds;
        while (reader.Read()) {
            for (int column = 0; column < kinds.Length; column++) {
                switch (kinds[column]) {
                    case CsvWriteFieldKind.Int: csv.WriteField(reader.GetInt32(column), default); break;
                    case CsvWriteFieldKind.Long: csv.WriteField(reader.GetInt64(column), default); break;
                    case CsvWriteFieldKind.Double: csv.WriteField(reader.GetDouble(column), default); break;
                    case CsvWriteFieldKind.Decimal: csv.WriteField(reader.GetDecimal(column), default); break;
                    case CsvWriteFieldKind.Date: csv.WriteField(reader.GetDateTime(column), DateFormat); break;
                    default: csv.WriteField(reader.GetString(column)); break;
                }
            }
            csv.EndRecord();
        }
    }

}

/// <summary>The date record with CsvHelper 34's format attribute, which is how its mapping takes a date format.</summary>
[CsvRecord]
public sealed partial class DateRecordWithFormat {
    public int Id { get; set; }
    [CsvFormat(CsvWriteSource.DateFormat)] public DateTime Created { get; set; }
    [CsvFormat(CsvWriteSource.DateFormat)] public DateTime Modified { get; set; }
    [CsvFormat(CsvWriteSource.DateFormat)] public DateTime Due { get; set; }
    public string Label { get; set; } = string.Empty;

    internal static DateRecordWithFormat From(DateRecord record) => new() {
        Id = record.Id, Created = record.Created, Modified = record.Modified, Due = record.Due, Label = record.Label
    };
}
