using System;
using CsvHelper;

namespace OfficeIMO.Csv.Benchmarks;

/// <summary>CsvHelper source-generated record writers for the shared write records.</summary>
[CsvRecordMap(typeof(QuotedTextRecord))] internal partial class QuotedTextRecordMap { }
[CsvRecordMap(typeof(NumberRecord))] internal partial class NumberRecordMap { }
[CsvRecordMap(typeof(WideRecord))] internal partial class WideRecordMap { }

/// <summary>The date record with CsvHelper's format attribute, which is how its mapping takes a date format.</summary>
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
