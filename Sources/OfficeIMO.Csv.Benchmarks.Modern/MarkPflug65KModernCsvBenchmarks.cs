using BenchmarkDotNet.Attributes;
using nietras.SeparatedValues;
using OfficeIMO.Benchmarks;
using System.Data.Common;
using System.Globalization;
using SepLib = nietras.SeparatedValues.Sep;

namespace OfficeIMO.Csv.Benchmarks;

/// <summary>Compares complete owned-string traversals through the current reader APIs.</summary>
[MemoryDiagnoser]
public class MarkPflug65KModernCsvBenchmarks {
    private CsvReadObservation _expected;

    [GlobalSetup]
    public void Setup() {
        string? priority = Environment.GetEnvironmentVariable("OFFICEIMO_BENCHMARK_PROCESS_PRIORITY");
        if (!string.IsNullOrEmpty(priority)) BenchmarkProcessorAffinity.ApplyPriority(priority);
        MarkPflug65KFixture.EnsureAuthentic(MarkPflug65KFixture.CsvFileName);
        _expected = new CsvReadObservation(MarkPflug65KFixture.ExpectedRows,
            MarkPflug65KFixture.ExpectedRows * MarkPflug65KFixture.ExpectedColumns,
            MarkPflug65KFixture.ExpectedCsvCharacters, MarkPflug65KFixture.ExpectedCsvChecksum);
        OfficeIMO(); Sep(); CsvHelper(); FourLambda(); Meziantou();
    }

    [Benchmark]
    public CsvReadObservation OfficeIMO() {
        using DbDataReader reader = CsvDocument.OpenReader(MarkPflug65KFixture.CsvPath,
            options: new CsvLoadOptions { DetectDelimiter = false });
        var values = new CsvObservationAccumulator();
        int rows = 0;
        while (reader.Read()) {
            int count = reader.FieldCount;
            for (int column = 0; column < count; column++) values.Add(reader.GetString(column));
            rows++;
        }
        return Validate(values.ToObservation(rows));
    }

    [Benchmark]
    public CsvReadObservation Sep() {
        using var reader = SepLib.Reader().FromFile(MarkPflug65KFixture.CsvPath);
        var values = new CsvObservationAccumulator();
        int rows = 0;
        foreach (var row in reader) {
            int count = row.ColCount;
            for (int column = 0; column < count; column++) values.Add(row[column].ToString());
            rows++;
        }
        return Validate(values.ToObservation(rows));
    }

    [Benchmark]
    public CsvReadObservation CsvHelper() {
        using var input = File.OpenRead(MarkPflug65KFixture.CsvPath);
        using var reader = global::CsvHelper.CsvReader.Create(input, new global::CsvHelper.CsvReaderOptions {
            FormatProvider = CultureInfo.InvariantCulture
        });
        var values = new CsvObservationAccumulator();
        int rows = 0;
        while (reader.Read()) {
            int count = reader.FieldCount;
            for (int column = 0; column < count; column++) values.Add(reader.GetString(column));
            rows++;
        }
        return Validate(values.ToObservation(rows));
    }

    [Benchmark]
    public CsvReadObservation FourLambda() {
        using var input = File.OpenRead(MarkPflug65KFixture.CsvPath);
        using var reader = global::FourLambda.Csv.CsvReader.Create(input, hasHeaders: true);
        var values = new CsvObservationAccumulator();
        int rows = 0;
        while (reader.ReadNext()) {
            int count = reader.FieldCount;
            for (int column = 0; column < count; column++) values.Add(reader.GetString(column));
            rows++;
        }
        return Validate(values.ToObservation(rows));
    }

    [Benchmark]
    public CsvReadObservation Meziantou() {
        using var reader = global::Meziantou.Framework.Csv.Utf8CsvReader.CreateFromFile(MarkPflug65KFixture.CsvPath);
        var values = new CsvObservationAccumulator();
        int rows = 0;
        while (reader.Read()) {
            var record = reader.Current;
            int count = record.ColumnCount;
            for (int column = 0; column < count; column++) values.Add(record[column].ToString());
            rows++;
        }
        return Validate(values.ToObservation(rows));
    }

    private CsvReadObservation Validate(CsvReadObservation actual) => actual == _expected
        ? actual : throw new InvalidDataException($"Incorrect decoded CSV traversal: {actual}.");
}
