using System.Globalization;

namespace OfficeIMO.Csv.Benchmarks;

/// <summary>The settings every CsvHelper lane shares: comma separated, invariant culture and LF line endings.</summary>
internal static class CsvHelperSettings {
    internal static readonly global::CsvHelper.CsvReaderOptions Reader = new() { Separator = ',', FormatProvider = CultureInfo.InvariantCulture };
    internal static readonly global::CsvHelper.CsvWriterOptions Writer = new() { NewLine = "\n", FormatProvider = CultureInfo.InvariantCulture };
}
