using OfficeIMO.Csv;
using Xunit;

namespace OfficeIMO.Csv.Tests;

public class CsvEscapingRegressionTests {
    [Theory]
    [InlineData(",", CsvQuoteMode.AsNeeded)]
    [InlineData(";", CsvQuoteMode.AsNeeded)]
    [InlineData("\t", CsvQuoteMode.AsNeeded)]
    [InlineData("||", CsvQuoteMode.AsNeeded)]
    [InlineData(",", CsvQuoteMode.Always)]
    [InlineData("||", CsvQuoteMode.Always)]
    [InlineData("\t", CsvQuoteMode.Never)]
    [InlineData(",", CsvQuoteMode.AsNeeded, false)]
    [InlineData(";", CsvQuoteMode.AsNeeded, false)]
    public void TextAndObjectWritersPreserveEscapingAcrossLongSegments(string delimiter, CsvQuoteMode mode, bool escapeFormulas = true) {
        string[] values = Values().ToArray();
        var options = new CsvWriterOptions {
            DelimiterText = delimiter,
            IncludeHeaderRow = false,
            NewLine = "\n",
            QuoteMode = mode,
            // Unquoted output must encode the corpus' tabs and line breaks.
            EscapeMode = mode == CsvQuoteMode.Never ? CsvEscapeMode.Backslash : CsvEscapeMode.None,
            // Preserved formulas keep text rows on the default writer path.
            FormulaInjectionPolicy = escapeFormulas ? CsvFormulaInjectionPolicy.Escape : CsvFormulaInjectionPolicy.Preserve
        };
        var document = CsvDocument.Create().Headers("Notes");
        using var textOutput = new StringWriter();
        using var objectOutput = new StringWriter();
        using (var textWriter = CsvDocument.CreateWriter(textOutput, CsvTestWriters.Writer(options, leaveOpen: true)))
        using (var objectWriter = CsvDocument.CreateWriter(objectOutput, CsvTestWriters.Writer(options, leaveOpen: true))) {
            foreach (string value in values) {
                document.AddRow(value);
                textWriter.WriteTextRow(new[] { "Notes" }, new[] { value });
                objectWriter.WriteRow(new[] { "Notes" }, new object?[] { value });
            }
        }
        string expected = string.Concat(values.Select(value => Quote(value, delimiter, mode, escapeFormulas) + "\n"));
        Assert.Equal(expected, document.ToCsv(options));
        Assert.Equal(expected, textOutput.ToString());
        Assert.Equal(expected, objectOutput.ToString());
    }

    private static IEnumerable<string> Values() {
        yield return "";
        yield return "\"\"\"\"";
        yield return new string('"', 4096);
        yield return string.Concat(Enumerable.Repeat("\"key\":\"value\",", 300));
        yield return "  =SUM(1;2), \"quoted\"";
        yield return "Łódź 😀,;||\r\n\t";
        yield return new string('a', 4096) + ";tail";
        yield return new string('a', 100) + ",tail";
        yield return new string('a', 4096) + "\ttail";
        yield return new string('a', 4096) + "\rtail";
        yield return new string('a', 4096) + "\ntail";
        yield return new string('a', 4096);
        foreach (int length in new[] { 0, 15, 16, 31, 32, 63, 64, 255, 256, 257, 511, 512, 513, 4096, 32768 }) {
            yield return new string('a', length) + "\"";
            yield return "\"" + new string('b', length) + "\"\"suffix";
            yield return string.Concat(Enumerable.Repeat("\"a", length / 2)) + "\"Łódź\ud83d\ude80";
            yield return new string('"', length);
        }
    }

    private static string Quote(string value, string delimiter, CsvQuoteMode mode, bool escapeFormulas) {
        // The corpus has one formula-leading value; its escaped text remains quoted
        // according to the same public mode as every other value.
        if (escapeFormulas && value.StartsWith("  =", StringComparison.Ordinal)) value = "'" + value;
        if (mode == CsvQuoteMode.Never)
            return value.Replace("\\", "\\\\").Replace("\t", "\\t").Replace("\r", "\\r").Replace("\n", "\\n");
        bool quoted = mode == CsvQuoteMode.Always || mode == CsvQuoteMode.AsNeeded &&
            (value.Contains(delimiter) || value.IndexOfAny(new[] { '"', '\r', '\n' }) >= 0);
        return quoted ? "\"" + value.Replace("\"", "\"\"") + "\"" : value;
    }
}
