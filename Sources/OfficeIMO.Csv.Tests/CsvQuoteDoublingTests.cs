using System.Data;
using System.IO;
using System.Linq;
using System.Text;
using Xunit;

namespace OfficeIMO.Csv.Tests;

/// <summary>Text holding quotes gets the same bytes from every writer, whatever its length and where its quotes fall.</summary>
public sealed class CsvQuoteDoublingTests {
    public static TheoryData<string> Delimiters => new() { ",", ";", "|", "||" };

    [Theory]
    [MemberData(nameof(Delimiters))]
    public void EveryWriterDoublesEachQuote(string delimiter) {
        string[] texts = Texts().ToArray();
        string expected = "Value" + delimiter + "Next\n"
            + string.Concat(texts.Select(text => "\"" + text.Replace("\"", "\"\"") + "\"" + delimiter + "end\n"));
        var table = new DataTable();
        table.Columns.Add("Value", typeof(string));
        table.Columns.Add("Next", typeof(string));
        foreach (string text in texts) table.Rows.Add(text, "end");

        AssertWritten(expected, delimiter, writer => writer.WriteDataTable(table));
        AssertWritten(expected, delimiter, writer => {
            using DataTableReader reader = table.CreateDataReader();
            writer.WriteDataReader(reader);
        });
        AssertWritten(expected, delimiter, writer => {
            foreach (string text in texts) writer.WriteObject(new Row { Value = text, Next = "end" });
        });
        AssertWritten(expected, delimiter, writer => {
            foreach (string text in texts) writer.WriteTextRow(new[] { "Value", "Next" }, new[] { text, "end" });
        });
        AssertWritten(expected, delimiter, writer => {
            foreach (string text in texts) writer.WriteRow(new[] { "Value", "Next" }, new object?[] { text, "end" });
        });
    }

    private static void AssertWritten(string expected, string delimiter, Action<CsvRowWriter> write) {
        var options = new CsvWriterOptions { DelimiterText = delimiter, NewLine = "\n", Encoding = new UTF8Encoding(false) };
        using var stream = new MemoryStream();
        using (CsvRowWriter writer = CsvDocument.CreateWriter(stream, options)) write(writer);
        Assert.Equal(expected, Encoding.UTF8.GetString(stream.ToArray()));
        using var text = new StringWriter();
        using (CsvRowWriter writer = CsvDocument.CreateWriter(text, options)) write(writer);
        Assert.Equal(expected, text.ToString());
    }

    /// <summary>Every text holds a quote. The long ones place quotes and a surrogate pair around offset 4096, where long text is split.</summary>
    private static IEnumerable<string> Texts() {
        foreach (string letter in new[] { "a", "ż" }) {
            foreach (int length in new[] { 0, 1, 6, 7, 8, 9, 15, 16, 17, 31, 62, 63, 64, 65, 300 }) {
                string run = string.Concat(Enumerable.Repeat(letter, length));
                yield return "\"" + run;
                yield return run + "\"";
                yield return run + "\"\"" + run + "\"" + letter;
            }

            string filler = string.Concat(Enumerable.Repeat(letter, 4094));
            yield return filler + "\"\"\"\"" + filler;
            yield return filler + "\"😀\"" + filler;
            yield return filler + letter + "😀\"" + filler + filler;
        }

        yield return new string('"', 5000);
        yield return "{" + string.Concat(Enumerable.Repeat("\"key\":\"wartość\",", 700)) + "}";
    }

    private sealed class Row {
        public string Value { get; set; } = "";
        public string Next { get; set; } = "";
    }
}
