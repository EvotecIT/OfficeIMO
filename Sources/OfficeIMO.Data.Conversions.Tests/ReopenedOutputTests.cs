using System.Text.Json.Nodes;
using OfficeIMO.Csv;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.Tests;
using Xunit;

namespace OfficeIMO.Data.Conversions.Tests;

// A conversion leaves output that reads back with its data, in an empty stream, a stream that held more before and a file.
public sealed class ReopenedOutputTests {
    private const string Rows = "[{\"name\":\"Ann\",\"score\":1},{\"name\":\"Bob\",\"score\":2}]";

    public static IEnumerable<object[]> Formats() =>
        from source in Enum.GetValues(typeof(DataFormat)).Cast<DataFormat>() from target in Enum.GetValues(typeof(DataFormat)).Cast<DataFormat>() select new object[] { source, target };

    [Theory]
    [MemberData(nameof(Formats))]
    public void ConvertedDataReadsBack(DataFormat source, DataFormat target) {
        byte[] input = ToStream(Encoding(Rows), DataFormat.Json, source, 0);

        foreach (int oldLength in new[] { 0, 1_000_000 })
            AssertRows(ToStream(input, source, target, oldLength), target, $"{source} to {target} over {oldLength} bytes");

        string folder = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "officeimo-data-reopen-" + Guid.NewGuid().ToString("N"))).FullName;
        try {
            string from = Path.Combine(folder, "in" + Extension(source)), to = Path.Combine(folder, "out" + Extension(target));
            File.WriteAllBytes(from, input);
            DataConversion.Convert(from, to, WithWorkbooks());
            AssertRows(File.ReadAllBytes(to), target, $"{source} to {target} as a file");
        } finally { Directory.Delete(folder, true); }
    }

    private static DataConversionOptions WithWorkbooks() {
        var options = new DataConversionOptions();
        options.Formats.Add(ExcelDataFormats.Provider);
        options.Formats.Add(OdsDataFormats.Provider);
        return options;
    }

    private static byte[] Encoding(string text) => System.Text.Encoding.UTF8.GetBytes(text);

    private static byte[] ToStream(byte[] input, DataFormat source, DataFormat target, int oldLength) {
        using var output = new MemoryStream();
        output.Write(new byte[oldLength], 0, oldLength);
        output.Position = 0;
        DataConversion.Convert(new MemoryStream(input), source, output, target, WithWorkbooks());
        return output.ToArray();
    }

    private static void AssertRows(byte[] output, DataFormat format, string what) {
        string json = System.Text.Encoding.UTF8.GetString(ToStream(output, format, DataFormat.Json, 0));
        // XML and TOML need a root name around the rows, and formats without types read numbers back as text.
        string[] values = Values(JsonNode.Parse(json)).ToArray();
        Assert.True(values.SequenceEqual(new[] { "Ann", "1", "Bob", "2" }), what + " read back as " + json);
    }

    private static IEnumerable<string> Values(JsonNode? node) => node switch {
        JsonArray array => array.SelectMany(Values),
        JsonObject item => item.SelectMany(property => Values(property.Value)),
        null => Array.Empty<string>(),
        _ => new[] { node.ToString() }
    };

    private static string Extension(DataFormat format) => format == DataFormat.JsonLines ? ".jsonl" : "." + format.ToString().ToLowerInvariant();
}
