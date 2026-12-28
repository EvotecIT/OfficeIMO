using System.Globalization;
using System.Text;
using System.Text.Json;

namespace OfficeIMO.Jupyter.Benchmarks.Comparisons;

/// <summary>One cell as every reader must return it. Markdown cells have no output. Verso does not return execution counts, so they are not compared.</summary>
internal sealed record NotebookCell(string Kind, string Source, string Output);

/// <summary>
/// Generated nbformat 4.5 notebooks: pairs of a Markdown cell and a code cell that printed text. Every output has one
/// form only, because Verso keeps one form of an output that a notebook saves in several. System.Text.Json writes the
/// files, so no compared library reads its own output.
/// </summary>
internal static class NotebookCorpus {
    internal const string Small = "Small";
    internal const string Large = "Large";

    internal static IReadOnlyList<NotebookCell> CreateCells(string scale) {
        int pairs = scale switch {
            Small => 10,
            Large => 250,
            _ => throw new ArgumentException("Unknown notebook benchmark scale: " + scale, nameof(scale))
        };
        var cells = new List<NotebookCell>(pairs * 2);
        for (int index = 1; index <= pairs; index++) {
            cells.Add(new("markdown", $"## Step {index}\n\nThe **totals** of region {index % 7} follow. See [the notes](https://example.com/{index}).", string.Empty));
            var source = new StringBuilder();
            var output = new StringBuilder();
            for (int line = 0; line < 12; line++) {
                source.Append(CultureInfo.InvariantCulture, $"total_{line} = sum(row[\"amount\"] for row in rows if row[\"region\"] == {line})\n");
                output.Append(CultureInfo.InvariantCulture, $"region {line}\ttotal {index * 1000 + line * 37}\tżółć\n");
            }
            cells.Add(new("code", source.Append("print(total_0)").ToString(), output.ToString()));
        }
        return cells;
    }

    internal static byte[] CreateFile(string scale) {
        using var stream = new MemoryStream();
        using (var writer = new Utf8JsonWriter(stream, new JsonWriterOptions { Indented = true })) {
            writer.WriteStartObject();
            writer.WriteStartArray("cells");
            int id = 0, count = 0;
            foreach (NotebookCell cell in CreateCells(scale)) {
                writer.WriteStartObject();
                writer.WriteString("cell_type", cell.Kind);
                if (cell.Kind == "code") writer.WriteNumber("execution_count", ++count);
                writer.WriteString("id", $"cell-{++id:D4}");
                writer.WriteStartObject("metadata");
                writer.WriteEndObject();
                if (cell.Kind == "code") {
                    writer.WriteStartArray("outputs");
                    writer.WriteStartObject();
                    writer.WriteString("name", "stdout");
                    writer.WriteString("output_type", "stream");
                    WriteLines(writer, "text", cell.Output);
                    writer.WriteEndObject();
                    writer.WriteEndArray();
                }
                WriteLines(writer, "source", cell.Source);
                writer.WriteEndObject();
            }
            writer.WriteEndArray();
            writer.WriteStartObject("metadata");
            writer.WriteStartObject("kernelspec");
            writer.WriteString("display_name", "Python 3");
            writer.WriteString("language", "python");
            writer.WriteString("name", "python3");
            writer.WriteEndObject();
            writer.WriteStartObject("language_info");
            writer.WriteString("name", "python");
            writer.WriteEndObject();
            writer.WriteEndObject();
            writer.WriteNumber("nbformat", 4);
            writer.WriteNumber("nbformat_minor", 5);
            writer.WriteEndObject();
        }
        return stream.ToArray();
    }

    // Jupyter saves text as an array of lines that keep their line feeds.
    private static void WriteLines(Utf8JsonWriter writer, string name, string text) {
        writer.WriteStartArray(name);
        for (int start = 0; start < text.Length;) {
            int end = text.IndexOf('\n', start) + 1;
            if (end == 0) end = text.Length;
            writer.WriteStringValue(text.AsSpan(start, end - start));
            start = end;
        }
        writer.WriteEndArray();
    }
}
