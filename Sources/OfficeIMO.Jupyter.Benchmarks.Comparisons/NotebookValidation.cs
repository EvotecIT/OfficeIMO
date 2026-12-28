using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using OfficeIMO.Benchmarks;

namespace OfficeIMO.Jupyter.Benchmarks.Comparisons;

/// <summary>Checks each library's result against the generated notebook before anything is timed, and records it.</summary>
internal static class NotebookValidation {
    internal static void RecordRead(string library, string scale, IReadOnlyList<NotebookCell> cells) {
        IReadOnlyList<NotebookCell> expected = NotebookCorpus.CreateCells(scale);
        int different = Enumerable.Range(0, Math.Min(cells.Count, expected.Count)).FirstOrDefault(index => cells[index] != expected[index], -1);
        Record(library, scale, cells.Count == expected.Count && different < 0,
            $"{expected.Count} cells with kind, source and printed text",
            cells.Count != expected.Count ? $"read {cells.Count} cells" : $"cell {different} is {cells[Math.Max(different, 0)]} instead of {expected[Math.Max(different, 0)]}");
    }

    /// <summary>
    /// Reads the saved file with System.Text.Json and compares it with the input: the same notebook and cell properties,
    /// cell ids included, with the source of one cell replaced. Text may be saved as one string or as an array of lines.
    /// </summary>
    internal static void RecordEdit(string library, string scale, byte[] input, int cell, byte[] output) {
        using JsonDocument source = JsonDocument.Parse(input), saved = JsonDocument.Parse(output);
        string expected = Canonical(source.RootElement, cell), actual = Canonical(saved.RootElement, -1);
        int same = expected.AsSpan().CommonPrefixLength(actual);
        Record(library, scale, expected == actual,
            $"{source.RootElement.GetProperty("cells").GetArrayLength()} cells with one source replaced, {output.Length} bytes, " +
            $"content SHA-256 {Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(expected)))}",
            $"expected '{Excerpt(expected, same)}', saved '{Excerpt(actual, same)}'");
    }

    private static string Canonical(JsonElement root, int replacedCell) {
        using var stream = new MemoryStream();
        using (var writer = new Utf8JsonWriter(stream)) Write(writer, root, null, replacedCell);
        return Encoding.UTF8.GetString(stream.ToArray());
    }

    private static void Write(Utf8JsonWriter writer, JsonElement value, string? name, int replacedCell) {
        if (name is "source" or "text" && value.ValueKind == JsonValueKind.Array) {
            writer.WriteStringValue(string.Concat(value.EnumerateArray().Select(static line => line.GetString())));
        } else if (value.ValueKind == JsonValueKind.Object) {
            writer.WriteStartObject();
            foreach (JsonProperty property in value.EnumerateObject().OrderBy(static property => property.Name, StringComparer.Ordinal)) {
                writer.WritePropertyName(property.Name);
                if (replacedCell == -2 && property.Name == "source") writer.WriteStringValue(NotebookWorkflows.NewSource);
                else Write(writer, property.Value, property.Name, property.Name == "cells" ? replacedCell : -1);
            }
            writer.WriteEndObject();
        } else if (value.ValueKind == JsonValueKind.Array) {
            writer.WriteStartArray();
            int index = 0;
            // -2 marks the cell whose source the edit replaces.
            foreach (JsonElement item in value.EnumerateArray()) Write(writer, item, null, name == "cells" && index++ == replacedCell ? -2 : -1);
            writer.WriteEndArray();
        } else {
            value.WriteTo(writer);
        }
    }

    private static string Excerpt(string text, int start) => text.Substring(Math.Max(0, start - 40), Math.Min(120, text.Length - Math.Max(0, start - 40)));

    private static void Record(string library, string scale, bool passed, string detail, string problem) {
        detail = $"Scale={scale}; {detail}";
        if (passed) {
            BenchmarkOutputValidationLog.Passed(library, detail, "Default");
            return;
        }
        BenchmarkOutputValidationLog.Failed(library, detail + "; " + problem, "Default");
        throw new InvalidDataException($"{library} at {scale}: {problem}.");
    }
}
