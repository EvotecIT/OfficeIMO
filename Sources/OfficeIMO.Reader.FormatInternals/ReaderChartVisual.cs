using System.Text;
using System.Text.Json;

namespace OfficeIMO.Reader.FormatInternals;

/// <summary>Describes the data of a chart in a presentation or document as a visual with a JSON payload.</summary>
internal static class ReaderChartVisual {
    internal static ReaderVisual Create(string language, OfficeChartSnapshot chart, IReadOnlyList<string>? axisTitles, ReaderLocation location) {
        string payload = BuildPayload(chart, axisTitles);
        return new ReaderVisual {
            Kind = "chart",
            Language = language,
            Content = payload,
            PayloadHash = OfficeDocumentAssetHash.ComputeSha256Hex(Encoding.UTF8.GetBytes(payload)),
            SourceName = chart.Name,
            Width = chart.Width.ToPoints(),
            Height = chart.Height.ToPoints(),
            PlacementCount = 1,
            Location = location
        };
    }

    private static string BuildPayload(OfficeChartSnapshot chart, IReadOnlyList<string>? axisTitles) {
        using var stream = new MemoryStream();
        using (var writer = new Utf8JsonWriter(stream)) {
            writer.WriteStartObject();
            writer.WriteString("name", chart.Name);
            writer.WriteString("title", chart.Title);
            writer.WriteString("kind", OfficeIMO.Internal.OfficeChartTypeName.Format(chart.ChartType));
            if (axisTitles is { Count: > 0 }) {
                writer.WritePropertyName("axisTitles");
                writer.WriteStartArray();
                foreach (string axisTitle in axisTitles) writer.WriteStringValue(axisTitle);
                writer.WriteEndArray();
            }
            writer.WritePropertyName("categories");
            writer.WriteStartArray();
            foreach (string category in chart.Data.Categories) writer.WriteStringValue(category);
            writer.WriteEndArray();
            writer.WritePropertyName("series");
            writer.WriteStartArray();
            foreach (OfficeSeries series in chart.Data.Series) {
                writer.WriteStartObject();
                writer.WriteString("name", series.Name);
                WriteValues(writer, "values", series.Values);
                if (series.XValues == null) writer.WriteNull("xValues");
                else WriteValues(writer, "xValues", series.XValues);
                writer.WriteString("kind", series.ChartType.HasValue ? OfficeIMO.Internal.OfficeChartTypeName.Format(series.ChartType.Value) : null);
                writer.WriteEndObject();
            }
            writer.WriteEndArray();
            writer.WriteEndObject();
        }
        return Encoding.UTF8.GetString(stream.ToArray());
    }

    private static void WriteValues(Utf8JsonWriter writer, string propertyName, IReadOnlyList<double> values) {
        writer.WritePropertyName(propertyName);
        writer.WriteStartArray();
        foreach (double value in values) ReaderJsonWriter.WriteNumberValue(writer, value);
        writer.WriteEndArray();
    }
}
