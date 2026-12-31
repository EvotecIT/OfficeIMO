using System.Text;
using System.Text.Json;

namespace OfficeIMO.Reader;

/// <summary>
/// Deterministic text exporters for <see cref="ReaderTable"/> instances.
/// </summary>
public static class ReaderTableExport {
    /// <summary>Serializes a reader table as RFC 4180-style CSV with CRLF row separators.</summary>
    /// <param name="table">Table to serialize.</param>
    /// <param name="cancellationToken">Cancellation token checked while scanning and writing rows.</param>
    public static string ToCsv(this ReaderTable table, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(table);
        cancellationToken.ThrowIfCancellationRequested();

        int columnCount = GetColumnCount(table, cancellationToken);
        if (columnCount == 0) {
            return string.Empty;
        }

        var builder = new StringBuilder();
        AppendCsvRow(builder, BuildHeaders(table, columnCount, cancellationToken), cancellationToken);
        IReadOnlyList<IReadOnlyList<string>> rows = table.Rows ?? Array.Empty<IReadOnlyList<string>>();
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            builder.Append("\r\n");
            AppendCsvRow(builder, NormalizeRow(rows[rowIndex], columnCount, cancellationToken), cancellationToken);
        }

        cancellationToken.ThrowIfCancellationRequested();
        return builder.ToString();
    }

    /// <summary>Serializes a reader table as a GitHub-style Markdown table.</summary>
    /// <param name="table">Table to serialize.</param>
    /// <param name="cancellationToken">Cancellation token checked while writing rows.</param>
    public static string ToMarkdownTable(this ReaderTable table, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(table);
        cancellationToken.ThrowIfCancellationRequested();

        int columnCount = GetColumnCount(table, cancellationToken);
        if (columnCount == 0) {
            return string.Empty;
        }

        var builder = new StringBuilder();
        ReaderMarkdownTableWriter.AppendRow(builder, BuildHeaders(table, columnCount, cancellationToken), ReaderMarkdownTableWriter.CellStyle.Export, cancellationToken);
        builder.AppendLine();
        ReaderMarkdownTableWriter.AppendSeparator(builder, columnCount, cancellationToken);

        IReadOnlyList<IReadOnlyList<string>> rows = table.Rows ?? Array.Empty<IReadOnlyList<string>>();
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            builder.AppendLine();
            ReaderMarkdownTableWriter.AppendRow(builder, NormalizeRow(rows[rowIndex], columnCount, cancellationToken), ReaderMarkdownTableWriter.CellStyle.Export, cancellationToken);
        }

        cancellationToken.ThrowIfCancellationRequested();
        return builder.ToString();
    }

    /// <summary>Serializes a reader table as deterministic JSON with normalized row width.</summary>
    /// <param name="table">Table to serialize.</param>
    /// <param name="cancellationToken">Cancellation token checked while scanning and writing rows.</param>
    /// <param name="indented">When true, writes indented JSON.</param>
    public static string ToJson(this ReaderTable table, bool indented = false, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(table);
        cancellationToken.ThrowIfCancellationRequested();

        int columnCount = GetColumnCount(table, cancellationToken);
        using var stream = new MemoryStream();
        using (var writer = new Utf8JsonWriter(stream, new JsonWriterOptions { Indented = indented })) {
            writer.WriteStartObject();
            ReaderJsonWriter.WriteNullableString(writer, "title", table.Title);
            ReaderJsonWriter.WriteNullableString(writer, "kind", table.Kind);
            ReaderJsonWriter.WriteNullableString(writer, "callId", table.CallId);
            ReaderJsonWriter.WriteNullableString(writer, "summary", table.Summary);
            ReaderJsonWriter.WriteNullableString(writer, "payloadHash", table.PayloadHash);
            ReaderJsonWriter.WriteLocation(writer, table.Location);
            writer.WriteNumber("totalRowCount", table.TotalRowCount);
            writer.WriteBoolean("truncated", table.Truncated);
            WriteDiagnostics(writer, table.Diagnostics);
            WriteStringArray(writer, "columns", BuildHeaders(table, columnCount, cancellationToken), cancellationToken);
            if (table.GeneratedColumns != null) {
                writer.WriteStartArray("generatedColumns");
                foreach (int column in table.GeneratedColumns) writer.WriteNumberValue(column);
                writer.WriteEndArray();
            }
            WriteRows(writer, table.Rows ?? Array.Empty<IReadOnlyList<string>>(), columnCount, cancellationToken);
            WriteMergedCells(writer, table.MergedCells, cancellationToken);
            WriteColumnProfiles(writer, table.ColumnProfiles ?? Array.Empty<ReaderTableColumnProfile>(), cancellationToken);
            writer.WriteEndObject();
        }

        cancellationToken.ThrowIfCancellationRequested();
        return Encoding.UTF8.GetString(stream.ToArray());
    }

    private static void WriteDiagnostics(Utf8JsonWriter writer, ReaderTableDiagnostics? diagnostics) {
        if (diagnostics == null) {
            return;
        }

        writer.WritePropertyName("diagnostics");
        writer.WriteStartObject();
        ReaderJsonWriter.WriteNumber(writer, "confidence", diagnostics.Confidence);
        ReaderJsonWriter.WriteNumber(writer, "schemaConfidence", diagnostics.SchemaConfidence);
        ReaderJsonWriter.WriteNumber(writer, "cellCompleteness", diagnostics.CellCompleteness);
        ReaderJsonWriter.WriteNumber(writer, "columnGeometryConfidence", diagnostics.ColumnGeometryConfidence);
        writer.WriteNumber("sourceRowCount", diagnostics.SourceRowCount);
        writer.WriteNumber("expectedCellCount", diagnostics.ExpectedCellCount);
        writer.WriteNumber("filledCellCount", diagnostics.FilledCellCount);
        writer.WriteNumber("missingCellCount", diagnostics.MissingCellCount);
        ReaderJsonWriter.WriteNumber(writer, "xStart", diagnostics.XStart);
        ReaderJsonWriter.WriteNumber(writer, "xEnd", diagnostics.XEnd);
        ReaderJsonWriter.WriteNumber(writer, "yTop", diagnostics.YTop);
        ReaderJsonWriter.WriteNumber(writer, "yBottom", diagnostics.YBottom);
        ReaderJsonWriter.WriteNumber(writer, "width", diagnostics.Width);
        ReaderJsonWriter.WriteNumber(writer, "height", diagnostics.Height);
        writer.WriteBoolean("hasGeometry", diagnostics.HasGeometry);
        writer.WriteEndObject();
    }

    private static int GetColumnCount(ReaderTable table, CancellationToken cancellationToken) {
        int columnCount = table.Columns?.Count ?? 0;
        IReadOnlyList<IReadOnlyList<string>> rows = table.Rows ?? Array.Empty<IReadOnlyList<string>>();
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            IReadOnlyList<string>? row = rows[rowIndex];
            if (row != null && row.Count > columnCount) columnCount = row.Count;
        }

        cancellationToken.ThrowIfCancellationRequested();
        return columnCount;
    }

    private static IReadOnlyList<string> BuildHeaders(ReaderTable table, int columnCount, CancellationToken cancellationToken) {
        var headers = new string[columnCount];
        IReadOnlyList<string> columns = table.Columns ?? Array.Empty<string>();
        for (int columnIndex = 0; columnIndex < columnCount; columnIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            string? name = columnIndex < columns.Count ? columns[columnIndex] : null;
            headers[columnIndex] = string.IsNullOrWhiteSpace(name)
                ? "Column" + (columnIndex + 1).ToString(System.Globalization.CultureInfo.InvariantCulture)
                : name!;
        }

        return headers;
    }

    private static IReadOnlyList<string> NormalizeRow(IReadOnlyList<string>? row, int columnCount, CancellationToken cancellationToken) {
        var cells = new string[columnCount];
        for (int columnIndex = 0; columnIndex < columnCount; columnIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            cells[columnIndex] = row != null && columnIndex < row.Count ? row[columnIndex] ?? string.Empty : string.Empty;
        }

        return cells;
    }

    private static void AppendCsvRow(StringBuilder builder, IReadOnlyList<string> cells, CancellationToken cancellationToken) {
        for (int i = 0; i < cells.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (i > 0) {
                builder.Append(',');
            }

            AppendCsvCell(builder, cells[i], cancellationToken);
        }
    }

    private static void AppendCsvCell(StringBuilder builder, string? value, CancellationToken cancellationToken) {
        string text = value ?? string.Empty;
        bool quote = text.IndexOfAny(new[] { '"', ',', '\r', '\n' }) >= 0;
        if (!quote) {
            builder.Append(text);
            return;
        }

        builder.Append('"');
        for (int i = 0; i < text.Length; i++) {
            if ((i & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            char c = text[i];
            if (c == '"') {
                builder.Append("\"\"");
            } else {
                builder.Append(c);
            }
        }

        builder.Append('"');
    }

    private static void WriteStringArray(Utf8JsonWriter writer, string name, IReadOnlyList<string> values, CancellationToken cancellationToken) {
        writer.WritePropertyName(name);
        writer.WriteStartArray();
        for (int i = 0; i < values.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            writer.WriteStringValue(values[i] ?? string.Empty);
        }

        writer.WriteEndArray();
    }

    private static void WriteRows(Utf8JsonWriter writer, IReadOnlyList<IReadOnlyList<string>> rows, int columnCount, CancellationToken cancellationToken) {
        writer.WritePropertyName("rows");
        writer.WriteStartArray();
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            IReadOnlyList<string> row = NormalizeRow(rows[rowIndex], columnCount, cancellationToken);
            writer.WriteStartArray();
            for (int columnIndex = 0; columnIndex < row.Count; columnIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                writer.WriteStringValue(row[columnIndex]);
            }

            writer.WriteEndArray();
        }

        writer.WriteEndArray();
    }

    private static void WriteMergedCells(Utf8JsonWriter writer, IReadOnlyList<ReaderTableMergedCell> cells, CancellationToken cancellationToken) {
        if (cells.Count == 0) return;
        writer.WritePropertyName("mergedCells");
        writer.WriteStartArray();
        foreach (ReaderTableMergedCell cell in cells) {
            cancellationToken.ThrowIfCancellationRequested();
            writer.WriteStartObject();
            writer.WriteNumber("rowIndex", cell.RowIndex);
            writer.WriteNumber("columnIndex", cell.ColumnIndex);
            writer.WriteNumber("rowSpan", cell.RowSpan);
            writer.WriteNumber("columnSpan", cell.ColumnSpan);
            writer.WriteEndObject();
        }

        writer.WriteEndArray();
    }

    private static void WriteColumnProfiles(Utf8JsonWriter writer, IReadOnlyList<ReaderTableColumnProfile> profiles, CancellationToken cancellationToken) {
        writer.WritePropertyName("columnProfiles");
        writer.WriteStartArray();
        for (int i = 0; i < profiles.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            ReaderTableColumnProfile profile = profiles[i];
            writer.WriteStartObject();
            writer.WriteNumber("index", profile.Index);
            writer.WriteString("name", profile.Name ?? string.Empty);
            writer.WriteString("kind", profile.Kind.ToString());
            writer.WriteNumber("nonEmptyCellCount", profile.NonEmptyCellCount);
            writer.WriteNumber("numericCellCount", profile.NumericCellCount);
            ReaderJsonWriter.WriteNumber(writer, "confidence", profile.Confidence);
            writer.WriteEndObject();
        }

        writer.WriteEndArray();
    }

}
