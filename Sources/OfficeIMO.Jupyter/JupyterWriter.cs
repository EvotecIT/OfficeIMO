namespace OfficeIMO.Jupyter;

internal static class JupyterWriter {
    internal static void WriteCell(Utf8JsonWriter writer, JupyterCell cell, bool legacy, CancellationToken cancellationToken) {
        if (!legacy && cell.Kind == JupyterCellKind.Unknown && !cell.SourceEdited && !cell.MetadataEdited &&
            JupyterJson.String(cell.Original, "id") == cell.Id) {
            cell.Original.WriteTo(writer);
            return;
        }

        writer.WriteStartObject();
        if (cell.Kind == JupyterCellKind.Unknown) {
            JupyterJson.CopyProperties(writer, cell.Original, static property => property.Name is not ("id" or "source" or "metadata"));
        } else {
            JupyterJson.CopyProperties(writer, cell.Original, property => IncludeAdditionalCellProperty(property, cell, legacy));
            string kind = cell.Kind == JupyterCellKind.Markdown ? "markdown" : cell.OriginalKind;
            writer.WriteString("cell_type", kind);
        }
        writer.WriteString("id", cell.Id);
        if (legacy || cell.MetadataEdited ||
            !JupyterJson.WriteOriginal(writer, "metadata", JupyterJson.Property(cell.Original, "metadata"))) {
            WriteCellMetadata(writer, cell, legacy);
        }
        bool keepSource = !legacy && !cell.SourceEdited && JupyterJson.WriteOriginal(writer, "source", cell.SourceElement);
        if (!keepSource && (cell.Kind != JupyterCellKind.Unknown || cell.SourceEdited)) writer.WriteString("source", cell.Source);

        if (cell.Kind == JupyterCellKind.Code) {
            WriteCodeCell(writer, cell, legacy, cancellationToken);
        } else if (cell.Kind is JupyterCellKind.Markdown or JupyterCellKind.Raw) {
            WriteAttachments(writer, cell, legacy);
        }
        writer.WriteEndObject();
    }

    private static void WriteCellMetadata(Utf8JsonWriter writer, JupyterCell cell, bool legacy) {
        IReadOnlyDictionary<string, JsonElement> metadata = cell.Metadata;
        if (legacy && cell.Kind == JupyterCellKind.Code &&
            JupyterJson.Property(cell.Original, "language") is { ValueKind: JsonValueKind.String } sourceLanguage &&
            !string.IsNullOrWhiteSpace(JupyterJson.Text(sourceLanguage)) &&
            (!metadata.TryGetValue("language", out JsonElement currentLanguage) || !JsonElement.DeepEquals(sourceLanguage, currentLanguage))) {
            // Version 4 carries the legacy source language in metadata.
            var normalized = metadata.ToDictionary(static property => property.Key, static property => property.Value, StringComparer.Ordinal);
            normalized["language"] = sourceLanguage;
            metadata = normalized;
        }
        JupyterJson.WriteMap(writer, "metadata", metadata);
    }

    private static void WriteCodeCell(Utf8JsonWriter writer, JupyterCell cell, bool legacy, CancellationToken cancellationToken) {
        if (legacy || cell.ExecutionCountEdited ||
            !JupyterJson.WriteOriginal(writer, "execution_count", JupyterJson.Property(cell.Original, "execution_count"))) {
            WriteCount(writer, cell.ExecutionCount);
        }
        JsonElement original = JupyterJson.Property(cell.Original, "outputs");
        if (!legacy && !cell.OutputsEdited && original.ValueKind != JsonValueKind.Array &&
            JupyterJson.WriteOriginal(writer, "outputs", original)) return;
        writer.WriteStartArray("outputs");
        foreach (JupyterOutput output in cell.Outputs) {
            cancellationToken.ThrowIfCancellationRequested();
            WriteOutput(writer, output);
        }
        writer.WriteEndArray();
    }

    private static void WriteAttachments(Utf8JsonWriter writer, JupyterCell cell, bool legacy) {
        JsonElement original = JupyterJson.Property(cell.Original, "attachments");
        if (!legacy && !cell.AttachmentsEdited && JupyterJson.WriteOriginal(writer, "attachments", original)) return;
        if (cell.Attachments.Count == 0) return;
        writer.WriteStartObject("attachments");
        if (!legacy) {
            JupyterJson.CopyProperties(writer, original, property => !cell.WasAttachmentEdited(property.Name));
        }
        foreach (KeyValuePair<string, IReadOnlyDictionary<string, JsonElement>> attachment in cell.Attachments) {
            if (legacy || cell.WasAttachmentEdited(attachment.Key)) {
                JupyterJson.WriteMap(writer, attachment.Key, attachment.Value);
            }
        }
        writer.WriteEndObject();
    }

    private static bool IncludeAdditionalCellProperty(JsonProperty property, JupyterCell cell, bool legacy) {
        if (property.Name is "id" or "cell_type" or "metadata" or "source") return false;
        // The Deepnote Jupyter exporter writes the same group ID outside and inside metadata.
        // The extra cell property is invalid in nbformat 4.5. Keep the canonical metadata value.
        if (property.NameEquals("block_group") && property.Value.ValueKind == JsonValueKind.String &&
            cell.Metadata.TryGetValue("deepnote_block_group", out JsonElement group) && group.ValueKind == JsonValueKind.String &&
            JsonElement.DeepEquals(property.Value, group)) return false;
        if (cell.Kind == JupyterCellKind.Code) {
            return property.Name is not ("execution_count" or "outputs") &&
                !(legacy && property.Name is "input" or "prompt_number" or "collapsed" or "language");
        }
        if (cell.Kind is JupyterCellKind.Markdown or JupyterCellKind.Raw && property.Name == "attachments") return false;
        return !(legacy && cell.OriginalKind == "heading" && property.Name == "level");
    }

    private static void WriteOutput(Utf8JsonWriter writer, JupyterOutput output) {
        if ((!output.Legacy || output.Kind == JupyterOutputKind.Unknown) &&
            output.Original.ValueKind != JsonValueKind.Undefined) {
            output.Original.WriteTo(writer);
            return;
        }

        writer.WriteStartObject();
        switch (output.Kind) {
            case JupyterOutputKind.Stream:
                JupyterJson.CopyProperties(writer, output.Original, static property =>
                    property.Name is not ("output_type" or "name" or "stream" or "text"));
                writer.WriteString("output_type", "stream");
                writer.WriteString("name", output.Name);
                writer.WriteString("text", output.Text);
                break;
            case JupyterOutputKind.DisplayData:
            case JupyterOutputKind.ExecuteResult:
                writer.WriteString("output_type", output.Kind == JupyterOutputKind.DisplayData ? "display_data" : "execute_result");
                if (output.Kind == JupyterOutputKind.ExecuteResult) WriteCount(writer, output.ExecutionCount);
                JupyterJson.WriteMap(writer, "data", output.Data);
                JupyterJson.WriteMap(writer, "metadata", output.Metadata);
                break;
            case JupyterOutputKind.Error:
                JupyterJson.CopyProperties(writer, output.Original, static property =>
                    property.Name is not ("output_type" or "ename" or "evalue" or "traceback"));
                writer.WriteString("output_type", "error");
                writer.WriteString("ename", output.ErrorName ?? string.Empty);
                writer.WriteString("evalue", output.ErrorValue ?? string.Empty);
                writer.WriteStartArray("traceback");
                foreach (string line in output.Traceback) writer.WriteStringValue(line);
                writer.WriteEndArray();
                break;
        }
        writer.WriteEndObject();
    }

    private static void WriteCount(Utf8JsonWriter writer, int? executionCount) {
        if (executionCount.HasValue) writer.WriteNumber("execution_count", executionCount.Value);
        else writer.WriteNull("execution_count");
    }
}
