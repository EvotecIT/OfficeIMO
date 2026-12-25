namespace OfficeIMO.Jupyter;

internal static class JupyterOutputParser {
    internal static List<JupyterOutput> Read(JsonElement source, bool legacy, JupyterLoadOptions options,
        int? projectionLimit, ref int totalOutputs, CancellationToken cancellationToken) {
        var outputs = new List<JupyterOutput>();
        JsonElement array = JupyterJson.Property(source, "outputs");
        if (array.ValueKind != JsonValueKind.Array) return outputs;
        int count = array.GetArrayLength();
        if (projectionLimit.HasValue) {
            count = Math.Min(count, projectionLimit.Value);
        } else {
            if (count > options.MaxOutputsPerCell) throw JupyterParser.Limit(nameof(options.MaxOutputsPerCell), options.MaxOutputsPerCell);
            if (count > options.MaxTotalOutputs - totalOutputs) throw JupyterParser.Limit(nameof(options.MaxTotalOutputs), options.MaxTotalOutputs);
            totalOutputs += count;
        }

        var items = array.EnumerateArray();
        while (outputs.Count < count && items.MoveNext()) {
            cancellationToken.ThrowIfCancellationRequested();
            outputs.Add(Parse(items.Current, legacy, options.MaxJsonDepth));
        }
        return outputs;
    }

    private static JupyterOutput Parse(JsonElement output, bool legacy, int maxJsonDepth) {
        string name = JupyterJson.String(output, "output_type") ?? string.Empty;
        JupyterOutputKind kind = name switch {
            "stream" => JupyterOutputKind.Stream,
            "display_data" => JupyterOutputKind.DisplayData,
            "execute_result" => JupyterOutputKind.ExecuteResult,
            "error" => JupyterOutputKind.Error,
            "pyout" when legacy => JupyterOutputKind.ExecuteResult,
            "pyerr" when legacy => JupyterOutputKind.Error,
            _ => JupyterOutputKind.Unknown
        };
        bool legacyDisplay = legacy && kind is JupyterOutputKind.DisplayData or JupyterOutputKind.ExecuteResult;
        Dictionary<string, JsonElement> data = legacyDisplay ? ReadLegacyData(output, maxJsonDepth) :
            JupyterJson.ReadMap(JupyterJson.Property(output, "data"));
        var metadata = JupyterJson.ReadMap(JupyterJson.Property(output, "metadata"), legacyDisplay ? MimeName : null);
        return new JupyterOutput(kind, name, output,
            JupyterJson.String(output, legacy ? "stream" : "name") ?? (legacy && kind == JupyterOutputKind.Stream ? "stdout" : null),
            JupyterJson.Property(output, "text"), null, JupyterJson.String(output, "ename"),
            JupyterJson.String(output, "evalue"), JupyterJson.Property(output, "traceback"), null,
            JupyterJson.Integer(output, legacy ? "prompt_number" : "execution_count"), data, metadata, legacy);
    }

    private static Dictionary<string, JsonElement> ReadLegacyData(JsonElement output, int maxJsonDepth) {
        var data = new Dictionary<string, JsonElement>(StringComparer.Ordinal);
        foreach (JsonProperty property in output.EnumerateObject()) {
            if (property.Name is "output_type" or "prompt_number" or "metadata") continue;
            string name = MimeName(property.Name);
            if (name == "application/json" && property.Value.ValueKind == JsonValueKind.String) {
                try {
                    using JsonDocument value = JsonDocument.Parse(JupyterJson.Text(property.Value), new JsonDocumentOptions { MaxDepth = maxJsonDepth });
                    data[name] = value.RootElement.Clone();
                } catch (JsonException) {
                    data[name] = property.Value;
                }
            } else {
                data[name] = property.Value;
            }
        }
        return data;
    }

    private static string MimeName(string alias) => alias switch {
        "text" => "text/plain",
        "html" => "text/html",
        "svg" => "image/svg+xml",
        "png" => "image/png",
        "jpeg" => "image/jpeg",
        "latex" => "text/latex",
        "json" => "application/json",
        "javascript" => "application/javascript",
        _ => alias
    };
}
