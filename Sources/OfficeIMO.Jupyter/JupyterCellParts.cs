namespace OfficeIMO.Jupyter;

/// <summary>The parts of a notebook cell that an export can leave out.</summary>
[Flags]
public enum JupyterCellParts {
    /// <summary>No part.</summary>
    None = 0,
    /// <summary>The cell's source: code, Markdown or raw text.</summary>
    Input = 1,
    /// <summary>The saved outputs of a code cell.</summary>
    Outputs = 2,
    /// <summary>The whole cell.</summary>
    All = Input | Outputs
}

/// <summary>Finds the parts of a cell that its author has hidden in Jupyter or marked with a tag.</summary>
internal static class JupyterHiddenParts {
    /// <summary>The tags that nbconvert users and Jupyter Book mark cells with.</summary>
    internal static Dictionary<string, JupyterCellParts> CreateDefaultTags() => new(StringComparer.Ordinal) {
        ["remove_cell"] = JupyterCellParts.All,
        ["remove-cell"] = JupyterCellParts.All,
        ["remove_input"] = JupyterCellParts.Input,
        ["remove-input"] = JupyterCellParts.Input,
        ["hide_input"] = JupyterCellParts.Input,
        ["hide-input"] = JupyterCellParts.Input,
        ["remove_output"] = JupyterCellParts.Outputs,
        ["remove-output"] = JupyterCellParts.Outputs,
        ["hide_output"] = JupyterCellParts.Outputs,
        ["hide-output"] = JupyterCellParts.Outputs
    };

    internal static void CopyTags(IDictionary<string, JupyterCellParts> source, IDictionary<string, JupyterCellParts> target) {
        target.Clear();
        foreach (KeyValuePair<string, JupyterCellParts> tag in source) target[tag.Key] = tag.Value;
    }

    internal static JupyterCellParts Find(JupyterCell cell, IDictionary<string, JupyterCellParts> tags) {
        var hidden = JupyterCellParts.None;
        if (cell.Metadata.TryGetValue("jupyter", out JsonElement jupyter)) {
            if (IsTrue(JupyterJson.Property(jupyter, "source_hidden"))) hidden |= JupyterCellParts.Input;
            if (IsTrue(JupyterJson.Property(jupyter, "outputs_hidden"))) hidden |= JupyterCellParts.Outputs;
        }
        // Written by the classic notebook's "Hide input" extension.
        if (cell.Metadata.TryGetValue("hide_input", out JsonElement hideInput) && IsTrue(hideInput)) hidden |= JupyterCellParts.Input;
        if (tags.Count != 0 && cell.Metadata.TryGetValue("tags", out JsonElement names) && names.ValueKind == JsonValueKind.Array) {
            foreach (JsonElement name in names.EnumerateArray()) {
                if (name.ValueKind == JsonValueKind.String && tags.TryGetValue(name.GetString()!, out JupyterCellParts parts)) hidden |= parts;
            }
        }
        return hidden;
    }

    private static bool IsTrue(JsonElement value) => value.ValueKind == JsonValueKind.True;
}
