namespace OfficeIMO.Notebook;

/// <summary>Checks the shape of notebook fields used or emitted by the codec.</summary>
internal sealed class NotebookStructureValidation(List<OfficeDiagnostic> diagnostics) {
    private const string InvalidStructure = "notebook-invalid-structure";
    private const string MoreFindings = "notebook-invalid-structure-limit";
    private const int MaximumFindings = 100;
    private int _findingCount;

    internal static bool IsStructureFinding(OfficeDiagnostic diagnostic) =>
        diagnostic.Code is InvalidStructure or MoreFindings;

    internal void CheckSourceRoot(JsonElement root, bool requireFields) {
        if (requireFields) {
            Check(root, "nbformat", "$", IsNonnegativeInteger, "a nonnegative integer", required: true);
            Check(root, "nbformat_minor", "$", IsNonnegativeInteger, "a nonnegative integer", required: true);
        }
        CheckObject(root, "metadata", "$", requireFields);
        JsonElement metadata = NotebookJson.Property(root, "metadata");
        CheckKernelSpec(NotebookJson.Property(metadata, "kernelspec"));
        CheckLanguageInfo(NotebookJson.Property(metadata, "language_info"));
    }

    internal void CheckSourceCell(NotebookCell cell, bool requireFields, bool allowOpaqueMime, CancellationToken token) {
        JsonElement source = cell.Original;
        string path = CellPath(cell.SourceIndex);
        Check(source, "cell_type", path, IsNonemptyString, "a nonempty string", required: true);
        CheckObject(source, "metadata", path, requireFields);
        if (cell.Kind == NotebookCellKind.Unknown) return;

        Check(source, "source", path, IsMultilineText, "a string or an array of strings", requireFields);
        if (cell.Kind == NotebookCellKind.Code) {
            CheckExecutionCount(source, path, requireFields);
            Check(source, "outputs", path, IsArray, "an array", requireFields);
            CheckOutputs(cell.Outputs, path, allowOpaqueMime, token);
        } else {
            CheckAttachments(NotebookJson.Property(source, "attachments"), path, allowOpaqueMime, token);
        }
    }

    internal void CheckSaveRoot(JsonElement root, IReadOnlyDictionary<string, JsonElement> metadata,
        ISet<string>? editedKeys, bool preserveMalformedSource) {
        if (!preserveMalformedSource && editedKeys == null) CheckObject(root, "metadata", "$", required: false);
        if (ShouldValidate("kernelspec") && metadata.TryGetValue("kernelspec", out JsonElement kernelSpec)) {
            CheckKernelSpec(kernelSpec);
        }
        if (ShouldValidate("language_info") && metadata.TryGetValue("language_info", out JsonElement languageInfo)) {
            CheckLanguageInfo(languageInfo);
        }

        bool ShouldValidate(string name) => !preserveMalformedSource || editedKeys?.Contains(name) == true;
    }

    private void CheckKernelSpec(JsonElement value) {
        const string path = "metadata.kernelspec";
        if (!CheckOptionalMetadataObject(value, path)) return;
        Check(value, "name", path, IsString, "a string", required: true);
        Check(value, "display_name", path, IsString, "a string", required: true);
    }

    private void CheckLanguageInfo(JsonElement value) {
        const string path = "metadata.language_info";
        if (!CheckOptionalMetadataObject(value, path)) return;
        Check(value, "name", path, IsString, "a string", required: true);
        Check(value, "codemirror_mode", path, static mode => mode.ValueKind is JsonValueKind.String or JsonValueKind.Object,
            "a string or an object", required: false);
        Check(value, "file_extension", path, IsString, "a string", required: false);
        Check(value, "mimetype", path, IsString, "a string", required: false);
        Check(value, "pygments_lexer", path, IsString, "a string", required: false);
    }

    private bool CheckOptionalMetadataObject(JsonElement value, string path) {
        if (value.ValueKind == JsonValueKind.Object) return true;
        if (value.ValueKind != JsonValueKind.Undefined) Add(path, "an object");
        return false;
    }

    internal void CheckSaveCell(NotebookCell cell, int index, bool legacy, bool preserveMalformedSource, bool allowOpaqueMime,
        CancellationToken token) {
        JsonElement original = cell.Original;
        string path = CellPath(index);
        if (!preserveMalformedSource) {
            if (cell.Kind == NotebookCellKind.Unknown) {
                Check(original, "cell_type", path, IsNonemptyString, "a nonempty string", required: true);
            }
            if (!legacy && !cell.MetadataEdited) CheckObject(original, "metadata", path, required: false);
        }
        if (cell.Kind == NotebookCellKind.Unknown) return;

        if (!preserveMalformedSource && !legacy && !cell.SourceEdited) {
            Check(original, "source", path, IsMultilineText, "a string or an array of strings", required: false);
        }

        if (cell.Kind == NotebookCellKind.Code) {
            if (!preserveMalformedSource && !legacy) {
                if (!cell.ExecutionCountEdited) CheckExecutionCount(original, path, required: false);
                if (!cell.OutputsEdited) Check(original, "outputs", path, IsArray, "an array", required: false);
            }
            if (legacy && cell.ExecutionCount < 0) Add(path + ".execution_count", "null or a nonnegative integer");
            CheckOutputs(cell.Outputs, path, allowOpaqueMime, token, preserveMalformedSource);
        } else if (!legacy && !cell.AttachmentsEdited) {
            if (!preserveMalformedSource) CheckAttachments(NotebookJson.Property(original, "attachments"), path, allowOpaqueMime, token);
        } else {
            foreach (KeyValuePair<string, IReadOnlyDictionary<string, JsonElement>> attachment in cell.Attachments) {
                token.ThrowIfCancellationRequested();
                CheckMimeMap(attachment.Value, MemberPath(path + ".attachments", attachment.Key), token);
            }
        }
    }

    private void CheckOutputs(IReadOnlyList<NotebookOutput> outputs, string cellPath, bool allowOpaqueMime, CancellationToken token,
        bool preserveMalformedSource = false) {
        for (int i = 0; i < outputs.Count; i++) {
            token.ThrowIfCancellationRequested();
            NotebookOutput output = outputs[i];
            string path = cellPath + ".outputs[" + i.ToString(CultureInfo.InvariantCulture) + "]";
            if ((!output.Legacy || output.Kind == NotebookOutputKind.Unknown) && output.Original.ValueKind != JsonValueKind.Undefined) {
                if (!preserveMalformedSource) CheckSourceOutput(output, path, allowOpaqueMime, token);
            } else if (output.Kind is NotebookOutputKind.DisplayData or NotebookOutputKind.ExecuteResult) {
                if (output.ExecutionCount < 0) Add(path + ".execution_count", "null or a nonnegative integer");
                CheckMimeMap(output.Data, path + ".data", token);
            }
        }
    }

    private void CheckSourceOutput(NotebookOutput output, string path, bool allowOpaqueMime, CancellationToken token) {
        JsonElement source = output.Original;
        if (source.ValueKind != JsonValueKind.Object) {
            Add(path, "an object");
            return;
        }
        Check(source, "output_type", path, IsNonemptyString, "a nonempty string", required: true);
        switch (output.Kind) {
            case NotebookOutputKind.Stream:
                Check(source, "name", path, IsString, "a string", required: true);
                Check(source, "text", path, IsMultilineText, "a string or an array of strings", required: true);
                break;
            case NotebookOutputKind.DisplayData:
            case NotebookOutputKind.ExecuteResult:
                CheckObject(source, "metadata", path, required: true);
                CheckMimeBundle(NotebookJson.Property(source, "data"), path + ".data", allowOpaqueMime, token);
                if (output.Kind == NotebookOutputKind.ExecuteResult) CheckExecutionCount(source, path, required: true);
                break;
            case NotebookOutputKind.Error:
                Check(source, "ename", path, IsString, "a string", required: true);
                Check(source, "evalue", path, IsString, "a string", required: true);
                Check(source, "traceback", path, IsTextArray, "an array of strings", required: true);
                break;
        }
    }

    private void CheckAttachments(JsonElement attachments, string cellPath, bool allowOpaqueMime, CancellationToken token) {
        if (attachments.ValueKind == JsonValueKind.Undefined) return;
        string path = cellPath + ".attachments";
        if (attachments.ValueKind != JsonValueKind.Object) {
            Add(path, "an object");
            return;
        }
        foreach (JsonProperty attachment in attachments.EnumerateObject()) {
            token.ThrowIfCancellationRequested();
            CheckMimeBundle(attachment.Value, MemberPath(path, attachment.Name), allowOpaqueMime, token);
        }
    }

    private void CheckMimeBundle(JsonElement data, string path, bool allowOpaqueMime, CancellationToken token) {
        if (data.ValueKind != JsonValueKind.Object) {
            Add(path, "a MIME bundle object");
            return;
        }
        foreach (JsonProperty mime in data.EnumerateObject()) {
            token.ThrowIfCancellationRequested();
            CheckMimeValue(mime.Name, mime.Value, path, allowOpaqueMime);
        }
    }

    private void CheckMimeMap(IReadOnlyDictionary<string, JsonElement> data, string path, CancellationToken token) {
        foreach (KeyValuePair<string, JsonElement> mime in data) {
            token.ThrowIfCancellationRequested();
            CheckMimeValue(mime.Key, mime.Value, path, allowOpaqueMime: false);
        }
    }

    private void CheckMimeValue(string mime, JsonElement value, string path, bool allowOpaqueMime) {
        if (mime.StartsWith("application/", StringComparison.Ordinal)
            && (mime == "application/json" || mime.EndsWith("+json", StringComparison.Ordinal))) return;
        if (allowOpaqueMime && !IsKnownTextMime(mime)) return;
        if (!IsMultilineText(value)) Add(MemberPath(path, mime), "a string or an array of strings");
    }

    private void CheckExecutionCount(JsonElement owner, string path, bool required) =>
        Check(owner, "execution_count", path,
            static value => value.ValueKind == JsonValueKind.Null || IsNonnegativeInteger(value), "null or a nonnegative integer", required);

    private void CheckObject(JsonElement owner, string property, string path, bool required) =>
        Check(owner, property, path, static value => value.ValueKind == JsonValueKind.Object, "an object", required);

    private void Check(JsonElement owner, string property, string path, Func<JsonElement, bool> predicate, string expected, bool required) {
        JsonElement value = NotebookJson.Property(owner, property);
        if (value.ValueKind == JsonValueKind.Undefined ? required : !predicate(value)) {
            Add(path == "$" ? property : path + "." + property, expected);
        }
    }

    private void Add(string path, string expected) {
        if (_findingCount++ < MaximumFindings) {
            diagnostics.Add(new OfficeDiagnostic(InvalidStructure, OfficeDiagnosticSeverity.Warning,
                "The notebook field must contain " + expected + ".", path, "Jupyter Notebook", OfficeConversionLossKind.Unassessed));
        } else if (_findingCount == MaximumFindings + 1) {
            diagnostics.Add(new OfficeDiagnostic(MoreFindings, OfficeDiagnosticSeverity.Warning,
                "Additional invalid notebook fields were found.", format: "Jupyter Notebook", lossKind: OfficeConversionLossKind.Unassessed));
        }
    }

    private static bool IsString(JsonElement value) => value.ValueKind == JsonValueKind.String;
    private static bool IsNonemptyString(JsonElement value) => IsString(value) && !string.IsNullOrEmpty(value.GetString());
    private static bool IsArray(JsonElement value) => value.ValueKind == JsonValueKind.Array;
    private static bool IsMultilineText(JsonElement value) => IsString(value) || IsTextArray(value);
    private static bool IsTextArray(JsonElement value) => IsArray(value) && value.EnumerateArray().All(IsString);

    private static bool IsNonnegativeInteger(JsonElement value) {
        if (value.ValueKind != JsonValueKind.Number) return false;
        if (value.TryGetInt32(out int integer)) return integer >= 0;
        string raw = value.GetRawText();
        return raw.All(static character => character is >= '0' and <= '9');
    }

    private static bool IsKnownTextMime(string mime) =>
        mime.StartsWith("text/", StringComparison.Ordinal) || mime.StartsWith("image/", StringComparison.Ordinal)
        || mime.StartsWith("audio/", StringComparison.Ordinal) || mime.StartsWith("video/", StringComparison.Ordinal)
        || mime is "application/javascript" or "application/pdf";

    private static string CellPath(int index) => "cells[" + index.ToString(CultureInfo.InvariantCulture) + "]";
    private static string MemberPath(string path, string name) =>
        path + "[" + JsonSerializer.Serialize(name, NotebookJsonContext.Default.String) + "]";
}
