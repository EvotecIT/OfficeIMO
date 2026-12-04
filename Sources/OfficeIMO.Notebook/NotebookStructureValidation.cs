namespace OfficeIMO.Notebook;

/// <summary>Checks the shape of notebook fields used or emitted by the codec.</summary>
internal sealed class NotebookStructureValidation(List<OfficeDiagnostic> diagnostics) {
    private const string InvalidStructure = "notebook-invalid-structure";
    private const string MoreFindings = "notebook-invalid-structure-limit";
    private const int MaximumFindings = 100;
    private const int MaximumLocationLength = 512;
    private const int MaximumQuotedMemberLength = 224;
    private int _findingCount;

    private bool CanCheck => _findingCount <= MaximumFindings;
    private bool CanLocate => _findingCount < MaximumFindings;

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
        if (!CanCheck) return;
        JsonElement source = cell.Original;
        string path = CanLocate ? CellPath(cell.SourceIndex) : string.Empty;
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
        if (!CanCheck) return;
        JsonElement original = cell.Original;
        string path = CanLocate ? CellPath(index) : string.Empty;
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
            if (legacy && cell.ExecutionCount < 0) Add(path, "null or a nonnegative integer", "execution_count");
            CheckOutputs(cell.Outputs, path, allowOpaqueMime, token, preserveMalformedSource);
        } else {
            CheckSaveAttachments(cell, path, legacy, preserveMalformedSource, allowOpaqueMime, token);
        }
    }

    private void CheckSaveAttachments(NotebookCell cell, string cellPath, bool legacy, bool preserveMalformedSource,
        bool allowOpaqueMime, CancellationToken token) {
        if (!legacy && !preserveMalformedSource) {
            JsonElement source = NotebookJson.Property(cell.Original, "attachments");
            if (!cell.AttachmentsEdited || source.ValueKind == JsonValueKind.Object) {
                CheckAttachments(source, cellPath, allowOpaqueMime, token, cell);
            }
        }
        if (!CanCheck || (!legacy && !cell.AttachmentsEdited)) return;
        string path = FieldPath(cellPath, "attachments");
        foreach (KeyValuePair<string, IReadOnlyDictionary<string, JsonElement>> attachment in cell.Attachments) {
            if (!CanCheck) break;
            token.ThrowIfCancellationRequested();
            if (legacy || cell.WasAttachmentEdited(attachment.Key)) {
                CheckMimeMap(attachment.Value, path, token, attachment.Key);
            }
        }
    }

    private void CheckOutputs(IReadOnlyList<NotebookOutput> outputs, string cellPath, bool allowOpaqueMime, CancellationToken token,
        bool preserveMalformedSource = false) {
        for (int i = 0; i < outputs.Count && CanCheck; i++) {
            token.ThrowIfCancellationRequested();
            NotebookOutput output = outputs[i];
            string path = CanLocate ? cellPath + ".outputs[" + i.ToString(CultureInfo.InvariantCulture) + "]" : string.Empty;
            if ((!output.Legacy || output.Kind == NotebookOutputKind.Unknown) && output.Original.ValueKind != JsonValueKind.Undefined) {
                if (!preserveMalformedSource || output.IsDetachedSource) {
                    CheckSourceOutput(output, path, allowOpaqueMime && !output.IsDetachedSource, token);
                }
            } else if (output.Kind is NotebookOutputKind.DisplayData or NotebookOutputKind.ExecuteResult) {
                if (output.ExecutionCount < 0) Add(path, "null or a nonnegative integer", "execution_count");
                CheckMimeMap(output.Data, FieldPath(path, "data"), token);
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
                CheckMimeBundle(NotebookJson.Property(source, "data"), FieldPath(path, "data"), allowOpaqueMime, token);
                if (output.Kind == NotebookOutputKind.ExecuteResult) CheckExecutionCount(source, path, required: true);
                break;
            case NotebookOutputKind.Error:
                Check(source, "ename", path, IsString, "a string", required: true);
                Check(source, "evalue", path, IsString, "a string", required: true);
                Check(source, "traceback", path, IsTextArray, "an array of strings", required: true);
                break;
        }
    }

    private void CheckAttachments(JsonElement attachments, string cellPath, bool allowOpaqueMime, CancellationToken token,
        NotebookCell? editedCell = null) {
        if (!CanCheck || attachments.ValueKind == JsonValueKind.Undefined) return;
        string path = FieldPath(cellPath, "attachments");
        if (attachments.ValueKind != JsonValueKind.Object) {
            Add(path, "an object");
            return;
        }
        foreach (JsonProperty attachment in attachments.EnumerateObject()) {
            if (!CanCheck) break;
            token.ThrowIfCancellationRequested();
            string name = attachment.Name;
            if (editedCell?.WasAttachmentEdited(name) != true) {
                CheckMimeBundle(attachment.Value, path, allowOpaqueMime, token, name);
            }
        }
    }

    private void CheckMimeBundle(JsonElement data, string path, bool allowOpaqueMime, CancellationToken token,
        string? attachmentName = null) {
        if (data.ValueKind != JsonValueKind.Object) {
            AddMimeFinding(path, "a MIME bundle object", attachmentName);
            return;
        }
        foreach (JsonProperty mime in data.EnumerateObject()) {
            if (!CanCheck) break;
            token.ThrowIfCancellationRequested();
            CheckMimeValue(mime.Name, mime.Value, path, allowOpaqueMime, attachmentName);
        }
    }

    private void CheckMimeMap(IReadOnlyDictionary<string, JsonElement> data, string path, CancellationToken token,
        string? attachmentName = null) {
        foreach (KeyValuePair<string, JsonElement> mime in data) {
            if (!CanCheck) break;
            token.ThrowIfCancellationRequested();
            CheckMimeValue(mime.Key, mime.Value, path, allowOpaqueMime: false, attachmentName);
        }
    }

    private void CheckMimeValue(string mime, JsonElement value, string path, bool allowOpaqueMime, string? attachmentName) {
        if (mime.StartsWith("application/", StringComparison.Ordinal)
            && (mime == "application/json" || mime.EndsWith("+json", StringComparison.Ordinal))) return;
        if (allowOpaqueMime && !IsKnownTextMime(mime)) return;
        if (!IsMultilineText(value)) AddMimeFinding(path, "a string or an array of strings", attachmentName, mime);
    }

    private void CheckExecutionCount(JsonElement owner, string path, bool required) =>
        Check(owner, "execution_count", path,
            static value => value.ValueKind == JsonValueKind.Null || IsNonnegativeInteger(value), "null or a nonnegative integer", required);

    private void CheckObject(JsonElement owner, string property, string path, bool required) =>
        Check(owner, property, path, static value => value.ValueKind == JsonValueKind.Object, "an object", required);

    private void Check(JsonElement owner, string property, string path, Func<JsonElement, bool> predicate, string expected, bool required) {
        if (!CanCheck) return;
        JsonElement value = NotebookJson.Property(owner, property);
        if (value.ValueKind == JsonValueKind.Undefined ? required : !predicate(value)) {
            Add(path, expected, property);
        }
    }

    private void Add(string path, string expected, string? property = null) {
        if (!TryReserveFinding()) return;
        if (property != null) path = path == "$" ? property : path + "." + property;
        RecordFinding(path, expected);
    }

    private void AddMimeFinding(string path, string expected, string? attachmentName, string? mime = null) {
        if (!TryReserveFinding()) return;
        if (attachmentName != null) path = MemberPath(path, attachmentName);
        if (mime != null) path = MemberPath(path, mime);
        RecordFinding(path, expected);
    }

    private bool TryReserveFinding() {
        if (!CanCheck) return false;
        if (_findingCount++ < MaximumFindings) return true;
        diagnostics.Add(new OfficeDiagnostic(MoreFindings, OfficeDiagnosticSeverity.Warning,
            "Additional invalid notebook fields were found.", format: "Jupyter Notebook", lossKind: OfficeConversionLossKind.Unassessed));
        return false;
    }

    private void RecordFinding(string path, string expected) =>
        diagnostics.Add(new OfficeDiagnostic(InvalidStructure, OfficeDiagnosticSeverity.Warning,
            "The notebook field must contain " + expected + ".", path, "Jupyter Notebook", OfficeConversionLossKind.Unassessed));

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
    private string FieldPath(string path, string field) => CanLocate ? path + "." + field : string.Empty;

    private static string MemberPath(string path, string name) {
        int quotedLimit = Math.Min(MaximumQuotedMemberLength, MaximumLocationLength - path.Length - 2);
        const string suffix = "...";
        const int quotes = 2;
        if (quotedLimit < quotes + suffix.Length) return path;
        if (name.Length <= quotedLimit - quotes) {
            string quoted = JsonSerializer.Serialize(name, NotebookJsonContext.Default.String);
            if (quoted.Length <= quotedLimit) return path + "[" + quoted + "]";
        }

        // A single UTF-16 code unit can produce up to six characters when escaped as \uXXXX.
        int prefixLength = (quotedLimit - quotes - suffix.Length) / 6;
        string abbreviated = NotebookJson.LimitText(name, prefixLength, out _) + suffix;
        return path + "[" + JsonSerializer.Serialize(abbreviated, NotebookJsonContext.Default.String) + "]";
    }
}
