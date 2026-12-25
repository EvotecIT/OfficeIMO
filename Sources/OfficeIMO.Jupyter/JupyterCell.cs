namespace OfficeIMO.Jupyter;

/// <summary>An ordered cell in a Jupyter notebook.</summary>
[PowerForge.Fluent.Fluent]
public sealed class JupyterCell {
    private readonly Dictionary<string, JsonElement> _metadata;
    private readonly List<JupyterOutput> _outputs;
    private readonly Dictionary<string, IReadOnlyDictionary<string, JsonElement>> _attachments;
    private readonly string? _sourceLanguage;
    private string? _source;
    private string? _language;
    private int? _executionCount;
    private HashSet<string>? _editedAttachmentNames;

    internal JupyterCell(JupyterCellKind kind, string originalKind, string id, int sourceIndex,
        JsonElement original, JsonElement source, string? normalizedSource, int? executionCount,
        Dictionary<string, JsonElement> metadata, List<JupyterOutput> outputs) {
        Kind = kind;
        OriginalKind = originalKind;
        Id = id;
        SourceIndex = sourceIndex;
        Original = original;
        SourceElement = source;
        _source = normalizedSource;
        _executionCount = executionCount;
        _metadata = metadata;
        _sourceLanguage = NonBlankLanguage(JupyterJson.String(original, "language"));
        _language = ResolveLanguage();
        _outputs = outputs;
        _attachments = ReadAttachments(JupyterJson.Property(original, "attachments"));
        Metadata = new ReadOnlyDictionary<string, JsonElement>(_metadata);
        Outputs = _outputs.AsReadOnly();
        Attachments = new ReadOnlyDictionary<string, IReadOnlyDictionary<string, JsonElement>>(_attachments);
    }

    /// <summary>Gets the notebook cell kind.</summary>
    public JupyterCellKind Kind { get; }

    /// <summary>Gets the source cell-type name, including extension names.</summary>
    public string OriginalKind { get; }

    /// <summary>Gets the stable cell identifier.</summary>
    public string Id { get; private set; }

    /// <summary>Gets or sets the cell source, with multiline JSON fragments joined as stored.</summary>
    public string Source {
        get => _source ??= JupyterJson.ReadText(SourceElement);
        set {
            _source = value ?? throw new ArgumentNullException(nameof(value));
            SourceEdited = true;
        }
    }

    /// <summary>Gets the effective cell-specific language from the cell's source and current metadata.</summary>
    /// <remarks>Blank hints are ignored. A nonblank source language takes precedence over metadata.</remarks>
    public string? Language => _language;

    /// <summary>Gets or sets the saved execution count of a code cell. Set it to <see langword="null"/> to clear the count.</summary>
    public int? ExecutionCount {
        get => _executionCount;
        set {
            if (Kind != JupyterCellKind.Code) throw new InvalidOperationException("Only code cells can have an execution count.");
            if (value < 0) throw new ArgumentOutOfRangeException(nameof(value));
            _executionCount = value;
            ExecutionCountEdited = true;
        }
    }

    /// <summary>Gets the cell metadata. Values from an input are valid for the document lifetime.</summary>
    public IReadOnlyDictionary<string, JsonElement> Metadata { get; }

    /// <summary>Gets the cell outputs in document order.</summary>
    public IReadOnlyList<JupyterOutput> Outputs { get; }

    /// <summary>Gets attachments keyed by their notebook-local names and MIME alternatives.</summary>
    public IReadOnlyDictionary<string, IReadOnlyDictionary<string, JsonElement>> Attachments { get; }

    /// <summary>Sets a cell metadata value. The cell takes an independent snapshot of the value.</summary>
    public void SetMetadata(string name, JsonElement value) {
        ArgumentNullException.ThrowIfNull(name);
        _metadata[name] = JupyterJson.CloneValue(value);
        MetadataEdited = true;
        if (name is "language" or "polyglot_notebook" or "dotnet_interactive" or "vscode") {
            _language = ResolveLanguage();
        }
    }

    /// <summary>Appends a saved output to this code cell.</summary>
    public void AddOutput(JupyterOutput output) {
        ArgumentNullException.ThrowIfNull(output);
        if (Kind != JupyterCellKind.Code) throw new InvalidOperationException("Only code cells can contain outputs.");
        _outputs.Add(output.Detach());
        OutputsEdited = true;
    }

    /// <summary>Clears all saved outputs of a code cell and retains its execution count.</summary>
    public void ClearOutputs() {
        if (Kind != JupyterCellKind.Code) throw new InvalidOperationException("Only code cells can contain outputs.");
        _outputs.Clear();
        OutputsEdited = true;
    }

    /// <summary>Sets a notebook-local attachment on a Markdown or raw cell.</summary>
    public void SetAttachment(string name, IReadOnlyDictionary<string, JsonElement> data) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        ArgumentNullException.ThrowIfNull(data);
        if (Kind is not (JupyterCellKind.Markdown or JupyterCellKind.Raw)) {
            throw new InvalidOperationException("Only Markdown and raw cells can contain attachments.");
        }
        _attachments[name] = new ReadOnlyDictionary<string, JsonElement>(JupyterJson.CopyMap(data));
        (_editedAttachmentNames ??= new HashSet<string>(StringComparer.Ordinal)).Add(name);
    }

    internal void SetImportedId(string id) => Id = id;

    internal int SourceIndex { get; }
    internal int SourceOutputCount => JupyterJson.Property(Original, "outputs") is { ValueKind: JsonValueKind.Array } outputs
        ? outputs.GetArrayLength() : 0;
    internal JsonElement Original { get; }
    internal JsonElement SourceElement { get; }
    internal bool SourceEdited { get; private set; }
    internal bool MetadataEdited { get; private set; }
    internal bool ExecutionCountEdited { get; private set; }
    internal bool OutputsEdited { get; private set; }
    internal bool AttachmentsEdited => _editedAttachmentNames != null;
    internal bool WasAttachmentEdited(string name) => _editedAttachmentNames?.Contains(name) == true;

    internal string GetSource(int maxChars, out bool truncated) => _source != null
        ? JupyterJson.LimitText(_source, maxChars, out truncated)
        : JupyterJson.ReadText(SourceElement, maxChars, out truncated);

    private string? ResolveLanguage() {
        string? language = _sourceLanguage ??
            (_metadata.TryGetValue("language", out JsonElement value) && value.ValueKind == JsonValueKind.String
                ? NonBlankLanguage(JupyterJson.Text(value)) : null) ??
            ReadVendorLanguage("polyglot_notebook", "kernelName") ??
            ReadVendorLanguage("dotnet_interactive", "language");
        if (language != null) return language;
        string? editorLanguage = ReadVendorLanguage("vscode", "languageId");
        return editorLanguage == "polyglot-notebook" ? null : editorLanguage;
    }

    private string? ReadVendorLanguage(string vendor, string key) =>
        _metadata.TryGetValue(vendor, out JsonElement metadata) ? NonBlankLanguage(JupyterJson.String(metadata, key)) : null;

    private static string? NonBlankLanguage(string? language) => string.IsNullOrWhiteSpace(language) ? null : language;

    private static Dictionary<string, IReadOnlyDictionary<string, JsonElement>> ReadAttachments(JsonElement value) {
        var attachments = new Dictionary<string, IReadOnlyDictionary<string, JsonElement>>(StringComparer.Ordinal);
        if (value.ValueKind == JsonValueKind.Object) {
            foreach (JsonProperty property in value.EnumerateObject()) {
                attachments[property.Name] = new ReadOnlyDictionary<string, JsonElement>(JupyterJson.ReadMap(property.Value));
            }
        }
        return attachments;
    }
}
