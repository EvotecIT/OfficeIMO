namespace OfficeIMO.Jupyter;

/// <summary>An editable, offline Jupyter notebook and its saved outputs.</summary>
/// <remarks>Dispose the document after using its source-backed JSON values. Editing and saving the same document concurrently is unsupported.</remarks>
public sealed partial class JupyterDocument : IOfficeDocument {
    OfficeDocumentFormat IOfficeDocument.Format => OfficeDocumentFormat.Notebook;

    private const int CurrentMinor = 5;
    private readonly List<JupyterCell> _cells = new();
    private readonly Dictionary<string, JsonElement> _metadata;
    private readonly JsonDocument? _json;
    private string? _path;
    private bool _disposed;
    private HashSet<string>? _editedMetadataKeys;

    private JupyterDocument(string? path, JsonDocument? json, int? major, int? minor) {
        _path = path;
        _json = json;
        DeclaredNbFormat = major;
        DeclaredNbFormatMinor = minor;
        NbFormat = major ?? 4;
        NbFormatMinor = minor ?? (json == null ? CurrentMinor : 0);
        _metadata = JupyterJson.ReadMap(JupyterJson.Property(Root, "metadata"));
        Metadata = new ReadOnlyDictionary<string, JsonElement>(_metadata);
        Cells = _cells.AsReadOnly();
    }

    /// <summary>Gets the source major version, or 4 for a new notebook.</summary>
    public int NbFormat { get; }

    /// <summary>Gets the source minor version, or the current writer version for a new notebook.</summary>
    public int NbFormatMinor { get; }

    /// <summary>Gets the default save path, or <see langword="null"/> for a notebook without one.</summary>
    public string? FilePath => _path;

    /// <summary>Gets ordered notebook cells. Legacy worksheets contribute cells in worksheet order.</summary>
    public IReadOnlyList<JupyterCell> Cells { get; }

    /// <summary>Gets notebook metadata. Source values are valid for the document lifetime.</summary>
    public IReadOnlyDictionary<string, JsonElement> Metadata { get; }

    /// <summary>Gets the notebook language from kernel or language metadata, when present.</summary>
    public string? Language {
        get {
            if (Metadata.TryGetValue("kernelspec", out JsonElement kernel)) {
                string? kernelLanguage = JupyterJson.String(kernel, "language");
                if (!string.IsNullOrWhiteSpace(kernelLanguage)) return kernelLanguage;
            }
            return Metadata.TryGetValue("language_info", out JsonElement language) ? JupyterJson.String(language, "name") : null;
        }
    }

    /// <summary>Gets source findings, including conversions applied during loading.</summary>
    public IReadOnlyList<OfficeDiagnostic> Diagnostics { get; private set; } = Array.Empty<OfficeDiagnostic>();

    /// <summary>Creates an in-memory nbformat 4.5 notebook.</summary>
    /// <param name="options">The kernel the notebook runs with, or <see langword="null"/> for a notebook without kernel metadata.</param>
    public static JupyterDocument Create(JupyterCreateOptions? options = null) => ApplyCreateOptions(new(null, null, 4, CurrentMinor), options);

    /// <summary>Creates a document bound to a writable, seekable stream. Saving replaces its contents and leaves it open.</summary>
    /// <param name="stream">The destination that saving replaces.</param>
    /// <param name="options">The kernel the notebook runs with, or <see langword="null"/> for none.</param>
    public static JupyterDocument Create(System.IO.Stream stream, JupyterCreateOptions? options = null) {
        global::OfficeIMO.Core.Internal.OfficeDocumentLifecycle.EnsureAssociatedDestination(stream, nameof(stream));
        var document = Create(options);
        document._destinationStream = stream;
        return document;
    }

    /// <summary>Creates an nbformat 4.5 notebook whose default save destination is the given path.</summary>
    /// <param name="path">The file that saving writes.</param>
    /// <param name="options">The kernel the notebook runs with, or <see langword="null"/> for none.</param>
    public static JupyterDocument Create(string path, JupyterCreateOptions? options = null) => ApplyCreateOptions(new(GetPath(path), null, 4, CurrentMinor), options);

    private static JupyterDocument ApplyCreateOptions(JupyterDocument document, JupyterCreateOptions? options) {
        if (options is null || (options.KernelName is null && options.Language is null)) return document;
        if (options.KernelName is { } kernelName) {
            document.SetMetadata("kernelspec", JsonObject(writer => {
                writer.WriteString("name", kernelName);
                writer.WriteString("display_name", options.KernelDisplayName ?? kernelName);
                if (options.Language is { } kernelLanguage) writer.WriteString("language", kernelLanguage);
            }));
        }
        if (options.Language is { } language) {
            document.SetMetadata("language_info", JsonObject(writer => writer.WriteString("name", language)));
        }
        return document;
    }

    private static JsonElement JsonObject(Action<Utf8JsonWriter> writeProperties) {
        using var buffer = new MemoryStream();
        using (var writer = new Utf8JsonWriter(buffer)) {
            writer.WriteStartObject();
            writeProperties(writer);
            writer.WriteEndObject();
        }
        using JsonDocument json = JsonDocument.Parse(buffer.ToArray());
        return json.RootElement.Clone();
    }

    /// <summary>Appends Markdown to the notebook and returns the new cell.</summary>
    public JupyterCell AddMarkdownCell(string source) => AddCell(JupyterCellKind.Markdown, "markdown", source);

    /// <summary>Appends code to the notebook and returns the new cell.</summary>
    public JupyterCell AddCodeCell(string source) => AddCell(JupyterCellKind.Code, "code", source);

    /// <summary>Appends code with a nonblank cell language and returns the new cell.</summary>
    public JupyterCell AddCodeCell(string source, string language) {
        ArgumentException.ThrowIfNullOrWhiteSpace(language);
        return AddCell(JupyterCellKind.Code, "code", source, language: language);
    }

    /// <summary>Appends a raw cell to the notebook and returns it.</summary>
    public JupyterCell AddRawCell(string source) => AddCell(JupyterCellKind.Raw, "raw", source);

    /// <summary>Removes the cell at the specified zero-based index.</summary>
    public void RemoveCell(int index) {
        CheckDisposed();
        _cells.RemoveAt(index);
    }

    /// <summary>Moves a cell to its final zero-based index while retaining its identity and contents.</summary>
    public void MoveCell(int fromIndex, int toIndex) {
        CheckDisposed();
        ArgumentOutOfRangeException.ThrowIfNegative(fromIndex);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(fromIndex, _cells.Count);
        ArgumentOutOfRangeException.ThrowIfNegative(toIndex);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(toIndex, _cells.Count);
        if (fromIndex == toIndex) return;

        JupyterCell cell = _cells[fromIndex];
        _cells.RemoveAt(fromIndex);
        _cells.Insert(toIndex, cell);
    }

    /// <summary>Sets a notebook metadata value. The document takes an independent snapshot of the value.</summary>
    public void SetMetadata(string name, JsonElement value) {
        CheckDisposed();
        ArgumentNullException.ThrowIfNull(name);
        _metadata[name] = JupyterJson.CloneValue(value);
        (_editedMetadataKeys ??= new HashSet<string>(StringComparer.Ordinal)).Add(name);
    }

    /// <summary>Releases the parsed JSON backing store and invalidates source-backed values.</summary>
    public void Dispose() {
        if (_disposed) return;
        _disposed = true;
        _json?.Dispose();
    }

    internal int? DeclaredNbFormat { get; }
    internal int? DeclaredNbFormatMinor { get; }
    internal int SourceCellCount { get; private set; }

    internal JupyterCell AddImportedCell(JupyterCellKind kind, string source, string? language, string id) {
        string name = kind switch {
            JupyterCellKind.Code => "code",
            JupyterCellKind.Markdown => "markdown",
            JupyterCellKind.Raw => "raw",
            _ => throw new ArgumentOutOfRangeException(nameof(kind))
        };
        return AddCell(kind, name, source, id, language);
    }

    internal void ApplyImportReport(OfficeConversionReport report) {
        CheckDisposed();
        Diagnostics = report.Diagnostics;
    }

    private JsonElement Root => _json?.RootElement ?? default;

    internal void CheckDisposed() {
        if (_disposed) throw new ObjectDisposedException(nameof(JupyterDocument));
    }

    private static string GetPath(string path) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        return Path.GetFullPath(path);
    }

    private JupyterCell AddCell(JupyterCellKind kind, string name, string source, string? id = null, string? language = null) {
        CheckDisposed();
        ArgumentNullException.ThrowIfNull(source);
        var metadata = new Dictionary<string, JsonElement>(StringComparer.Ordinal);
        if (language != null) metadata.Add("language", JupyterJson.StringValue(language));
        var cell = new JupyterCell(kind, name, id ?? Guid.NewGuid().ToString("N"), SourceCellCount++, default, default,
            source, null, metadata, new List<JupyterOutput>());
        _cells.Add(cell);
        return cell;
    }
}
