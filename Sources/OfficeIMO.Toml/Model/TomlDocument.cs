namespace OfficeIMO.Toml;

/// <summary>
/// A TOML file loaded into a lossless, editable model. Every key, value, comment, blank line and spelling of the input
/// is kept: saving an unchanged document reproduces the input byte for byte, including a UTF-8 byte-order mark, and
/// saving an edited document changes only the text of what was edited.
/// </summary>
/// <remarks>
/// <para>The document retains its decoded source text once; loaded nodes are offsets into it, so a node costs about one
/// object and comments and whitespace cost nothing until asked for. Values are decoded lazily and cached.</para>
/// <para>Loading checks TOML 1.1 completely, including duplicate keys and the rules for defining and extending tables,
/// and enforces the limits in <see cref="TomlLoadOptions"/>. Invalid input throws <see cref="TomlException"/>.</para>
/// </remarks>
public sealed partial class TomlDocument : IOfficeDocument {
    OfficeDocumentFormat IOfficeDocument.Format => OfficeDocumentFormat.Toml;

    internal readonly bool _byteOrderMark;
    internal readonly TomlTable _root;
    private List<OfficeDiagnostic>? _diagnostics;
    /// <summary>Tables with a <c>[header]</c> or <c>[[header]]</c> line, in source order.</summary>
    internal readonly List<TomlTable> _headers = new List<TomlTable>();
    private int[]? _lineStarts;
    private TomlLayout? _layout;
    /// <summary>Trailing comments set by editing; few nodes ever have one, so nodes do not carry a field for it.</summary>
    private Dictionary<TomlNode, string?>? _changedComments;
    /// <summary>Loaded nodes removed from each container by editing, kept so saving can delete their text.</summary>
    private Dictionary<TomlNode, List<TomlNode>>? _removedNodes;

    private TomlDocument(string source, bool byteOrderMark, string? filePath) {
        _sourceStorage = source;
        _byteOrderMark = byteOrderMark;
        FilePath = filePath;
        _root = new TomlTable(this, TomlTableKind.Root) { _state = TomlNodeState.Loaded };
    }

#pragma warning disable RS0026 // The required path or stream argument keeps the Create overloads unambiguous.
    /// <summary>Creates an empty document in memory. Save it with <see cref="Save(string, TomlSaveOptions?, System.Threading.CancellationToken)"/> or <see cref="Save(Stream, TomlSaveOptions?, System.Threading.CancellationToken)"/>.</summary>
    /// <param name="options">How the document is written, or <see langword="null"/> for UTF-8 without a byte order mark.</param>
    public static TomlDocument Create(TomlCreateOptions? options = null) => new TomlDocument(string.Empty, options?.ByteOrderMark == true, filePath: null);
#pragma warning restore RS0026

#pragma warning disable RS0026 // The required path or stream argument keeps the Create overloads unambiguous.
    /// <summary>Creates a document bound to a writable, seekable stream. Saving replaces its contents and leaves it open.</summary>
    /// <param name="stream">The destination that saving replaces.</param>
    /// <param name="options">How the document is written, or <see langword="null"/> for the defaults.</param>
    public static TomlDocument Create(System.IO.Stream stream, TomlCreateOptions? options = null) {
        global::OfficeIMO.Core.Internal.OfficeDocumentLifecycle.EnsureAssociatedDestination(stream, nameof(stream));
        var document = Create(options);
        document._destinationStream = stream;
        return document;
    }
#pragma warning restore RS0026

#pragma warning disable RS0026 // The required path or stream argument keeps the Create overloads unambiguous.
    /// <summary>
    /// Creates an empty document that <see cref="Save(TomlSaveOptions?, System.Threading.CancellationToken)"/> writes to <paramref name="path"/>. Nothing is written until
    /// it is saved.
    /// </summary>
    /// <param name="path">The file the document saves to.</param>
    /// <param name="options">How the document is written, or <see langword="null"/> for the defaults.</param>
    public static TomlDocument Create(string path, TomlCreateOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        return new TomlDocument(string.Empty, options?.ByteOrderMark == true, Path.GetFullPath(path));
    }
#pragma warning restore RS0026

    /// <summary>
    /// Gets the full path of the file the document was loaded from, created for or last saved to, which <see cref="Save(TomlSaveOptions?, System.Threading.CancellationToken)"/>
    /// writes; <see langword="null"/> for parsed or stream documents not yet saved to a file.
    /// </summary>
    public string? FilePath { get; private set; }

    /// <summary>Gets the root table: the key/value pairs before the first header, and every top-level table.</summary>
    public TomlTable Root => _root;

    /// <summary>
    /// Gets the notes editing recorded on this document, oldest first: each value a merge replaced with a different kind
    /// (<see cref="OfficeDiagnosticCodes.TomlMergeKindConflict"/>). TOML loading accepts no deviations from the
    /// specification, so a freshly loaded document has none. Each edit's report carries its own notes as well.
    /// </summary>
    public IReadOnlyList<OfficeDiagnostic> Diagnostics => (IReadOnlyList<OfficeDiagnostic>?)_diagnostics ?? Array.Empty<OfficeDiagnostic>();

    internal void AddDiagnostic(OfficeDiagnostic diagnostic) => (_diagnostics ??= new List<OfficeDiagnostic>()).Add(diagnostic);

    /// <summary>
    /// Returns the node a path addresses from the root, or <see langword="null"/>. See <see cref="TomlNode.Select"/> for
    /// the grammar; <c>tool.ruff.line-length</c> and <c>package[0].name</c> are typical paths.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="path"/> is null.</exception>
    /// <exception cref="ArgumentException"><paramref name="path"/> is malformed.</exception>
    public TomlNode? Select(string path) => _root.Select(path);

    /// <summary>
    /// Returns every node a query selects from the root, in document order, with the path of each. See
    /// <see cref="TomlNode.Query"/> for the grammar; <c>dependencies.*</c> and <c>..version</c> are typical queries.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="query"/> is null.</exception>
    /// <exception cref="ArgumentException"><paramref name="query"/> is malformed.</exception>
    public IReadOnlyList<TomlQueryMatch> Query(string query) => _root.Query(query);

    /// <summary>
    /// Sets the value a path addresses and returns the node now there. The last step must be a key or an array index;
    /// missing tables on the way are added with <see cref="TomlTable.AddTable"/>, so
    /// <c>Set("tool.ruff.line-length", 100)</c> works on a file without a <c>[tool.ruff]</c> table. An index equal to its
    /// array's count appends.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="path"/> or <paramref name="value"/> is null.</exception>
    /// <exception cref="ArgumentException"><paramref name="path"/> is malformed or <paramref name="value"/> is not representable.</exception>
    /// <exception cref="InvalidOperationException">A step goes through a value, or an index is outside its array.</exception>
    public TomlNode Set(string path, object value) => TomlPath.Set(_root, path, value);

    /// <summary>Removes the node a path addresses and returns whether it existed.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="path"/> is null.</exception>
    /// <exception cref="ArgumentException"><paramref name="path"/> is malformed or addresses the root.</exception>
    public bool Remove(string path) => TomlPath.Remove(_root, path);

    /// <summary>
    /// Deep-merges an overlay document into this one, the way layered configuration files combine: a base
    /// <c>pyproject.toml</c> or <c>Cargo.toml</c> with local or environment overrides. Tables merge key by key whatever
    /// their syntax (the root, <c>[header]</c> tables, tables made by dotted keys and inline tables); overlay values are
    /// assigned, so an equal value keeps this document's spelling and a changed one keeps its quoting where it can; arrays
    /// and arrays of tables follow <see cref="TomlMergeOptions.Lists"/>. Keys the overlay adds keep its spelling and its
    /// comment at the end of the line, and are placed by the editing rules: key/value lines after the table's last pair,
    /// new tables as sections after its last section. The overlay is not changed, and saving writes only what the merge
    /// touched, so this document's comments and layout stay.
    /// </summary>
    /// <remarks>
    /// <para>A key holds one value, so the merged document never defines a key twice and always reloads to the merged
    /// data. Copies take the syntax their place allows: inside an inline table everything stays inline and an array of
    /// tables becomes an array of inline tables; elsewhere tables made by dotted keys stay dotted when they hold only
    /// key/value pairs, and other tables become <c>[header]</c> sections.</para>
    /// <para>When a value changes kind where tables merge, such as a table over a string or an array over a table, the
    /// overlay wins and the conflict is reported as a <c>toml-merge-kind-conflict</c> warning. Inside an array that
    /// <see cref="OfficeListMerge.Replace"/> replaces, items and their entries take the overlay's value whatever their kind,
    /// without a warning, since the overlay's array replaces the base's. Array values and arrays of tables are both arrays
    /// and merge as such; an array of tables that would receive items other than tables, or no items, is replaced by the
    /// overlay's array value.</para>
    /// <para>TOML has no null, so where tables merge an overlay cannot remove a key; remove keys with <see cref="Remove"/>.
    /// Replacing an array does remove what the overlay's array lacks: base items beyond its length, and the keys of a
    /// replaced table item that the overlay's item does not have. A merge is not transactional: when an edit fails, the
    /// edits before it stay.</para>
    /// </remarks>
    /// <example>
    /// <code>
    /// using var lockFile = TomlDocument.Load("uv.lock");
    /// using var update = TomlDocument.Load("uv.update.lock");
    /// OfficeEditReport report = lockFile.Merge(update, new TomlMergeOptions { Lists = OfficeListMerge.MergeByKey("name") });
    /// lockFile.Save();
    /// </code>
    /// </example>
    /// <returns>The added and replaced paths and the kind conflicts of the merge.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="overlay"/> is null.</exception>
    /// <exception cref="ArgumentException"><paramref name="overlay"/> is this document.</exception>
    public OfficeEditReport Merge(TomlDocument overlay, TomlMergeOptions? options = null) => TomlMerge.Merge(this, overlay, options);

    /// <summary>
    /// Applies an RFC 6902 JSON Patch given as JSON text: an array of <c>add</c>, <c>remove</c>, <c>replace</c>,
    /// <c>move</c>, <c>copy</c> and <c>test</c> operations whose RFC 6901 pointers address tables by key and arrays and
    /// arrays of tables by index. The patch is all or nothing, and saving writes only what it touched.
    /// </summary>
    /// <remarks>
    /// <para>Values are written through the editing methods: an equal value keeps its spelling, strings follow their
    /// neighbors' quoting, objects become <c>[header]</c> tables and arrays of objects <c>[[header]]</c> arrays of tables
    /// (inline tables inside inline tables and arrays). An array of tables takes new tables only at its end. TOML has no
    /// null, so a null value fails the patch. <c>move</c> and <c>copy</c> carry the value, date-times included, and
    /// <c>test</c> compares a date-time with a string by its RFC 3339 text.</para>
    /// <para>The patch runs on a copy loaded from the document's saved text first, so a failed <c>test</c>, a pointer to
    /// nothing or a refused edit throws <see cref="OfficePatchException"/> and leaves the document unchanged.</para>
    /// </remarks>
    /// <example>
    /// <code>
    /// using var project = TomlDocument.Load("pyproject.toml");
    /// project.ApplyJsonPatch("""
    ///     [
    ///       { "op": "test", "path": "/project/version", "value": "1.4.0" },
    ///       { "op": "replace", "path": "/project/version", "value": "1.5.0" },
    ///       { "op": "add", "path": "/project/dependencies/-", "value": "httpx>=0.27" }
    ///     ]
    ///     """);
    /// project.Save();
    /// </code>
    /// </example>
    /// <returns>The added, replaced and removed paths.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="patch"/> is null.</exception>
    /// <exception cref="OfficePatchException">The patch is not valid JSON, is malformed, or an operation fails; the document is unchanged.</exception>
    public OfficeEditReport ApplyJsonPatch(string patch) => TomlPatch.ApplyJsonPatch(this, patch);

    /// <summary>
    /// Applies an RFC 7386 JSON Merge Patch given as JSON text: an object whose members merge into the root table, where
    /// a null removes the key, an object merges into a table, and any other value, arrays included, replaces. Saving
    /// writes only what the patch touched.
    /// </summary>
    /// <remarks>
    /// The non-null part merges as <see cref="Merge"/> does: an equal value keeps the document's spelling and a replaced
    /// array changes only the items that differ. The patch is an object, since the root of a TOML document is a table,
    /// and nulls inside arrays fail, since TOML has no null. A failure throws <see cref="OfficePatchException"/> and leaves
    /// the document unchanged.
    /// </remarks>
    /// <returns>The added, replaced and removed paths.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="patch"/> is null.</exception>
    /// <exception cref="OfficePatchException">The patch is not a valid JSON object or cannot be applied; the document is unchanged.</exception>
    public OfficeEditReport ApplyMergePatch(string patch) => TomlPatch.ApplyMergePatch(this, patch);

    /// <summary>
    /// Previews an RFC 6902 JSON Patch against the current document, including pending edits. The preview leaves the
    /// document unchanged.
    /// </summary>
    /// <returns>A unified text diff, or an empty string when the saved text would be identical.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="patch"/> is null.</exception>
    /// <exception cref="OfficePatchException">The patch is not valid JSON, is malformed, or an operation fails.</exception>
    public string PreviewJsonPatch(string patch) => TomlPatch.PreviewJsonPatch(this, patch);

    /// <summary>
    /// Previews an RFC 7386 JSON Merge Patch against the current document, including pending edits. The preview leaves
    /// the document unchanged.
    /// </summary>
    /// <returns>A unified text diff, or an empty string when the saved text would be identical.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="patch"/> is null.</exception>
    /// <exception cref="OfficePatchException">The patch is not a valid JSON object or cannot be applied.</exception>
    public string PreviewMergePatch(string patch) => TomlPatch.PreviewMergePatch(this, patch);

    /// <summary>Releases nothing; a document holds only managed memory. It exists so <c>using</c> works as for every OfficeIMO document.</summary>
    public void Dispose() {
    }

    internal TomlLayout Layout => _layout ??= new TomlLayout(this);

    internal string? GetChangedComment(TomlNode node) => _changedComments != null && _changedComments.TryGetValue(node, out string? comment) ? comment : null;

    internal void SetChangedComment(TomlNode node, string? comment) => (_changedComments ??= new Dictionary<TomlNode, string?>())[node] = comment;

    internal List<TomlNode>? RemovedFrom(TomlNode container) => _removedNodes != null && _removedNodes.TryGetValue(container, out List<TomlNode>? removed) ? removed : null;

    /// <summary>Loaded nodes whose key was renamed, in rename order.</summary>
    internal List<TomlNode>? _renamedKeys;

    internal void AddRemoved(TomlNode container, TomlNode node) {
        _removedNodes ??= new Dictionary<TomlNode, List<TomlNode>>();
        if (!_removedNodes.TryGetValue(container, out List<TomlNode>? removed)) _removedNodes[container] = removed = new List<TomlNode>();
        removed.Add(node);
    }

    /// <summary>Converts an offset into the source to a position, building the line table on first use.</summary>
    internal OfficeTextPosition GetPosition(int offset) {
        int[] lines = _lineStarts ??= BuildLineStarts(_source);
        int low = 0, high = lines.Length - 1;
        while (low < high) {
            int mid = (low + high + 1) >> 1;
            if (lines[mid] <= offset) low = mid;
            else high = mid - 1;
        }
        return new OfficeTextPosition(offset, low + 1, offset - lines[low] + 1);
    }

    private static int[] BuildLineStarts(string text) {
        int count = 1;
        for (int i = 0; i < text.Length; i++) {
            if (text[i] == '\n') count++;
        }
        var starts = new int[count];
        int line = 1;
        for (int i = 0; i < text.Length; i++) {
            if (text[i] == '\n') starts[line++] = i + 1;
        }
        return starts;
    }
}
