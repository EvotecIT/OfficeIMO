namespace OfficeIMO.Yaml;

/// <summary>
/// A YAML file or stream loaded into a lossless model: every document, node, comment, blank line and spelling of the
/// input is kept, and saving an unchanged document reproduces the input byte for byte, including its encoding and
/// byte-order mark.
/// </summary>
/// <remarks>
/// <para>The document retains its decoded source text once; nodes are offsets into it, so a node costs about one object
/// and comments and whitespace cost nothing until asked for. Values are decoded lazily and cached.</para>
/// <para>Loading enforces the limits in <see cref="YamlLoadOptions"/>, including the alias-expansion bound that stops
/// "billion laughs" inputs, and resolves every alias to its anchor. Malformed input throws <see cref="YamlException"/>.</para>
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed partial class YamlDocument : IOfficeDocument {
    OfficeDocumentFormat IOfficeDocument.Format => OfficeDocumentFormat.Yaml;

    internal readonly string _source;
    internal readonly YamlTextEncoding _encoding;
    internal readonly bool _byteOrderMark;
    private readonly List<YamlDocumentPart> _parts = new List<YamlDocumentPart>(1);
    private List<OfficeDiagnostic>? _diagnostics;
    private int[]? _lineStarts;
    private YamlLayoutProfile? _layout;
    private YamlWriterOptions? _writerOptions;
    private YamlNode? _firstSharedEdit;
    private HashSet<YamlNode>? _additionalSharedEdits;
    /// <summary>Set by any edit; an unedited document saves as one copy of its source.</summary>
    internal bool _partsDirty;
    private string? _path;
    /// <summary>The schema the load forced with <see cref="YamlLoadOptions.Schema"/>, if any.</summary>
    private YamlSchema? _loadSchema;
    /// <summary>The loaded nodes; null for a document created in memory.</summary>
    internal YamlNodeTable? _table;
    /// <summary>The pooled UTF-8 input, byte-order mark included, of a document loaded from bytes; null otherwise.</summary>
    internal byte[]? _utf8;
    internal int _utf8Length;

    private YamlDocument(string source, YamlTextEncoding encoding, bool byteOrderMark, YamlDuplicateKeyPolicy duplicateKeys, bool strict) {
        _source = source;
        _encoding = encoding;
        _byteOrderMark = byteOrderMark;
        DuplicateKeys = duplicateKeys;
        Strict = strict;
    }

    /// <summary>
    /// Creates an empty document in memory, with no YAML documents in its stream. Set <see cref="Root"/>, call
    /// <see cref="Set"/> with a path, or <see cref="AddDocument"/> to give it content; saving writes UTF-8 without a
    /// byte-order mark unless <paramref name="options"/> asks for one.
    /// </summary>
    /// <param name="options">How the document is written, or <see langword="null"/> for the defaults.</param>
    /// <example>
    /// <code>
    /// using var doc = YamlDocument.Create();
    /// doc.Set("name", "web");
    /// doc.Set("spec.replicas", 3);
    /// doc.Add("spec.ports", 80);
    /// doc.Save("service.yaml");
    /// </code>
    /// </example>
    public static YamlDocument Create(YamlCreateOptions? options = null) => new YamlDocument(string.Empty, YamlTextEncoding.Utf8, options?.ByteOrderMark == true, YamlDuplicateKeyPolicy.LastWins, strict: false);

    /// <summary>Creates a document bound to a writable, seekable stream. Saving replaces its contents and leaves it open.</summary>
    /// <param name="stream">The destination that saving replaces.</param>
    /// <param name="options">How the document is written, or <see langword="null"/> for the defaults.</param>
    public static YamlDocument Create(System.IO.Stream stream, YamlCreateOptions? options = null) {
        global::OfficeIMO.Core.Internal.OfficeDocumentLifecycle.EnsureAssociatedDestination(stream, nameof(stream));
        var document = Create(options);
        document._destinationStream = stream;
        return document;
    }

    /// <summary>
    /// Creates an empty document in memory associated with a path, without writing a file. <see cref="Save(YamlSaveOptions?, System.Threading.CancellationToken)"/> writes
    /// it there.
    /// </summary>
    /// <param name="path">The file the document will be saved to.</param>
    /// <param name="options">How the document is written, or <see langword="null"/> for the defaults.</param>
    public static YamlDocument Create(string path, YamlCreateOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        YamlDocument document = Create(options);
        document._path = System.IO.Path.GetFullPath(path);
        return document;
    }

    /// <summary>
    /// Gets the full path that <see cref="Save(YamlSaveOptions?, System.Threading.CancellationToken)"/> writes to: the path of <see cref="Create(string, YamlCreateOptions?)"/>, or of the last
    /// file load or save. Documents parsed from text or loaded from a stream have none until they are saved to a path.
    /// </summary>
    public string? FilePath => _path;

    /// <summary>Gets the policy the document was loaded with; lookups among equal keys follow it.</summary>
    internal YamlDuplicateKeyPolicy DuplicateKeys { get; }

    /// <summary>Gets whether the document was loaded with <see cref="YamlLoadOptions.Strict"/>; without it, merge keys also apply under the core schema.</summary>
    internal bool Strict { get; }

    /// <summary>Gets the dialect the document was loaded with.</summary>
    internal YamlDialect Dialect { get; set; }

    /// <summary>Gets the documents of the stream in source order. An empty or comment-only stream has none.</summary>
    public IReadOnlyList<YamlDocumentPart> Documents => _parts;

    /// <summary>
    /// Gets the root node of the first document, or <see langword="null"/> when the stream has no documents. Setting it
    /// replaces that root, or adds a first document to an empty stream.
    /// </summary>
    public YamlNode? Root {
        get => _parts.Count == 0 ? null : _parts[0].Root;
        set {
            if (_parts.Count == 0) AddDocument(value ?? new YamlScalar((string?)null));
            else _parts[0].Root = value!;
        }
    }

    /// <summary>
    /// Gets findings recorded while loading and editing, with a line and column as the location: each duplicate key a
    /// non-strict load or a lenient <see cref="YamlDuplicateKeyPolicy"/> admitted (<see cref="OfficeDiagnosticCodes.YamlDuplicateKey"/>), each
    /// indentation the specification rejects that a non-strict load accepted (<see cref="OfficeDiagnosticCodes.YamlLenientIndentation"/>),
    /// one note per document part that uses <c>&lt;&lt;</c> merge keys without a <c>%YAML 1.1</c> directive
    /// (<see cref="OfficeDiagnosticCodes.YamlMergeKeyWithoutDirective"/>), and each edit of a node that aliases share
    /// (<see cref="OfficeDiagnosticCodes.YamlAliasedNodeEdited"/>).
    /// </summary>
    public IReadOnlyList<OfficeDiagnostic> Diagnostics {
        get {
            FlushNotes();
            return (IReadOnlyList<OfficeDiagnostic>?)_diagnostics ?? Array.Empty<OfficeDiagnostic>();
        }
    }

    /// <summary>
    /// Returns the node a path addresses, or <see langword="null"/>. With one document the path starts at its root; with
    /// several, a leading <c>$[n]</c> picks the zero-based document, as the paths <c>OfficeIMO.Reader.Yaml</c> reports for
    /// multi-document streams do, and paths without it start at the first document. See <see cref="YamlNode.Select"/>
    /// for the grammar.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="path"/> is null.</exception>
    /// <exception cref="ArgumentException"><paramref name="path"/> is malformed.</exception>
    public YamlNode? Select(string path) => YamlPath.Select(this, path);

    /// <summary>
    /// Returns every node a query selects, in document order, with the path of each from the document root. JSON loads
    /// as YAML, so the same queries read JSON files. With several documents, a leading <c>$[n]</c>, <c>$[-n]</c>,
    /// <c>$[*]</c> or <c>$[?(condition)]</c> picks documents (<c>$[?(@.kind == 'Service')].metadata.name</c>), and other
    /// queries start at the first document, as <see cref="Select"/> paths do. See <see cref="YamlNode.Query"/> for the
    /// grammar.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="query"/> is null.</exception>
    /// <exception cref="ArgumentException"><paramref name="query"/> is malformed.</exception>
    public IReadOnlyList<YamlQueryMatch> Query(string query) => YamlQuery.Query(this, query);

    /// <summary>
    /// Sets the value at a path, creating missing mappings on the way (and a sequence where the next step is an index),
    /// in the layout of their neighbors. The last step sets a mapping value as <see cref="YamlMapping.Set"/> does, replaces
    /// a sequence item, or appends when the index equals the sequence's count. <c>$</c> or an empty path sets the root.
    /// </summary>
    /// <returns>The node now at the path.</returns>
    /// <exception cref="ArgumentException">The path is malformed.</exception>
    /// <exception cref="ArgumentOutOfRangeException">An index is past the end of its sequence.</exception>
    /// <exception cref="InvalidOperationException">The path goes through a scalar, or a key step meets a sequence or an index step a mapping.</exception>
    public YamlNode Set(string path, YamlNode? value) => YamlPath.Set(this, path, value ?? new YamlScalar((string?)null));

    /// <summary>
    /// Appends a value to the sequence at a path, creating the sequence and missing mappings on the way.
    /// </summary>
    /// <returns>The added node.</returns>
    /// <exception cref="InvalidOperationException">The path addresses something other than a sequence, or goes through a scalar.</exception>
    public YamlNode Add(string path, YamlNode? value) => YamlPath.Add(this, path, value ?? new YamlScalar((string?)null));

    /// <summary>
    /// Removes the mapping entry or sequence item a path addresses, with its comment lines and its line.
    /// </summary>
    /// <returns><see langword="true"/> when something was removed; <see langword="false"/> when nothing is at the path.</returns>
    /// <exception cref="ArgumentException">The path is malformed or addresses a document root.</exception>
    /// <exception cref="InvalidOperationException">The path goes through a scalar, or aliases refer to an anchor inside the removed node.</exception>
    public bool Remove(string path) => YamlPath.Remove(this, path);

    /// <summary>
    /// Deep-merges an overlay document into this one, document part by part in order, the way Helm combines values files.
    /// Mappings merge key by key; overlay scalars are assigned, so an equal value keeps this document's spelling;
    /// sequences follow <see cref="YamlMergeOptions.Lists"/>; new keys are appended with the overlay's comments in this
    /// document's layout. When a value changes kind (a mapping over a scalar, for example) the overlay wins and the
    /// conflict is reported. The overlay is not changed, and saving writes only what the merge touched.
    /// </summary>
    /// <remarks>
    /// <para>An overlay value that lands on an alias edits the anchored node, as any edit through an alias does, and is
    /// reported. Overlay anchors and aliases are copied with their names; a name the document already uses is renamed and
    /// reported. <c>&lt;&lt;</c> merge keys follow the typed view: the overlay's merged entries count as its entries, and a
    /// key this document gets only from a merge receives an entry of its own; merge keys are never flattened.</para>
    /// <para>Overlay parts beyond this document's are added. An empty overlay part changes nothing. A merge is not
    /// transactional: when an edit fails, the edits before it stay.</para>
    /// </remarks>
    /// <example>
    /// <code>
    /// using var values = YamlDocument.Load("values.yaml");
    /// using var production = YamlDocument.Load("values.prod.yaml");
    /// OfficeEditReport report = values.Merge(production, new YamlMergeOptions { NullRemovesKey = true });
    /// values.Save("values.merged.yaml");
    /// </code>
    /// </example>
    /// <returns>The added, replaced and removed paths and the findings of the merge.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="overlay"/> is null.</exception>
    /// <exception cref="ArgumentException"><paramref name="overlay"/> is this document.</exception>
    public OfficeEditReport Merge(YamlDocument overlay, YamlMergeOptions? options = null) => YamlMerge.Merge(this, overlay, options);

    /// <summary>
    /// Applies an RFC 6902 JSON Patch given as JSON (or YAML) text: an array of <c>add</c>, <c>remove</c>,
    /// <c>replace</c>, <c>move</c>, <c>copy</c> and <c>test</c> operations whose RFC 6901 pointers address the first
    /// document of the stream. The patch is all or nothing, and saving writes only the lines it touched.
    /// </summary>
    /// <remarks>
    /// <para>Pointers follow aliases and the keys <c>&lt;&lt;</c> merges provide, as <see cref="Select"/> does. Setting a
    /// key that only a merge provides adds an entry of its own; removing one fails, because merged mappings are never
    /// edited. An edit through an alias edits the anchored node and is reported. Removing or replacing a node that
    /// aliases still use fails, and so does a <c>move</c> that would put an alias before its anchor.</para>
    /// <para>Values are copied as their typed view: aliases expanded, merges flattened, anchors left out. New collections
    /// take block layout (flow inside a flow collection) and strings the document's quoting; a <c>move</c> keeps the
    /// moved node's comments and spelling. <c>test</c> compares as JSON: mappings regardless of order, and numbers by value.</para>
    /// <para>The patch runs on a copy loaded from the document's saved text first, so a failed <c>test</c>, a pointer to
    /// nothing or a refused edit throws <see cref="OfficePatchException"/> and leaves the document unchanged.</para>
    /// </remarks>
    /// <example>
    /// <code>
    /// using var deployment = YamlDocument.Load("deployment.yaml");
    /// deployment.ApplyJsonPatch("""
    ///     [
    ///       { "op": "test", "path": "/spec/replicas", "value": 2 },
    ///       { "op": "replace", "path": "/spec/replicas", "value": 3 },
    ///       { "op": "add", "path": "/spec/template/spec/containers/0/env/-", "value": { "name": "MODE", "value": "prod" } }
    ///     ]
    ///     """);
    /// deployment.Save();
    /// </code>
    /// </example>
    /// <returns>The added, replaced and removed paths and the findings of the patch.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="patch"/> is null.</exception>
    /// <exception cref="YamlException"><paramref name="patch"/> is not valid JSON or YAML, or an object repeats a member name.</exception>
    /// <exception cref="OfficePatchException">The patch is malformed or an operation fails; the document is unchanged.</exception>
    public OfficeEditReport ApplyJsonPatch(string patch) {
        using YamlDocument operations = Parse(patch ?? throw new ArgumentNullException(nameof(patch)), YamlPatch.TextOptions);
        return YamlPatch.ApplyJsonPatch(this, operations);
    }

    /// <summary>
    /// Applies an RFC 6902 JSON Patch held in a loaded document, for example one written in YAML; see
    /// <see cref="ApplyJsonPatch(string)"/>. The patch document is only read.
    /// </summary>
    /// <returns>The added, replaced and removed paths and the findings of the patch.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="patch"/> is null.</exception>
    /// <exception cref="ArgumentException"><paramref name="patch"/> is this document.</exception>
    /// <exception cref="OfficePatchException">The patch is malformed or an operation fails; the document is unchanged.</exception>
    public OfficeEditReport ApplyJsonPatch(YamlDocument patch) => YamlPatch.ApplyJsonPatch(this, patch);

    /// <summary>
    /// Applies an RFC 7386 JSON Merge Patch given as JSON (or YAML) text to the first document of the stream: an object
    /// merges key by key, a null removes the key, and any other value, arrays included, replaces. Saving writes only the
    /// lines the patch touched.
    /// </summary>
    /// <remarks>
    /// <para>It merges as <see cref="Merge"/> does with <see cref="YamlMergeOptions.NullRemovesKey"/>: an equal value keeps
    /// the document's spelling, a replaced sequence changes only the items that differ, and new keys are appended in the
    /// document's layout. A patch object over a value that is not a mapping replaces it with the patch's non-null
    /// entries. A key that only a <c>&lt;&lt;</c> merge provides gets an entry of its own; a null for one fails, because
    /// merged mappings are never edited.</para>
    /// <para>A failure throws <see cref="OfficePatchException"/> and leaves the document unchanged. An empty patch stream
    /// changes nothing; a patch that is <c>null</c> replaces the root with null, as the RFC says.</para>
    /// </remarks>
    /// <returns>The added, replaced and removed paths and the findings of the patch.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="patch"/> is null.</exception>
    /// <exception cref="YamlException"><paramref name="patch"/> is not valid JSON or YAML, or an object repeats a member name.</exception>
    /// <exception cref="OfficePatchException">The patch cannot be applied; the document is unchanged.</exception>
    public OfficeEditReport ApplyMergePatch(string patch) {
        using YamlDocument values = Parse(patch ?? throw new ArgumentNullException(nameof(patch)), YamlPatch.TextOptions);
        return YamlPatch.ApplyMergePatch(this, values);
    }

    /// <summary>
    /// Applies an RFC 7386 JSON Merge Patch held in a loaded document, for example a YAML values file; see
    /// <see cref="ApplyMergePatch(string)"/>. Comments in the patch go with the values they describe. The patch document is
    /// only read.
    /// </summary>
    /// <returns>The added, replaced and removed paths and the findings of the patch.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="patch"/> is null.</exception>
    /// <exception cref="ArgumentException"><paramref name="patch"/> is this document.</exception>
    /// <exception cref="OfficePatchException">The patch cannot be applied; the document is unchanged.</exception>
    public OfficeEditReport ApplyMergePatch(YamlDocument patch) => YamlPatch.ApplyMergePatch(this, patch);

    /// <summary>
    /// Previews an RFC 6902 JSON Patch given as JSON or YAML text against the current first document, including pending
    /// edits. The preview leaves the document unchanged.
    /// </summary>
    /// <returns>A unified text diff, or an empty string when the saved text would be identical.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="patch"/> is null.</exception>
    /// <exception cref="YamlException"><paramref name="patch"/> cannot be parsed.</exception>
    /// <exception cref="OfficePatchException">The patch is malformed or an operation fails.</exception>
    public string PreviewJsonPatch(string patch) {
        using YamlDocument operations = Parse(patch ?? throw new ArgumentNullException(nameof(patch)), YamlPatch.TextOptions);
        return PreviewJsonPatch(operations);
    }

    /// <summary>Previews an RFC 6902 JSON Patch held in a loaded document. Both documents are only read.</summary>
    /// <returns>A unified text diff, or an empty string when the saved text would be identical.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="patch"/> is null.</exception>
    /// <exception cref="ArgumentException"><paramref name="patch"/> is this document.</exception>
    /// <exception cref="OfficePatchException">The patch is malformed or an operation fails.</exception>
    public string PreviewJsonPatch(YamlDocument patch) => YamlPatch.PreviewJsonPatch(this, patch);

    /// <summary>
    /// Previews an RFC 7386 JSON Merge Patch given as JSON or YAML text against the current first document, including
    /// pending edits. The preview leaves the document unchanged.
    /// </summary>
    /// <returns>A unified text diff, or an empty string when the saved text would be identical.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="patch"/> is null.</exception>
    /// <exception cref="YamlException"><paramref name="patch"/> cannot be parsed.</exception>
    /// <exception cref="OfficePatchException">The patch cannot be applied.</exception>
    public string PreviewMergePatch(string patch) {
        using YamlDocument values = Parse(patch ?? throw new ArgumentNullException(nameof(patch)), YamlPatch.TextOptions);
        return PreviewMergePatch(values);
    }

    /// <summary>Previews an RFC 7386 JSON Merge Patch held in a loaded document. Both documents are only read.</summary>
    /// <returns>A unified text diff, or an empty string when the saved text would be identical.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="patch"/> is null.</exception>
    /// <exception cref="ArgumentException"><paramref name="patch"/> is this document.</exception>
    /// <exception cref="OfficePatchException">The patch cannot be applied.</exception>
    public string PreviewMergePatch(YamlDocument patch) => YamlPatch.PreviewMergePatch(this, patch);

    /// <summary>Adds a document with the given root at the end of the stream, after a <c>---</c> marker when it is not the first.</summary>
    /// <returns>The new document part.</returns>
    public YamlDocumentPart AddDocument(YamlNode root) {
        if (root is null) throw new ArgumentNullException(nameof(root));
        var part = new YamlDocumentPart(this, YamlSchema.Core, hasStartMarker: _parts.Count > 0);
        _parts.Add(part);
        try {
            YamlEdit.ReplaceRoot(part, root);
        } catch {
            _parts.Remove(part);
            throw;
        }
        _partsDirty = true;
        return part;
    }

    /// <summary>
    /// Returns the document's pooled storage: its node table and, for a document loaded from a file or stream, its input
    /// bytes. The document holds only managed memory. Do not use the document after disposing it: nodes reached before
    /// keep their values, and reaching any other node throws <see cref="ObjectDisposedException"/>.
    /// </summary>
    public void Dispose() {
        _table?.Release();
        if (Interlocked.Exchange(ref _utf8, null) is { } bytes) ArrayPool<byte>.Shared.Return(bytes);
    }

    /// <summary>The layout conventions new nodes follow, read from the source on first use.</summary>
    internal YamlLayoutProfile Layout => _layout ??= YamlLayoutProfile.Infer(this);

    /// <summary>Writer settings that reproduce the document's layout for new text.</summary>
    internal YamlWriterOptions WriterOptions => _writerOptions ??= Layout.ToWriterOptions();

    internal void AddPart(YamlDocumentPart part) => _parts.Add(part);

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

    /// <summary>
    /// Returns what <see cref="GetPosition"/> returns without building the line table, by counting the line breaks
    /// before the offset: for a single position needed while loading, such as a note's, which the table would cost a
    /// pass over the whole source for.
    /// </summary>
    internal OfficeTextPosition FindPosition(int offset) {
        if (_lineStarts is not null) return GetPosition(offset);
        string text = _source;
        ReadOnlySpan<char> before = text.AsSpan(0, offset);
        int line = 0, lineStart = 0;
        for (int i = 0; ;) {
            int index = before.Slice(i).IndexOfAny('\n', '\r');
            if (index < 0) break;
            i += index;
            if (text[i] == '\n' || i + 1 == text.Length || text[i + 1] != '\n') {
                line++;
                lineStart = i + 1;
            }
            i++;
        }
        return new OfficeTextPosition(offset, line + 1, offset - lineStart + 1);
    }

    private static int[] BuildLineStarts(string text) {
        int count = 1;
        for (int i = 0; i < text.Length; i++) {
            char ch = text[i];
            if (ch == '\n' || (ch == '\r' && (i + 1 == text.Length || text[i + 1] != '\n'))) count++;
        }
        var starts = new int[count];
        int line = 1;
        for (int i = 0; i < text.Length; i++) {
            char ch = text[i];
            if (ch == '\n' || (ch == '\r' && (i + 1 == text.Length || text[i + 1] != '\n'))) starts[line++] = i + 1;
        }
        return starts;
    }
}
