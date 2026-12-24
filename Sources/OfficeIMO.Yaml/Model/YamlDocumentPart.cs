namespace OfficeIMO.Yaml;

/// <summary>
/// One document of a YAML stream: its directives, its <c>---</c> and <c>...</c> markers, its root node and the
/// comments around it. A file with several documents (a Kubernetes manifest list, for example) has one part per document.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class YamlDocumentPart {
    internal readonly YamlDocument _document;
    /// <summary>The root object, created from <see cref="_table"/> on first use for a loaded part.</summary>
    internal YamlNode? _rootNode;
    internal YamlNodeTable? _table;
    internal int _rootRecord = -1;
    /// <summary>Start of the part: its first directive, its <c>---</c>, or its first content when both are absent.</summary>
    internal int _start;
    /// <summary>End of the <c>---</c> marker, or <see cref="_start"/> without one.</summary>
    internal int _markerEnd;
    internal int _end;
    /// <summary>Where the part was last found in its document; checked before use, since editing moves parts.</summary>
    internal int _indexHint;
    /// <summary>Whether the part was added by editing and has no source text; saving writes it whole.</summary>
    internal readonly bool _new;
    internal bool _commentBeforeSet;
    internal string? _commentBefore;
    internal bool _commentAfterSet;
    internal string? _commentAfter;
    internal bool _commentSet;
    internal string? _comment;
    private readonly YamlTagDirective[] _tagDirectives;
    /// <summary>Unity dialect: the directives that resolve this document's tags, its own or inherited ones; otherwise <see langword="null"/>.</summary>
    internal YamlTagDirective[]? _activeTagDirectives;

    /// <summary>The directives edited tags may be written with.</summary>
    internal YamlTagDirective[] ShorthandDirectives => _activeTagDirectives ?? _tagDirectives;

    internal YamlDocumentPart(YamlDocument document, YamlSchema schema, string? version, YamlTagDirective[] tagDirectives, bool hasStartMarker, int start, int markerEnd) {
        _document = document;
        Schema = schema;
        Version = version;
        _tagDirectives = tagDirectives;
        HasStartMarker = hasStartMarker;
        _start = start;
        _markerEnd = markerEnd;
    }

    /// <summary>Creates a part added by editing.</summary>
    internal YamlDocumentPart(YamlDocument document, YamlSchema schema, bool hasStartMarker) {
        _document = document;
        Schema = schema;
        _tagDirectives = Array.Empty<YamlTagDirective>();
        HasStartMarker = hasStartMarker;
        _new = true;
        _start = _markerEnd = _end = -1;
    }

    /// <summary>
    /// Gets the root node, or sets a new one in its place. A document without content has an empty plain scalar root,
    /// which reads as null. Setting writes the new root in place of the old one and leaves the comments around it.
    /// </summary>
    /// <exception cref="InvalidOperationException">Setting: the node already belongs to a document, or aliases refer to the old root.</exception>
    [PowerForge.Fluent.NoFluent]
    public YamlNode Root {
        get => RootNode!;
        set => YamlEdit.ReplaceRoot(this, value ?? new YamlScalar((string?)null));
    }

    /// <summary>The root node, created from the node table on first use; null only while a part added by editing has none.</summary>
    internal YamlNode? RootNode {
        get => Volatile.Read(ref _rootNode) ?? (_rootRecord >= 0 ? _table!.MaterializeRoot(this, _rootRecord) : null);
        set => _rootNode = value;
    }

    /// <summary>
    /// Gets the schema the typed reads of this document use: the schema forced through
    /// <see cref="YamlLoadOptions.Schema"/>, otherwise <see cref="YamlSchema.Yaml11"/> for a <c>%YAML 1.1</c> document and
    /// <see cref="YamlSchema.Core"/> for every other document.
    /// </summary>
    public YamlSchema Schema { get; }

    /// <summary>
    /// Whether <c>&lt;&lt;</c> keys merge in this document: always under <see cref="YamlSchema.Yaml11"/>, and under
    /// <see cref="YamlSchema.Core"/> unless the document was loaded with <see cref="YamlLoadOptions.Strict"/>.
    /// </summary>
    internal bool MergeKeys => Schema == YamlSchema.Yaml11 || (Schema == YamlSchema.Core && !_document.Strict);

    /// <summary>Gets the version a <c>%YAML</c> directive declares, such as <c>1.1</c>, or <see langword="null"/> without one.</summary>
    public string? Version { get; }

    /// <summary>Gets the document's <c>%TAG</c> directives in source order.</summary>
    public IReadOnlyList<YamlTagDirective> TagDirectives => _tagDirectives;

    /// <summary>Gets whether the document starts with an explicit <c>---</c> marker.</summary>
    public bool HasStartMarker { get; }

    /// <summary>Gets whether the document ends with an explicit <c>...</c> marker.</summary>
    public bool HasEndMarker { get; internal set; }

    /// <summary>
    /// Gets whether the document's <c>---</c> line marks it <c>stripped</c> after its anchor, as Unity writes for prefab
    /// placeholders (<c>--- !u!1 &amp;700001 stripped</c>). Only a load with <see cref="YamlDialect.Unity"/> reads it;
    /// saving keeps the marker.
    /// </summary>
    public bool IsStripped { get; internal set; }

    /// <summary>
    /// Gets the document's header comments, such as a license, joined with line breaks and without their <c>#</c> and one
    /// following space; <see langword="null"/> when there are none. They are the comment lines before <c>---</c>, or, in a
    /// document without one, the comment lines at its top that a blank line separates from the first entry.
    /// </summary>
    public string? LeadingComment => YamlTrivia.PartComments(this, header: true);

    /// <summary>Gets the comment lines after the root's last line, joined with line breaks; <see langword="null"/> when there are none.</summary>
    public string? TrailingComment => YamlTrivia.PartComments(this, header: false);

    /// <summary>
    /// Gets the comment at the end of the <c>---</c> line (<c>--- # generated by Helm</c>), without its <c>#</c> and one
    /// following space; <see langword="null"/> when there is none or the document has no <c>---</c>. When the root or
    /// its anchor or tag starts on the <c>---</c> line (<c>--- |</c>, <c>--- !!map</c>, an empty document), the comment
    /// on that line is the root's <see cref="YamlNode.TrailingComment"/> instead.
    /// </summary>
    public string? MarkerComment => _commentSet ? _comment : YamlTrivia.MarkerComment(this);

    /// <summary>
    /// Sets the comment at the end of the <c>---</c> line, or removes it with <see langword="null"/>. In a document added
    /// by editing whose root is a scalar or flow collection, the root is written on the <c>---</c> line and the comment
    /// follows it.
    /// </summary>
    /// <returns>This part.</returns>
    /// <exception cref="ArgumentException">The text contains a line break.</exception>
    /// <exception cref="InvalidOperationException">The document has no <c>---</c> marker, or its root starts on the
    /// <c>---</c> line, where the comment is the root's.</exception>
    [PowerForge.Fluent.FluentMutator]
    internal YamlDocumentPart SetMarkerComment(string? text) {
        if (text is not null && (text.IndexOf('\n') >= 0 || text.IndexOf('\r') >= 0)) throw new ArgumentException("A trailing comment is one line.", nameof(text));
        if (!HasStartMarker) throw new InvalidOperationException("The document has no '---' line to hold a comment.");
        if (!_new && YamlTrivia.MarkerLineHasContent(this)) {
            throw new InvalidOperationException("The document's root starts on its '---' line, so the comment there is the root's; use the root's TrailingComment.");
        }
        _commentSet = true;
        _comment = text;
        _document._partsDirty = true;
        return this;
    }

    /// <summary>
    /// Replaces the header comments; each line of <paramref name="text"/> becomes one <c># line</c> comment. In a document
    /// without <c>---</c> a blank line follows them so they stay the document's. <see langword="null"/> removes them.
    /// </summary>
    /// <returns>This part.</returns>
    [PowerForge.Fluent.FluentMutator]
    internal YamlDocumentPart SetLeadingComment(string? text) {
        _commentBeforeSet = true;
        _commentBefore = string.IsNullOrEmpty(text) ? null : text;
        _document._partsDirty = true;
        return this;
    }

    /// <summary>Replaces the comment lines after the root's last line; <see langword="null"/> removes them.</summary>
    /// <returns>This part.</returns>
    [PowerForge.Fluent.FluentMutator]
    internal YamlDocumentPart SetTrailingComment(string? text) {
        _commentAfterSet = true;
        _commentAfter = string.IsNullOrEmpty(text) ? null : text;
        _document._partsDirty = true;
        return this;
    }

    /// <summary>Whether a <c>%TAG</c> directive redefines <c>!!</c>, so standard tags must be written verbatim.</summary>
    internal bool RedefinesSecondaryHandle {
        get {
            foreach (YamlTagDirective directive in _tagDirectives) {
                if (directive.Handle == "!!") return true;
            }
            return false;
        }
    }

    /// <summary>Converts this document's root to the JSON data model, with source positions. See <see cref="YamlNode.ToJsonData"/>.</summary>
    /// <exception cref="InvalidOperationException">The value nests deeper than 512 levels.</exception>
    public OfficeIMO.Json.JsonData ToJsonData() => YamlJsonData.Convert(Root);

    /// <summary>
    /// Validates this document's root against a JSON Schema. Findings identify failing values by pointer, line and
    /// column. Schema validation reads timestamps, custom-tagged scalars and malformed tagged scalars as strings.
    /// Projection failures such as non-string mapping keys prevent evaluation.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="schema"/> is null.</exception>
    public OfficeIMO.Json.JsonSchemaValidationResult Validate(OfficeIMO.Json.JsonSchema schema) {
        if (schema is null) throw new ArgumentNullException(nameof(schema));
        return YamlJsonData.Validate(Root, schema);
    }
}
