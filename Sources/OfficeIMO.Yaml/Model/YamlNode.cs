namespace OfficeIMO.Yaml;

/// <summary>Model state flags. Editing sets them; saving copies the source of every node without dirty flags.</summary>
[Flags]
internal enum YamlNodeState : ushort {
    None = 0,
    /// <summary>The node's text is emitted in place of its region (its own source span, or the span of the node it replaced).</summary>
    Dirty = 1,
    /// <summary>A descendant has an edit: saving walks into the node instead of copying its span whole.</summary>
    ContainsDirty = 2,
    /// <summary>At least one alias refers to the node.</summary>
    Aliased = 8,
    /// <summary>The node's content comes from the model, not the source: created, re-valued or moved by editing.</summary>
    New = 16,
    /// <summary>The anchor or tag changed on a node whose content is still copied from the source.</summary>
    PropertiesDirty = 32,
    /// <summary>A comment or blank line owned by the node changed.</summary>
    CommentsDirty = 64,
    /// <summary>Entries or items were inserted or removed; the collection keeps a snapshot of its loaded children.</summary>
    Restructured = 128,
    /// <summary>The node took the region of a block collection, so it starts on the key's line rather than below it.</summary>
    ReplacedBlock = 256,
    /// <summary>The scalar is a loaded key whose source text is its value, so its string is shared through the table's key cache.</summary>
    VerbatimKey = 512,
    /// <summary>An alias to the node was created, whether or not it joined a document. Unlike <see cref="Aliased"/> it says nothing about the node's document.</summary>
    AliasCreated = 1024
}

/// <summary>
/// Anchor, tag and comment edits of a node. Most nodes have none of these, so they share no object.
/// </summary>
internal sealed class YamlNodeProperties {
    public string? Anchor;
    public string? Tag;
    public bool CommentBeforeSet;
    public string? CommentBefore;
    public bool CommentSet;
    public string? Comment;
    public bool SpaceBeforeSet;
    public bool SpaceBefore;
    // The schema of the document a detached scalar was read from, so a converter's node resolves as that document did.
    public YamlSchema? DetachedSchema;
    // The spans of a collection's loaded children, kept once it is restructured (see YamlNode._original).
    public int[]? Original;
    // A scalar keeps its value or its properties in one field; with properties, its value and block indentation are here.
    public string? ScalarValue;
    public int ScalarIndent;
    /// <summary>Source text between a loaded collection's start and its content, apart from an opening bracket: its anchor and tag.</summary>
    public int ContentOffset;
}

/// <summary>
/// A node of a <see cref="YamlDocument"/>: a <see cref="YamlScalar"/>, <see cref="YamlMapping"/>,
/// <see cref="YamlSequence"/> or <see cref="YamlAlias"/>. Loaded nodes are views over the retained source text: they
/// store offsets, not copies, and decode values only when asked. Nodes created by editing hold their values directly.
/// </summary>
/// <remarks>
/// <para>Typed reads (<see cref="AsString"/>, <see cref="GetValue{T}"/>, <see cref="AsMapping"/> and the others) look
/// through aliases to the anchored node; the tree itself keeps every alias as a <see cref="YamlAlias"/>. Reading never
/// changes the source text.</para>
/// <para>Editing changes only what it touches. Saving copies every untouched node from the source and writes only the
/// edited ones, so comments, quoting, indentation and spellings such as <c>TRUE</c> survive everywhere else. Methods
/// that configure a node return it, so calls chain: <c>mapping.Add("image", "nginx").TrailingComment("pinned by CI")</c>.</para>
/// <para>A loaded document can be read from several threads at once. Lazily built caches (decoded values, key indexes,
/// positions) are computed idempotently. Editing is not thread-safe.</para>
/// </remarks>
[PowerForge.Fluent.Fluent]
public abstract class YamlNode {
    /// <summary>The collection that holds the node, or the document part of a node without one; null for a node in neither.</summary>
    private object? _owner;
    internal int _start;
    internal int _end;
    /// <summary>The node's position in its parent, a hint that makes finding its entry constant time.</summary>
    internal int _index;
    /// <summary>The node's row in the document's <see cref="YamlNodeTable"/>, or -1 for a node created by editing.</summary>
    internal int _record = -1;
    internal YamlStyle _style;
    internal YamlNodeState _state;

    private protected YamlNode(YamlDocumentPart part, YamlNode? parent, YamlStyle style, int start, int end) {
        _owner = (object?)parent ?? part;
        _style = style;
        _start = start;
        _end = end;
    }

    /// <summary>Creates a node that belongs to no document yet.</summary>
    private protected YamlNode(YamlStyle style) {
        _style = style;
        _start = -1;
        _end = -1;
        _state = YamlNodeState.New;
    }

    /// <summary>
    /// The document part the node belongs to. Scalars and aliases, which are most nodes, read it from the collection that
    /// holds them, and collections store it, so finding it never walks up the tree.
    /// </summary>
    internal virtual YamlDocumentPart? _part {
        get => _owner is YamlNode parent ? parent._part : (YamlDocumentPart?)_owner;
        set {
            if (_owner is not YamlNode) _owner = value;
        }
    }

    /// <summary>The collection that holds the node. A node taken out of its collection still knows the part it came from.</summary>
    internal YamlNode? _parent {
        get => _owner as YamlNode;
        set => _owner = (object?)value ?? _part;
    }

    /// <summary>The anchor, tag and comment edits, or null for the nodes that have none.</summary>
    internal abstract YamlNodeProperties? _properties { get; set; }

    /// <summary>
    /// The loaded entries or items of a collection as (start, end) source pairs, kept from the first insertion or removal
    /// so saving can find their source text.
    /// </summary>
    internal int[]? _original {
        get => _properties?.Original;
        set {
            if (value is not null) (_properties ??= new YamlNodeProperties()).Original = value;
            else if (_properties is { } properties) properties.Original = null;
        }
    }

    /// <summary>Where a loaded collection's content starts: after its anchor and tag, and after the bracket of a flow collection.</summary>
    internal int _contentStart {
        get => _start + (_style == YamlStyle.Flow ? 1 : 0) + (_properties?.ContentOffset ?? 0);
        set {
            int offset = value - _start - (_style == YamlStyle.Flow ? 1 : 0);
            if (offset != 0) (_properties ??= new YamlNodeProperties()).ContentOffset = offset;
            else if (_properties is { } properties) properties.ContentOffset = 0;
        }
    }

    /// <summary>
    /// Gets the presentation style: <see cref="YamlStyle.Plain"/>, a quoted or block scalar style, or
    /// <see cref="YamlStyle.Block"/>/<see cref="YamlStyle.Flow"/> for collections. Aliases report <see cref="YamlStyle.None"/>,
    /// and so does a new string scalar until it joins a document, which picks its style from its context.
    /// </summary>
    public YamlStyle Style => _style;

    /// <summary>
    /// Gets the node's resolved tag (<c>!!str</c> becomes <c>tag:yaml.org,2002:str</c>, <c>!Ref</c> stays <c>!Ref</c>),
    /// or <see langword="null"/> when it has none. Custom tags are kept verbatim and never fail a load.
    /// </summary>
    public string? Tag => _properties?.Tag;

    /// <summary>Gets the anchor name (without <c>&amp;</c>) defined on this node, or <see langword="null"/>.</summary>
    public string? Anchor => _properties?.Anchor;

    /// <summary>Gets the mapping or sequence that holds the node, or <see langword="null"/> for a document root or a node not in a document.</summary>
    [PowerForge.Fluent.NoFluent]
    public YamlNode? Parent => _parent;

    /// <summary>
    /// Gets where the node starts in the loaded source, with its offset and one-based line and column: its first property
    /// (anchor or tag) when present, otherwise its content. Nodes whose content comes from editing (created, re-valued
    /// or moved) have no source position and return the default value, whose <see cref="OfficeTextPosition.Line"/> is 0.
    /// </summary>
    /// <remarks>
    /// Positions refer to the text as loaded; edits elsewhere never shift them. The first position read builds the
    /// document's line table once; nodes store only offsets. <see cref="IsModified"/> tells whether the node's text in
    /// a save would still be the text at this position.
    /// </remarks>
    public OfficeTextPosition Start => HasSourceSpan ? _part!._document.GetPosition(_start) : default;

    /// <summary>
    /// Gets where the node ends in the loaded source. A block collection ends where its last content ends; an empty node
    /// is zero-width at the point where the omitted node would be. Nodes created by editing return the default value.
    /// </summary>
    public OfficeTextPosition End => HasSourceSpan ? _part!._document.GetPosition(_end) : default;

    /// <summary>
    /// Gets whether editing changed the node or anything inside it since the document was loaded: its value, anchor,
    /// tag or comments, or a descendant's, or entries or items added or removed. It is <see langword="true"/> for nodes
    /// created by editing, and <see langword="false"/> for an untouched loaded node, whose source text between
    /// <see cref="Start"/> and <see cref="End"/> is what saving writes for it.
    /// </summary>
    public bool IsModified => !HasSourceSpan || (_state & (YamlNodeState.Dirty | YamlNodeState.ContainsDirty | YamlNodeState.PropertiesDirty
        | YamlNodeState.CommentsDirty | YamlNodeState.Restructured)) != 0;

    /// <summary>
    /// Gets whether the node resolves to null under its document's schema: an untagged plain scalar such as <c>null</c>,
    /// <c>~</c> or an empty node (core schema), or a scalar tagged <c>!!null</c>. Aliases answer for their anchored node;
    /// collections and quoted scalars are never null.
    /// </summary>
    public bool IsNull => Resolved is YamlScalar scalar && scalar.ResolvesToNull();

    /// <summary>Gets the node itself, or the anchored node for an alias. The anchored node is never itself an alias.</summary>
    internal YamlNode Resolved => this is YamlAlias alias ? alias.Target : this;

    internal YamlDocument? Document => _part?._document;

    /// <summary>
    /// The schema typed reads use: the document part's; for a node not in a document, the schema of the document it was
    /// read from, if the serializer recorded one, otherwise the core schema.
    /// </summary>
    internal YamlSchema Schema => _part?.Schema ?? _properties?.DetachedSchema ?? YamlSchema.Core;

    /// <summary>Whether the node's content is still the loaded source text at <see cref="_start"/>.</summary>
    internal bool HasSourceSpan => (_state & YamlNodeState.New) == 0 && _part is not null && _start >= 0;

    /// <summary>Whether the node is a block collection without anchor or tag, which starts where its first child starts.</summary>
    internal bool IsTransparentBlock => _style == YamlStyle.Block && this is YamlMapping or YamlSequence && _properties?.Anchor is null && _properties?.Tag is null;

    /// <summary>Returns the scalar this node is, or the scalar an alias refers to.</summary>
    /// <exception cref="InvalidOperationException">The node is a mapping or sequence.</exception>
    public YamlScalar AsScalar() => Resolved as YamlScalar ?? throw WrongKind("a scalar");

    /// <summary>Returns the mapping this node is, or the mapping an alias refers to.</summary>
    /// <exception cref="InvalidOperationException">The node is a scalar or sequence.</exception>
    public YamlMapping AsMapping() => Resolved as YamlMapping ?? throw WrongKind("a mapping");

    /// <summary>Returns the sequence this node is, or the sequence an alias refers to.</summary>
    /// <exception cref="InvalidOperationException">The node is a scalar or mapping.</exception>
    public YamlSequence AsSequence() => Resolved as YamlSequence ?? throw WrongKind("a sequence");

    /// <summary>
    /// Returns the scalar's decoded text (folding, escapes and block chomping applied) whatever it resolves to, so
    /// <c>~</c> returns <c>"~"</c> and <c>0x1F</c> returns <c>"0x1F"</c>. Use <see cref="GetValue{T}"/> for typed values.
    /// </summary>
    /// <exception cref="InvalidOperationException">The node is a mapping or sequence.</exception>
    public string AsString() => AsScalar().Value;

    /// <summary>
    /// Reads the scalar as <typeparamref name="T"/> through its document's schema. Supported types are
    /// <see cref="string"/>, <see cref="bool"/>, <see cref="int"/>, <see cref="long"/>, <see cref="double"/>,
    /// <see cref="float"/>, <see cref="decimal"/> and their nullable forms. A null scalar reads as <see langword="null"/>
    /// for <see cref="string"/> and nullable types. A <see cref="string"/> read returns the text of any non-null scalar,
    /// including custom-tagged ones.
    /// </summary>
    /// <exception cref="InvalidOperationException">The node is a mapping or sequence.</exception>
    /// <exception cref="FormatException">The scalar does not resolve to <typeparamref name="T"/>.</exception>
    /// <exception cref="NotSupportedException"><typeparamref name="T"/> is not a supported type.</exception>
    public T GetValue<T>() {
        YamlScalar scalar = AsScalar();
        if (YamlValueConverter.TryConvert(scalar, out T value)) return value;
        throw new FormatException("The scalar '" + YamlValueConverter.Describe(scalar) + "'" + scalar.Where()
            + " is not a " + typeof(T).Name + " under the " + scalar.Schema + " schema.");
    }

    /// <summary>
    /// Tries to read the node as <typeparamref name="T"/> through its document's schema, with the conversions of
    /// <see cref="GetValue{T}"/>. Returns <see langword="false"/> for collections and for scalars that do not resolve.
    /// </summary>
    /// <exception cref="NotSupportedException"><typeparamref name="T"/> is not a supported type.</exception>
    public bool TryGetValue<T>(out T value) {
        if (Resolved is YamlScalar scalar) return YamlValueConverter.TryConvert(scalar, out value);
        YamlValueConverter.RequireSupported<T>();
        value = default!;
        return false;
    }

    /// <summary>
    /// Returns the node a path addresses from here, or <see langword="null"/> when nothing matches. Paths share their
    /// grammar with the paths <c>OfficeIMO.Reader.Yaml</c> reports:
    /// <list type="bullet">
    /// <item><description><c>.name</c> selects a mapping value by key text. A name runs to the next <c>.</c> or <c>[</c>
    /// and may contain any other character, spaces included; the leading dot of the first step may be omitted
    /// (<c>spec.replicas</c>).</description></item>
    /// <item><description><c>["key"]</c> selects any key, and is needed for keys that contain <c>.</c> or <c>[</c>, are
    /// empty, or start with <c>$</c>. The text is JSON-quoted: <c>\"</c>, <c>\\</c>, <c>\/</c>, <c>\b</c>, <c>\f</c>,
    /// <c>\n</c>, <c>\r</c>, <c>\t</c> and <c>\uXXXX</c> (<c>labels["app.kubernetes.io/name"]</c>,
    /// <c>["say \"hi\""]</c>).</description></item>
    /// <item><description><c>[n]</c> selects the zero-based item of a sequence. A mapping key that is a number is a key
    /// step: <c>.0</c> or <c>["0"]</c>.</description></item>
    /// <item><description>A leading <c>$</c> stands for this node. On a <see cref="YamlDocument"/> with several
    /// documents, a leading <c>$[n]</c> picks the document.</description></item>
    /// </list>
    /// <para>Key steps compare the step text with each scalar key's decoded value, whatever its style or type: <c>'a'</c>,
    /// <c>"a"</c> and <c>a</c> are all <c>.a</c>, and the integer key <c>0x1F</c> is <c>.0x1F</c>. They follow aliases and
    /// <c>&lt;&lt;</c> merge keys where merges apply. When no scalar key matches, a step matches a collection key by
    /// its YAML text, the form <see cref="ToString"/> returns and <c>OfficeIMO.Reader.Yaml</c> reports:
    /// <c>["[a, b]"]</c> for <c>[a, b]: x</c>. Keys with equal text resolve as lookups do, by the duplicate-key policy
    /// (by default the last); enumerate <see cref="YamlMapping"/> entries to reach the others, such as <c>1</c> next to
    /// <c>"1"</c>.</para>
    /// <para>Paths address one node; <see cref="Query"/> adds wildcards, recursive descent and filters. <see cref="GetPath"/> returns the path
    /// of a node, and <see cref="YamlDocument.Set"/>, <see cref="YamlDocument.Add"/> and <see cref="YamlDocument.Remove"/>
    /// edit by the same paths.</para>
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="path"/> is null.</exception>
    /// <exception cref="ArgumentException"><paramref name="path"/> is malformed.</exception>
    public YamlNode? Select(string path) => YamlPath.Select(this, path, 0);

    /// <summary>
    /// Returns every node a query selects, in document order, with the path of each. Queries extend the
    /// <see cref="Select"/> grammar, so every path is also a query that selects at most one node:
    /// <list type="bullet">
    /// <item><description><c>*</c> as a step (<c>.*</c>, <c>[*]</c>) selects every mapping value or sequence item; a
    /// key named <c>*</c> is <c>["*"]</c>.</description></item>
    /// <item><description><c>..</c> before a step applies it to this node and every descendant: <c>..image</c>,
    /// <c>..*</c>, <c>..[0]</c>.</description></item>
    /// <item><description><c>[-n]</c> counts from the end of a sequence.</description></item>
    /// <item><description><c>[?(condition)]</c> (or <c>[?condition]</c>) selects the mapping values or sequence items
    /// for which the condition holds. Conditions compare <c>@</c> paths (<c>@</c>, <c>@.name</c>, <c>@["a.b"][0]</c>)
    /// and literals (<c>'text'</c>, <c>"text"</c>, numbers, <c>true</c>, <c>false</c>, <c>null</c>) with
    /// <c>==</c>, <c>!=</c>, <c>&lt;</c>, <c>&lt;=</c>, <c>&gt;</c> and <c>&gt;=</c>, test that a <c>@</c> path exists,
    /// and combine with <c>&amp;&amp;</c>, <c>||</c>, <c>!</c> and parentheses.</description></item>
    /// <item><description><c>["key"]</c> and <c>['key']</c> both select keys.</description></item>
    /// </list>
    /// <para>Scalars compare by what they resolve to under the schema: <c>8080</c> equals <c>8080.0</c>, <c>true</c> is a
    /// boolean and <c>'8080'</c> a string. Values of different types are never equal and only numbers or strings order.
    /// Wildcards and filters see merged keys as key steps do. Recursive descent visits the written tree and stops at
    /// aliases. All three follow the same key lookup precedence as <see cref="Select"/>, so the paths they return address
    /// their results. Paths are relative to this node.</para>
    /// <para>The same grammar queries TOML through <c>OfficeIMO.Toml</c>, so one query reads YAML, JSON and TOML
    /// configuration alike.</para>
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="query"/> is null.</exception>
    /// <exception cref="ArgumentException"><paramref name="query"/> is malformed.</exception>
    public IReadOnlyList<YamlQueryMatch> Query(string query) => YamlQuery.Query(this, query);

    /// <summary>Returns the path of this node from its document root, in the grammar <see cref="Select"/> reads.</summary>
    /// <remarks>Keys that are not plain names (empty, <c>*</c>, starting with <c>$</c>, or containing dots, brackets, quotes,
    /// backslashes, whitespace or control characters) use the <c>["key"]</c> form; a value under a collection key uses
    /// the key's YAML text.</remarks>
    /// <exception cref="InvalidOperationException">The node is a mapping key; paths address values.</exception>
    public string GetPath() => YamlPath.Format(this);

    /// <summary>
    /// Converts the node to the JSON data model that <see cref="OfficeIMO.Json.JsonSchema"/> validates. Scalars take
    /// the type their document's schema resolves, so <c>yes</c> is a boolean under YAML 1.1 and a string under the core
    /// schema; timestamps and custom-tagged scalars stay strings. Merge keys apply, aliases share their anchored value,
    /// and collection keys become their flow text. Each value records its line, column and source node.
    /// </summary>
    /// <exception cref="InvalidOperationException">The value nests deeper than 512 levels.</exception>
    public OfficeIMO.Json.JsonData ToJsonData() => YamlJsonData.Convert(this);

    /// <summary>
    /// Projects this node to JSON data without coercing incompatible YAML values. A failed projection reports the
    /// first incompatible value and its location. Its pointer is relative to this node and points to the enclosing
    /// mapping when the key itself cannot be represented.
    /// </summary>
    /// <param name="value">The projected value when this method returns true.</param>
    /// <param name="finding">A positioned projection finding when this method returns false.</param>
    public bool TryProjectJson(out OfficeIMO.Json.JsonData? value, out OfficeIMO.Json.JsonSchemaFinding? finding) =>
        YamlJsonData.TryConvert(this, out value, out finding);

    /// <summary>
    /// Gets the comment lines above the node's entry, joined with line breaks, without their <c>#</c> and one following
    /// space; <see langword="null"/> when there are none.
    /// </summary>
    /// <remarks>
    /// <para>The comments belong to the line where the node's entry starts. A mapping value shares them with its key, and
    /// the first entry of a block collection that is a sequence item or the document root shares them with that
    /// collection; reading or setting them through any of these nodes reaches the same lines.</para>
    /// <para>They are the own-line comments directly above the entry, with no blank line between. Comments that a blank
    /// line separates from the entry belong to no entry, such as a commented-out example, and stay when the entry is
    /// removed; above the first entry of a document they are the document's header
    /// (<see cref="YamlDocumentPart.LeadingComment"/>). Comments inside flow collections are kept in the source but not
    /// reported.</para>
    /// </remarks>
    public string? LeadingComment => YamlTrivia.GetCommentBefore(this);

    /// <summary>
    /// Gets the comment at the end of the node's line, without its <c>#</c> and one following space, or
    /// <see langword="null"/>. A block scalar's comment is the one on its header line (<c>key: | # comment</c>); a block
    /// collection that is a mapping value reports its key's line (<c>key: # comment</c>). Other block collections have no
    /// line of their own: the comment after their last line belongs to the innermost node ending there. A key whose value
    /// starts on the same line has none; the comment after that value is the value's.
    /// </summary>
    public string? TrailingComment => YamlTrivia.GetComment(this);

    /// <summary>
    /// Gets whether a blank line separates the node's entry from the previous content, above any
    /// <see cref="LeadingComment"/> lines. Mapping values and first entries share this with the same nodes as
    /// <see cref="LeadingComment"/>.
    /// </summary>
    public bool SpaceBefore => YamlTrivia.GetSpaceBefore(this);

    /// <summary>
    /// Replaces the comment lines above the node's entry; each line of <paramref name="text"/> becomes one <c># line</c>
    /// comment at the entry's indentation. <see langword="null"/> or an empty string removes them.
    /// </summary>
    /// <returns>This node.</returns>
    /// <exception cref="InvalidOperationException">The node is inside a flow collection, where comment lines cannot be placed.</exception>
    [PowerForge.Fluent.FluentMutator]
    internal YamlNode SetLeadingComment(string? text) {
        YamlEdit.SetCommentBefore(this, string.IsNullOrEmpty(text) ? null : text);
        return this;
    }

    /// <summary>
    /// Sets the comment at the end of the node's line (<c>value # text</c>), or removes it with <see langword="null"/>.
    /// </summary>
    /// <returns>This node.</returns>
    /// <exception cref="ArgumentException">The text contains a line break.</exception>
    /// <exception cref="InvalidOperationException">The node has no line of its own: a block collection that is a sequence item or
    /// the root, a key whose value starts on its line, or a node inside a flow collection.</exception>
    [PowerForge.Fluent.FluentMutator]
    internal YamlNode SetTrailingComment(string? text) {
        if (text is not null && (text.IndexOf('\n') >= 0 || text.IndexOf('\r') >= 0)) throw new ArgumentException("A trailing comment is one line.", nameof(text));
        YamlEdit.SetComment(this, text);
        return this;
    }

    /// <summary>Sets whether a blank line separates the node's entry from the previous content.</summary>
    /// <returns>This node.</returns>
    /// <exception cref="InvalidOperationException">The node is inside a flow collection.</exception>
    [PowerForge.Fluent.FluentMutator]
    internal YamlNode SetSpaceBefore(bool value) {
        YamlEdit.SetSpaceBefore(this, value);
        return this;
    }

    /// <summary>
    /// Sets, renames or removes (<see langword="null"/>) the node's anchor. Renaming updates every alias that refers to
    /// the node; removing an anchor that aliases still use fails.
    /// </summary>
    /// <returns>This node.</returns>
    /// <exception cref="ArgumentException">The name is not a valid anchor, or another node of the document already uses it.</exception>
    /// <exception cref="InvalidOperationException">The node is an alias, or aliases refer to the anchor being removed.</exception>
    [PowerForge.Fluent.FluentMutator]
    internal YamlNode SetAnchor(string? name) {
        YamlEdit.SetAnchor(this, name);
        return this;
    }

    /// <summary>
    /// Sets or removes (<see langword="null"/>) the node's tag, in the resolved form <see cref="Tag"/> reports
    /// (<c>tag:yaml.org,2002:str</c>, <c>!Ref</c>). Tags change how a scalar resolves; they never activate .NET types.
    /// </summary>
    /// <returns>This node.</returns>
    /// <exception cref="InvalidOperationException">The node is an alias.</exception>
    [PowerForge.Fluent.FluentMutator]
    internal YamlNode SetTag(string? tag) {
        YamlEdit.SetTag(this, string.IsNullOrEmpty(tag) ? null : tag);
        return this;
    }

    /// <summary>
    /// Enumerates this node and every node below it, depth first in document order: for a mapping, each key and then its
    /// value. Aliases are returned as themselves and not followed. The walk keeps one small stack and allocates nothing
    /// per node.
    /// </summary>
    public YamlNodeWalk Descendants() => new YamlNodeWalk(this);

    /// <summary>
    /// Enumerates this node and its descendants of type <typeparamref name="TNode"/> in document order.
    /// Aliases are visited as nodes and are never followed. Unvisited branches can be skipped without
    /// creating their node objects when the loaded records show no match.
    /// </summary>
    public IEnumerable<TNode> Descendants<TNode>() where TNode : YamlNode {
        YamlRecordKind? kind = typeof(TNode) == typeof(YamlMapping) ? YamlRecordKind.Mapping
            : typeof(TNode) == typeof(YamlSequence) ? YamlRecordKind.Sequence
            : typeof(TNode) == typeof(YamlScalar) ? YamlRecordKind.Scalar
            : typeof(TNode) == typeof(YamlAlias) ? YamlRecordKind.Alias : null;
        var walk = Descendants().GetEnumerator();
        try {
            while (walk.MoveNext(kind)) {
                if (walk.Current is TNode match) yield return match;
            }
        } finally {
            walk.Dispose();
        }
    }

    /// <summary>
    /// Returns the node's YAML text: its source text for a loaded, unchanged node, otherwise the text saving would write
    /// for it on its own.
    /// </summary>
    public override string ToString() {
        if (HasSourceSpan && (_state & (YamlNodeState.Dirty | YamlNodeState.ContainsDirty | YamlNodeState.PropertiesDirty)) == 0) {
            return _part!._document._source.Substring(_start, _end - _start);
        }
        return YamlModelWriter.Render(this);
    }

    /// <summary>Creates a string scalar; its style is chosen from its context when it joins a document.</summary>
    public static implicit operator YamlNode(string? value) => new YamlScalar(value);

    /// <summary>Creates an integer scalar.</summary>
    public static implicit operator YamlNode(long value) => new YamlScalar(value);

    /// <summary>Creates a floating-point scalar.</summary>
    public static implicit operator YamlNode(double value) => new YamlScalar(value);

    /// <summary>Creates a boolean scalar.</summary>
    public static implicit operator YamlNode(bool value) => new YamlScalar(value);

    /// <summary>Formats " at line:column" for messages, or nothing for a node without a source position.</summary>
    internal string Where() => HasSourceSpan ? " at " + Start : string.Empty;

    private InvalidOperationException WrongKind(string expected) {
        YamlNode resolved = Resolved;
        string actual = resolved switch {
            YamlMapping => "a mapping",
            YamlSequence => "a sequence",
            _ => "a scalar"
        };
        string via = ReferenceEquals(resolved, this) ? string.Empty : " (through alias *" + ((YamlAlias)this).Name + ")";
        return new InvalidOperationException("Expected " + expected + " but the node" + Where() + " is " + actual + via + ".");
    }
}
