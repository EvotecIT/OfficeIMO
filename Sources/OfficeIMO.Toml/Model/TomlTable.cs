namespace OfficeIMO.Toml;

/// <summary>
/// A table: the document root, a <c>[table]</c>, an inline table, a table made by dotted keys, or one table of an array
/// of tables. Keys are unique and keep source order; new keys are appended.
/// </summary>
/// <remarks>
/// A table is one logical object even when TOML spreads it over the file: <c>[a]</c>, <c>[a.b]</c> and
/// <c>a.c = 1</c> lines all contribute to the same tree. Editing keeps that layout: new key/value pairs are written after
/// the table's last pair, and new sub-tables after the table's last section.
/// </remarks>
public sealed class TomlTable : TomlNode, IReadOnlyCollection<KeyValuePair<string, TomlNode>> {
    private const int LinearLookupLimit = 8;

    internal TomlTableKind _tableKind;
    /// <summary>The entries in order; each node holds its own key.</summary>
    internal TomlNode[] _nodes = Array.Empty<TomlNode>();
    internal int _count;
    /// <summary>
    /// An open-addressed hash index of a table past <see cref="LinearLookupLimit"/>, built on first use: each slot holds an
    /// entry's position plus one, or 0. The keys stay in the nodes, and its length is a power of two.
    /// </summary>
    private int[]? _index;
    /// <summary>Loaded entries removed by editing, kept so saving can delete their text.</summary>
    internal List<TomlNode>? _removed => _document.RemovedFrom(this);
    /// <summary>The index of the table's header in <see cref="TomlDocument._headers"/>, or -1.</summary>
    internal int _section = -1;

    internal TomlTable(TomlDocument document, TomlTableKind kind) : base(document) {
        _tableKind = kind;
    }

    /// <inheritdoc />
    public override TomlNodeKind Kind => TomlNodeKind.Table;

    /// <summary>Gets how the table is defined in the source.</summary>
    public TomlTableKind TableKind => _tableKind;

    /// <summary>Gets the number of keys.</summary>
    public int Count => _count;

    /// <summary>Gets the keys in order.</summary>
    public IEnumerable<string> Keys {
        get {
            for (int i = 0; i < _count; i++) yield return _nodes[i]._key!;
        }
    }

    /// <summary>Gets the node stored under a key.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="key"/> is null.</exception>
    /// <exception cref="KeyNotFoundException">The table has no such key.</exception>
    public TomlNode this[string key] {
        get {
            if (TryGetValue(key, out TomlNode? node)) return node!;
            throw new KeyNotFoundException("The table has no key '" + key + "'.");
        }
    }

    /// <summary>Gets the node stored under a key.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="key"/> is null.</exception>
    public bool TryGetValue(string key, out TomlNode? node) {
        if (key is null) throw new ArgumentNullException(nameof(key));
        int index = IndexOf(key);
        node = index >= 0 ? _nodes[index] : null;
        return index >= 0;
    }

    /// <summary>Returns whether the table has a key.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="key"/> is null.</exception>
    public bool ContainsKey(string key) => TryGetValue(key, out _);

    /// <summary>
    /// Adds a key with a value and returns the new node: a <see cref="TomlValue"/>, or a <see cref="TomlArray"/> or
    /// inline <see cref="TomlTable"/> for sequences and dictionaries. New strings follow the quoting of their siblings.
    /// </summary>
    /// <param name="key">The key. Any string is allowed; keys that are not bare are written quoted.</param>
    /// <param name="value">A string, number, boolean or date-time (see <c>TomlValue.Value(value)</c>), a sequence for
    /// an array, or a dictionary with string keys for an inline table.</param>
    /// <exception cref="ArgumentNullException"><paramref name="key"/> or <paramref name="value"/> is null.</exception>
    /// <exception cref="ArgumentException">The key exists, or <paramref name="value"/> is not representable in TOML.</exception>
    public TomlNode Add(string key, object value) {
        RequireNewKey(key);
        TomlNode node = TomlValueConverter.CreateNode(_document, value, nameof(value), TomlEditing.PreferredStringStyle(this));
        Append(key, node);
        return node;
    }

    /// <summary>
    /// Sets a key's value and returns the node now stored there. An existing value is updated in place with
    /// <c>TomlValue.Value(value)</c>, keeping its spelling when equal and its style when possible; a missing key is
    /// added as with <see cref="Add"/>; an existing table or array is replaced.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="key"/> or <paramref name="value"/> is null.</exception>
    /// <exception cref="ArgumentException"><paramref name="value"/> is not representable in TOML.</exception>
    public TomlNode Set(string key, object value) {
        if (key is null) throw new ArgumentNullException(nameof(key));
        int index = IndexOf(key);
        if (index < 0) return Add(key, value);
        TomlNode current = _nodes[index];
        if (current is TomlValue scalar && TomlValueConverter.IsScalar(value)) return scalar.SetValue(value);
        TomlNode node = TomlValueConverter.CreateNode(_document, value, nameof(value), TomlEditing.PreferredStringStyle(this));
        PutNode(key, node);
        return node;
    }

    /// <summary>
    /// Stores a new node under a key: added when the key is missing, written at the old value's position when both are
    /// written as <c>key = value</c>, otherwise removed and appended so the editing layer places it.
    /// </summary>
    internal void PutNode(string key, TomlNode node) {
        int index = IndexOf(key);
        if (index < 0) {
            Append(key, node);
            return;
        }
        TomlNode current = _nodes[index];
        bool inlineValue = node is TomlValue || node is TomlArray || (node is TomlTable table && table._tableKind == TomlTableKind.Inline);
        if (current.IsKeyValue && inlineValue) {
            // Written at the old value's position on the same line.
            TomlEditing.Adopt(current, node);
            node._parent = this;
            node._key = key;
            _nodes[index] = node;
            TomlEditing.MarkChanged(this);
            return;
        }
        RemoveAt(index);
        Append(key, node);
    }

    /// <summary>
    /// Adds an empty table and returns it. Under a document table it is written as a <c>[header]</c> section after this
    /// table's last section; inside an inline table it is an inline table.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="key"/> is null.</exception>
    /// <exception cref="ArgumentException">The key exists.</exception>
    public TomlTable AddTable(string key) {
        RequireNewKey(key);
        var table = new TomlTable(_document, IsInlineScope() ? TomlTableKind.Inline : TomlTableKind.Header);
        Append(key, table);
        return table;
    }

    /// <summary>Adds an empty inline table (<c>key = { }</c>) and returns it.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="key"/> is null.</exception>
    /// <exception cref="ArgumentException">The key exists.</exception>
    public TomlTable AddInlineTable(string key) {
        RequireNewKey(key);
        var table = new TomlTable(_document, TomlTableKind.Inline);
        Append(key, table);
        return table;
    }

    /// <summary>Adds an empty array (<c>key = []</c>) and returns it.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="key"/> is null.</exception>
    /// <exception cref="ArgumentException">The key exists.</exception>
    public TomlArray AddArray(string key) {
        RequireNewKey(key);
        var array = new TomlArray(_document);
        Append(key, array);
        return array;
    }

    /// <summary>
    /// Adds an empty array of tables and returns it; add its tables with <see cref="TomlTableArray.AddTable"/>. Each table
    /// is written as a <c>[[key]]</c> section. An array of tables with no tables has no text and is not written.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="key"/> is null.</exception>
    /// <exception cref="ArgumentException">The key exists.</exception>
    /// <exception cref="InvalidOperationException">This table is inside an inline table or array, where <c>[[ ]]</c> headers cannot appear.</exception>
    public TomlTableArray AddTableArray(string key) {
        RequireNewKey(key);
        if (IsInlineScope()) throw new InvalidOperationException("An array of tables cannot be added inside an inline table; add an array of inline tables instead.");
        var array = new TomlTableArray(_document);
        Append(key, array);
        return array;
    }

    /// <summary>
    /// Removes a key and returns whether it existed. On save its text is deleted: the key/value line with the comment
    /// lines directly above it, or a table's header sections with all their contents.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="key"/> is null.</exception>
    public bool Remove(string key) {
        if (key is null) throw new ArgumentNullException(nameof(key));
        int index = IndexOf(key);
        if (index < 0) return false;
        RemoveAt(index);
        // A table made only by dotted keys or by deeper headers has no text of its own, so once empty it would vanish
        // on save; remove it here too, so the model matches what reloading the saved text gives.
        if (_count == 0 && _tableKind is TomlTableKind.Dotted or TomlTableKind.Implicit && _parent is TomlTable parent && (_state & TomlNodeState.Detached) == 0) {
            parent.Remove(_key!);
        }
        return true;
    }

    /// <summary>
    /// Renames a key, keeping its value, its place among the keys and its comments. Saving rewrites the key wherever the
    /// source spells it: its own key/value pair or header, and the headers and dotted keys of everything below it. The
    /// new key is written bare when TOML allows it, otherwise quoted.
    /// </summary>
    /// <returns>The node stored under the key.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="key"/> or <paramref name="newKey"/> is null.</exception>
    /// <exception cref="KeyNotFoundException">The table has no key <paramref name="key"/>.</exception>
    /// <exception cref="ArgumentException">The table already has a key <paramref name="newKey"/>.</exception>
    public TomlNode RenameKey(string key, string newKey) {
        if (key is null) throw new ArgumentNullException(nameof(key));
        if (newKey is null) throw new ArgumentNullException(nameof(newKey));
        int index = IndexOf(key);
        if (index < 0) throw new KeyNotFoundException("The table has no key '" + key + "'.");
        TomlNode node = _nodes[index];
        if (string.Equals(key, newKey, StringComparison.Ordinal)) return node;
        if (IndexOf(newKey) >= 0) throw new ArgumentException("The table already has the key '" + newKey + "'.", nameof(newKey));
        node._key = newKey;
        _index = null;
        if ((node._state & TomlNodeState.KeyRenamed) == 0) {
            node._state |= TomlNodeState.KeyRenamed;
            if (node.IsLoaded) (_document._renamedKeys ??= new List<TomlNode>()).Add(node);
        }
        TomlEditing.MarkChanged(this);
        return node;
    }

    /// <summary>Returns an enumerator over the keys and nodes in order.</summary>
    public Enumerator GetEnumerator() => new Enumerator(this);

    IEnumerator<KeyValuePair<string, TomlNode>> IEnumerable<KeyValuePair<string, TomlNode>>.GetEnumerator() => GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    /// <summary>Enumerates the keys and nodes of a table in order without allocating.</summary>
    public struct Enumerator : IEnumerator<KeyValuePair<string, TomlNode>> {
        private readonly TomlTable _table;
        private int _index;

        internal Enumerator(TomlTable table) {
            _table = table;
            _index = -1;
        }

        /// <inheritdoc />
        public KeyValuePair<string, TomlNode> Current {
            get {
                TomlNode node = _table._nodes[_index];
                return new KeyValuePair<string, TomlNode>(node._key!, node);
            }
        }

        object IEnumerator.Current => Current;

        /// <inheritdoc />
        public bool MoveNext() => ++_index < _table._count;

        /// <inheritdoc />
        public void Reset() => _index = -1;

        /// <inheritdoc />
        public void Dispose() {
        }
    }

    /// <summary>Returns whether new tables under this one must be inline: it is inline or inside an inline table or array.</summary>
    internal bool IsInlineScope() => _tableKind == TomlTableKind.Inline || InInlineContext();

    internal int IndexOf(string key) {
        if (_count <= LinearLookupLimit) {
            for (int i = 0; i < _count; i++) {
                if (string.Equals(_nodes[i]._key, key, StringComparison.Ordinal)) return i;
            }
            return -1;
        }
        int[] index = _index ??= BuildIndex(_count);
        return index[FindSlot(index, key)] - 1;
    }

    // While loading a wide table, check uniqueness and record the slot with a single hash probe.
    internal bool TryAddEntry(string key, TomlNode node) {
        if (_count <= LinearLookupLimit) {
            if (IndexOf(key) >= 0) return false;
            AppendNode(key, node);
            return true;
        }
        int[] index = _index ??= BuildIndex(_count);
        int slot = FindSlot(index, key);
        if (index[slot] != 0) return false;
        AppendNode(key, node);
        Record(index, slot);
        return true;
    }

    /// <summary>Returns the slot that holds a key's entry, or the empty slot where it belongs.</summary>
    private int FindSlot(int[] index, string key) {
        int mask = index.Length - 1;
        // string.GetHashCode is randomized per process on .NET, so crafted keys cannot collide on purpose there.
        int hash = key.GetHashCode();
        int slot = (hash ^ (hash >> 16)) & mask;
        while (index[slot] != 0 && !string.Equals(_nodes[index[slot] - 1]._key, key, StringComparison.Ordinal)) slot = (slot + 1) & mask;
        return slot;
    }

    /// <summary>Records the last entry in its slot, moving to a larger index before three quarters of the slots are taken.</summary>
    private void Record(int[] index, int slot) {
        if (_count > index.Length / 4 * 3) _index = BuildIndex(_count);
        else index[slot] = _count;
    }

    private int[] BuildIndex(int count) {
        int length = 32;
        while (count > length / 8 * 5) length *= 2;
        var index = new int[length];
        for (int i = 0; i < count; i++) index[FindSlot(index, _nodes[i]._key!)] = i + 1;
        return index;
    }

    private void RequireNewKey(string key) {
        if (key is null) throw new ArgumentNullException(nameof(key));
        if (IndexOf(key) >= 0) throw new ArgumentException("The table already has the key '" + key + "'.", nameof(key));
    }

    private void Append(string key, TomlNode node) {
        AddEntry(key, node);
        TomlEditing.MarkChanged(this);
    }

    private void RemoveAt(int index) {
        TomlNode node = _nodes[index];
        Array.Copy(_nodes, index + 1, _nodes, index, _count - index - 1);
        _count--;
        _nodes[_count] = null!;
        _index = null;
        TomlEditing.Detach(this, node);
        TomlEditing.MarkChanged(this);
    }

    /// <summary>Adds an entry without change tracking; the builder and editing both use it.</summary>
    internal void AddEntry(string key, TomlNode node) {
        AppendNode(key, node);
        if (_index is { } index) Record(index, FindSlot(index, key));
    }

    private void AppendNode(string key, TomlNode node) {
        if (_count == _nodes.Length) Array.Resize(ref _nodes, Math.Max(4, _count * 2));
        _nodes[_count] = node;
        _count++;
        node._parent = this;
        node._key = key;
    }
}
