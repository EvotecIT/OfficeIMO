using System.Collections;

namespace OfficeIMO.Yaml;

/// <summary>One key and value of a <see cref="YamlMapping"/>. Keys are nodes, so complex keys are representable.</summary>
public readonly struct YamlMappingEntry {
    internal YamlMappingEntry(YamlNode key, YamlNode value) {
        Key = key;
        Value = value;
    }

    /// <summary>Gets the key node.</summary>
    public YamlNode Key { get; }

    /// <summary>Gets the value node; an omitted value is an empty plain scalar.</summary>
    public YamlNode Value { get; }
}

/// <summary>
/// A mapping node: block (<c>key: value</c>) or flow (<c>{a: 1}</c>). Entries keep source order, including equal keys
/// a lenient <see cref="YamlDuplicateKeyPolicy"/> admitted.
/// </summary>
/// <example>
/// <code>
/// YamlMapping spec = document.Select("spec")!.AsMapping();
/// spec["replicas"] = 3;                                // only the value's text changes
/// spec.Add("paused", false).TrailingComment("rollout hold");
/// spec.Remove("progressDeadlineSeconds");             // its comments and line go with it
/// </code>
/// </example>
/// <remarks>
/// String-key lookups (the indexer, <see cref="TryGetValue"/>, <see cref="ContainsKey"/> and paths) are the mapping's
/// typed view. They match scalar keys, including keys reached through an alias, by decoded text, so <c>"a"</c> and
/// <c>a</c> are the same key, and they are O(1) after the first lookup builds an index. Under the YAML 1.1 schema, and
/// under the core schema unless the load is strict, they also see the entries of <c>&lt;&lt;</c> merge keys: the mapping's own keys win, then merged mappings in order.
/// Enumeration and <see cref="Count"/> show the tree as written; merges are never flattened into it.
/// </remarks>
public sealed class YamlMapping : YamlNode, IReadOnlyList<YamlMappingEntry> {
    /// <summary>Mappings up to this size are searched linearly instead of through a hash index.</summary>
    private const int LinearLookupLimit = 8;

    /// <summary>
    /// An indexed prefix of the entries, null until first access. While <see cref="_slots"/> is set, an entry
    /// whose objects were not created yet is empty and its key record is the one <see cref="YamlNodeTable.KeyRecord"/> gives.
    /// </summary>
    internal YamlMappingEntry[]? _entries = Array.Empty<YamlMappingEntry>();
    /// <summary>
    /// The key record of each entry while some entries have no objects yet, or <see cref="YamlNodeTable.Unindexed"/> for a
    /// small mapping, whose records are found by walking them; null once all entries have objects.
    /// </summary>
    internal int[]? _slots;
    internal int _count;
    private YamlKeyIndex? _keyIndex;

    internal override YamlDocumentPart? _part { get; set; }
    internal override YamlNodeProperties? _properties { get; set; }

    internal YamlMapping(YamlDocumentPart part, YamlNode? parent, YamlStyle style, int start, int end, int contentStart, int count) : base(part, parent, style, start, end) {
        _part = part;
        _contentStart = contentStart;
        _count = count;
        _entries = count == 0 ? Array.Empty<YamlMappingEntry>() : null;
    }

    /// <summary>The document's node table; a disposed document has returned it, and reaching nodes not created before fails.</summary>
    private YamlNodeTable Table {
        get {
            YamlNodeTable table = _part!._document._table!;
            table.ThrowIfReleased();
            return table;
        }
    }

    /// <summary>The entries with their objects, creating the objects of every entry that has none yet.</summary>
    internal YamlMappingEntry[] Entries {
        get {
            YamlMappingEntry[] entries = Slots;
            if (Volatile.Read(ref _slots) is not null) Table.LoadEntries(this);
            return entries;
        }
    }

    /// <summary>The entry array, whose entries may still have no objects (see <see cref="IsLoaded"/>).</summary>
    internal YamlMappingEntry[] Slots => SlotsFor(_count - 1);

    private YamlMappingEntry[] SlotsFor(int index) {
        YamlMappingEntry[]? entries = Volatile.Read(ref _entries);
        return entries is not null && index < entries.Length ? entries : Table.CreateSlots(this, index);
    }

    /// <summary>The entry at a position, creating the objects of that entry only.</summary>
    internal YamlMappingEntry EntryAt(int index) {
        YamlMappingEntry entry = SlotsFor(index)[index];
        return entry.Key is not null && entry.Value is not null ? entry : Table.LoadEntry(this, index);
    }

    /// <summary>Whether the entry at a position has its objects; entries without them are untouched source.</summary>
    internal bool IsLoaded(int index) {
        YamlMappingEntry[] entries = SlotsFor(index);
        return Volatile.Read(ref _slots) is null || (entries[index].Key is not null && entries[index].Value is not null);
    }

    // A concurrent full traversal can publish all entries and clear the slots.
    // Keep the observed array alive or use the now materialized entry.
    private bool TryGetKeyRecord(int index, out int record) {
        if (!IsLoaded(index) && Volatile.Read(ref _slots) is { } slots) {
            record = Table.KeyRecord(this, slots, index);
            return true;
        }
        record = -1;
        return false;
    }

    /// <summary>Where the entry's key starts in the source, or -1 for a key created by editing; reads no objects.</summary>
    internal int KeyStart(int index) {
        if (TryGetKeyRecord(index, out int record)) return Table.Records[record].Start;
        YamlNode key = EntryAt(index).Key;
        return key._start >= 0 && key._part is not null ? key._start : -1;
    }

    /// <summary>Where the entry's value ends in the source; reads no objects for an entry that has none.</summary>
    internal int ValueEnd(int index) => TryGetKeyRecord(index, out int record) ? Table.Records[Table.Next(record)].End : EntryAt(index).Value._end;

    /// <summary>
    /// Returns the text a string lookup matches for an entry's key, or false for a collection key. An entry without
    /// objects is read from the node table unless its key is an alias, whose anchored node an edit may have changed.
    /// </summary>
    private bool TryGetKeyText(int index, out ReadOnlySpan<char> text) {
        if (TryGetKeyRecord(index, out int record)) {
            YamlNodeTable table = Table;
            if (table.Records[record].Kind != YamlRecordKind.Alias) return table.TryGetKeyText(record, out text);
        }
        if (EntryAt(index).Key.Resolved is YamlScalar scalar) {
            text = scalar.ValueSpan;
            return true;
        }
        text = default;
        return false;
    }

    internal bool IsMergeKeyAt(int index) {
        if (TryGetKeyRecord(index, out int record)) return Table.IsMergeKey(record, _part!.MergeKeys);
        return EntryAt(index).Key is YamlScalar key && key.IsMergeKey();
    }

    private bool IsAliasKeyAt(int index) =>
        TryGetKeyRecord(index, out int record) ? Table.Records[record].Kind == YamlRecordKind.Alias : EntryAt(index).Key is YamlAlias;

    /// <summary>The key lookup index, built when there is none or an edit behind an aliased key outdated it.</summary>
    private YamlKeyIndex KeyIndex() {
        YamlKeyIndex? index = _keyIndex;
        if (index is null || !index.IsCurrent) _keyIndex = index = YamlKeyIndex.Build(this);
        return index;
    }

    /// <summary>
    /// Counts edits to scalars that aliases may refer to. The mappings with such aliases as keys are not known from the
    /// scalar and may belong to no document, so their indexes compare this count instead.
    /// </summary>
    private static int _anchoredEdits;

    internal static void NoteAnchoredEdit() => Interlocked.Increment(ref _anchoredEdits);

    private bool IsCollectionKeyAt(int index) {
        if (TryGetKeyRecord(index, out int record)) {
            YamlNodeTable table = Table;
            if (table.Records[record].Kind != YamlRecordKind.Alias) return table.Records[record].Kind != YamlRecordKind.Scalar;
        }
        return EntryAt(index).Key.Resolved is not YamlScalar;
    }

    /// <summary>Creates an empty block mapping. Inside a flow collection it is written as flow.</summary>
    public YamlMapping() : base(YamlStyle.Block) {
    }

    /// <summary>Creates an empty mapping with a style: <see cref="YamlStyle.Block"/> or <see cref="YamlStyle.Flow"/> (<c>{a: 1}</c>).</summary>
    /// <exception cref="ArgumentOutOfRangeException"><paramref name="style"/> is not a collection style.</exception>
    public YamlMapping(YamlStyle style) : base(YamlEdit.CheckCollectionStyle(style)) {
    }

    /// <summary>Gets the number of entries as written, without merged entries.</summary>
    public int Count => _count;

    /// <summary>Gets the entry at a zero-based position in source order.</summary>
    /// <exception cref="ArgumentOutOfRangeException"><paramref name="index"/> is outside the mapping.</exception>
    public YamlMappingEntry this[int index] {
        get {
            if ((uint)index >= (uint)_count) throw new ArgumentOutOfRangeException(nameof(index), index, "The index is outside the mapping.");
            return EntryAt(index);
        }
    }

    /// <summary>
    /// Gets the value of the key with the given text, or sets it as <see cref="Set"/> does. Aliases are returned as
    /// <see cref="YamlAlias"/> nodes.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="key"/> is null.</exception>
    /// <exception cref="KeyNotFoundException">Getting: no key has the text, including merged keys.</exception>
    public YamlNode this[string key] {
        get {
            if (TryGetValue(key, out YamlNode? value)) return value!;
            throw new KeyNotFoundException("The mapping" + Where() + " has no key '" + key + "'.");
        }
        set => Set(key, value);
    }

    /// <summary>
    /// Sets the value of a key, adding the entry at the end when the mapping has no such key of its own. A key that only
    /// a <c>&lt;&lt;</c> merge provides gets an entry of its own, which overrides the merged one; merged mappings are never
    /// edited. A scalar set over a scalar updates it in place, keeping its anchor, tag, comments and, for an equal value,
    /// its text; other values replace the node.
    /// </summary>
    /// <param name="key">The key text.</param>
    /// <param name="value">The value; <see langword="null"/> sets a null scalar. Strings, numbers and booleans convert implicitly.</param>
    /// <returns>The node now at the key.</returns>
    /// <exception cref="InvalidOperationException"><paramref name="value"/> already belongs to a collection.</exception>
    public YamlNode Set(string key, YamlNode? value) {
        if (key is null) throw new ArgumentNullException(nameof(key));
        int index = IndexOf(key);
        if (index < 0) return Insert(_count, key, value);
        return YamlEdit.ReplaceValue(this, index, value ?? new YamlScalar((string?)null));
    }

    /// <summary>Adds an entry at the end.</summary>
    /// <returns>The value node, now in the mapping.</returns>
    /// <exception cref="ArgumentException">The mapping already has the key.</exception>
    /// <exception cref="InvalidOperationException"><paramref name="value"/> already belongs to a collection.</exception>
    public YamlNode Add(string key, YamlNode? value) => Insert(_count, key, value);

    /// <summary>Adds an entry with a key node at the end, for keys with a chosen style, a tag, or a collection as key.</summary>
    /// <returns>The value node, now in the mapping.</returns>
    public YamlNode Add(YamlNode key, YamlNode? value) => Insert(_count, key, value);

    /// <summary>
    /// Inserts an entry before the entry at <paramref name="index"/>, or at the end when it equals <see cref="Count"/>.
    /// The new entry takes the indentation, layout and quoting of its neighbors.
    /// </summary>
    /// <returns>The value node, now in the mapping.</returns>
    /// <exception cref="ArgumentOutOfRangeException"><paramref name="index"/> is outside 0..<see cref="Count"/>.</exception>
    /// <exception cref="ArgumentException">The mapping already has the key.</exception>
    public YamlNode Insert(int index, string key, YamlNode? value) {
        if (key is null) throw new ArgumentNullException(nameof(key));
        return Insert(index, new YamlScalar(key), value);
    }

    /// <summary>Inserts an entry with a key node; see <see cref="Insert(int, string, YamlNode?)"/>.</summary>
    /// <returns>The value node, now in the mapping.</returns>
    public YamlNode Insert(int index, YamlNode key, YamlNode? value) {
        if (key is null) throw new ArgumentNullException(nameof(key));
        if ((uint)index > (uint)_count) throw new ArgumentOutOfRangeException(nameof(index), index, "The index is outside the mapping.");
        return YamlEdit.InsertEntry(this, index, key, value ?? new YamlScalar((string?)null));
    }

    /// <summary>
    /// Removes the entry with the given key text, together with the comment lines above it, its line and its trailing
    /// comment. Neighbors keep their comments and blank lines. Merged keys are never removed from their source.
    /// </summary>
    /// <returns>Whether the mapping had the key.</returns>
    /// <exception cref="InvalidOperationException">Aliases elsewhere refer to an anchor inside the entry.</exception>
    public bool Remove(string key) {
        int index = IndexOf(key ?? throw new ArgumentNullException(nameof(key)));
        if (index < 0) return false;
        RemoveAt(index);
        return true;
    }

    /// <summary>Removes the entry at a position; see <see cref="Remove(string)"/>.</summary>
    /// <exception cref="ArgumentOutOfRangeException"><paramref name="index"/> is outside the mapping.</exception>
    public void RemoveAt(int index) {
        if ((uint)index >= (uint)_count) throw new ArgumentOutOfRangeException(nameof(index), index, "The index is outside the mapping.");
        YamlEdit.RemoveChild(this, index);
    }

    /// <summary>
    /// Renames a key, keeping its entry's position, value and comments. The key keeps its quoting when that can represent
    /// the new text.
    /// </summary>
    /// <returns>The key node.</returns>
    /// <exception cref="KeyNotFoundException">The mapping has no key <paramref name="key"/> of its own.</exception>
    /// <exception cref="ArgumentException">The mapping already has a key <paramref name="newKey"/>.</exception>
    public YamlScalar RenameKey(string key, string newKey) {
        if (key is null) throw new ArgumentNullException(nameof(key));
        if (newKey is null) throw new ArgumentNullException(nameof(newKey));
        int index = IndexOf(key);
        if (index < 0) throw new KeyNotFoundException("The mapping" + Where() + " has no key '" + key + "' of its own.");
        YamlNode renamed = EntryAt(index).Key;
        if (renamed.Resolved is not YamlScalar scalar || renamed is YamlAlias) {
            throw new InvalidOperationException("Only a scalar key can be renamed.");
        }
        if (key == newKey) return scalar;
        if (IndexOf(newKey) >= 0) throw new ArgumentException("The mapping already has the key '" + newKey + "'.", nameof(newKey));
        scalar.SetValue(newKey);
        return scalar;
    }

    /// <summary>
    /// Deep-merges an overlay mapping into this one with the rules of <see cref="YamlDocument.Merge"/>, for a subtree
    /// such as the result of <see cref="YamlNode.Select"/>. The overlay can come from another document or be a new mapping.
    /// Reported paths start at this document's root.
    /// </summary>
    /// <returns>The added, replaced and removed paths and the findings of the merge.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="overlay"/> is null.</exception>
    /// <exception cref="ArgumentException"><paramref name="overlay"/> is this mapping, or is inside or around it.</exception>
    public OfficeEditReport Merge(YamlMapping overlay, YamlMergeOptions? options = null) => YamlMerge.Merge(this, overlay, options);

    /// <summary>Returns the position of the mapping's own entry with the key text, or -1. Merged keys are not counted.</summary>
    public int IndexOf(string key) {
        if (key is null) throw new ArgumentNullException(nameof(key));
        return KeyIndex().Find(this, key);
    }

    /// <summary>
    /// Records each child's position from <paramref name="from"/> on, so lookups of a node's entry take constant time.
    /// Entries without objects get theirs when the objects are created.
    /// </summary>
    internal void Renumber(int from) {
        YamlMappingEntry[] entries = _entries!;
        for (int i = from; i < _count; i++) {
            if (entries[i].Key is null) continue;
            entries[i].Key._index = i;
            entries[i].Value._index = i;
        }
    }

    /// <summary>Drops the key lookup index after keys change.</summary>
    internal void ResetIndex() => _keyIndex = null;

    /// <summary>Updates the key lookup index after an entry was inserted at a position.</summary>
    internal void IndexInserted(int index) {
        if (index != _count - 1 || _keyIndex?.TryAppend(this) != true) _keyIndex = null;
    }

    /// <summary>Gets the value of the key with the given text, looking through merge keys where they apply (see the remarks).</summary>
    /// <exception cref="ArgumentNullException"><paramref name="key"/> is null.</exception>
    public bool TryGetValue(string key, out YamlNode? value) {
        if (key is null) throw new ArgumentNullException(nameof(key));
        return TryGetValueCore(key, out value);
    }

    /// <summary>Returns whether a key has the given text, including merged keys where they apply.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="key"/> is null.</exception>
    public bool ContainsKey(string key) => TryGetValue(key, out _);

    /// <summary>Returns an enumerator over the entries as written that does not allocate.</summary>
    public Enumerator GetEnumerator() => new Enumerator(this);

    IEnumerator<YamlMappingEntry> IEnumerable<YamlMappingEntry>.GetEnumerator() => GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    private bool TryGetValueCore(string key, out YamlNode? value) {
        YamlKeyIndex index = KeyIndex();
        int found = index.Find(this, key);
        if (found >= 0) {
            value = EntryAt(found).Value;
            return true;
        }
        if (index.Merges.Length > 0) return TryGetMergedValue(key, index.Merges, out value);
        value = null;
        return false;
    }

    /// <summary>Searches merge sources in depth-first precedence order, visiting each mapping at most once.</summary>
    private bool TryGetMergedValue(string key, int[] merges, out YamlNode? value) {
        var visited = new HashSet<YamlMapping> { this };
        var pending = new Stack<YamlMapping>();
        PushMergeSources(merges, pending);
        while (pending.Count > 0) {
            YamlMapping mapping = pending.Pop();
            if (!visited.Add(mapping)) continue;

            YamlKeyIndex index = mapping.KeyIndex();
            int found = index.Find(mapping, key);
            if (found >= 0) {
                value = mapping.EntryAt(found).Value;
                return true;
            }
            mapping.PushMergeSources(index.Merges, pending);
        }
        value = null;
        return false;
    }

    private void PushMergeSources(int[] merges, Stack<YamlMapping> pending) {
        // Push sources in reverse order so earlier merge entries and sequence items are searched first.
        for (int m = merges.Length - 1; m >= 0; m--) {
            YamlNode source = EntryAt(merges[m]).Value.Resolved;
            if (source is YamlMapping merged) {
                pending.Push(merged);
            } else if (source is YamlSequence list) {
                for (int s = list._count - 1; s >= 0; s--) {
                    if (list.ItemAt(s).Resolved is YamlMapping item) pending.Push(item);
                }
            }
        }
    }

    /// <summary>
    /// Returns the position of the own entry whose collection key (<c>[a, b]: x</c>, <c>{a: 1}: x</c>) has the given YAML
    /// text, the form <see cref="YamlNode.ToString"/> and <c>OfficeIMO.Reader.Yaml</c> paths use, or -1. Paths fall back to
    /// it when no scalar key has the text; equal collection keys follow the duplicate-key policy.
    /// </summary>
    internal int IndexOfCollectionKey(string text) {
        YamlKeyIndex index = KeyIndex();
        if (!index.HasCollectionKeys) return -1;
        bool first = Document?.DuplicateKeys == YamlDuplicateKeyPolicy.FirstWins;
        int found = -1;
        for (int i = 0; i < _count; i++) {
            if (!IsCollectionKeyAt(i) || !string.Equals(EntryAt(i).Key.Resolved.ToString(), text, StringComparison.Ordinal)) continue;
            found = i;
            if (first) break;
        }
        return found;
    }

    /// <summary>Returns the decoded text a string lookup matches for a key, or null for collection keys.</summary>
    internal static string? KeyText(YamlNode key) => key.Resolved is YamlScalar scalar ? scalar.Value : null;

    /// <summary>Finds the entry holding a node; entries without objects cannot hold it and are not created.</summary>
    internal int IndexOfNode(YamlNode node, out bool isKey) {
        YamlMappingEntry[] entries = Volatile.Read(ref _entries) ?? Array.Empty<YamlMappingEntry>();
        int count = Math.Min(entries.Length, _count);
        int known = node._index;
        if ((uint)known < (uint)count) {
            if (ReferenceEquals(entries[known].Key, node)) { isKey = true; return known; }
            if (ReferenceEquals(entries[known].Value, node)) { isKey = false; return known; }
        }
        for (int i = 0; i < count; i++) {
            if (ReferenceEquals(entries[i].Key, node)) { isKey = true; return i; }
            if (ReferenceEquals(entries[i].Value, node)) { isKey = false; return i; }
        }
        isKey = false;
        return -1;
    }

    /// <summary>
    /// The lazily built lookup state of one mapping: a hash index over the key texts for large mappings, and the merge
    /// entries. The index reads key texts as spans, from the source for entries without objects, so building it creates
    /// no node objects and no strings.
    /// </summary>
    private sealed class YamlKeyIndex {
        private static readonly YamlKeyIndex Empty = new YamlKeyIndex(null, null, null, Array.Empty<int>(), hasCollectionKeys: false, aliasKeys: false, anchoredEdits: 0);

        private readonly int[]? _buckets;
        private int[]? _next;
        private int[]? _hashes;
        private bool _aliasKeys;
        private int _anchoredEditsSeen;

        private YamlKeyIndex(int[]? buckets, int[]? next, int[]? hashes, int[] merges, bool hasCollectionKeys, bool aliasKeys, int anchoredEdits) {
            _buckets = buckets;
            _next = next;
            _hashes = hashes;
            _aliasKeys = aliasKeys;
            _anchoredEditsSeen = anchoredEdits;
            Merges = merges;
            HasCollectionKeys = hasCollectionKeys;
        }

        /// <summary>Whether the indexed texts still hold: a key's own changes drop the index, an anchored scalar's cannot.</summary>
        public bool IsCurrent => !_aliasKeys || _anchoredEditsSeen == Volatile.Read(ref _anchoredEdits);

        public int[] Merges { get; }

        /// <summary>Whether a key is a mapping or sequence, which only <see cref="IndexOfCollectionKey"/> can find.</summary>
        public bool HasCollectionKeys { get; }

        /// <summary>Returns the position of the entry whose key has the text, choosing among equal keys by the duplicate-key policy.</summary>
        public int Find(YamlMapping mapping, string key) {
            bool last = mapping.Document?.DuplicateKeys == YamlDuplicateKeyPolicy.LastWins;
            int found = -1;
            if (_buckets is null) {
                for (int i = 0; i < mapping._count; i++) {
                    if (!mapping.TryGetKeyText(i, out ReadOnlySpan<char> text) || !text.SequenceEqual(key.AsSpan())) continue;
                    if (!last) return i;
                    found = i;
                }
                return found;
            }
            int hash = YamlNodeTable.HashText(key.AsSpan());
            // Chains list later entries first.
            for (int i = _buckets[hash & (_buckets.Length - 1)] - 1; i >= 0; i = _next![i] - 1) {
                if (_hashes![i] != hash || !mapping.TryGetKeyText(i, out ReadOnlySpan<char> text) || !text.SequenceEqual(key.AsSpan())) continue;
                if (last) return i;
                found = i;
            }
            return found;
        }

        /// <summary>
        /// Adds the entry just appended to the mapping, so filling a mapping does not rebuild the index for each key.
        /// Returns false when the index has to be built again.
        /// </summary>
        public bool TryAppend(YamlMapping mapping) {
            int added = mapping._count - 1;
            if (_buckets is null || !IsCurrent || mapping._count > _buckets.Length || mapping.IsMergeKeyAt(added) || mapping.IsCollectionKeyAt(added)
                || !mapping.TryGetKeyText(added, out ReadOnlySpan<char> text)) return false;
            if (added >= _next!.Length) {
                Array.Resize(ref _next, _buckets.Length);
                Array.Resize(ref _hashes, _buckets.Length);
            }
            if (!_aliasKeys && mapping.IsAliasKeyAt(added)) {
                _aliasKeys = true;
                _anchoredEditsSeen = Volatile.Read(ref _anchoredEdits);
            }
            int hash = YamlNodeTable.HashText(text);
            int bucket = hash & (_buckets.Length - 1);
            _hashes![added] = hash;
            _next[added] = _buckets[bucket];
            _buckets[bucket] = added + 1;
            return true;
        }

        public static YamlKeyIndex Build(YamlMapping mapping) {
            // The index examines every key, so allocate the full slot array once.
            _ = mapping.Slots;
            int anchoredEdits = Volatile.Read(ref _anchoredEdits);
            int count = mapping._count;
            int merges = 0;
            bool collectionKeys = false;
            bool aliasKeys = false;
            for (int i = 0; i < count; i++) {
                if (mapping.IsMergeKeyAt(i)) merges++;
                else if (mapping.IsCollectionKeyAt(i)) collectionKeys = true;
                else if (mapping.IsAliasKeyAt(i)) aliasKeys = true;
            }
            int[]? buckets = null, next = null, hashes = null;
            if (count > LinearLookupLimit) {
                int size = 16;
                while (size < count * 2) size <<= 1;
                buckets = new int[size];
                next = new int[count];
                hashes = new int[count];
                for (int i = 0; i < count; i++) {
                    if (!mapping.TryGetKeyText(i, out ReadOnlySpan<char> text)) continue;
                    int hash = YamlNodeTable.HashText(text);
                    int bucket = hash & (size - 1);
                    hashes[i] = hash;
                    next[i] = buckets[bucket];
                    buckets[bucket] = i + 1;
                }
            }
            if (buckets is null && merges == 0 && !collectionKeys) return Empty;
            int[] mergeEntries = merges == 0 ? Array.Empty<int>() : new int[merges];
            for (int i = 0, m = 0; m < merges; i++) {
                if (mapping.IsMergeKeyAt(i)) mergeEntries[m++] = i;
            }
            return new YamlKeyIndex(buckets, next, hashes, mergeEntries, collectionKeys, aliasKeys, anchoredEdits);
        }
    }

    /// <summary>Enumerates the entries of a <see cref="YamlMapping"/> as written.</summary>
    public struct Enumerator : IEnumerator<YamlMappingEntry> {
        private readonly YamlMapping _mapping;
        private int _index;

        internal Enumerator(YamlMapping mapping) {
            _mapping = mapping;
            _index = -1;
        }

        /// <inheritdoc />
        public YamlMappingEntry Current => _mapping.EntryAt(_index);

        object IEnumerator.Current => Current;

        /// <inheritdoc />
        public bool MoveNext() => ++_index < _mapping._count;

        /// <inheritdoc />
        public void Reset() => _index = -1;

        /// <inheritdoc />
        public void Dispose() { }
    }
}
