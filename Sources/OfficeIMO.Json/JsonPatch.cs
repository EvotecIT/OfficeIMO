using System.Globalization;

namespace OfficeIMO.Json;

/// <summary>
/// JSON Patch (RFC 6902): a list of <c>add</c>, <c>remove</c>, <c>replace</c>, <c>move</c>, <c>copy</c> and <c>test</c>
/// operations. Applying one returns a new document, or fails and changes nothing.
/// </summary>
/// <example>
/// <code>JsonData changed = JsonPatch.Parse(patchJson).Apply(JsonData.Parse(json));</code>
/// </example>
public sealed class JsonPatch {
    /// <summary>
    /// How many values <c>copy</c> operations of one patch may copy, counting long strings by length. Each copy can
    /// double the document, so without a limit a few dozen operations stand for more output than any disk holds.
    /// </summary>
    private const long MaxCopied = 10_000_000;

    private readonly List<Operation> _operations;
    private readonly JsonData _data;

    private JsonPatch(JsonData data, List<Operation> operations) {
        _data = data;
        _operations = operations;
    }

    private sealed class Operation {
        public JsonPatchOperationKind Kind;
        public string Path = string.Empty;
        public string[] Tokens = Array.Empty<string>();
        public string[]? From;
        public JsonData? Value;
    }

    /// <summary>Reads a patch from JSON text.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="json"/> is null.</exception>
    /// <exception cref="FormatException">The text is not JSON.</exception>
    /// <exception cref="JsonPatchException">The JSON is not a patch: an operation, a member or a pointer is missing or wrong.</exception>
    public static JsonPatch Parse(string json) => From(JsonData.ParseWithUniquePropertyNames(json));

    /// <summary>Reads a patch from JSON data.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="patch"/> is null.</exception>
    /// <exception cref="JsonPatchException">The data is not a patch: an operation, a member or a pointer is missing or wrong.</exception>
    public static JsonPatch From(JsonData patch) {
        if (patch is null) throw new ArgumentNullException(nameof(patch));
        if (patch.Kind != JsonDataKind.Array) throw new JsonPatchException(-1, null, "A JSON Patch is an array of operations.");
        JsonData[] items = patch.ItemArray;
        var operations = new List<Operation>(items.Length);
        for (int i = 0; i < items.Length; i++) {
            JsonData item = items[i];
            if (item.Kind != JsonDataKind.Object) throw new JsonPatchException(i, null, "The operation is not an object.");
            string name = Member(item, "op", i, null), path = Member(item, "path", i, null);
            if (!JsonPatchOperations.TryParse(name, out JsonPatchOperationKind kind)) {
                throw new JsonPatchException(i, path, "'" + name + "' is not an operation; use add, remove, replace, move, copy or test.");
            }
            var operation = new Operation { Kind = kind, Path = path, Tokens = Pointer(path, i, path) };
            if (JsonPatchOperations.NeedsFrom(kind)) operation.From = Pointer(Member(item, "from", i, path), i, path);
            if (JsonPatchOperations.NeedsValue(kind)) {
                if (!item.TryGetProperty("value", out JsonData value)) throw new JsonPatchException(i, path, "The '" + name + "' operation has no 'value' member.");
                operation.Value = value;
            }
            operations.Add(operation);
        }
        return new JsonPatch(patch, operations);
    }

    /// <summary>
    /// Builds a patch that turns <paramref name="source"/> into <paramref name="target"/>. Objects are compared by
    /// member. Array items that differ between equal beginnings and ends are replaced, and the rest added or removed.
    /// Documents with so many differences that listing them takes more than 10,000,000 steps, which repeated subtrees can
    /// cause, are replaced as a whole.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="source"/> or <paramref name="target"/> is null.</exception>
    /// <exception cref="InvalidOperationException">The target is too deep to fit in one operation and has too many deep values to list.</exception>
    public static JsonPatch Create(JsonData source, JsonData target) {
        if (source is null) throw new ArgumentNullException(nameof(source));
        if (target is null) throw new ArgumentNullException(nameof(target));
        return From(JsonData.CreateArray(Comparison.Run(source, target)));
    }

    /// <summary>Gets the patch as JSON data, an array of operations.</summary>
    public JsonData ToJsonData() => _data;

    /// <summary>Writes the patch as compact JSON.</summary>
    public override string ToString() => _data.ToString();

    /// <summary>Applies the operations in order and returns the result; <paramref name="target"/> stays as it is.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="target"/> is null.</exception>
    /// <exception cref="JsonPatchException">An operation addresses nothing, a test fails, or the result would be too large or too deep.</exception>
    public JsonData Apply(JsonData target) {
        if (target is null) throw new ArgumentNullException(nameof(target));
        var root = new Node(target);
        long copied = 0;
        for (int i = 0; i < _operations.Count; i++) {
            Operation operation = _operations[i];
            try {
                switch (operation.Kind) {
                    case JsonPatchOperationKind.Add:
                        root = Add(root, operation.Tokens, new Node(operation.Value!));
                        break;
                    case JsonPatchOperationKind.Remove:
                        root = Remove(root, operation.Tokens, out _);
                        break;
                    case JsonPatchOperationKind.Replace:
                        root = Replace(root, operation.Tokens, new Node(operation.Value!));
                        break;
                    case JsonPatchOperationKind.Move:
                        if (JsonPointer.AreEqual(operation.From!, operation.Tokens)) {
                            Find(root, operation.From!);
                            break;
                        }
                        if (JsonPointer.IsProperPrefix(operation.From!, operation.Tokens)) throw new InvalidOperationException("A value cannot be moved into itself.");
                        root = Remove(root, operation.From!, out Node moved);
                        // As data, so its nesting is checked and repeated moves cannot build a value deeper than the stack.
                        root = Add(root, operation.Tokens, new Node(moved.Freeze()));
                        break;
                    case JsonPatchOperationKind.Copy:
                        JsonData value = Find(root, operation.From!).Freeze();
                        Count(value, ref copied);
                        root = Add(root, operation.Tokens, new Node(value));
                        break;
                    default:
                        if (!JsonData.DeepEquals(Find(root, operation.Tokens).Freeze(), operation.Value)) throw new InvalidOperationException("The value is not the one the test expects.");
                        break;
                }
            } catch (Exception exception) when (exception is InvalidOperationException or ArgumentException && exception is not JsonPatchException) {
                throw new JsonPatchException(i, operation.Path, exception.Message, exception);
            }
        }
        try {
            return root.Freeze();
        } catch (ArgumentException exception) {
            throw new JsonPatchException(-1, null, exception.Message, exception);
        }
    }

    // ------------------------------------------------------------------ applying

    /// <summary>
    /// A value being edited. It stays the immutable original until an operation changes something below it, so a patch
    /// costs its operations and the containers they touch, not the whole document each time.
    /// </summary>
    private sealed class Node {
        private JsonData _data;
        private bool _expanded, _changed;
        // Children stay plain data until an operation goes into them.
        private List<object>? _items;
        // Removed members leave an empty entry, so removing many members of a large object stays linear.
        private List<KeyValuePair<string, object?>>? _members;
        // Only for objects with many members.
        private Dictionary<string, int>? _positions;
        private int _memberCount;

        public Node(JsonData data) => _data = data;

        public JsonDataKind Kind => _data.Kind;

        public int Count {
            get {
                Expand();
                return _items!.Count;
            }
        }

        public Node Item(int index) {
            Expand();
            if (_items![index] is Node node) return node;
            _items[index] = node = new Node((JsonData)_items[index]);
            return node;
        }

        public void SetItem(int index, Node value) {
            Expand();
            _items![index] = value;
        }

        public void InsertItem(int index, Node value) {
            Expand();
            _items!.Insert(index, value);
        }

        public void RemoveItem(int index) {
            Expand();
            _items!.RemoveAt(index);
        }

        public Node? Member(string name) {
            int position = Position(name);
            if (position < 0) return null;
            if (_members![position].Value is Node node) return node;
            node = new Node((JsonData)_members[position].Value!);
            _members[position] = new KeyValuePair<string, object?>(name, node);
            return node;
        }

        public void SetMember(string name, Node value) {
            int position = Position(name);
            if (position >= 0) {
                _members![position] = new KeyValuePair<string, object?>(name, value);
                return;
            }
            _positions?.Add(name, _members!.Count);
            _members!.Add(new KeyValuePair<string, object?>(name, value));
            _memberCount++;
            if (_positions is null && _members.Count > JsonData.LinearLookupLimit) IndexMembers();
        }

        public void RemoveMember(string name) {
            _members![Position(name)] = new KeyValuePair<string, object?>(name, null);
            _positions?.Remove(name);
            _memberCount--;
        }

        /// <summary>Marks the value as changed; every container on the way to an edit is marked.</summary>
        public void Touch() => _changed = true;

        private int Position(string name) {
            Expand();
            if (_positions is not null) return _positions.TryGetValue(name, out int position) ? position : -1;
            for (int i = 0; i < _members!.Count; i++) {
                if (_members[i].Value is not null && string.Equals(_members[i].Key, name, StringComparison.Ordinal)) return i;
            }
            return -1;
        }

        private void Expand() {
            if (_expanded) return;
            _expanded = true;
            if (_data.Kind == JsonDataKind.Array) {
                JsonData[] items = _data.ItemArray;
                _items = new List<object>(items.Length + 1);
                _items.AddRange(items);
                return;
            }
            KeyValuePair<string, JsonData>[] properties = _data.PropertyArray;
            _members = new List<KeyValuePair<string, object?>>(properties.Length + 1);
            foreach (KeyValuePair<string, JsonData> property in properties) _members.Add(new KeyValuePair<string, object?>(property.Key, property.Value));
            _memberCount = properties.Length;
            if (properties.Length > JsonData.LinearLookupLimit) IndexMembers();
        }

        private void IndexMembers() {
            _positions = new Dictionary<string, int>(_members!.Count + 1, StringComparer.Ordinal);
            for (int i = 0; i < _members.Count; i++) {
                if (_members[i].Value is not null) _positions.Add(_members[i].Key, i);
            }
        }

        /// <summary>Gets the value as it is now.</summary>
        public JsonData Freeze() {
            if (!_changed) return _data;
            _changed = false;
            // Plain loops: this runs once per level, up to the nesting limit.
            if (_data.Kind == JsonDataKind.Array) {
                var items = new JsonData[_items!.Count];
                for (int i = 0; i < items.Length; i++) items[i] = _items[i] as JsonData ?? ((Node)_items[i]).Freeze();
                return _data = JsonData.FromItems(items, _data.Location);
            }
            var members = new KeyValuePair<string, JsonData>[_memberCount];
            int count = 0;
            foreach (KeyValuePair<string, object?> member in _members!) {
                if (member.Value is not null) members[count++] = new KeyValuePair<string, JsonData>(member.Key, member.Value as JsonData ?? ((Node)member.Value).Freeze());
            }
            return _data = JsonData.FromProperties(members, _data.Location);
        }
    }

    private static Node Add(Node root, string[] tokens, Node value) {
        if (tokens.Length == 0) return value;
        Node container = Container(root, tokens);
        string last = tokens[tokens.Length - 1];
        if (container.Kind == JsonDataKind.Object) container.SetMember(last, value);
        else container.InsertItem(Index(last, container.Count, container.Count + 1, allowEnd: true), value);
        return root;
    }

    private static Node Replace(Node root, string[] tokens, Node value) {
        if (tokens.Length == 0) return value;
        Node container = Container(root, tokens);
        string last = tokens[tokens.Length - 1];
        if (container.Kind == JsonDataKind.Object) {
            if (container.Member(last) is null) throw Missing(last);
            container.SetMember(last, value);
        } else {
            container.SetItem(Index(last, container.Count, container.Count, allowEnd: false), value);
        }
        return root;
    }

    private static Node Remove(Node root, string[] tokens, out Node removed) {
        if (tokens.Length == 0) throw new InvalidOperationException("The whole document cannot be removed.");
        Node container = Container(root, tokens);
        string last = tokens[tokens.Length - 1];
        if (container.Kind == JsonDataKind.Object) {
            removed = container.Member(last) ?? throw Missing(last);
            container.RemoveMember(last);
        } else {
            int index = Index(last, container.Count, container.Count, allowEnd: false);
            removed = container.Item(index);
            container.RemoveItem(index);
        }
        return root;
    }

    /// <summary>Finds the object or array that holds the last token, marking everything on the way as changed.</summary>
    private static Node Container(Node root, string[] tokens) {
        Find(root, tokens, tokens.Length - 1, touch: false);
        return Find(root, tokens, tokens.Length - 1, touch: true);
    }

    private static Node Find(Node root, string[] tokens) => tokens.Length == 0 ? root : Step(Find(root, tokens, tokens.Length - 1, touch: false), tokens[tokens.Length - 1]);

    private static Node Find(Node root, string[] tokens, int count, bool touch) {
        Node current = root;
        if (touch) current.Touch();
        for (int i = 0; i < count; i++) {
            current = Step(current, tokens[i]);
            if (touch) current.Touch();
        }
        if (current.Kind is not (JsonDataKind.Object or JsonDataKind.Array)) throw new InvalidOperationException("The value that should contain '" + tokens[count] + "' is not an object or array.");
        return current;
    }

    private static Node Step(Node node, string token) {
        if (node.Kind == JsonDataKind.Object) return node.Member(token) ?? throw Missing(token);
        if (node.Kind == JsonDataKind.Array) return node.Item(Index(token, node.Count, node.Count, allowEnd: false));
        throw Missing(token);
    }

    private static int Index(string token, int count, int limit, bool allowEnd) =>
        JsonPointer.TryGetIndex(token, count, limit, allowEnd, out int index) ? index
            : throw new InvalidOperationException("'" + token + "' is not an index in an array of " + count.ToString(CultureInfo.InvariantCulture) + " items.");

    private static InvalidOperationException Missing(string token) => new InvalidOperationException("There is no '" + token + "' at that place.");

    private static void Count(JsonData value, ref long copied) {
        copied += 1 + (value.Kind == JsonDataKind.String ? value.GetString().Length / 64 : 0);
        if (copied > MaxCopied) throw new InvalidOperationException("The patch copies more than " + MaxCopied.ToString(CultureInfo.InvariantCulture) + " values.");
        foreach (JsonData item in value.Items) Count(item, ref copied);
        foreach (KeyValuePair<string, JsonData> property in value.Properties) Count(property.Value, ref copied);
    }

    // ------------------------------------------------------------------ comparing

    /// <summary>Collects the operations that turn one document into another.</summary>
    private sealed class Comparison {
        // Subtrees shared inside a document, as YAML aliases are, can stand for more places than could ever be listed.
        private const long MaxSteps = 10_000_000;
        // An operation holds its value two levels down, in an object in an array.
        private const int MaxValueHeight = JsonData.MaxNesting - 2;
        private readonly List<JsonData> _operations = new List<JsonData>();
        private long _steps;

        public static List<JsonData> Run(JsonData source, JsonData target) {
            var comparison = new Comparison();
            comparison.Compare(source, target, null);
            if (comparison._steps > MaxSteps) {
                comparison._operations.Clear();
                comparison._steps = 0;
                comparison.Put("replace", null, target);
                if (comparison._steps > MaxSteps) throw new InvalidOperationException("The patch would hold more operations than can be listed: the target is nested to the limit and repeats its deepest values too often.");
            }
            return comparison._operations;
        }

        private void Compare(JsonData source, JsonData target, JsonPointerPath? path) {
            if (++_steps > MaxSteps || JsonData.DeepEquals(source, target)) return;
            if (source.Kind == JsonDataKind.Object && target.Kind == JsonDataKind.Object) {
                foreach (KeyValuePair<string, JsonData> member in source.Properties) {
                    if (!target.TryGetProperty(member.Key, out _)) Append("remove", JsonPointerPath.Child(path, member.Key), null);
                }
                foreach (KeyValuePair<string, JsonData> member in target.Properties) {
                    JsonPointerPath? child = JsonPointerPath.Child(path, member.Key);
                    if (source.TryGetProperty(member.Key, out JsonData existing)) Compare(existing, member.Value, child);
                    else Put("add", child, member.Value);
                }
                return;
            }
            if (source.Kind == JsonDataKind.Array && target.Kind == JsonDataKind.Array) {
                IReadOnlyList<JsonData> before = source.Items, after = target.Items;
                int start = 0, beforeEnd = before.Count, afterEnd = after.Count;
                while (start < beforeEnd && start < afterEnd && JsonData.DeepEquals(before[start], after[start])) start++;
                while (beforeEnd > start && afterEnd > start && JsonData.DeepEquals(before[beforeEnd - 1], after[afterEnd - 1])) {
                    beforeEnd--;
                    afterEnd--;
                }
                _steps += after.Count - (afterEnd - start);
                int shared = Math.Min(beforeEnd, afterEnd);
                for (int i = start; i < shared; i++) Compare(before[i], after[i], JsonPointerPath.Child(path, i));
                for (int i = beforeEnd - 1; i >= shared; i--) Append("remove", JsonPointerPath.Child(path, i), null);
                for (int i = shared; i < afterEnd; i++) Put("add", JsonPointerPath.Child(path, i), after[i]);
                return;
            }
            Put("replace", path, target);
        }

        /// <summary>Adds or replaces a value. One too deep to fit in an operation is built from its items or members.</summary>
        private void Put(string name, JsonPointerPath? path, JsonData value) {
            if (_steps > MaxSteps) return;
            if (value.Height <= MaxValueHeight) {
                Append(name, path, value);
            } else if (value.Kind == JsonDataKind.Array) {
                Append(name, path, JsonData.CreateArray(Array.Empty<JsonData>()));
                for (int i = 0; i < value.Items.Count; i++) Put("add", JsonPointerPath.Child(path, i), value.Items[i]);
            } else {
                Append(name, path, JsonData.CreateObject(Array.Empty<KeyValuePair<string, JsonData>>()));
                foreach (KeyValuePair<string, JsonData> member in value.Properties) Put("add", JsonPointerPath.Child(path, member.Key), member.Value);
            }
        }

        private void Append(string name, JsonPointerPath? path, JsonData? value) {
            if (_steps > MaxSteps) return;
            string pointer = JsonPointerPath.Format(path);
            // An operation takes far more memory than a comparison, and more with a longer path.
            _steps += 10 + pointer.Length / 8;
            _operations.Add(Write(name, pointer, value));
        }
    }

    private static JsonData Write(string name, string pointer, JsonData? value) {
        var members = new List<KeyValuePair<string, JsonData>>(3) {
            new KeyValuePair<string, JsonData>("op", JsonData.CreateString(name)),
            new KeyValuePair<string, JsonData>("path", JsonData.CreateString(pointer))
        };
        if (value is not null) members.Add(new KeyValuePair<string, JsonData>("value", value));
        return JsonData.CreateObject(members);
    }

    // ------------------------------------------------------------------ reading

    private static string Member(JsonData item, string name, int index, string? path) {
        if (!item.TryGetProperty(name, out JsonData value)) throw new JsonPatchException(index, path, "The operation has no '" + name + "' member.");
        return value.Kind == JsonDataKind.String ? value.GetString() : throw new JsonPatchException(index, path, "The operation's '" + name + "' member is not a string.");
    }

    private static string[] Pointer(string pointer, int index, string path) {
        string[] tokens = JsonPointer.Parse(pointer, out string? error) ?? throw new JsonPatchException(index, path, "'" + pointer + "' is not a JSON Pointer: " + error + ".");
        if (tokens.Length > JsonData.MaxNesting) throw new JsonPatchException(index, null, "The pointer has more than " + JsonData.MaxNesting.ToString(CultureInfo.InvariantCulture) + " parts.");
        return tokens;
    }
}

/// <summary>A JSON Patch that cannot be read or applied.</summary>
public sealed class JsonPatchException : InvalidOperationException {
    internal JsonPatchException(int operationIndex, string? path, string message, Exception? innerException = null)
        : base((operationIndex < 0 ? string.Empty : "Operation " + operationIndex.ToString(CultureInfo.InvariantCulture) + (path is null ? string.Empty : " at '" + path + "'") + ": ") + message, innerException) {
        OperationIndex = operationIndex;
        Path = path;
    }

    /// <summary>Gets the zero-based index of the operation that failed, or -1 when the problem is the patch as a whole.</summary>
    public int OperationIndex { get; }

    /// <summary>Gets the pointer the operation addresses, or null when it has none.</summary>
    public string? Path { get; }
}
