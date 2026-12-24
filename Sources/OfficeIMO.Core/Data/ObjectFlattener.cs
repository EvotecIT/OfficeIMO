using System.Collections;
using System.Collections.Concurrent;
using System.Diagnostics.CodeAnalysis;
using System.Reflection;
using System.Text;

namespace OfficeIMO.Data {
    /// <summary>
    /// Configuration for flattening objects into key/value pairs where keys represent dotted paths.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed partial class ObjectFlattenerOptions {
        /// <summary>Default maximum number of projected table columns.</summary>
        public static int DefaultMaxColumns => 16_384;
        /// <summary>Default maximum number of projected table cells, including the header row.</summary>
        public static long DefaultMaxCells => 1_000_000L;
        /// <summary>Property names or dotted paths to expand (descend into) rather than treat as simple values.</summary>
        public IList<string> ExpandProperties { get; } = new List<string>();
        /// <summary>When true, includes the original object under its path in addition to expanded fields.</summary>
        public bool IncludeFullObjects { get; set; }
        /// <summary>Maximum recursion depth when expanding nested objects.</summary>
        public int MaxDepth { get; set; } = 64;
        /// <summary>
        /// Maximum number of source or expanded rows a tabular consumer may materialize.
        /// The default matches the maximum Excel data rows available below one header row.
        /// </summary>
        public int MaxRows { get; set; } = 1_048_575;
        /// <summary>Maximum number of projected table columns.</summary>
        public int MaxColumns { get; set; } = DefaultMaxColumns;
        /// <summary>Maximum number of projected table cells, including the header row.</summary>
        public long MaxCells { get; set; } = DefaultMaxCells;
        /// <summary>Maximum number of items enumerated from one nested collection.</summary>
        public int MaxCollectionItems { get; set; } = 1_048_575;
        /// <summary>Header casing strategy for generated column names.</summary>
        public HeaderCase HeaderCase { get; set; } = HeaderCase.Raw;
        /// <summary>Optional prefixes to trim from generated headers.</summary>
        public string[] HeaderPrefixTrimPaths { get; set; } = Array.Empty<string>();
        /// <summary>Optional explicit column whitelist (dotted paths).</summary>
        public string[]? Columns { get; set; }
        /// <summary>Paths to exclude from output.</summary>
        public string[] Ignore { get; set; } = Array.Empty<string>();
        /// <summary>
        /// Optional include filter using property names or dotted paths. When specified, only matching columns are
        /// kept. Unlike <see cref="Columns"/>, this filter also matches a dotted path by its last property segment
        /// and does not define output order.
        /// </summary>
        public string[] IncludeProperties { get; set; } = Array.Empty<string>();
        /// <summary>
        /// Optional convenience exclude list using property names or dotted paths. A match occurs when the full dotted path
        /// matches or the last segment (property name) matches case-insensitively. This augments <see cref="Ignore"/> which
        /// treats values as dotted-path prefixes.
        /// </summary>
        public string[] ExcludeProperties { get; set; } = Array.Empty<string>();
        /// <summary>
        /// Optional list of dotted paths to pin to the front of the generated column order when <see cref="Columns"/> is not specified.
        /// Matching paths keep the specified order; any non-matching paths follow in natural order.
        /// </summary>
        public string[] PinnedFirst { get; set; } = Array.Empty<string>();
        /// <summary>
        /// Optional list of dotted paths to pin to the end of the generated column order. Processed after <see cref="PinnedFirst"/>.
        /// </summary>
        public string[] PinnedLast { get; set; } = Array.Empty<string>();
        /// <summary>
        /// Optional per-column priority ordering. Lower numbers appear earlier. Keys can be dotted paths or property names.
        /// When not specified, relative discovery order is preserved. Applied after <see cref="PinnedFirst"/> and before <see cref="PinnedLast"/>.
        /// </summary>
        public IDictionary<string, int> PropertyPriority { get; } = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        /// <summary>How null values are represented.</summary>
        public NullPolicy NullPolicy { get; set; } = NullPolicy.NullLiteral;
        /// <summary>Per‑path default values used when <see cref="NullPolicy.DefaultValue"/> is selected.</summary>
        public IDictionary<string, object?> DefaultValues { get; } = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
        /// <summary>Per‑path formatting delegates applied to values.</summary>
        public IDictionary<string, Func<object?, object?>> Formatters { get; private set; } = new Dictionary<string, Func<object?, object?>>(StringComparer.OrdinalIgnoreCase);
        /// <summary>How to handle collections.</summary>
        public CollectionMode CollectionMode { get; set; } = CollectionMode.JoinWith;
        /// <summary>Delimiter used when <see cref="CollectionMode.JoinWith"/> is selected.</summary>
        public string CollectionJoinWith { get; set; } = ",";
        /// <summary>Delimiter used between entries when a dictionary is rendered as one cell.</summary>
        public string DictionaryEntryJoinWith { get; set; } = "; ";
        /// <summary>Delimiter used between a dictionary key and value when rendered as one cell.</summary>
        public string DictionaryKeyValueSeparator { get; set; } = ": ";

        /// <summary>
        /// Maps collection paths (e.g., "ScoreBreakdown") to dynamic columns using element properties.
        /// Example: map path "ScoreBreakdown" with KeyProperty="Name", ValueProperty="Value" to produce columns like
        /// "ScoreBreakdown.HasMX" = 2, "ScoreBreakdown.EffectiveSPFSends" = 2.
        /// </summary>
        public System.Collections.Generic.IDictionary<string, CollectionColumnMapping> CollectionMapColumns { get; } = new System.Collections.Generic.Dictionary<string, CollectionColumnMapping>(System.StringComparer.OrdinalIgnoreCase);

        // Convenience fluent helpers ------------------------------------------------------------
        /// <summary>Adds or appends to <see cref="PinnedFirst"/> while preserving order and uniqueness.</summary>
        public ObjectFlattenerOptions PinFirst(params string[] paths) {
            if (paths == null || paths.Length == 0) return this;
            var list = new List<string>(PinnedFirst ?? Array.Empty<string>());
            foreach (var p in paths)
                if (!string.IsNullOrWhiteSpace(p) && !list.Contains(p, StringComparer.OrdinalIgnoreCase)) list.Add(p);
            PinnedFirst = list.ToArray();
            return this;
        }

        /// <summary>Adds or appends to <see cref="PinnedLast"/> while preserving order and uniqueness.</summary>
        public ObjectFlattenerOptions PinLast(params string[] paths) {
            if (paths == null || paths.Length == 0) return this;
            var list = new List<string>(PinnedLast ?? Array.Empty<string>());
            foreach (var p in paths)
                if (!string.IsNullOrWhiteSpace(p) && !list.Contains(p, StringComparer.OrdinalIgnoreCase)) list.Add(p);
            PinnedLast = list.ToArray();
            return this;
        }

        /// <summary>Sets priority order 1..N for the provided paths (full path or property name).</summary>
        public ObjectFlattenerOptions PriorityOrder(params string[] paths) {
            if (paths == null || paths.Length == 0) return this;
            for (int i = 0; i < paths.Length; i++) {
                var key = paths[i]; if (string.IsNullOrWhiteSpace(key)) continue;
                PropertyPriority[key] = i + 1;
            }
            return this;
        }

        /// <summary>Appends to <see cref="IncludeProperties"/> while preserving uniqueness.</summary>
        public ObjectFlattenerOptions Include(params string[] properties) {
            if (properties == null || properties.Length == 0) return this;
            var list = new List<string>(IncludeProperties ?? Array.Empty<string>());
            foreach (var p in properties)
                if (!string.IsNullOrWhiteSpace(p) && !list.Contains(p, StringComparer.OrdinalIgnoreCase)) list.Add(p);
            IncludeProperties = list.ToArray();
            return this;
        }

        /// <summary>Appends to <see cref="ExcludeProperties"/> while preserving uniqueness.</summary>
        public ObjectFlattenerOptions Exclude(params string[] properties) {
            if (properties == null || properties.Length == 0) return this;
            var list = new List<string>(ExcludeProperties ?? Array.Empty<string>());
            foreach (var p in properties)
                if (!string.IsNullOrWhiteSpace(p) && !list.Contains(p, StringComparer.OrdinalIgnoreCase)) list.Add(p);
            ExcludeProperties = list.ToArray();
            return this;
        }

        /// <summary>
        /// One-call convenience: set pin-first, priority order, and pin-last.
        /// Any argument may be null; order is applied as PinFirst → PriorityOrder → PinLast.
        /// </summary>
        public ObjectFlattenerOptions Order(string[]? pinFirst = null, string[]? priority = null, string[]? pinLast = null) {
            if (pinFirst != null && pinFirst.Length > 0) PinFirst(pinFirst);
            if (priority != null && priority.Length > 0) PriorityOrder(priority);
            if (pinLast != null && pinLast.Length > 0) PinLast(pinLast);
            return this;
        }

    }

    /// <summary>
    /// Flattens objects to a dictionary of dotted-path keys to values suitable for table generation.
    /// </summary>
    internal partial class ObjectFlattener {
        private static readonly ConcurrentDictionary<Type, ObjectFlattenerProperty[]> _propertyCache = new();
        private static readonly ConcurrentDictionary<CollectionMapAccessorKey, CollectionMapAccessors> _collectionMapAccessorCache = new();
        private static readonly ConcurrentDictionary<Type, FieldInfo[]> _valueTupleFieldCache = new();

        /// <summary>
        /// Flattens <paramref name="item"/> into a dictionary according to <paramref name="opts"/>.
        /// </summary>
        public Dictionary<string, object?> Flatten<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicFields)] T>(T item, ObjectFlattenerOptions opts) {
            ArgumentNullException.ThrowIfNull(opts);
            return FlattenPrepared(item, opts.CreateProjectionSnapshot(), new FlatteningState());
        }

        private Dictionary<string, object?> FlattenPrepared<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicFields)] T>(T item, ObjectFlattenerOptions opts, FlatteningState state) {
            ValidateLimits(opts);
            if (item == null) {
                return new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
            }

            object source = item!;
            Type sourceType = source.GetType();
            int capacity = ObjectDictionaryAdapter.IsDictionaryType(sourceType)
                ? state.FoundPathCount
                : Math.Min(GetInitialFlattenCapacity(sourceType, opts), opts.MaxColumns);
            var result = new Dictionary<string, object?>(capacity, StringComparer.OrdinalIgnoreCase);
            FlattenInternal(source, result, string.Empty, 0, opts, state);
            if (result.Count > opts.MaxColumns) {
                throw CreateRawColumnLimitException("Object flattening", result.Count, opts.MaxColumns);
            }

            // Rows of one table nearly always have the same paths, and the paths alone decide which are kept and in what order.
            if (!state.HasResolved(result.Keys)) state.SetResolved(result.Keys, ResolvePathsPrepared(result.Keys, opts));
            if (state.KeepsPathsAsFound) return result;

            List<string> selectedPaths = state.ResolvedPaths;
            var selected = new Dictionary<string, object?>(selectedPaths.Count, StringComparer.OrdinalIgnoreCase);
            foreach (string path in selectedPaths) {
                selected[path] = result[path];
            }

            return selected;
        }

        /// <summary>
        /// Computes all reachable dotted paths for a given <paramref name="type"/> under <paramref name="opts"/>.
        /// </summary>
        public List<string> GetPaths([DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicFields)] Type type, ObjectFlattenerOptions opts) {
            ArgumentNullException.ThrowIfNull(type);
            ArgumentNullException.ThrowIfNull(opts);
            return GetPathsPrepared(type, opts.CreateProjectionSnapshot());
        }

        private List<string> GetPathsPrepared([DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicFields)] Type type, ObjectFlattenerOptions opts) {
            ValidateLimits(opts);
            var paths = new List<string>(Math.Min(GetInitialFlattenCapacity(type, opts), opts.MaxColumns));
            var addedPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            BuildPaths(type, string.Empty, 0, opts, paths, addedPaths);
            return ResolvePathsPrepared(paths, opts);
        }

        /// <summary>
        /// Applies the configured include, exclude, pin, and priority rules to discovered table paths.
        /// </summary>
        public List<string> ResolvePaths(IEnumerable<string> paths, ObjectFlattenerOptions opts) {
            ArgumentNullException.ThrowIfNull(paths);
            ArgumentNullException.ThrowIfNull(opts);
            return ResolvePathsPrepared(paths, opts.CreateProjectionSnapshot());
        }

        private List<string> ResolvePathsPrepared(IEnumerable<string> paths, ObjectFlattenerOptions opts) {
            ValidateLimits(opts);
            var filtered = new List<string>();
            var added = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string path in paths) {
                if (string.IsNullOrWhiteSpace(path)
                    || !IsPathSelectedForMaterialization(path, opts)
                    || !added.Add(path)) {
                    continue;
                }
                if (filtered.Count >= opts.MaxColumns) {
                    throw CreateRawColumnLimitException("Path resolution", checked(filtered.Count + 1), opts.MaxColumns);
                }
                filtered.Add(path);
            }
            if (opts.Columns != null && opts.Columns.Length > 0) {
                return ApplyExplicitColumnOrdering(filtered, opts.Columns, opts.MaxColumns);
            }

            return ApplyOrdering(filtered, opts);
        }

        private static int GetInitialFlattenCapacity(Type type, ObjectFlattenerOptions opts) {
            if (opts.Columns != null && opts.Columns.Length > 0) {
                return Math.Min(opts.Columns.Length, opts.MaxColumns);
            }

            if (IsValueTuple(type)) {
                int fieldCount = GetValueTupleItemCount(type, opts.MaxDepth, opts.MaxCollectionItems);
                return fieldCount > 0 ? fieldCount : type.IsGenericType ? type.GetGenericArguments().Length : 0;
            }

            return GetObjectFlattenerProperties(type).Length;
        }

        private static void FlattenInternal(object obj, Dictionary<string, object?> dict, string prefix, int depth, ObjectFlattenerOptions opts, FlatteningState state) {
            if (depth >= opts.MaxDepth) return;

            var type = obj.GetType();
            bool trackReference = !type.IsValueType;
            if (trackReference && !state.ActiveObjects.Add(obj)) {
                string path = string.IsNullOrEmpty(prefix) ? "<root>" : prefix;
                throw new InvalidDataException($"The object graph contains a reference cycle at '{path}'.");
            }

            try {
                FlattenInternalCore(obj, dict, prefix, depth, opts, state, type);
            } finally {
                if (trackReference) {
                    state.ActiveObjects.Remove(obj);
                }
            }
        }

        private static void FlattenInternalCore(object obj, Dictionary<string, object?> dict, string prefix, int depth, ObjectFlattenerOptions opts, FlatteningState state, Type type) {

            bool hasSelectionRules = (opts.Columns != null && opts.Columns.Length > 0)
                || opts.IncludeProperties.Length > 0
                || opts.ExcludeProperties.Length > 0
                || opts.Ignore.Length > 0;
            int dictionaryItemLimit = opts.MaxCollectionItems;
            Func<object?, bool>? includeDictionaryKey = hasSelectionRules
                ? key => IsDictionaryEntryRelevant(key, prefix, opts)
                : null;
            // The entries stay in use while nested values are flattened, so only the row itself uses the shared list.
            List<ObjectDictionaryEntry> dictionaryEntries = depth == 0 ? state.RootEntries : new List<ObjectDictionaryEntry>();
            if (ObjectDictionaryAdapter.TryGetEntries(
                    obj,
                    dictionaryItemLimit,
                    includeDictionaryKey,
                    opts.MaxColumns,
                    state.GetRetainedKeys(),
                    dictionaryEntries)) {
                FlattenDictionary(dictionaryEntries, dict, prefix, depth, opts, state);
                return;
            }

            // Special-case: ValueTuple (struct tuples) expose public fields (Item1..ItemN) not properties.
            if (IsValueTuple(type)) {
                FlattenValueTuple(obj, dict, prefix, depth, opts, state);
                return;
            }

            var props = GetObjectFlattenerProperties(type);
            if (opts.ExpandProperties.Count == 0) {
                FlattenInternalWithoutExpansion(obj, dict, prefix, opts, props);
                return;
            }

            foreach (var prop in props) {
                var path = string.IsNullOrEmpty(prefix) ? prop.Name : prefix + "." + prop.Name;
                if (ShouldIgnorePath(path, opts.Ignore)) continue;
                bool expand = opts.ExpandProperties.Contains(prop.Name) || opts.ExpandProperties.Contains(path);
                bool mapsCollection = opts.CollectionMapColumns.ContainsKey(path);
                bool materializePath = IsPathSelectedForMaterialization(path, opts);
                bool traversePath = (expand || mapsCollection) && CanContainSelectedDescendant(path, opts);
                if (!materializePath && !traversePath) continue;

                var value = prop.GetValue(obj);

                bool isCollection = value is IEnumerable && value is not string;

                if (value == null) {
                    if (materializePath) {
                        SetColumnValue(dict, path, ApplyNullPolicy(path, null, opts), opts);
                    }
                    continue;
                }

                if (isCollection) {
                    if (traversePath && opts.CollectionMapColumns.TryGetValue(path, out var map)) {
                        MapCollectionToColumns(path, (IEnumerable)value, map, dict, opts);
                    } else if (materializePath) {
                        EnsureColumnCapacity(dict, path, opts);
                        SetColumnValue(dict, path, HandleCollection(path, (IEnumerable)value, opts), opts);
                    }
                    continue;
                }

                if (!expand || IsSimple(prop.PropertyType)) {
                    if (materializePath) {
                        SetColumnValue(dict, path, ApplyFormatting(path, value, opts), opts);
                    }
                    continue;
                }

                if (opts.IncludeFullObjects && materializePath) {
                    SetColumnValue(dict, path, value, opts);
                }

                if (traversePath && depth + 1 < opts.MaxDepth) {
                    FlattenInternal(value, dict, path, depth + 1, opts, state);
                }
            }
        }

        private static bool IsValueTuple(Type t) {
            if (!t.IsValueType) return false;
            var n = t.Name;
            if (n.StartsWith("ValueTuple`", StringComparison.Ordinal)) return true;
            // non-generic System.ValueTuple
            return string.Equals(t.FullName, "System.ValueTuple", StringComparison.Ordinal);
        }

        private static void FlattenValueTuple(object obj, Dictionary<string, object?> dict, string prefix, int depth, ObjectFlattenerOptions opts, FlatteningState state) {
            int tupleItemCount = GetValueTupleItemCount(
                obj.GetType(),
                opts.MaxDepth - depth,
                opts.MaxCollectionItems);
#if !NETSTANDARD2_0
            // ITuple exposes tuple items without reflecting over runtime-generated accessors.
            if (obj is System.Runtime.CompilerServices.ITuple tuple) {
                if (tuple.Length > tupleItemCount) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Office, "MaxCollectionItems", opts.MaxCollectionItems, tuple.Length, $"The tuple at '{(string.IsNullOrEmpty(prefix) ? "<root>" : prefix)}' exceeds the {opts.MaxCollectionItems}-item flattening limit.");
                }
                for (int i = 0; i < tuple.Length; i++) {
                    var path = string.IsNullOrEmpty(prefix) ? $"Item{i + 1}" : $"{prefix}.Item{i + 1}";
                    bool materializePath = IsPathSelectedForMaterialization(path, opts);
                    bool traversePath = CanContainSelectedDescendant(path, opts);
                    if (!materializePath && !traversePath) continue;
                    var val = tuple[i];
                    if (val == null) {
                        if (materializePath) {
                            SetColumnValue(dict, path, ApplyNullPolicy(path, null, opts), opts);
                        }
                    } else if (IsSimple(val.GetType())) {
                        if (materializePath) {
                            SetColumnValue(dict, path, ApplyFormatting(path, val, opts), opts);
                        }
                    } else if (traversePath) {
                        FlattenInternal(val, dict, path, depth + 1, opts, state);
                    }
                }
                return;
            }
#endif

            int idx = 1;
            FlattenValueTupleFields(obj, dict, prefix, depth, opts, state, ref idx);
        }

        private static void FlattenValueTupleFields(object obj, Dictionary<string, object?> dict, string prefix, int depth, ObjectFlattenerOptions opts, FlatteningState state, ref int idx) {
            object? current = obj;
            int tupleDepth = 0;
            while (current != null && IsValueTuple(current.GetType())) {
                foreach (FieldInfo field in GetValueTupleFields(current.GetType())) {
                    if (idx > opts.MaxCollectionItems) {
                        throw new OfficeLimitExceededException(OfficeLimitOwners.Office, "MaxCollectionItems", opts.MaxCollectionItems, message: $"The tuple at '{(string.IsNullOrEmpty(prefix) ? "<root>" : prefix)}' exceeds the {opts.MaxCollectionItems}-item flattening limit.");
                    }

                    var path = string.IsNullOrEmpty(prefix) ? $"Item{idx}" : $"{prefix}.Item{idx}";
                    bool materializePath = IsPathSelectedForMaterialization(path, opts);
                    bool traversePath = CanContainSelectedDescendant(path, opts);
                    if (!materializePath && !traversePath) {
                        idx++;
                        continue;
                    }
                    object? value = field.GetValue(current);
                    if (value == null) {
                        if (materializePath) {
                            SetColumnValue(dict, path, ApplyNullPolicy(path, null, opts), opts);
                        }
                    } else if (IsSimple(value.GetType())) {
                        if (materializePath) {
                            SetColumnValue(dict, path, ApplyFormatting(path, value, opts), opts);
                        }
                    } else if (traversePath) {
                        FlattenInternal(value, dict, path, depth + tupleDepth + 1, opts, state);
                    }
                    idx++;
                }

                FieldInfo? restField = GetValueTupleRestField(current.GetType());
                current = restField?.GetValue(current);
                tupleDepth++;
            }
        }

        private static void MapCollectionToColumns(string basePath, IEnumerable enumerable, CollectionColumnMapping map, Dictionary<string, object?> dict, ObjectFlattenerOptions opts) {
            Type? lastType = null;
            CollectionMapAccessors? lastAccessors = null;
            int itemCount = 0;
            foreach (var item in enumerable) {
                if (itemCount++ >= opts.MaxCollectionItems) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Office, "MaxCollectionItems", opts.MaxCollectionItems, message: $"The collection at '{basePath}' exceeds the {opts.MaxCollectionItems}-item flattening limit.");
                }
                if (item == null) continue;
                Type itemType = item.GetType();
                var accessors = itemType == lastType
                    ? lastAccessors!
                    : GetCollectionMapAccessors(itemType, map);
                lastType = itemType;
                lastAccessors = accessors;
                if (!accessors.IsValid) continue;

                var keyObj = accessors.GetKey(item);
                if (keyObj == null) continue;
                var key = keyObj.ToString() ?? string.Empty;
                if (string.IsNullOrWhiteSpace(key)) continue;

                var colPath = basePath + "." + key;
                if (ShouldIgnorePath(colPath, opts.Ignore)) continue;
                if (!IsPathSelectedForMaterialization(colPath, opts)) continue;
                EnsureColumnCapacity(dict, colPath, opts);
                var value = accessors.GetValue(item);
                SetColumnValue(dict, colPath, ApplyFormatting(colPath, value, opts), opts);
            }
        }

        private static void FlattenInternalWithoutExpansion(object obj, Dictionary<string, object?> dict, string prefix, ObjectFlattenerOptions opts, ObjectFlattenerProperty[] props) {
            foreach (var prop in props) {
                var path = string.IsNullOrEmpty(prefix) ? prop.Name : prefix + "." + prop.Name;
                if (ShouldIgnorePath(path, opts.Ignore)) continue;
                bool mapsCollection = opts.CollectionMapColumns.ContainsKey(path);
                bool materializePath = IsPathSelectedForMaterialization(path, opts);
                bool traversePath = mapsCollection && CanContainSelectedDescendant(path, opts);
                if (!materializePath && !traversePath) continue;

                var value = prop.GetValue(obj);

                if (value == null) {
                    if (materializePath) {
                        SetColumnValue(dict, path, ApplyNullPolicy(path, null, opts), opts);
                    }
                    continue;
                }

                if (value is IEnumerable enumerable && value is not string) {
                    if (traversePath && opts.CollectionMapColumns.TryGetValue(path, out var map)) {
                        MapCollectionToColumns(path, enumerable, map, dict, opts);
                    } else if (materializePath) {
                        EnsureColumnCapacity(dict, path, opts);
                        SetColumnValue(dict, path, HandleCollection(path, enumerable, opts), opts);
                    }
                    continue;
                }

                if (materializePath) {
                    SetColumnValue(dict, path, ApplyFormatting(path, value, opts), opts);
                }
            }
        }

        [UnconditionalSuppressMessage(
            "Trimming",
            "IL2072",
            Justification = "The public GetPaths(Type) boundary requires public properties and fields, and recursive expansion is explicitly selected by the caller. NativeAOT callers that expand nested models must preserve those nested model members as part of their application contract.")]
        private static void BuildPaths([DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicFields)] Type type, string prefix, int depth, ObjectFlattenerOptions opts, List<string> paths, HashSet<string> addedPaths) {
            if (depth >= opts.MaxDepth) return;
            if (IsValueTuple(type)) {
                int itemCount = GetValueTupleItemCount(
                    type,
                    opts.MaxDepth - depth,
                    opts.MaxCollectionItems);
                // If field count is 0 but the type is generic, fall back to generic arity (covers ITuple-backed cases)
                if (itemCount == 0 && type.IsGenericType)
                    itemCount = type.GetGenericArguments().Length;

                for (int i = 1; i <= itemCount; i++) {
                    var path = string.IsNullOrEmpty(prefix) ? $"Item{i}" : $"{prefix}.Item{i}";
                    AddTypePathBounded(paths, addedPaths, path, opts);
                }
                return;
            }

            var props = GetObjectFlattenerProperties(type);
            if (opts.ExpandProperties.Count == 0) {
                BuildPathsWithoutExpansion(prefix, opts, paths, addedPaths, props);
                return;
            }

            foreach (var prop in props) {
                var path = string.IsNullOrEmpty(prefix) ? prop.Name : prefix + "." + prop.Name;
                if (ShouldIgnorePath(path, opts.Ignore)) continue;
                bool expand = opts.ExpandProperties.Contains(prop.Name) || opts.ExpandProperties.Contains(path);
                bool isCollection = typeof(IEnumerable).IsAssignableFrom(prop.PropertyType) && prop.PropertyType != typeof(string);
                bool materializePath = IsPathSelectedForMaterialization(path, opts);
                bool traversePath = expand && !IsSimple(prop.PropertyType) && CanContainSelectedDescendant(path, opts);
                if (!materializePath && !traversePath) continue;
                if (isCollection) {
                    if (materializePath) AddTypePathBounded(paths, addedPaths, path, opts);
                    continue;
                }
                if (materializePath && (!expand || opts.IncludeFullObjects || IsSimple(prop.PropertyType))) {
                    AddTypePathBounded(paths, addedPaths, path, opts);
                }
                if (traversePath) {
                    BuildPaths(prop.PropertyType, path, depth + 1, opts, paths, addedPaths);
                }
            }
        }

        private static void AddTypePathBounded(List<string> paths, HashSet<string> addedPaths, string path, ObjectFlattenerOptions opts) {
            if (!IsPathSelectedForMaterialization(path, opts)) return;
            if (!addedPaths.Add(path)) return;
            if (paths.Count >= opts.MaxColumns) {
                throw CreateRawColumnLimitException("Object path discovery", checked(paths.Count + 1), opts.MaxColumns);
            }
            paths.Add(path);
        }

        private static FieldInfo[] GetValueTupleFields(Type valueTupleType)
            => _valueTupleFieldCache.GetOrAdd(valueTupleType, CreateValueTupleFields);

        private static int GetValueTupleItemCount(Type valueTupleType, int maximumDepth, int maximumItems) {
            int count = 0;
            int depth = 0;
            Type currentType = valueTupleType;
            while (IsValueTuple(currentType)) {
                if (depth++ >= maximumDepth) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Office, "MaxDepth", maximumDepth, message: $"ValueTuple traversal exceeds the {maximumDepth}-level depth limit.");
                }

                count = checked(count + GetValueTupleFields(currentType).Length);
                if (count > maximumItems) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Office, "MaxCollectionItems", maximumItems, message: $"ValueTuple traversal exceeds the {maximumItems}-item limit.");
                }

                FieldInfo? restField = GetValueTupleRestField(currentType);
                if (restField == null || !IsValueTuple(restField.FieldType)) {
                    break;
                }
                currentType = restField.FieldType;
            }
            return count;
        }

        [UnconditionalSuppressMessage(
            "Trimming",
            "IL2070",
            Justification = "ValueTuple.Rest is part of the runtime tuple contract; the generic Flatten<T> and GetPaths(Type) entry points preserve public fields for the supplied tuple type.")]
        private static FieldInfo? GetValueTupleRestField(Type valueTupleType) {
            try {
                return valueTupleType.GetField("Rest", BindingFlags.Public | BindingFlags.Instance);
            } catch {
                return null;
            }
        }

        [UnconditionalSuppressMessage(
            "Trimming",
            "IL2070",
            Justification = "ValueTuple fields are part of the runtime tuple contract; the generic Flatten<T> and GetPaths(Type) entry points preserve public fields for the supplied tuple type.")]
        private static FieldInfo[] CreateValueTupleFields(Type valueTupleType) {
            try {
                return valueTupleType
                    .GetFields(BindingFlags.Public | BindingFlags.Instance)
                    .Where(f => f.Name.StartsWith("Item", StringComparison.Ordinal))
                    .OrderBy(f => f.Name, StringComparer.Ordinal)
                    .ToArray();
            } catch { return Array.Empty<FieldInfo>(); }
        }

        private static object? HandleCollection(string path, IEnumerable enumerable, ObjectFlattenerOptions opts) {
            if (opts.CollectionMode == CollectionMode.JoinWith) {
                if (ObjectDictionaryAdapter.TryGetEntries(enumerable, opts.MaxCollectionItems, out var entries)) {
                    var dictionaryText = string.Join(
                        opts.DictionaryEntryJoinWith,
                        entries.Select(entry =>
                            (entry.Key?.ToString() ?? string.Empty) +
                            opts.DictionaryKeyValueSeparator +
                            (entry.Value?.ToString() ?? string.Empty)));
                    return ApplyFormatting(path, dictionaryText, opts);
                }
                var joined = JoinCollectionValues(path, enumerable, opts.CollectionJoinWith, opts.MaxCollectionItems);
                return ApplyFormatting(path, joined, opts);
            }
            return opts.CollectionMode == CollectionMode.ExpandRows
                ? FormatExpandedCollection(path, enumerable, opts) : enumerable;
        }

        // Hosts expand this lazy sequence into rows. Format each selected element
        // once here, alongside scalar/joined values, before a host appends its table.
        private static IEnumerable<object?> FormatExpandedCollection(string path, IEnumerable source, ObjectFlattenerOptions options) {
            int count = 0;
            foreach (object? value in source) {
                if (count++ >= options.MaxCollectionItems)
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Office, "MaxCollectionItems", options.MaxCollectionItems, message: $"The collection at '{path}' exceeds the {options.MaxCollectionItems}-item flattening limit.");
                yield return ApplyFormatting(path, value, options);
            }
            if (count == 0) yield return ApplyFormatting(path, null, options);
        }

        private static string JoinCollectionValues(string path, IEnumerable enumerable, string separator, int maximumItems) {
            var enumerator = enumerable.GetEnumerator();
            try {
                if (!enumerator.MoveNext()) {
                    return string.Empty;
                }

                string first = enumerator.Current?.ToString() ?? string.Empty;
                int itemCount = 1;
                if (!enumerator.MoveNext()) {
                    return first;
                }

                var joined = new StringBuilder(first);
                do {
                    if (itemCount++ >= maximumItems) {
                        throw new OfficeLimitExceededException(OfficeLimitOwners.Office, "MaxCollectionItems", maximumItems, message: $"The collection at '{path}' exceeds the {maximumItems}-item flattening limit.");
                    }
                    joined.Append(separator);
                    joined.Append(enumerator.Current?.ToString() ?? string.Empty);
                } while (enumerator.MoveNext());

                return joined.ToString();
            } finally {
                (enumerator as IDisposable)?.Dispose();
            }
        }

        private static void ValidateLimits(ObjectFlattenerOptions options) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxDepth, nameof(options.MaxDepth));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxCollectionItems, nameof(options.MaxCollectionItems));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxColumns, nameof(options.MaxColumns));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxCells, nameof(options.MaxCells));
        }

        private static bool IsPathSelectedForMaterialization(string path, ObjectFlattenerOptions options) {
            if (ShouldIgnorePath(path, options.Ignore)) return false;
            if (options.Columns != null && options.Columns.Length > 0
                && options.ExplicitColumnLookup?.Contains(path) != true) return false;
            if (ContainsPathOrLastSegment(options.ExcludeProperties, path)) return false;
            if (options.IncludeProperties.Length > 0
                && !ContainsPathOrLastSegment(options.IncludeProperties, path)) return false;
            return true;
        }

        private static bool CanContainSelectedDescendant(string path, ObjectFlattenerOptions options) {
            if (options.Columns != null && options.Columns.Length > 0
                && options.ExplicitColumnAncestorLookup?.Contains(path) != true) return false;

            if (options.IncludeProperties.Length == 0) return true;
            foreach (string include in options.IncludeProperties) {
                if (string.IsNullOrWhiteSpace(include)) continue;
                if (include.IndexOf('.') < 0) return true;
                if (include.Length > path.Length
                    && include.StartsWith(path, StringComparison.OrdinalIgnoreCase)
                    && include[path.Length] == '.') return true;
            }
            return false;
        }

        private static bool IsDictionaryEntryRelevant(object? key, string prefix, ObjectFlattenerOptions options) {
            string? name = key?.ToString();
            if (string.IsNullOrWhiteSpace(name)) return false;
            string path = string.IsNullOrEmpty(prefix) ? name! : prefix + "." + name;
            if (IsPathSelectedForMaterialization(path, options)) return true;
            bool expand = options.ExpandProperties.Contains(name!) || options.ExpandProperties.Contains(path);
            return expand && CanContainSelectedDescendant(path, options);
        }

        private static bool ContainsPathOrLastSegment(string[] values, string path) {
            if (values.Length == 0) return false;
            string segment = LastSegment(path);
            foreach (string value in values) {
                if (string.Equals(value, path, StringComparison.OrdinalIgnoreCase)
                    || string.Equals(value, segment, StringComparison.OrdinalIgnoreCase)) return true;
            }
            return false;
        }

        private static void SetColumnValue(
            Dictionary<string, object?> columns,
            string path,
            object? value,
            ObjectFlattenerOptions options) {
            EnsureColumnCapacity(columns, path, options);
            columns[path] = value;
        }

        private static void EnsureColumnCapacity(
            Dictionary<string, object?> columns,
            string path,
            ObjectFlattenerOptions options) {
            if (columns.Count >= options.MaxColumns && !columns.ContainsKey(path)) {
                throw CreateRawColumnLimitException("Object flattening", checked(columns.Count + 1), options.MaxColumns);
            }
        }

        /// <summary>What flattening the rows of one table can reuse from row to row. One thread uses it at a time.</summary>
        private sealed class FlatteningState {
            private readonly Dictionary<string, int> _retainedKeys = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            private string[] _foundPaths = Array.Empty<string>();
            private bool _resolved;

            /// <summary>The objects being flattened, from the row down, to find reference cycles.</summary>
            internal HashSet<object> ActiveObjects { get; } = new HashSet<object>(ObjectReferenceComparer.Instance);

            /// <summary>The entries of the row being flattened when it is a dictionary.</summary>
            internal List<ObjectDictionaryEntry> RootEntries { get; } = new List<ObjectDictionaryEntry>();

            /// <summary>How many paths the last resolved row had, before any were left out.</summary>
            internal int FoundPathCount => _foundPaths.Length;

            /// <summary>The paths kept from the last resolved row, in column order.</summary>
            internal List<string> ResolvedPaths { get; private set; } = new List<string>();

            /// <summary>Whether the last resolved row keeps every path in the order it was found.</summary>
            internal bool KeepsPathsAsFound { get; private set; }

            /// <summary>An empty map for one pass over a dictionary's keys.</summary>
            internal Dictionary<string, int> GetRetainedKeys() {
                _retainedKeys.Clear();
                return _retainedKeys;
            }

            internal bool HasResolved(Dictionary<string, object?>.KeyCollection paths) =>
                _resolved && SamePaths(paths, _foundPaths);

            internal void SetResolved(Dictionary<string, object?>.KeyCollection paths, List<string> resolved) {
                var found = new string[paths.Count];
                paths.CopyTo(found, 0);
                _foundPaths = found;
                ResolvedPaths = resolved;
                KeepsPathsAsFound = SamePaths(paths, resolved);
                _resolved = true;
            }

            private static bool SamePaths(Dictionary<string, object?>.KeyCollection paths, IReadOnlyList<string> other) {
                if (paths.Count != other.Count) return false;
                int index = 0;
                foreach (string path in paths) {
                    if (!string.Equals(path, other[index++], StringComparison.Ordinal)) return false;
                }
                return true;
            }
        }

        private sealed class ObjectReferenceComparer : IEqualityComparer<object> {
            internal static ObjectReferenceComparer Instance { get; } = new ObjectReferenceComparer();

            public new bool Equals(object? left, object? right) => ReferenceEquals(left, right);

            public int GetHashCode(object value) => System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(value);
        }

        private static object? ApplyFormatting(string path, object? value, ObjectFlattenerOptions opts) {
            if (value == null) return ApplyNullPolicy(path, null, opts);
            if (opts.Formatters.TryGetValue(path, out var formatter)) {
                return formatter(value);
            }
            return value;
        }

        private static object? ApplyNullPolicy(string path, object? value, ObjectFlattenerOptions opts) {
            return opts.NullPolicy switch {
                NullPolicy.EmptyString => string.Empty,
                NullPolicy.DefaultValue => opts.DefaultValues.TryGetValue(path, out var v) ? v : null,
                _ => null
            };
        }

        private static bool IsSimple(Type type) {
            return type.IsPrimitive || type.IsEnum || type == typeof(string) || type == typeof(decimal) || type == typeof(DateTime) || type == typeof(DateTimeOffset) || type == typeof(TimeSpan) || type == typeof(Guid);
        }

        private static bool ShouldIgnorePath(string path, string[] ignorePaths) {
            for (int i = 0; i < ignorePaths.Length; i++) {
                if (path.StartsWith(ignorePaths[i], StringComparison.OrdinalIgnoreCase)) {
                    return true;
                }
            }

            return false;
        }

        private static ObjectFlattenerProperty[] GetObjectFlattenerProperties(Type type)
            => _propertyCache.GetOrAdd(type, CreateObjectFlattenerProperties);

        private static CollectionMapAccessors GetCollectionMapAccessors(Type type, CollectionColumnMapping map) {
            var key = new CollectionMapAccessorKey(type, map.KeyProperty, map.ValueProperty);
            return _collectionMapAccessorCache.GetOrAdd(key, CreateCollectionMapAccessors);
        }

        [UnconditionalSuppressMessage(
            "Trimming",
            "IL2072",
            Justification = "Collection column mapping is an explicit property-name contract. NativeAOT callers preserve the mapped item model's public properties through the containing generic row model.")]
        private static CollectionMapAccessors CreateCollectionMapAccessors(CollectionMapAccessorKey key) {
            var keyProperty = PublicInstanceProperties.Find(key.ItemType, key.KeyProperty);
            var valueProperty = PublicInstanceProperties.Find(key.ItemType, key.ValueProperty);
            if (keyProperty == null || valueProperty == null ||
                !IsReadableInstanceProperty(keyProperty) || !IsReadableInstanceProperty(valueProperty)) {
                return CollectionMapAccessors.Missing;
            }

            return new CollectionMapAccessors(
                CreateObjectFlattenerPropertyGetter(keyProperty),
                CreateObjectFlattenerPropertyGetter(valueProperty));
        }

        [UnconditionalSuppressMessage(
            "Trimming",
            "IL2067",
            Justification = "The generic Flatten<T> and GetPaths(Type) entry points preserve public properties for the supplied row type. Reflection is limited to reading those public properties and does not generate code at runtime.")]
        private static ObjectFlattenerProperty[] CreateObjectFlattenerProperties(Type type) {
            var properties = PublicInstanceProperties.Get(type)
                .Where(IsReadableInstanceProperty)
                .OrderBy(GetMetadataOrder)
                .ThenBy(p => p.Name, StringComparer.Ordinal)
                .ToArray();
            var result = new ObjectFlattenerProperty[properties.Length];
            for (int i = 0; i < properties.Length; i++) {
                result[i] = new ObjectFlattenerProperty(properties[i], CreateObjectFlattenerPropertyGetter(properties[i]));
            }

            return result;
        }

        internal static int GetMetadataOrder(MemberInfo member) {
            try {
                return member.MetadataToken;
            } catch (InvalidOperationException) {
                return int.MaxValue;
            } catch (NotSupportedException) {
                return int.MaxValue;
            }
        }

        private static ObjectFlattenerPropertyGetter CreateObjectFlattenerPropertyGetter(PropertyInfo property) {
            return row => property.GetValue(row, null);
        }

        private static bool IsReadableInstanceProperty(PropertyInfo property) =>
            property.GetMethod?.IsPublic == true && !property.GetMethod.IsStatic &&
            property.GetIndexParameters().Length == 0;

        private static void BuildPathsWithoutExpansion(string prefix, ObjectFlattenerOptions opts, List<string> paths, HashSet<string> addedPaths, ObjectFlattenerProperty[] props) {
            foreach (var prop in props) {
                var path = string.IsNullOrEmpty(prefix) ? prop.Name : prefix + "." + prop.Name;
                AddTypePathBounded(paths, addedPaths, path, opts);
            }
        }

        private static string LastSegment(string path) {
            if (string.IsNullOrEmpty(path)) return path;
            int i = path.LastIndexOf('.');
            return i >= 0 ? path.Substring(i + 1) : path;
        }

        private static bool LastSegmentEquals(string path, string value) {
            if (string.Equals(path, value, StringComparison.OrdinalIgnoreCase)) {
                return true;
            }

            int start = path.LastIndexOf('.') + 1;
            if (start == 0 || path.Length - start != value.Length) {
                return false;
            }

            return string.Compare(path, start, value, 0, value.Length, StringComparison.OrdinalIgnoreCase) == 0;
        }

        private sealed class ObjectFlattenerProperty {
            private readonly ObjectFlattenerPropertyGetter _getter;

            internal ObjectFlattenerProperty(PropertyInfo property, ObjectFlattenerPropertyGetter getter) {
                Name = property.Name;
                PropertyType = property.PropertyType;
                _getter = getter;
            }

            internal string Name { get; }

            internal Type PropertyType { get; }

            internal object? GetValue(object source) => _getter(source);
        }

        private delegate object? ObjectFlattenerPropertyGetter(object row);

        private readonly struct CollectionMapAccessorKey : IEquatable<CollectionMapAccessorKey> {
            internal CollectionMapAccessorKey(Type itemType, string keyProperty, string valueProperty) {
                ItemType = itemType;
                KeyProperty = keyProperty;
                ValueProperty = valueProperty;
            }

            internal Type ItemType { get; }

            internal string KeyProperty { get; }

            internal string ValueProperty { get; }

            public bool Equals(CollectionMapAccessorKey other)
                => ItemType == other.ItemType
                   && string.Equals(KeyProperty, other.KeyProperty, StringComparison.Ordinal)
                   && string.Equals(ValueProperty, other.ValueProperty, StringComparison.Ordinal);

            public override bool Equals(object? obj)
                => obj is CollectionMapAccessorKey other && Equals(other);

            public override int GetHashCode() {
                unchecked {
                    int hash = ItemType.GetHashCode();
                    hash = (hash * 397) ^ StringComparer.Ordinal.GetHashCode(KeyProperty);
                    hash = (hash * 397) ^ StringComparer.Ordinal.GetHashCode(ValueProperty);
                    return hash;
                }
            }
        }

        private sealed class CollectionMapAccessors {
            internal static readonly CollectionMapAccessors Missing = new CollectionMapAccessors();

            private readonly ObjectFlattenerPropertyGetter? _keyGetter;
            private readonly ObjectFlattenerPropertyGetter? _valueGetter;

            private CollectionMapAccessors() {
            }

            internal CollectionMapAccessors(ObjectFlattenerPropertyGetter keyGetter, ObjectFlattenerPropertyGetter valueGetter) {
                _keyGetter = keyGetter;
                _valueGetter = valueGetter;
                IsValid = true;
            }

            internal bool IsValid { get; }

            internal object? GetKey(object source) => _keyGetter!(source);

            internal object? GetValue(object source) => _valueGetter!(source);
        }

        private readonly struct OrderedPath {
            internal OrderedPath(string path, int originalIndex, int priority) {
                Path = path;
                OriginalIndex = originalIndex;
                Priority = priority;
            }

            internal string Path { get; }

            internal int OriginalIndex { get; }

            internal int Priority { get; }
        }

        private static List<string> ApplyOrdering(List<string> input, ObjectFlattenerOptions opts) {
            if (input == null || input.Count == 0) return new List<string>();

            if ((opts.PinnedFirst == null || opts.PinnedFirst.Length == 0)
                && (opts.PinnedLast == null || opts.PinnedLast.Length == 0)
                && opts.PropertyPriority.Count == 0) {
                return new List<string>(input);
            }

            string[] pinnedFirst = opts.PinnedFirst ?? Array.Empty<string>();
            string[] pinnedLast = opts.PinnedLast ?? Array.Empty<string>();
            var result = new List<string>(input.Count);
            var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // 1) PinnedFirst in the given order
            foreach (var pin in pinnedFirst) {
                var match = input.FirstOrDefault(p => LastSegmentEquals(p, pin));
                if (!string.IsNullOrEmpty(match) && set.Add(match)) result.Add(match);
            }

            // 2) Remaining, grouped by priority ascending
            int GetPriority(string path) {
                if (opts.PropertyPriority.Count == 0) {
                    return 0;
                }

                string segment = LastSegment(path);
                bool hasPath = opts.PropertyPriority.TryGetValue(path, out int pathPriority);
                int segmentPriority = 0;
                bool hasSegment = !string.Equals(path, segment, StringComparison.Ordinal)
                    && opts.PropertyPriority.TryGetValue(segment, out segmentPriority);

                if (hasPath && hasSegment && pathPriority != segmentPriority) {
                    foreach (var priority in opts.PropertyPriority) {
                        if (string.Equals(priority.Key, path, StringComparison.OrdinalIgnoreCase)
                            || string.Equals(priority.Key, segment, StringComparison.OrdinalIgnoreCase)) {
                            return priority.Value;
                        }
                    }
                }

                if (hasPath) return pathPriority;
                if (hasSegment) return segmentPriority;
                return 0;
            }

            var remaining = new List<OrderedPath>(input.Count);
            for (int i = 0; i < input.Count; i++) {
                string path = input[i];
                if (pinnedFirst.Length != 0 && set.Contains(path)) {
                    continue;
                }

                remaining.Add(new OrderedPath(path, i, GetPriority(path)));
            }

            remaining.Sort((left, right) => {
                int priorityComparison = left.Priority.CompareTo(right.Priority);
                return priorityComparison != 0
                    ? priorityComparison
                    : left.OriginalIndex.CompareTo(right.OriginalIndex);
            });

            // 3) PinnedLast moved to the end in the given order
            if (pinnedLast.Length == 0) {
                foreach (var ordered in remaining) if (set.Add(ordered.Path)) result.Add(ordered.Path);
                return result;
            }

            var pinnedLastMatches = new List<string>(pinnedLast.Length);
            foreach (var pin in pinnedLast) {
                foreach (var ordered in remaining) {
                    string path = ordered.Path;
                    if (LastSegmentEquals(path, pin)) {
                        pinnedLastMatches.Add(path);
                        break;
                    }
                }
            }

            if (pinnedLastMatches.Count == 0) {
                foreach (var ordered in remaining) if (set.Add(ordered.Path)) result.Add(ordered.Path);
                return result;
            }

            // Remove pinned-last matches from prioritized
            var pinnedLastSet = new HashSet<string>(pinnedLastMatches, StringComparer.OrdinalIgnoreCase);

            // Merge
            foreach (var ordered in remaining) if (!pinnedLastSet.Contains(ordered.Path) && set.Add(ordered.Path)) result.Add(ordered.Path);
            foreach (var p in pinnedLastMatches) if (set.Add(p)) result.Add(p);

            return result;
        }

        private static List<string> ApplyExplicitColumnOrdering(List<string> input, string[] columns, int maxColumns) {
            var result = new List<string>(Math.Min(input.Count, columns.Length));
            var available = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (string path in input) {
                if (!available.ContainsKey(path)) {
                    available.Add(path, path);
                }
            }
            var added = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string column in columns) {
                if (string.IsNullOrWhiteSpace(column)) {
                    continue;
                }
                if (available.TryGetValue(column, out string? match) && added.Add(match)) {
                    if (result.Count >= maxColumns) {
                        throw CreateRawColumnLimitException("Explicit column resolution", checked(result.Count + 1), maxColumns);
                    }
                    result.Add(match);
                }
            }

            return result;
        }
    }
}
namespace OfficeIMO.Data {
/// <summary>
/// Configuration for mapping a collection of objects into dynamic columns.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class CollectionColumnMapping {
    /// <summary>Property name on the item to use as the header suffix (key).</summary>
    public string KeyProperty { get; set; } = "Name";
    /// <summary>Property name on the item to use as the cell value.</summary>
    public string ValueProperty { get; set; } = "Value";
    /// <summary>
    /// Optional replacement for the collection path in displayed column headers.
    /// Null keeps the collection path; an empty string displays only the item key.
    /// Column selection, formatting and flattened dictionary keys keep their original paths.
    /// </summary>
    public string? HeaderPrefix { get; set; }
}
}
