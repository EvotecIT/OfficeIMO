namespace OfficeIMO.Core.Internal {
    /// <summary>
    /// Builds deterministic CFB directory entries from slash-separated stream paths.
    /// </summary>
    internal sealed class OfficeCompoundWriterLayout {
        private const uint NoStream = 0xffffffff;
        private static readonly char[] ReservedCharacters = { '/', '\\', ':', '!' };
        private readonly List<OfficeCompoundWriterEntry> _entries = new List<OfficeCompoundWriterEntry>();

        private OfficeCompoundWriterEntry _lastStorage;

        private OfficeCompoundWriterLayout(OfficeCompoundWriterEntry root) {
            Root = root;
            _lastStorage = root;
        }

        internal OfficeCompoundWriterEntry Root { get; }

        internal IReadOnlyList<OfficeCompoundWriterEntry> Entries => _entries;

        internal IReadOnlyList<OfficeCompoundWriterEntry> Streams { get; private set; } = Array.Empty<OfficeCompoundWriterEntry>();

        internal static OfficeCompoundWriterLayout Create(IReadOnlyList<OfficeCompoundStream> streams,
            OfficeCompoundFile? source = null,
            IReadOnlyCollection<string>? removedPaths = null) {
            var root = new OfficeCompoundWriterEntry("Root Entry", string.Empty, 5, null);
            var layout = new OfficeCompoundWriterLayout(root);
            if (source != null) {
                root.ApplyMetadata(source.RootEntry);
                foreach (OfficeCompoundFileEntry storage in source.Entries.Where(entry =>
                             entry.ObjectType == 1 && !entry.IsFallback
                             && !IsRemoved(entry.Path, removedPaths))
                         .OrderBy(entry => entry.Path.Count(character => character == '/'))
                         .ThenBy(entry => entry.Path, StringComparer.OrdinalIgnoreCase)) {
                    layout.AddStorage(storage.Path);
                }
            }
            foreach (OfficeCompoundStream stream in streams) layout.AddStream(stream);
            if (source != null) layout.ApplyMetadata(source);
            layout.AssignDirectoryEntries();
            layout.AssignTreeLinks(root);
            return layout;
        }

        private static bool IsRemoved(string path, IReadOnlyCollection<string>? removedPaths) {
            if (removedPaths == null) return false;
            foreach (string removedPath in removedPaths) {
                if (string.Equals(path, removedPath, StringComparison.OrdinalIgnoreCase)
                    || path.StartsWith(removedPath + "/", StringComparison.OrdinalIgnoreCase)) {
                    return true;
                }
            }
            return false;
        }

        private void AddStorage(string storagePath) {
            string normalized = storagePath.Replace('\\', '/').Trim('/');
            if (normalized.Length == 0) return;
            string[] segments = normalized.Split(new[] { '/' }, StringSplitOptions.RemoveEmptyEntries);
            OfficeCompoundWriterEntry parent = Root;
            string path = string.Empty;
            foreach (string name in segments) {
                ValidateName(name);
                path = path.Length == 0 ? name : string.Concat(path, "/", name);
                OfficeCompoundWriterEntry? existing = parent.FindChild(name);
                if (existing != null) {
                    if (existing.ObjectType != 1) {
                        throw new ArgumentException(string.Concat("Conflicting compound storage path '", path, "'."),
                            nameof(storagePath));
                    }
                    parent = existing;
                    continue;
                }
                var created = new OfficeCompoundWriterEntry(name, path, 1, null);
                parent.AddChild(created);
                parent = created;
            }
        }

        private void ApplyMetadata(OfficeCompoundFile source) {
            var metadata = source.Entries.Where(entry => !entry.IsFallback)
                .GroupBy(entry => entry.Path, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(group => group.Key, group => group.First(), StringComparer.OrdinalIgnoreCase);
            ApplyMetadata(Root, metadata);
        }

        private static void ApplyMetadata(OfficeCompoundWriterEntry entry,
            IReadOnlyDictionary<string, OfficeCompoundFileEntry> metadata) {
            if (entry.Path.Length > 0 && metadata.TryGetValue(entry.Path, out OfficeCompoundFileEntry? sourceEntry)) {
                entry.ApplyMetadata(sourceEntry);
            }
            foreach (OfficeCompoundWriterEntry child in entry.Children) ApplyMetadata(child, metadata);
        }

        private void AddStream(OfficeCompoundStream stream) {
            string normalized = stream.Name.Replace('\\', '/').Trim('/');
            if (normalized.Length == 0) throw new ArgumentException("Compound stream path is required.", nameof(stream));
            // Writers add the streams of one storage together, so the last storage is usually the right one.
            int separator = normalized.LastIndexOf('/');
            if (separator < 0) {
                AddStreamEntry(Root, normalized, normalized, stream);
                return;
            }
            if (separator == _lastStorage.Path.Length && normalized.StartsWith(_lastStorage.Path, StringComparison.Ordinal)) {
                AddStreamEntry(_lastStorage, normalized.Substring(separator + 1), normalized, stream);
                return;
            }
            string[] segments = normalized.Split(new[] { '/' }, StringSplitOptions.RemoveEmptyEntries);
            OfficeCompoundWriterEntry parent = Root;
            string path = string.Empty;
            for (int i = 0; i + 1 < segments.Length; i++) {
                string name = segments[i];
                ValidateName(name);
                path = path.Length == 0 ? name : string.Concat(path, "/", name);
                OfficeCompoundWriterEntry? existing = parent.FindChild(name);
                if (existing == null) {
                    existing = new OfficeCompoundWriterEntry(name, path, 1, null);
                    parent.AddChild(existing);
                } else if (existing.ObjectType != 1) {
                    throw CreateConflict(path);
                }
                parent = existing;
            }
            string streamName = segments[segments.Length - 1];
            AddStreamEntry(parent, streamName, normalized.Length == path.Length + 1 + streamName.Length
                ? normalized
                : string.Concat(path, "/", streamName), stream);
            _lastStorage = parent;
        }

        private static void AddStreamEntry(OfficeCompoundWriterEntry storage, string name, string path, OfficeCompoundStream stream) {
            ValidateName(name);
            if (storage.FindChild(name) != null) throw CreateConflict(path);
            storage.AddChild(new OfficeCompoundWriterEntry(name, path, 2, stream));
        }

        private static ArgumentException CreateConflict(string path) =>
            new ArgumentException(string.Concat("Duplicate or conflicting compound path '", path, "'."), "stream");

        private void AssignDirectoryEntries() {
            _entries.Clear();
            AssignDirectoryEntry(Root);
            Streams = _entries.Where(entry => entry.ObjectType == 2).ToArray();
        }

        private void AssignDirectoryEntry(OfficeCompoundWriterEntry entry) {
            entry.DirectoryIndex = _entries.Count;
            _entries.Add(entry);
            if (entry.Children.Count == 0) return;
            entry.SortChildren();
            foreach (OfficeCompoundWriterEntry child in entry.Children) AssignDirectoryEntry(child);
        }

        /// <summary>
        /// Visits the streams in the order of their paths without regard to case, which is the order of their sectors.
        /// Sorting one storage at a time gives that order and compares the names only.
        /// </summary>
        internal void VisitStreamsByPath(Action<OfficeCompoundWriterEntry> visit) => VisitStreamsByPath(Root, visit);

        private static void VisitStreamsByPath(OfficeCompoundWriterEntry storage, Action<OfficeCompoundWriterEntry> visit) {
            OfficeCompoundWriterEntry[] children = storage.Children.ToArray();
            Array.Sort(children, ComparePaths);
            foreach (OfficeCompoundWriterEntry child in children) {
                if (child.ObjectType == 2) visit(child);
                else VisitStreamsByPath(child, visit);
            }
        }

        /// <summary>Compares siblings as their paths compare, where the name of a storage is followed by a slash.</summary>
        private static int ComparePaths(OfficeCompoundWriterEntry left, OfficeCompoundWriterEntry right) {
            int common = Math.Min(left.Name.Length, right.Name.Length);
            int order = string.Compare(left.Name, 0, right.Name, 0, common, StringComparison.OrdinalIgnoreCase);
            return order != 0 ? order : GetPathCharacter(left, common).CompareTo(GetPathCharacter(right, common));
        }

        private static int GetPathCharacter(OfficeCompoundWriterEntry entry, int index) =>
            index < entry.Name.Length ? entry.Name[index] : entry.ObjectType == 1 ? '/' : -1;

        private void AssignTreeLinks(OfficeCompoundWriterEntry storage) {
            // The directory entries were numbered in this order.
            IReadOnlyList<OfficeCompoundWriterEntry> children = storage.Children;
            storage.ChildId = BuildBalancedTree(children, 0, children.Count - 1);
            foreach (OfficeCompoundWriterEntry child in children) {
                if (child.ObjectType == 1) AssignTreeLinks(child);
            }
        }

        private static uint BuildBalancedTree(IReadOnlyList<OfficeCompoundWriterEntry> entries, int first, int last) {
            if (first > last) return NoStream;
            int middle = first + ((last - first) / 2);
            OfficeCompoundWriterEntry entry = entries[middle];
            entry.LeftSiblingId = BuildBalancedTree(entries, first, middle - 1);
            entry.RightSiblingId = BuildBalancedTree(entries, middle + 1, last);
            return unchecked((uint)entry.DirectoryIndex);
        }

        private static void ValidateName(string name) {
            if (name.Length == 0) throw new ArgumentException("Compound entry name is required.", nameof(name));
            if (name.Length > 31) throw new ArgumentException("Compound entry names cannot exceed 31 UTF-16 characters.", nameof(name));
            if (name.IndexOfAny(ReservedCharacters) >= 0) {
                throw new ArgumentException(string.Concat("Compound entry name '", name, "' contains a reserved character."), nameof(name));
            }
        }
    }

    internal sealed class OfficeCompoundWriterEntry {
        // Most entries are streams, which have no children.
        private Dictionary<string, OfficeCompoundWriterEntry>? _childrenByName;
        private List<OfficeCompoundWriterEntry>? _children;

        internal OfficeCompoundWriterEntry(string name, string path, byte objectType, OfficeCompoundStream? stream) {
            Name = name;
            Path = path;
            ObjectType = objectType;
            Stream = stream;
        }

        internal string Name { get; }

        internal string Path { get; }

        internal byte ObjectType { get; }

        internal OfficeCompoundStream? Stream { get; }

        internal IReadOnlyList<OfficeCompoundWriterEntry> Children =>
            _children ?? (IReadOnlyList<OfficeCompoundWriterEntry>)Array.Empty<OfficeCompoundWriterEntry>();

        // Names of siblings are unique without regard to case, so the order has no ties.
        internal void SortChildren() => _children?.Sort((left, right) =>
            OfficeCompoundDirectoryNameComparer.Instance.Compare(left.Name, right.Name));

        internal OfficeCompoundWriterEntry? FindChild(string name) =>
            _childrenByName != null && _childrenByName.TryGetValue(name, out OfficeCompoundWriterEntry? child)
                ? child
                : null;

        internal void AddChild(OfficeCompoundWriterEntry child) {
            _childrenByName ??= new Dictionary<string, OfficeCompoundWriterEntry>(StringComparer.OrdinalIgnoreCase);
            _children ??= new List<OfficeCompoundWriterEntry>();
            // Callers look the name up first, so a duplicate cannot reach this point.
            _childrenByName.Add(child.Name, child);
            _children.Add(child);
        }

        internal Guid ClassId { get; private set; }

        internal uint StateBits { get; private set; }

        internal ulong CreationTime { get; private set; }

        internal ulong ModifiedTime { get; private set; }

        internal void ApplyMetadata(OfficeCompoundFileEntry entry) {
            ClassId = entry.ClassId;
            StateBits = entry.StateBits;
            CreationTime = entry.CreationTime;
            ModifiedTime = entry.ModifiedTime;
        }

        internal int DirectoryIndex { get; set; }

        internal uint LeftSiblingId { get; set; } = 0xffffffff;

        internal uint RightSiblingId { get; set; } = 0xffffffff;

        internal uint ChildId { get; set; } = 0xffffffff;
    }

    internal sealed class OfficeCompoundDirectoryNameComparer : IComparer<string> {
        internal static OfficeCompoundDirectoryNameComparer Instance { get; } = new OfficeCompoundDirectoryNameComparer();

        public int Compare(string? left, string? right) {
            int length = (left?.Length ?? 0).CompareTo(right?.Length ?? 0);
            if (length != 0) return length;
            int ignoreCase = StringComparer.OrdinalIgnoreCase.Compare(left, right);
            return ignoreCase != 0 ? ignoreCase : StringComparer.Ordinal.Compare(left, right);
        }
    }
}
