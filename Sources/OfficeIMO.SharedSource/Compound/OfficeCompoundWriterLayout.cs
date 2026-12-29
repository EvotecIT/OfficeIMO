namespace OfficeIMO.Core.Internal {
    /// <summary>
    /// Builds deterministic CFB directory entries from slash-separated stream paths.
    /// </summary>
    internal sealed class OfficeCompoundWriterLayout {
        private const uint NoStream = 0xffffffff;
        private static readonly char[] ReservedCharacters = { '/', '\\', ':', '!' };
        private readonly List<OfficeCompoundWriterEntry> _entries;

        private OfficeCompoundWriterEntry _lastStorage;

        private OfficeCompoundWriterLayout(OfficeCompoundWriterEntry root, int streamCount) {
            _entries = new List<OfficeCompoundWriterEntry>(streamCount + 8);
            Root = root;
            _lastStorage = root;
            root.ReserveChildren(streamCount);
        }

        internal OfficeCompoundWriterEntry Root { get; }

        internal IReadOnlyList<OfficeCompoundWriterEntry> Entries => _entries;

        internal IReadOnlyList<OfficeCompoundWriterEntry> Streams { get; private set; } = Array.Empty<OfficeCompoundWriterEntry>();

        internal static OfficeCompoundWriterLayout Create(IReadOnlyList<OfficeCompoundStream> streams,
            OfficeCompoundFile? source = null,
            IReadOnlyCollection<string>? removedPaths = null) {
            var root = new OfficeCompoundWriterEntry("Root Entry", string.Empty, 5, null);
            var layout = new OfficeCompoundWriterLayout(root, streams.Count);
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
                OfficeCompoundWriterEntry? existing = parent.FindStorage(name);
                if (existing != null) {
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
                OfficeCompoundWriterEntry? existing = parent.FindStorage(name);
                if (existing == null) {
                    existing = new OfficeCompoundWriterEntry(name, path, 1, null);
                    parent.AddChild(existing);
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
            storage.AddChild(new OfficeCompoundWriterEntry(name, path, 2, stream));
        }

        private void AssignDirectoryEntries() {
            AssignDirectoryEntry(Root);
            var streams = new List<OfficeCompoundWriterEntry>(_entries.Count);
            foreach (OfficeCompoundWriterEntry entry in _entries) {
                if (entry.ObjectType == 2) streams.Add(entry);
            }
            Streams = streams;
        }

        private void AssignDirectoryEntry(OfficeCompoundWriterEntry entry) {
            entry.DirectoryIndex = _entries.Count;
            _entries.Add(entry);
            entry.SortChildren();
            foreach (OfficeCompoundWriterEntry child in entry.Children) AssignDirectoryEntry(child);
        }

        /// <summary>
        /// Visits the streams in the order of their paths without regard to case, which is the order of their sectors.
        /// </summary>
        internal void VisitStreamsByPath(Action<OfficeCompoundWriterEntry> visit) => VisitStreamsByPath(Root, visit);

        private static void VisitStreamsByPath(OfficeCompoundWriterEntry storage, Action<OfficeCompoundWriterEntry> visit) {
            foreach (OfficeCompoundWriterEntry child in storage.ChildrenByPath) {
                if (child.ObjectType == 2) visit(child);
                else VisitStreamsByPath(child, visit);
            }
        }

        private void AssignTreeLinks(OfficeCompoundWriterEntry storage) {
            // The directory entries were numbered in this order.
            OfficeCompoundWriterEntry[] children = storage.Children;
            storage.ChildId = BuildBalancedTree(children, 0, children.Length - 1);
            foreach (OfficeCompoundWriterEntry child in children) {
                if (child.ObjectType == 1) AssignTreeLinks(child);
            }
        }

        private static uint BuildBalancedTree(OfficeCompoundWriterEntry[] entries, int first, int last) {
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
        private static readonly Comparer<OfficeCompoundWriterEntry> PathComparer = Comparer<OfficeCompoundWriterEntry>.Create(ComparePaths);
        // Most entries are streams, which have no children. Only storages are looked up while paths are added.
        private Dictionary<string, OfficeCompoundWriterEntry>? _storagesByName;
        private List<OfficeCompoundWriterEntry>? _added;
        private OfficeCompoundWriterEntry[]? _children;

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

        /// <summary>The children in the order of the directory tree once they are sorted, and as they were added before.</summary>
        internal OfficeCompoundWriterEntry[] Children =>
            _children ?? _added?.ToArray() ?? Array.Empty<OfficeCompoundWriterEntry>();

        /// <summary>The sorted children in the order of their paths.</summary>
        internal OfficeCompoundWriterEntry[] ChildrenByPath { get; private set; } = Array.Empty<OfficeCompoundWriterEntry>();

        /// <summary>
        /// Sorts the children by path, and from that by directory order, which puts shorter names first and agrees with the
        /// path order among names of one length. Names must be unique without regard to case.
        /// </summary>
        internal void SortChildren() {
            if (_added == null) return;
            OfficeCompoundWriterEntry[] byPath = _added.ToArray();
            SortByPath(byPath, new ulong[byPath.Length], 0, byPath.Length);
            var lengths = new long[byPath.Length];
            bool sameLength = true;
            for (int index = 0; index < byPath.Length; index++) {
                lengths[index] = (long)byPath[index].Name.Length << 32 | (uint)index;
                sameLength &= byPath[index].Name.Length == byPath[0].Name.Length;
            }
            OfficeCompoundWriterEntry[] children = byPath;
            if (!sameLength) {
                children = (OfficeCompoundWriterEntry[])byPath.Clone();
                Array.Sort(lengths, children);
            }
            for (int index = 1; index < children.Length; index++) {
                if (string.Equals(children[index - 1].Name, children[index].Name, StringComparison.OrdinalIgnoreCase)) {
                    throw new ArgumentException(string.Concat("Duplicate or conflicting compound path '", children[index].Path, "'."), "stream");
                }
            }
            ChildrenByPath = byPath;
            _children = children;
        }

        // Names of siblings mostly share a prefix and differ in the few characters after it, so those are compared as numbers.
        private static void SortByPath(OfficeCompoundWriterEntry[] entries, ulong[] keys, int start, int count) {
            if (count < 2) return;
            string first = entries[start].Name;
            int prefix = first.Length;
            for (int index = 1; index < count; index++) {
                string name = entries[start + index].Name;
                int length = Math.Min(prefix, name.Length);
                prefix = 0;
                while (prefix < length && name[prefix] == first[prefix]) prefix++;
            }
            bool comparable = true;
            for (int index = 0; index < count && comparable; index++) {
                OfficeCompoundWriterEntry entry = entries[start + index];
                ulong key = 0;
                for (int offset = 0; offset < 8; offset++) {
                    int character = GetPathCharacter(entry, prefix + offset);
                    if (character is 0 or > 127) comparable = false;
                    if (character is >= 'a' and <= 'z') character -= 'a' - 'A';
                    key = key << 8 | (uint)Math.Max(0, character);
                }
                keys[start + index] = key;
            }
            if (!comparable) {
                Array.Sort(entries, start, count, PathComparer);
                return;
            }
            Array.Sort(keys, entries, start, count);
            for (int run = start; run < start + count;) {
                int end = run + 1;
                while (end < start + count && keys[end] == keys[run]) end++;
                // Names that differ in case only within the prefix do not get any further this way.
                if (end - run == count) Array.Sort(entries, start, count, PathComparer);
                else SortByPath(entries, keys, run, end - run);
                run = end;
            }
        }

        /// <summary>Compares siblings as their paths compare, where the name of a storage is followed by a slash.</summary>
        private static int ComparePaths(OfficeCompoundWriterEntry left, OfficeCompoundWriterEntry right) {
            int common = Math.Min(left.Name.Length, right.Name.Length);
            int order = string.Compare(left.Name, 0, right.Name, 0, common, StringComparison.OrdinalIgnoreCase);
            return order != 0 ? order : GetPathCharacter(left, common).CompareTo(GetPathCharacter(right, common));
        }

        private static int GetPathCharacter(OfficeCompoundWriterEntry entry, int index) =>
            index < entry.Name.Length ? entry.Name[index] : index == entry.Name.Length && entry.ObjectType == 1 ? '/' : -1;

        internal OfficeCompoundWriterEntry? FindStorage(string name) =>
            _storagesByName != null && _storagesByName.TryGetValue(name, out OfficeCompoundWriterEntry? child)
                ? child
                : null;

        /// <summary>Makes room for the children of a storage that is about to get many.</summary>
        internal void ReserveChildren(int count) => _added = new List<OfficeCompoundWriterEntry>(count);

        internal void AddChild(OfficeCompoundWriterEntry child) {
            (_added ??= new List<OfficeCompoundWriterEntry>()).Add(child);
            if (child.ObjectType != 1) return;
            // Callers look the name up first, so a duplicate cannot reach this point.
            _storagesByName ??= new Dictionary<string, OfficeCompoundWriterEntry>(StringComparer.OrdinalIgnoreCase);
            _storagesByName.Add(child.Name, child);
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

        /// <summary>Where the writer placed the stream: its sectors are 64 bytes long in the mini stream and 512 bytes outside.</summary>
        internal bool IsMiniStream { get; set; }

        internal int SectorCount { get; set; }

        internal uint StartSector { get; set; } = 0xfffffffe;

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
