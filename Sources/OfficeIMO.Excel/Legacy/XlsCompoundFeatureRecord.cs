namespace OfficeIMO.Excel.Legacy {
    /// <summary>
    /// Describes a preserve-only feature discovered in the XLS compound container.
    /// </summary>
    public sealed class XlsCompoundFeatureRecord {
        /// <summary>
        /// Creates compound feature metadata.
        /// </summary>
        public XlsCompoundFeatureRecord(
            XlsCompoundFeatureRecordKind kind,
            IReadOnlyList<string> entries,
            IReadOnlyDictionary<string, XlsCompoundFeatureEntryRole>? entryRoles = null,
            IReadOnlyDictionary<string, long>? entrySizes = null,
            IReadOnlyDictionary<string, XlsCompoundFeatureEntryObjectType>? entryObjectTypes = null,
            IReadOnlyDictionary<string, XlsCompoundFeatureEntryContentKind>? entryContentKinds = null) {
            Kind = kind;
            Entries = entries?.ToArray() ?? throw new ArgumentNullException(nameof(entries));
            var roles = new Dictionary<string, XlsCompoundFeatureEntryRole>(StringComparer.OrdinalIgnoreCase);
            if (entryRoles != null) {
                foreach (KeyValuePair<string, XlsCompoundFeatureEntryRole> role in entryRoles) {
                    roles[role.Key] = role.Value;
                }
            }

            EntryRoles = roles;
            var sizes = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
            if (entrySizes != null) {
                foreach (KeyValuePair<string, long> size in entrySizes) {
                    sizes[size.Key] = size.Value;
                }
            }

            EntrySizes = sizes;
            var objectTypes = new Dictionary<string, XlsCompoundFeatureEntryObjectType>(StringComparer.OrdinalIgnoreCase);
            if (entryObjectTypes != null) {
                foreach (KeyValuePair<string, XlsCompoundFeatureEntryObjectType> objectType in entryObjectTypes) {
                    objectTypes[objectType.Key] = objectType.Value;
                }
            }

            EntryObjectTypes = objectTypes;
            var contentKinds = new Dictionary<string, XlsCompoundFeatureEntryContentKind>(StringComparer.OrdinalIgnoreCase);
            if (entryContentKinds != null) {
                foreach (KeyValuePair<string, XlsCompoundFeatureEntryContentKind> contentKind in entryContentKinds) {
                    contentKinds[contentKind.Key] = contentKind.Value;
                }
            }

            EntryContentKinds = contentKinds;
            EntryDetails = Entries
                .Select(entry => new XlsCompoundFeatureEntryInfo(
                    entry,
                    EntryRoles.TryGetValue(entry, out XlsCompoundFeatureEntryRole role) ? role : XlsCompoundFeatureEntryRole.Unknown,
                    EntryObjectTypes.TryGetValue(entry, out XlsCompoundFeatureEntryObjectType objectType) ? objectType : XlsCompoundFeatureEntryObjectType.Unknown,
                    EntrySizes.TryGetValue(entry, out long size) ? size : null,
                    EntryContentKinds.TryGetValue(entry, out XlsCompoundFeatureEntryContentKind contentKind) ? contentKind : XlsCompoundFeatureEntryContentKind.Unknown))
                .ToArray();
        }

        /// <summary>Gets the compound feature kind.</summary>
        public XlsCompoundFeatureRecordKind Kind { get; }

        /// <summary>Gets matching compound directory entry paths or names.</summary>
        public IReadOnlyList<string> Entries { get; }

        /// <summary>Gets matching compound directory entry roles keyed by entry path or name.</summary>
        public IReadOnlyDictionary<string, XlsCompoundFeatureEntryRole> EntryRoles { get; }

        /// <summary>Gets matching compound directory entry declared sizes keyed by entry path or name.</summary>
        public IReadOnlyDictionary<string, long> EntrySizes { get; }

        /// <summary>Gets matching compound directory entry object types keyed by entry path or name.</summary>
        public IReadOnlyDictionary<string, XlsCompoundFeatureEntryObjectType> EntryObjectTypes { get; }

        /// <summary>Gets matching compound directory entry content shapes keyed by entry path or name.</summary>
        public IReadOnlyDictionary<string, XlsCompoundFeatureEntryContentKind> EntryContentKinds { get; }

        /// <summary>Gets typed metadata for matching compound directory entries.</summary>
        public IReadOnlyList<XlsCompoundFeatureEntryInfo> EntryDetails { get; }

        /// <summary>Gets the total declared byte size of matching compound directory entries with known sizes.</summary>
        public long EntryByteCount => EntryDetails
            .Where(entry => entry.SizeBytes.HasValue)
            .Sum(entry => entry.SizeBytes!.Value);

        /// <summary>Gets VBA module stream names discovered in this compound feature.</summary>
        public IReadOnlyList<string> VbaModuleNames => EntryDetails
            .Where(entry => entry.Role == XlsCompoundFeatureEntryRole.VbaModuleStream)
            .Select(entry => GetEntryLeafName(entry.Path))
            .ToArray();

        /// <summary>Gets the number of VBA module streams discovered in this compound feature.</summary>
        public int VbaModuleCount => VbaModuleNames.Count;

        /// <summary>Gets the total declared byte size of VBA module streams with known sizes.</summary>
        public long VbaModuleByteCount => EntryDetails
            .Where(entry => entry.Role == XlsCompoundFeatureEntryRole.VbaModuleStream && entry.SizeBytes.HasValue)
            .Sum(entry => entry.SizeBytes!.Value);

        private static string GetEntryLeafName(string entry) {
            int slashIndex = entry.LastIndexOf('/');
            int backslashIndex = entry.LastIndexOf('\\');
            int separatorIndex = Math.Max(slashIndex, backslashIndex);
            return separatorIndex >= 0 && separatorIndex + 1 < entry.Length ? entry.Substring(separatorIndex + 1) : entry;
        }
    }
}
