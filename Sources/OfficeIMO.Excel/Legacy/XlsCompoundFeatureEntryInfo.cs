namespace OfficeIMO.Excel.Legacy {
    /// <summary>
    /// Describes one OLE compound directory entry that belongs to a preserve-only XLS feature.
    /// </summary>
    public sealed class XlsCompoundFeatureEntryInfo {
        /// <summary>
        /// Creates compound feature entry metadata.
        /// </summary>
        public XlsCompoundFeatureEntryInfo(
            string path,
            XlsCompoundFeatureEntryRole role,
            XlsCompoundFeatureEntryObjectType objectType = XlsCompoundFeatureEntryObjectType.Unknown,
            long? sizeBytes = null,
            XlsCompoundFeatureEntryContentKind contentKind = XlsCompoundFeatureEntryContentKind.Unknown) {
            Path = string.IsNullOrWhiteSpace(path) ? throw new ArgumentException("Entry path must not be empty.", nameof(path)) : path;
            Role = role;
            ObjectType = objectType;
            SizeBytes = sizeBytes;
            ContentKind = contentKind;
        }

        /// <summary>Gets the compound directory entry path or name.</summary>
        public string Path { get; }

        /// <summary>Gets the preserve-only role assigned to this compound entry.</summary>
        public XlsCompoundFeatureEntryRole Role { get; }

        /// <summary>Gets the OLE compound directory object type.</summary>
        public XlsCompoundFeatureEntryObjectType ObjectType { get; }

        /// <summary>Gets the stream or storage size declared by the OLE compound directory, when known.</summary>
        public long? SizeBytes { get; }

        /// <summary>Gets the preserve-only content shape of this compound entry.</summary>
        public XlsCompoundFeatureEntryContentKind ContentKind { get; }

        /// <summary>Gets whether this entry is an OLE compound storage.</summary>
        public bool IsStorage => ObjectType == XlsCompoundFeatureEntryObjectType.Storage
            || ObjectType == XlsCompoundFeatureEntryObjectType.RootStorage;

        /// <summary>Gets whether this entry is an OLE compound stream.</summary>
        public bool IsStream => ObjectType == XlsCompoundFeatureEntryObjectType.Stream;
    }
}
