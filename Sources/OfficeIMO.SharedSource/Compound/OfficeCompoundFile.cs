using System.Threading;

#if OFFICEIMO_READER_CORE
namespace OfficeIMO.Reader.Internal.Compound {
#else
namespace OfficeIMO.Core.Internal {
#endif
    /// <summary>
    /// Represents an OLE compound document container with decoded stream bytes and directory entries.
    /// </summary>
    internal sealed class OfficeCompoundFile {
        private readonly Func<IReadOnlyList<OfficeCompoundFileEntry>>? _readEntries;
        private IReadOnlyList<OfficeCompoundFileEntry>? _entries;
        private IReadOnlyList<string>? _storagePaths;

        internal OfficeCompoundFile(
            IReadOnlyDictionary<string, byte[]> streams,
            IReadOnlyList<OfficeCompoundFileEntry> entries,
            OfficeCompoundFileEntry rootEntry) {
            Streams = streams;
            _entries = entries;
            RootEntry = rootEntry;
        }

        /// <summary>
        /// Creates a container whose entries are built and sorted when <see cref="Entries"/> is first read, since many
        /// readers need the streams only. <paramref name="readEntries"/> returns equal lists on every call.
        /// </summary>
        internal OfficeCompoundFile(
            IReadOnlyDictionary<string, byte[]> streams,
            Func<IReadOnlyList<OfficeCompoundFileEntry>> readEntries,
            IReadOnlyList<string> storagePaths,
            OfficeCompoundFileEntry rootEntry) {
            Streams = streams;
            _readEntries = readEntries;
            _storagePaths = storagePaths;
            RootEntry = rootEntry;
        }

        internal IReadOnlyDictionary<string, byte[]> Streams { get; }

        /// <summary>
        /// The lengths of the streams that <see cref="OfficeCompoundReadOptions.LeaveOutStream"/> left out, or null without any.
        /// Those are empty in <see cref="Streams"/>.
        /// </summary>
        internal IReadOnlyDictionary<string, long>? LeftOutLengths { get; init; }

        internal IReadOnlyList<OfficeCompoundFileEntry> Entries {
            get {
                IReadOnlyList<OfficeCompoundFileEntry>? entries = Volatile.Read(ref _entries);
                if (entries != null) return entries;
                // Concurrent first readers build equal lists, and all of them keep the one stored first.
                entries = _readEntries!();
                return Interlocked.CompareExchange(ref _entries, entries, null) ?? entries;
            }
        }

        /// <summary>
        /// The paths of the storages reachable from the root, in no particular order beyond a stable one: the storages of
        /// <see cref="Entries"/> without its fallback entries.
        /// </summary>
        internal IReadOnlyList<string> StoragePaths =>
            _storagePaths ??= Entries.Where(entry => entry.IsStorage && !entry.IsFallback).Select(entry => entry.Path).ToArray();

        internal OfficeCompoundFileEntry RootEntry { get; }
    }
}
