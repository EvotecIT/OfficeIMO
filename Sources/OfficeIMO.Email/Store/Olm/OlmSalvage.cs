using System.Buffers.Binary;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Email.Store;

/// <summary>
/// Recovers an OLM archive whose ZIP structure is damaged. Entries come from the central directory when it is
/// intact and from local entry headers otherwise; each entry is verified against its CRC-32 before it is copied to
/// a rebuilt archive inside the destination root, which the normal OLM reader then projects.
/// </summary>
internal sealed class OlmSalvage {
    private const uint LocalHeaderSignature = 0x04034b50;
    private const uint CentralHeaderSignature = 0x02014b50;
    private const uint EndOfCentralDirectorySignature = 0x06054b50;
    private const uint DataDescriptorSignature = 0x08074b50;
    private const uint Zip64EndOfCentralDirectorySignature = 0x06064b50;
    // Bounds what one entry path costs the folder catalog, which keeps every prefix of every path.
    private const int MaximumEntryPathLength = 4096;
    // A UTF-8 name of MaximumEntryPathLength characters needs at most four bytes per character.
    private const int MaximumEntryNameBytes = MaximumEntryPathLength * 4;
    // Bounds the entry names held at once while the archive is cataloged.
    private const long MaximumRetainedNameBytes = 128L * 1024 * 1024;
    private const long DescriptorSearchAllowance = 1024 * 1024;
    private const long PayloadReadAllowance = 64L * 1024 * 1024;
    // Text of mail and calendars shrinks to a tenth or a twentieth in a ZIP, so a real archive stays far below this.
    private const long DecodedBytesPerInputByte = 100;
    // Lets a small archive hold a large attachment that compresses unusually well, such as an uncompressed picture.
    private const long DecodedBytesAllowance = 256L * 1024 * 1024;
    private const int LocalHeaderLength = 30;
    private const int SearchBufferLength = 1 << 16;
    private const string ItemPrefix = "olm:item:";

    private readonly Stream _source;
    private readonly string _archiveName;
    private readonly EmailStoreSalvageOptions _options;
    private readonly EmailStoreReaderOptions _limits;
    private readonly EmailStoreSalvageWriter _output;
    private readonly CancellationToken _cancellationToken;
    private readonly long _length;
    private readonly List<EmailDiagnostic> _diagnostics = new List<EmailDiagnostic>();
    private readonly Dictionary<string, long> _entryOffsets = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, long> _damagedEntries = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, Repair> _repairedEntries = new Dictionary<string, Repair>(StringComparer.OrdinalIgnoreCase);
    private readonly List<EmailStoreSalvageEntry> _results = new List<EmailStoreSalvageEntry>();
    // Entries that could not supply records; they join the item outcomes in source order before the outcome bound.
    private readonly List<EmailStoreSalvageEntry> _failures = new List<EmailStoreSalvageEntry>();
    // Records of a repaired entry that were left out, by their position in the source entry.
    private readonly Dictionary<string, List<int>> _omittedRecords = new Dictionary<string, List<int>>(StringComparer.OrdinalIgnoreCase);
    // Decoded bytes the whole recovery may produce, and what that bound is called in a report.
    private readonly long _decodedLimit;
    private readonly string _decodedLimitName;
    private long _decodedBytes;
    private int _itemsAdmitted;
    private long _rebuiltBytes;
    private long _largestRebuiltEntry;
    private long _largestRepairedXml;
    private readonly HashSet<string> _recoveredPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    private bool _stoppedAtLimit;
    private bool _discoveryCompleted = true;
    private long _retainedNameBytes;
    // Bytes the data-descriptor search may examine across the whole scan. An intact archive needs about one pass
    // over its unsized entries' data, and each entry whose descriptor is lost costs up to two passes over the rest
    // of the file; the bound keeps many such entries from rescanning the file each time.
    private long _descriptorSearchBudget;
    private bool _descriptorSearchExhausted;
    // False headers can each claim the rest of the file. Entries that do not overlap are read a few times at most.
    private long _payloadReadBudget;
    private bool _payloadReadsExhausted;

    internal OlmSalvage(Stream source, string? sourceName, EmailStoreSalvageOptions options,
        EmailStoreSalvageWriter output, CancellationToken cancellationToken) {
        _source = source;
        _options = options;
        _limits = options.ReaderOptions;
        _output = output;
        _cancellationToken = cancellationToken;
        _length = source.Length;
        _descriptorSearchBudget = 4 * _length + DescriptorSearchAllowance;
        _payloadReadBudget = 8 * _length + PayloadReadAllowance;
        long inputLimit = _length > (long.MaxValue - DecodedBytesAllowance) / DecodedBytesPerInputByte
            ? long.MaxValue : _length * DecodedBytesPerInputByte + DecodedBytesAllowance;
        _decodedLimit = Math.Min(_limits.MaxArchiveDecodedBytes, inputLimit);
        _decodedLimitName = _limits.MaxArchiveDecodedBytes <= inputLimit ? nameof(EmailStoreReaderOptions.MaxArchiveDecodedBytes)
            : "the " + inputLimit.ToString(CultureInfo.InvariantCulture) + " decoded bytes that recovery allows for a file of this size";
        string baseName = string.IsNullOrWhiteSpace(sourceName)
            ? "Archive" : Path.GetFileNameWithoutExtension(sourceName) ?? "Archive";
        _archiveName = (baseName.Length == 0 ? "Archive" : baseName) + ".olm";
    }

    internal EmailStoreSalvageReport Run() {
        // Offsets are absolute within the archive, so scanning starts at its origin whatever the caller's position.
        _source.Position = 0;
        List<ZipEntry> entries = ReadCentralDirectory() ?? ScanLocalHeaders();
        using (FileStream rebuilt = _output.CreateSpill(".olm", deleteOnClose: true)) {
            using (var archive = new ZipArchive(rebuilt, ZipArchiveMode.Create, leaveOpen: true)) {
                foreach (ZipEntry entry in entries) {
                    _cancellationToken.ThrowIfCancellationRequested();
                    CopyEntry(entry, archive);
                }
            }
            rebuilt.Position = 0;
            ExportItems(rebuilt);
        }
        EmailStoreSalvageEntry[] ordered = _results.ToArray();
        string? manifest = _output.WriteManifest(ordered, _diagnostics);
        return new EmailStoreSalvageReport(EmailStoreFormat.Olm, _output.Root, manifest, _stoppedAtLimit,
            Array.AsReadOnly(ordered), _diagnostics.ToArray(), _discoveryCompleted);
    }

    private List<ZipEntry>? ReadCentralDirectory() {
        var records = new BoundedDirectoryRecords(this);
        OfficeArchiveSafety.ZipCentralDirectoryScanResult scan;
        try {
            scan = OfficeArchiveSafety.ScanZipCentralDirectoryForExtraction(_source, _length,
                _limits.MaxArchiveEntries, records, _cancellationToken);
        } catch (Exception exception) when (exception is InvalidDataException || exception is IOException) {
            scan = OfficeArchiveSafety.ZipCentralDirectoryScanResult.Invalid(exception.Message);
        }
        if (!scan.IsValid || scan.LimitExceeded) {
            Add(scan.LimitExceeded ? "EMAIL_STORE_OLM_SALVAGE_DIRECTORY_LIMIT" : "EMAIL_STORE_OLM_SALVAGE_DIRECTORY_UNREADABLE",
                (scan.LimitExceeded
                    ? "The central directory lists more entries than " + nameof(EmailStoreReaderOptions.MaxArchiveEntries) + "."
                    : "The ZIP central directory is missing or damaged (" + (scan.Error ?? "unreadable") + ").") +
                " Entries are recovered from their local headers.",
                OfficeDiagnosticSeverity.Warning, null);
            return DiscardDirectory();
        }
        var entries = new List<ZipEntry>(records.Count);
        var header = new byte[LocalHeaderLength];
        foreach (DirectoryRecord record in records.Records) {
            _cancellationToken.ThrowIfCancellationRequested();
            // A directory that points at a missing or different local header cannot be trusted for any entry, so
            // every entry is recovered from its own local header instead.
            if (record.LocalHeaderOffset < 0 ||
                ReadAvailable(record.LocalHeaderOffset, header, LocalHeaderLength) < LocalHeaderLength ||
                EmailBinary.ReadUInt32(header, 0) != LocalHeaderSignature || !LocalNameMatches(record, EmailBinary.ReadUInt16(header, 26))) {
                Add("EMAIL_STORE_OLM_SALVAGE_DIRECTORY_INCONSISTENT",
                    "The central directory points at a missing or different local entry header. Entries are recovered from their local headers.",
                    OfficeDiagnosticSeverity.Warning, record.LocalHeaderOffset);
                return DiscardDirectory();
            }
            entries.Add(new ZipEntry(record.Name, record.Flags, record.CompressionMethod,
                record.Crc32, record.CompressedSize, record.UncompressedSize, record.LocalHeaderOffset, dataOffset: null,
                nameTooLong: record.NameTooLong, directoryNameBytes: record.NameBytes,
                payloadUpperBound: record.PayloadUpperBound, directoryUsesZip64Sizes: record.UsesZip64Sizes));
        }
        if (records.NamesExceeded) {
            Add("EMAIL_STORE_OLM_SALVAGE_DIRECTORY_LIMIT",
                "The central directory's entry names exceed the recovery metadata bound; later entries were not recovered.",
                OfficeDiagnosticSeverity.Warning, null);
            _stoppedAtLimit = true;
        }
        return entries;
    }

    /// <summary>Drops a directory that will not be used, so the local scan starts with the full name allowance.</summary>
    private List<ZipEntry>? DiscardDirectory() {
        _retainedNameBytes = 0;
        return null;
    }

    /// <summary>Whether the local header at a directory record's offset carries the same name.</summary>
    private bool LocalNameMatches(DirectoryRecord record, int localNameLength) {
        if (localNameLength != record.NameLength) return false;
        if (record.NameTooLong) return true;
        var local = new byte[localNameLength];
        if (ReadAvailable(record.LocalHeaderOffset + LocalHeaderLength, local, localNameLength) < localNameLength) return false;
        return local.AsSpan().SequenceEqual(record.NameBytes);
    }

    /// <summary>Keeps a bounded name for an entry, or only a preview when the name is too long to recover.</summary>
    private bool TryRetainName(int length, out bool tooLong) {
        tooLong = length > MaximumEntryNameBytes;
        long retained = tooLong ? 0 : length;
        if (_retainedNameBytes + retained > MaximumRetainedNameBytes) return false;
        _retainedNameBytes += retained;
        return true;
    }

    private readonly struct DirectoryRecord {
        internal DirectoryRecord(OfficeArchiveSafety.ZipCentralDirectoryRecord record, bool tooLong) {
            NameTooLong = tooLong;
            NameLength = record.NameBytes.Length;
            NameBytes = tooLong ? Array.Empty<byte>() : record.NameBytes;
            Name = tooLong ? DecodeName(record.NameBytes.AsSpan(0, 64).ToArray()) : DecodeName(record.NameBytes);
            Flags = record.Flags;
            CompressionMethod = record.CompressionMethod;
            Crc32 = record.Crc32;
            CompressedSize = record.CompressedSize;
            UncompressedSize = record.UncompressedSize;
            LocalHeaderOffset = record.LocalHeaderOffset;
            PayloadUpperBound = record.PayloadUpperBound;
            UsesZip64Sizes = record.UsesZip64Sizes;
        }

        internal long PayloadUpperBound { get; }
        internal bool UsesZip64Sizes { get; }
        internal bool NameTooLong { get; }
        internal int NameLength { get; }
        internal byte[] NameBytes { get; }
        internal string Name { get; }
        internal ushort Flags { get; }
        internal ushort CompressionMethod { get; }
        internal uint Crc32 { get; }
        internal long CompressedSize { get; }
        internal long UncompressedSize { get; }
        internal long LocalHeaderOffset { get; }
    }

    /// <summary>Receives directory records from the shared scanner and keeps only bounded names.</summary>
    private sealed class BoundedDirectoryRecords : ICollection<OfficeArchiveSafety.ZipCentralDirectoryRecord> {
        private readonly OlmSalvage _owner;
        internal BoundedDirectoryRecords(OlmSalvage owner) => _owner = owner;
        internal List<DirectoryRecord> Records { get; } = new List<DirectoryRecord>();
        internal bool NamesExceeded { get; private set; }
        public int Count => Records.Count;
        public bool IsReadOnly => false;

        public void Add(OfficeArchiveSafety.ZipCentralDirectoryRecord item) {
            if (NamesExceeded) return;
            if (!_owner.TryRetainName(item.NameBytes.Length, out bool tooLong)) {
                NamesExceeded = true;
                return;
            }
            Records.Add(new DirectoryRecord(item, tooLong));
        }

        public void Clear() => Records.Clear();
        public bool Contains(OfficeArchiveSafety.ZipCentralDirectoryRecord item) => throw new NotSupportedException();
        public void CopyTo(OfficeArchiveSafety.ZipCentralDirectoryRecord[] array, int arrayIndex) => throw new NotSupportedException();
        public bool Remove(OfficeArchiveSafety.ZipCentralDirectoryRecord item) => throw new NotSupportedException();
        public IEnumerator<OfficeArchiveSafety.ZipCentralDirectoryRecord> GetEnumerator() => throw new NotSupportedException();
        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
    }

    private List<ZipEntry> ScanLocalHeaders() {
        var entries = new List<ZipEntry>();
        long position = 0;
        var header = new byte[LocalHeaderLength];
        bool reachedEnd = false;
        while (position + LocalHeaderLength <= _length) {
            _cancellationToken.ThrowIfCancellationRequested();
            ReadAvailable(position, header, LocalHeaderLength);
            uint signature = EmailBinary.ReadUInt32(header, 0);
            if (signature == CentralHeaderSignature || signature == EndOfCentralDirectorySignature ||
                signature == Zip64EndOfCentralDirectorySignature) {
                reachedEnd = true;
                break;
            }
            if (signature != LocalHeaderSignature) {
                long resync = FindSignature(position + 1, LocalHeaderSignature);
                Add("EMAIL_STORE_OLM_SALVAGE_RESYNCHRONIZED",
                    resync < 0
                        ? "Bytes after this offset contain no further local entry header."
                        : "Skipped " + (resync - position).ToString(CultureInfo.InvariantCulture) +
                          " unreadable byte(s) before the resync local entry header.",
                    OfficeDiagnosticSeverity.Warning, position);
                if (resync < 0) {
                    position = _length + 1;
                    break;
                }
                position = resync;
                continue;
            }
            if (entries.Count >= _limits.MaxArchiveEntries) {
                _stoppedAtLimit = true;
                Add("EMAIL_STORE_OLM_SALVAGE_DIRECTORY_LIMIT", "Scanning stopped at " +
                    nameof(EmailStoreReaderOptions.MaxArchiveEntries) + ".", OfficeDiagnosticSeverity.Warning, position);
                break;
            }
            ushort flags = EmailBinary.ReadUInt16(header, 6);
            ushort method = EmailBinary.ReadUInt16(header, 8);
            uint crc = EmailBinary.ReadUInt32(header, 14);
            long compressed = EmailBinary.ReadUInt32(header, 18);
            long expanded = EmailBinary.ReadUInt32(header, 22);
            int nameLength = EmailBinary.ReadUInt16(header, 26);
            int extraLength = EmailBinary.ReadUInt16(header, 28);
            long dataOffset = position + LocalHeaderLength + nameLength + extraLength;
            if (dataOffset > _length) {
                Add("EMAIL_STORE_OLM_SALVAGE_ENTRY_TRUNCATED", "The file ends inside a local entry header.",
                    OfficeDiagnosticSeverity.Error, position);
                _discoveryCompleted = false;
                break;
            }
            if (!TryRetainName(nameLength, out bool nameTooLong)) {
                _stoppedAtLimit = true;
                Add("EMAIL_STORE_OLM_SALVAGE_DIRECTORY_LIMIT",
                    "The archive's entry names exceed the recovery metadata bound; later entries were not recovered.",
                    OfficeDiagnosticSeverity.Warning, position);
                position = _length + 1;
                break;
            }
            var nameBytes = new byte[nameTooLong ? 64 : nameLength];
            ReadAvailable(position + LocalHeaderLength, nameBytes, nameBytes.Length);
            var extra = new byte[extraLength];
            ReadAvailable(position + LocalHeaderLength + nameLength, extra, extraLength);
            string name = DecodeName(nameBytes);
            if (compressed == uint.MaxValue || expanded == uint.MaxValue) ReadZip64Sizes(extra, ref expanded, ref compressed);

            bool zip64 = HasZip64Extra(extra);
            bool sized = (flags & 0x08) == 0 || compressed != 0 || expanded != 0;
            long next;
            if (sized) {
                next = dataOffset + compressed;
                if (!EndsAtRecord(next, flags)) {
                    // A damaged size would skip or run past the entries that follow; this entry fails verification
                    // and scanning resumes at the next local header after its data starts.
                    entries.Add(new ZipEntry(name, flags, method, crc, compressed, expanded, position, dataOffset, nameTooLong));
                    Add("EMAIL_STORE_OLM_SALVAGE_ENTRY_SPAN_INVALID",
                        "The entry's recorded size does not end at another ZIP record; scanning continues at the next local entry header.",
                        OfficeDiagnosticSeverity.Warning, position, name);
                    long resume = FindSignature(dataOffset, LocalHeaderSignature);
                    if (resume < 0) {
                        position = _length + 1;
                        break;
                    }
                    position = resume;
                    continue;
                }
            } else if (TryFindDataDescriptor(dataOffset, zip64, out uint descriptorCrc, out long descriptorCompressed,
                           out long descriptorExpanded, out long descriptorEnd)) {
                crc = descriptorCrc;
                compressed = descriptorCompressed;
                expanded = descriptorExpanded;
                next = descriptorEnd;
            } else {
                // Without sizes or a descriptor the entry runs to the end of the file; it cannot be verified.
                entries.Add(new ZipEntry(name, flags, method, crc, _length - dataOffset, -1, position, dataOffset, nameTooLong));
                long resume = FindSignature(dataOffset, LocalHeaderSignature);
                if (resume < 0) {
                    position = _length + 1;
                    break;
                }
                position = resume;
                continue;
            }
            entries.Add(new ZipEntry(name, flags, method, crc, compressed, expanded, position, dataOffset, nameTooLong));
            if (next <= position) {
                position = _length + 1;
                break;
            }
            position = next;
        }
        // Without a central directory the scan is complete only when it ends exactly at the last entry or at a
        // directory record; anything else means part of the file could not be examined.
        if (!reachedEnd && (position != _length || entries.Count == 0) && _discoveryCompleted) {
            _discoveryCompleted = false;
            Add("EMAIL_STORE_OLM_SALVAGE_SCAN_INCOMPLETE",
                entries.Count == 0
                    ? "No complete ZIP entry was found, so the archive could not be examined."
                    : "Scanning ended before the end of the archive; later entries may be missing.",
                OfficeDiagnosticSeverity.Error, Math.Min(position, _length));
        }
        return entries;
    }

    /// <summary>Whether an entry's data ends at the end of the file or where another ZIP record begins.</summary>
    private bool EndsAtRecord(long end, ushort flags) {
        if (end == _length) return true;
        if (end < 0 || end + 4 > _length) return false;
        var bytes = new byte[4];
        ReadAvailable(end, bytes, 4);
        uint signature = EmailBinary.ReadUInt32(bytes, 0);
        if (signature == LocalHeaderSignature || signature == CentralHeaderSignature ||
            signature == EndOfCentralDirectorySignature || signature == Zip64EndOfCentralDirectorySignature ||
            signature == DataDescriptorSignature) return true;
        if ((flags & 0x08) == 0) return false;
        // A descriptor without its signature is 12 or 20 bytes long.
        foreach (int length in new[] { 12, 20 }) {
            if (end + length == _length) return true;
            if (end + length + 4 <= _length) {
                ReadAvailable(end + length, bytes, 4);
                uint following = EmailBinary.ReadUInt32(bytes, 0);
                if (following == LocalHeaderSignature || following == CentralHeaderSignature ||
                    following == EndOfCentralDirectorySignature) return true;
            }
        }
        return false;
    }

    private void CopyEntry(ZipEntry entry, ZipArchive archive) {
        string location = entry.Name;
        if (entry.NameTooLong) {
            _stoppedAtLimit = true;
            Add("EMAIL_STORE_OLM_SALVAGE_PATH_LIMIT", "An entry whose path is longer than recovery allows was not recovered.",
                OfficeDiagnosticSeverity.Error, entry.LocalHeaderOffset, location + "...");
            return;
        }
        if (!OlmStoreReader.TryNormalizeArchivePath(entry.Name, out string normalized)) {
            Add("EMAIL_STORE_OLM_UNSAFE_ENTRY_PATH", "An archive entry with an unsafe path was ignored.",
                OfficeDiagnosticSeverity.Warning, entry.LocalHeaderOffset, location);
            return;
        }
        bool isXmlPath = normalized.EndsWith(".xml", StringComparison.OrdinalIgnoreCase);
        if (normalized.Length > MaximumEntryPathLength ||
            normalized.Count(character => character == '/') >= _limits.MaxDirectoryDepth) {
            _stoppedAtLimit = true;
            Damaged(normalized.Length > MaximumEntryPathLength ? normalized.Substring(0, MaximumEntryPathLength) : normalized,
                entry, "EMAIL_STORE_OLM_SALVAGE_PATH_LIMIT",
                "The entry path is longer or deeper than " + nameof(EmailStoreReaderOptions.MaxDirectoryDepth) +
                " allows, so it was not recovered.", isXmlPath);
            return;
        }
        if (!_entryOffsets.ContainsKey(normalized)) _entryOffsets.Add(normalized, entry.LocalHeaderOffset);
        bool isDirectory = entry.Name.EndsWith("/", StringComparison.Ordinal) || entry.Name.EndsWith("\\", StringComparison.Ordinal);
        bool isXml = normalized.EndsWith(".xml", StringComparison.OrdinalIgnoreCase);
        if (isDirectory) {
            archive.CreateEntry(entry.Name.Replace('\\', '/'));
            return;
        }
        if ((entry.Flags & 0x41) != 0 || (entry.Method != 0 && entry.Method != 8)) {
            Damaged(normalized, entry, "EMAIL_STORE_OLM_SALVAGE_ENTRY_UNSUPPORTED",
                "The entry is encrypted or uses an unsupported compression method.", isXml);
            return;
        }
        long dataOffset;
        try {
            dataOffset = ResolveDataOffset(entry);
        } catch (InvalidDataException exception) {
            Damaged(normalized, entry, "EMAIL_STORE_OLM_SALVAGE_LOCAL_HEADER_INVALID", exception.Message, isXml);
            return;
        }
        if (entry.ExpandedSize > _limits.MaxArchiveEntryBytes) {
            _stoppedAtLimit = true;
            Damaged(normalized, entry, "EMAIL_STORE_OLM_SALVAGE_ENTRY_LIMIT",
                "The entry is larger than " + nameof(EmailStoreReaderOptions.MaxArchiveEntryBytes) + ".", isXml);
            return;
        }

        if (_recoveredPaths.Contains(normalized)) {
            // The reader keeps the first copy of a path, so a later copy is skipped before it costs any decoding.
            // A directory that repeats one record many times therefore decodes that entry once.
            Add("EMAIL_STORE_OLM_DUPLICATE_ENTRY",
                "A later copy of an entry that was already recovered was ignored, as the OLM reader would ignore it.",
                OfficeDiagnosticSeverity.Warning, entry.LocalHeaderOffset, normalized);
            return;
        }
        // Every decoding attempt, including failed verification and repair, counts against the archive budget.
        long remaining = _decodedLimit - _decodedBytes;
        // A size that the data cannot reach is damaged, and such an entry can still be repaired.
        if (remaining <= 0 || entry.ExpandedSize > remaining && (CanExpandTo(entry, dataOffset, entry.ExpandedSize) ||
                entry.ExpandedSize > _limits.MaxArchiveDecodedBytes - _decodedBytes)) {
            DecodedLimit(entry);
            if (isXml) EntryNotRecovered(normalized, entry, "EMAIL_STORE_OLM_SALVAGE_DECODED_LIMIT",
                "The archive reached " + _decodedLimitName + " before this entry.");
            return;
        }
        if (_payloadReadBudget <= 0) {
            const string message = "The archive's entries overlap so much that recovery stopped reading them; this entry was not recovered.";
            _stoppedAtLimit = true;
            if (!_payloadReadsExhausted) {
                _payloadReadsExhausted = true;
                Add("EMAIL_STORE_OLM_SALVAGE_READ_LIMIT", message, OfficeDiagnosticSeverity.Warning, entry.LocalHeaderOffset, location);
            }
            if (isXml) EntryNotRecovered(normalized, entry, "EMAIL_STORE_OLM_SALVAGE_READ_LIMIT", message);
            return;
        }
        string? failure = Verify(entry, dataOffset, remaining, out long decoded, out uint verifiedCrc);
        _decodedBytes += decoded;
        if (_decodedBytes > _decodedLimit) DecodedLimit(entry);
        int itemsRemaining = _limits.MaxItems - _itemsAdmitted;
        int count = failure == null && isXml ? CountXmlItems(entry, dataOffset) : 0;
        // A checksum-valid entry that is not well-formed XML goes through repair instead of being admitted empty,
        // so a later readable copy of the same path stays eligible when repair keeps nothing.
        if (count < 0) failure = "The entry is not well-formed XML or exceeds the XML reading limits.";

        if (failure == null) {
            if (isXml) {
                if (count > itemsRemaining) {
                    // Keep the records that fit the source item bound; the rest of the entry is not examined.
                    // The entry was verified and charged in full, so its subset is bounded by its own size.
                    if (itemsRemaining > 0 && TryRepairXml(entry, dataOffset, itemsRemaining, entry.ExpandedSize,
                            out FileStream? subset, out int kept, out _, out _, out _)) {
                        using (subset) WriteSpill(archive, entry.Name, subset!);
                        _itemsAdmitted += kept;
                        Admit(normalized, entry);
                    }
                    SourceItemLimit(entry);
                    return;
                }
                _itemsAdmitted += count;
                Admit(normalized, entry);
            }
            ZipArchiveEntry target = archive.CreateEntry(entry.Name, CompressionLevel.NoCompression);
            using Stream input = OpenPayload(entry, dataOffset);
            using Stream output = target.Open();
            CopyVerified(input, output, decoded, verifiedCrc);
            TrackRebuilt(decoded);
            if (!isXml) _recoveredPaths.Add(normalized);
            return;
        }

        FileStream? repaired = null;
        int items = 0;
        long consumed = 0;
        string? stopReason = null;
        bool limited = false;
        bool repairedAny = isXml && itemsRemaining > 0 && _decodedBytes < _decodedLimit &&
            TryRepairXml(entry, dataOffset, itemsRemaining, _decodedLimit - _decodedBytes,
                out repaired, out items, out consumed, out stopReason, out limited);
        _decodedBytes += consumed;
        if (repairedAny) {
            using (repaired) WriteSpill(archive, entry.Name, repaired!);
            _itemsAdmitted += items;
            Admit(normalized, entry);
            _repairedEntries[normalized] = new Repair(entry.LocalHeaderOffset, failure);
            Add("EMAIL_STORE_OLM_SALVAGE_ENTRY_REPAIRED",
                failure + " " + items.ToString(CultureInfo.InvariantCulture) +
                " complete record(s) were kept; they cannot be verified against the entry checksum." +
                (stopReason == null ? string.Empty : " Reading stopped after " +
                    consumed.ToString(CultureInfo.InvariantCulture) + " decoded byte(s): " + stopReason),
                OfficeDiagnosticSeverity.Warning, entry.LocalHeaderOffset, location);
            if (limited) SourceItemLimit(entry);
            return;
        }
        Damaged(normalized, entry, isXml ? "EMAIL_STORE_OLM_SALVAGE_XML_ENTRY_UNREADABLE" : "EMAIL_STORE_OLM_SALVAGE_ENTRY_DAMAGED",
            failure, isXml);
    }

    /// <summary>Records an item-bearing entry that supplied no records, so its loss has a manifest row.</summary>
    private void EntryNotRecovered(string normalized, ZipEntry entry, string code, string message) =>
        _failures.Add(new EmailStoreSalvageEntry("olm:entry:" + normalized, EmailStoreSalvageStatus.NotRecovered,
            normalized, entry.LocalHeaderOffset, 0, entry.ExpandedSize >= 0 ? entry.ExpandedSize : null, null,
            entry.LocalHeaderOffset, code, null, null, null, 0,
            new[] { EmailDiagnostic.ForStore(code, message, OfficeDiagnosticSeverity.Error, normalized) }));

    /// <summary>Records that this copy of an XML path supplies the recovered records, including its offset.</summary>
    private void Admit(string normalized, ZipEntry entry) {
        _recoveredPaths.Add(normalized);
        _entryOffsets[normalized] = entry.LocalHeaderOffset;
    }

    /// <summary>Records what the rebuilt archive holds, so it can be opened with limits that cover it.</summary>
    private void TrackRebuilt(long length) {
        _rebuiltBytes += length;
        if (length > _largestRebuiltEntry) _largestRebuiltEntry = length;
    }

    private void WriteSpill(ZipArchive archive, string name, FileStream spill) {
        TrackRebuilt(spill.Length);
        // Re-serialized XML can escape characters the source left bare, so a record read within the XML character
        // bound may be a little longer once written. UTF-8 has at least one byte per character.
        if (spill.Length > _largestRepairedXml) _largestRepairedXml = spill.Length;
        ZipArchiveEntry target = archive.CreateEntry(name, CompressionLevel.NoCompression);
        spill.Position = 0;
        using Stream output = target.Open();
        spill.CopyTo(output);
    }

    /// <summary>Counts an XML entry's top-level records, or returns -1 when the entry is not well-formed XML.</summary>
    private int CountXmlItems(ZipEntry entry, long dataOffset) {
        try {
            using Stream input = OpenPayload(entry, dataOffset);
            using XmlReader reader = OpenXml(input);
            if (reader.MoveToContent() != XmlNodeType.Element) return 0;
            string rootName = reader.LocalName;
            int count = 0;
            bool empty = reader.IsEmptyElement;
            reader.Read();
            while (!empty && !reader.EOF && reader.NodeType != XmlNodeType.EndElement) {
                _cancellationToken.ThrowIfCancellationRequested();
                if (reader.NodeType == XmlNodeType.Element) {
                    if (OlmRecordReader.IsRecord(rootName, reader.LocalName) && ++count == int.MaxValue) return count;
                    reader.Skip();
                } else {
                    reader.Read();
                }
            }
            // Read to the end of the document so malformed trailing content is not admitted as a valid entry.
            while (reader.Read()) _cancellationToken.ThrowIfCancellationRequested();
            return count;
        } catch (Exception exception) when (exception is XmlException || exception is InvalidDataException ||
                                             exception is OfficeLimitExceededException) {
            return -1;
        }
    }

    private const string RecoveryXmlName = "OLM recovery XML";

    /// <summary>Opens an entry with the OLM reader's bounds, so recovery admits and materializes no more than a normal read.</summary>
    private OfficeXmlLimitingReader OpenXml(Stream input) =>
        OlmXmlTextReader.Open(input, RecoveryXmlName, _limits, () => _cancellationToken, out _);

    /// <summary>
    /// Whether reading stopped at a configured XML bound rather than at damage. A UTF-8 document has at least as
    /// many bytes as characters, so an XML error after more bytes than the character bound is that bound.
    /// </summary>
    private bool IsXmlLimit(Exception exception, long bytesRead) =>
        exception is OfficeLimitExceededException ||
        (exception is XmlException && bytesRead > _limits.MaxXmlCharactersPerItem);

    /// <summary>Whether the stored data can have a decoded size. Deflate never expands to more than 1,032 times its input.</summary>
    private bool CanExpandTo(ZipEntry entry, long dataOffset, long size) {
        long stored = Math.Max(0, Math.Min(entry.CompressedSize, _length - dataOffset));
        return entry.Method == 0 ? size <= stored : size / 1032 <= stored;
    }

    private string? Verify(ZipEntry entry, long dataOffset, long maximum, out long decoded, out uint verifiedCrc) {
        decoded = 0;
        verifiedCrc = 0;
        if (entry.ExpandedSize < 0) return "The entry has no recorded size or data descriptor, so it cannot be verified.";
        if (dataOffset + entry.CompressedSize > _length) return "The file ends inside the entry data.";
        uint crc = OfficeCrc32.Begin();
        var buffer = new byte[81920];
        try {
            using Stream input = OpenPayload(entry, dataOffset);
            while (true) {
                _cancellationToken.ThrowIfCancellationRequested();
                // Reading at most one byte past the declared size detects overlong data without extra work.
                int read = input.Read(buffer, 0, (int)Math.Min(buffer.Length, entry.ExpandedSize - decoded + 1));
                if (read == 0) break;
                decoded += read;
                if (decoded > entry.ExpandedSize) return "The entry decodes to more bytes than it declares.";
                if (decoded > maximum) return "The entry decodes to more bytes than recovery allows.";
                crc = OfficeCrc32.Append(crc, buffer, 0, read);
            }
        } catch (InvalidDataException exception) {
            return "The entry data cannot be decompressed (" + exception.Message + ").";
        }
        if (decoded != entry.ExpandedSize) return "The entry decodes to fewer bytes than it declares.";
        verifiedCrc = OfficeCrc32.Complete(crc);
        if (verifiedCrc != entry.Crc && !MatchesLocalChecksum(entry, dataOffset, verifiedCrc))
            return "The entry data does not match its CRC-32.";
        return null;
    }

    private bool MatchesLocalChecksum(ZipEntry entry, long dataOffset, uint checksum) {
        if (entry.DirectoryNameBytes == null) return false;
        // Reuse the local-header and descriptor checks with the actual checksum. The name, method,
        // size and payload bounds still come from the directory.
        var corrected = new OfficeArchiveSafety.ZipCentralDirectoryRecord(entry.Flags, entry.Method, checksum,
            entry.CompressedSize, entry.ExpandedSize, entry.DirectoryNameBytes, entry.LocalHeaderOffset,
            entry.PayloadUpperBound, usesZip64: entry.DirectoryUsesZip64Sizes, usesZip64Sizes: entry.DirectoryUsesZip64Sizes);
        try {
            return OfficeArchiveSafety.ValidateEntryPayload(_source, corrected) == dataOffset;
        } catch (Exception exception) when (exception is InvalidDataException || exception is IOException) {
            return false;
        }
    }

    private bool TryRepairXml(ZipEntry entry, long dataOffset, int maxItems, long maxRead, out FileStream? repaired,
        out int items, out long consumed, out string? stopReason, out bool limited) {
        repaired = null;
        items = 0;
        consumed = 0;
        stopReason = null;
        limited = false;
        FileStream spill = _output.CreateSpill(".xml", deleteOnClose: true);
        bool transferred = false;
        try {
            transferred = RepairXml(entry, dataOffset, maxItems, maxRead, spill, ref items, ref consumed, ref stopReason,
                ref limited);
            if (transferred) repaired = spill;
            return transferred;
        } finally {
            if (!transferred) spill.Dispose();
        }
    }

    /// <summary>Copies up to <paramref name="maxItems"/> complete top-level records of an XML entry into a spill.</summary>
    private bool RepairXml(ZipEntry entry, long dataOffset, int maxItems, long maxRead, FileStream spill, ref int items,
        ref long consumed, ref string? stopReason, ref bool limited) {
        bool archiveBound = maxRead < _limits.MaxArchiveEntryBytes;
        var counting = new CountingStream(OpenPayload(entry, dataOffset, tolerateTruncation: true),
            Math.Min(_limits.MaxArchiveEntryBytes, maxRead),
            archiveBound ? _decodedLimitName : nameof(EmailStoreReaderOptions.MaxArchiveEntryBytes));
        try {
            using (counting)
            using (OfficeXmlLimitingReader reader = OpenXml(counting))
            using (XmlWriter writer = XmlWriter.Create(spill, new XmlWriterSettings {
                       Encoding = new UTF8Encoding(false), CloseOutput = false, OmitXmlDeclaration = true })) {
                bool started = false;
                int ordinal = 0;
                var oversized = new List<int>();
                try {
                    if (reader.MoveToContent() != XmlNodeType.Element) return false;
                    string rootName = reader.LocalName;
                    writer.WriteStartElement(reader.Prefix, reader.LocalName, reader.NamespaceURI);
                    started = true;
                    if (reader.HasAttributes) writer.WriteAttributes(reader, defattr: false);
                    // Gives a record the prefixes of the root while it is written.
                    var root = new XElement(XName.Get(reader.LocalName, reader.NamespaceURI));
                    while (reader.MoveToNextAttribute()) {
                        if (reader.Prefix == "xmlns" || reader.Name == "xmlns")
                            root.Add(new XAttribute(reader.Prefix.Length == 0 ? "xmlns" : XNamespace.Xmlns + reader.LocalName, reader.Value));
                    }
                    reader.MoveToElement();
                    if (!reader.IsEmptyElement) {
                        reader.Read();
                        while (!reader.EOF && reader.NodeType != XmlNodeType.EndElement) {
                            _cancellationToken.ThrowIfCancellationRequested();
                            if (reader.NodeType == XmlNodeType.Element) {
                                if (!OlmRecordReader.IsRecord(rootName, reader.LocalName)) {
                                    reader.Skip();
                                    continue;
                                }
                                // The record is read through a subtree reader, so it is kept as soon as its end tag
                                // is read; damage right after it no longer discards it.
                                XElement? node = null;
                                using (XmlReader record = reader.ReadSubtree()) {
                                    reader.BeginRecord(OlmRecordReader.MaximumNodes(_limits));
                                    try {
                                        record.MoveToContent();
                                        node = (XElement)XNode.ReadFrom(record);
                                    } catch (OfficeLimitExceededException) when (reader.IsRecordTooLarge) {
                                        oversized.Add(ordinal);
                                    }
                                    reader.BeginRecord(long.MaxValue);
                                }
                                ordinal++;
                                if (node != null) {
                                    root.Add(node);
                                    RemoveInheritedDeclarations(node);
                                    node.WriteTo(writer);
                                    node.Remove();
                                }
                                if (node != null && ++items >= maxItems) {
                                    try {
                                        reader.Read();
                                        limited = reader.MoveToContent() == XmlNodeType.Element;
                                    } catch (Exception exception) when (exception is XmlException ||
                                                                         exception is InvalidDataException ||
                                                                         exception is IOException) {
                                        // What follows the last kept record is unknown, so the bound counts as reached.
                                        limited = true;
                                    }
                                    break;
                                }
                                reader.Read();
                            } else {
                                reader.Read();
                            }
                        }
                    }
                } catch (Exception exception) when (exception is XmlException || exception is InvalidDataException ||
                                                     exception is IOException) {
                    stopReason = exception.Message;
                    if (IsXmlLimit(exception, counting.BytesRead) || counting.ReachedLimit) _stoppedAtLimit = true;
                }
                if (started) writer.WriteEndElement();
                // Without any kept record the whole entry is reported as damaged.
                if (oversized.Count > 0 && items > 0 && OlmStoreReader.TryNormalizeArchivePath(entry.Name, out string normalized))
                    _omittedRecords[normalized] = oversized;
            }
        } catch (Exception exception) when (exception is XmlException || exception is InvalidDataException || exception is IOException) {
            stopReason = exception.Message;
            return false;
        } finally {
            // Bytes read count against the budget whether or not repair keeps any record.
            consumed = counting.BytesRead;
            if (counting.ReachedLimit) _stoppedAtLimit = true;
        }
        return items > 0;
    }

    /// <summary>
    /// Removes declarations that repeat the one of a parent. The subtree reader adds them where a prefix of the root is used,
    /// and each one would count as a field of the record. One that the record itself repeats goes too, so repair can keep a record that
    /// a normal read refuses for exactly these declarations. It has no more content than the limit allows.
    /// </summary>
    private static void RemoveInheritedDeclarations(XElement record) {
        foreach (XElement element in record.DescendantsAndSelf()) {
            foreach (XAttribute declaration in element.Attributes().Where(attribute => attribute.IsNamespaceDeclaration).ToList()) {
                XNamespace? inherited = declaration.Name.Namespace == XNamespace.None ? element.Parent!.GetDefaultNamespace()
                    : element.Parent!.GetNamespaceOfPrefix(declaration.Name.LocalName);
                if (inherited?.NamespaceName == declaration.Value) declaration.Remove();
            }
        }
    }

    private void ExportItems(Stream rebuilt) {
        bool catalogRead = false;
        try {
            using var archive = new ZipArchive(rebuilt, ZipArchiveMode.Read, leaveOpen: true);
            var entries = new List<RecoveryEntry>();
            var outcomes = new List<Outcome>(_failures.Count);
            foreach (EmailStoreSalvageEntry failure in _failures) outcomes.Add(new Outcome(-1, failure));
            foreach (KeyValuePair<string, List<int>> omitted in _omittedRecords)
                foreach (int ordinal in omitted.Value) outcomes.Add(new Outcome(ordinal, OmittedRecord(omitted.Key, ordinal)));

            // The source and archive bounds were enforced during rebuild. The uncompressed spill and re-serialized
            // records can be larger, so the reader's archive/XML bounds cover what was actually written.
            EmailStoreReaderOptions rebuiltLimits = _limits.WithArchiveLimits(
                Math.Max(_limits.MaxInputBytes, rebuilt.Length),
                Math.Max(_limits.MaxArchiveEntryBytes, _largestRebuiltEntry),
                Math.Max(_limits.MaxArchiveDecodedBytes, _rebuiltBytes),
                Math.Max(_limits.MaxXmlCharactersPerItem, _largestRepairedXml));
            var reader = new OlmStoreReader(rebuiltLimits, isolateItemFailures: true);
            EmailStoreReadResult catalog = reader.ReadArchive(archive, _archiveName, rebuilt.Length, _cancellationToken,
                (item, path, index, kind) => {
                    if (entries.Count == 0 || entries[entries.Count - 1].Path != path)
                        entries.Add(new RecoveryEntry(path, EntryOffset(path), item.FolderId.Value, kind));

                    // The path, folder and kind are shared by the collection. Retain only the entry
                    // index and ordinal for each projected record, and construct its ID at export time.
                    outcomes.Add(new Outcome(entries.Count - 1, index));
                });
            catalogRead = true;

            // Isolated failures keep their rows even when the reader's diagnostic catalog fills up.
            foreach (EmailDiagnostic diagnostic in reader.IsolatedFailures) {
                if (diagnostic.Code == "EMAIL_STORE_OLM_XML_INVALID" && diagnostic.Location != null &&
                    OlmStoreReader.TryNormalizeArchivePath(diagnostic.Location, out string entryPath)) {
                    long? offset = EntryOffset(entryPath);
                    outcomes.Add(new Outcome(-1, new EmailStoreSalvageEntry("olm:entry:" + entryPath,
                        EmailStoreSalvageStatus.NotRecovered, entryPath, offset, 0, null, null, offset, diagnostic.Code,
                        null, null, null, 0, new[] { diagnostic })));
                } else if (diagnostic.Code == "EMAIL_STORE_OLM_ITEM_UNREADABLE" && diagnostic.Location != null &&
                           TrySplitItemLocation(diagnostic.Location, out string itemEntry, out int index)) {
                    index = SourceOrdinal(itemEntry, index);
                    long? offset = EntryOffset(itemEntry);
                    string location = itemEntry + "#" + index.ToString(CultureInfo.InvariantCulture);
                    outcomes.Add(new Outcome(index, new EmailStoreSalvageEntry(ItemPrefix + location,
                        EmailStoreSalvageStatus.NotRecovered, location, offset, 0, null, null, offset, diagnostic.Code,
                        null, null, null, 0, new[] { diagnostic.At(location) })));
                } else {
                    _diagnostics.Add(diagnostic);
                }
            }
            foreach (EmailDiagnostic diagnostic in reader.Diagnostics) {
                if (diagnostic.Code != "EMAIL_STORE_OLM_XML_INVALID" && diagnostic.Code != "EMAIL_STORE_OLM_ITEM_UNREADABLE" &&
                    diagnostic.Code != "EMAIL_STORE_OLM_ATTACHMENT_MISSING" && diagnostic.Code != "EMAIL_STORE_OLM_ATTACHMENT_PATH_MISSING") {
                    _diagnostics.Add(diagnostic);
                }
            }
            var folders = catalog.Store.Folders.Select(folder => new EmailStoreFolderInfo(folder.Id.Value, folder.ParentId?.Value, folder.Name, 0, 0));
            var paths = new EmailStoreExportPathBuilder(_output.Root, folders, preserveHierarchy: true);
            EmailFileFormat format = _options.Format ?? EmailFileFormat.OutlookMsg;
            // Successes and failures share the same bound and are reported in source order. Each
            // collection's selected ordinals are therefore read in one forward pass.
            foreach (Outcome outcome in outcomes.OrderBy(outcome => outcome.GetOffset(entries) ?? long.MaxValue)
                         .ThenBy(outcome => outcome.Failure == null ? SourceOrdinal(entries[outcome.EntryIndex].Path, outcome.Index) : outcome.Index)) {
                _cancellationToken.ThrowIfCancellationRequested();
                if (AtItemLimit()) break;
                _results.Add(outcome.Failure ?? ExportItem(reader, entries[outcome.EntryIndex], outcome.Index, paths, format));
            }
        } catch (Exception exception) when (!catalogRead && (exception is InvalidDataException || exception is IOException ||
                                             exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.EmailStore })) {
            Add("EMAIL_STORE_OLM_SALVAGE_REBUILD_UNREADABLE", exception.Message, OfficeDiagnosticSeverity.Error, null);
            _discoveryCompleted = false;
            foreach (EmailStoreSalvageEntry failure in _failures.OrderBy(failure => failure.SourceOffset ?? long.MaxValue)) {
                _cancellationToken.ThrowIfCancellationRequested();
                if (AtItemLimit()) break;
                _results.Add(failure);
            }
        }
    }

    private EmailStoreSalvageEntry OmittedRecord(string entryPath, int ordinal) {
        const string code = "EMAIL_STORE_OLM_SALVAGE_RECORD_LIMIT";
        string location = entryPath + "#" + ordinal.ToString(CultureInfo.InvariantCulture);
        long? offset = EntryOffset(entryPath);
        return new EmailStoreSalvageEntry(ItemPrefix + location, EmailStoreSalvageStatus.NotRecovered, location, offset, 0,
            null, null, offset, code, null, null, null, 0, new[] { EmailDiagnostic.ForStore(code, "The record has more fields than " +
                nameof(EmailStoreReaderOptions.MaxPropertiesPerItem) + " allows.", OfficeDiagnosticSeverity.Error, location) });
    }

    /// <summary>Position in the source entry of a record that was kept, which moved up when records before it were left out.</summary>
    private int SourceOrdinal(string entryPath, int index) {
        if (_omittedRecords.Count == 0 || !OlmStoreReader.TryNormalizeArchivePath(entryPath, out string normalized) ||
            !_omittedRecords.TryGetValue(normalized, out List<int>? omitted)) return index;
        // An omitted record has as many kept records before it as its position without the omitted ones before it.
        int low = 0, high = omitted.Count;
        while (low < high) {
            int middle = low + (high - low) / 2;
            if (omitted[middle] - middle <= index) low = middle + 1;
            else high = middle;
        }
        return index + low;
    }

    private long? EntryOffset(string entryPath) =>
        OlmStoreReader.TryNormalizeArchivePath(entryPath, out string normalized) &&
        _entryOffsets.TryGetValue(normalized, out long value) ? value : null;

    /// <summary>Splits an item location such as <c>path/Contacts.xml#3</c> into its entry path and record index.</summary>
    private static bool TrySplitItemLocation(string location, out string entryPath, out int index) {
        int hash = location.LastIndexOf('#');
        index = -1;
        entryPath = hash < 0 ? location : location.Substring(0, hash).Replace('\\', '/');
        return hash >= 0 && int.TryParse(location.Substring(hash + 1), NumberStyles.None, CultureInfo.InvariantCulture, out index);
    }

    /// <summary>Applies the outcome bound; the stop diagnostic is reported once.</summary>
    private bool AtItemLimit() {
        if (_results.Count < _options.MaxRecoveredItems) return false;
        if (!_stoppedAtLimit || !_diagnostics.Any(diagnostic => diagnostic.Code == "EMAIL_STORE_SALVAGE_ITEM_LIMIT"))
            Add("EMAIL_STORE_SALVAGE_ITEM_LIMIT", "Recovery stopped at the configured item bound.",
                OfficeDiagnosticSeverity.Warning, null);
        _stoppedAtLimit = true;
        return true;
    }

    private EmailStoreSalvageEntry ExportItem(OlmStoreReader reader, RecoveryEntry entry, int index,
        EmailStoreExportPathBuilder paths, EmailFileFormat format) {
        var diagnostics = new List<EmailDiagnostic>();
        string location = entry.Path.Replace('\\', '/') + "#" + SourceOrdinal(entry.Path, index).ToString(CultureInfo.InvariantCulture);
        var reference = new EmailStoreItemReference(ItemPrefix + location, entry.FolderId, false, false);
        long? sourceOffset = entry.Offset;
        long? damageOffset = null;
        string? damageCode = null;
        if (OlmStoreReader.TryNormalizeArchivePath(entry.Path, out string normalizedEntry) &&
            _repairedEntries.TryGetValue(normalizedEntry, out Repair repair)) {
            damageOffset = repair.Offset;
            damageCode = "EMAIL_STORE_OLM_SALVAGE_ENTRY_REPAIRED";
            diagnostics.Add(EmailDiagnostic.ForStore(damageCode,
                "The record came from a damaged XML entry and cannot be verified: " + repair.Reason,
                OfficeDiagnosticSeverity.Warning, location));
        }
        OutlookItemKind? kind = null;
        string? subject = null;
        EmailReadWorkspace? workspace = null;
        try {
            // Attachment content is staged inside the destination, in files that live only while this item is written.
            workspace = new EmailReadWorkspace(Path.Combine(_output.Root, ".officeimo-read-" + Guid.NewGuid().ToString("N")));
            EmailStoreItem item = reader.ReadSelected(entry.Path, index, entry.Kind, reference.Id.Value, reference.FolderId.Value,
                new EmailStoreItemReadOptions { PreferStreamingAttachmentContent = true }, workspace, _cancellationToken);
            kind = item.Document.OutlookItemKind;
            subject = item.Document.Subject;
            foreach (EmailAttachment attachment in item.Document.Attachments.ToArray()) {
                if (attachment.Content != null || attachment.ContentSource != null) continue;
                // The artifact omits an attachment whose bytes were lost instead of writing an empty placeholder.
                item.Document.AttachmentList.Remove(attachment);
                if (string.IsNullOrWhiteSpace(attachment.ContentLocation)) {
                    damageCode ??= "EMAIL_STORE_OLM_SALVAGE_ATTACHMENT_MISSING";
                    diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_OLM_SALVAGE_ATTACHMENT_MISSING",
                        "An attachment record has no archive entry path, so its content was not recovered: " +
                        (attachment.FileName ?? "(unnamed)"), OfficeDiagnosticSeverity.Warning, location));
                    continue;
                }
                string attachmentPath = attachment.ContentLocation!.Replace('\\', '/').Trim();
                bool damaged = _damagedEntries.TryGetValue(attachmentPath, out long attachmentOffset);
                damageOffset ??= damaged ? attachmentOffset : null;
                damageCode ??= "EMAIL_STORE_OLM_SALVAGE_ATTACHMENT_MISSING";
                diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_OLM_SALVAGE_ATTACHMENT_MISSING",
                    damaged
                        ? "The attachment entry is damaged and was not recovered: " + attachmentPath
                        : "The attachment entry is missing from the archive: " + attachmentPath,
                    OfficeDiagnosticSeverity.Warning, location));
            }
            string path = _output.ResolvePath(paths, reference, subject, format);
            long written = _output.WriteDocument(item.Document, path, format, reference.Id.Value, diagnostics);
            if (written < 0)
                return new EmailStoreSalvageEntry(reference.Id.Value, EmailStoreSalvageStatus.NotRecovered, location,
                    sourceOffset, 0, null, null, damageOffset, damageCode ?? "EMAIL_STORE_SALVAGE_ITEM_WRITE_FAILED",
                    kind, subject, null, 0, diagnostics.AsReadOnly());
            return new EmailStoreSalvageEntry(reference.Id.Value,
                damageCode == null ? EmailStoreSalvageStatus.Recovered : EmailStoreSalvageStatus.Partial,
                location, sourceOffset, item.DecodedPropertyBytes ?? 0, null, null, damageOffset, damageCode, kind, subject,
                path, written, diagnostics.AsReadOnly());
        } catch (Exception exception) when (exception is InvalidDataException || exception is IOException ||
                                             exception is UnauthorizedAccessException || exception is NotSupportedException ||
                                             exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.EmailStore } || exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.Email }) {
            diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_SALVAGE_ITEM_WRITE_FAILED", exception.Message,
                OfficeDiagnosticSeverity.Error, location));
            return new EmailStoreSalvageEntry(reference.Id.Value, EmailStoreSalvageStatus.NotRecovered, location,
                sourceOffset, 0, null, null, damageOffset, damageCode ?? "EMAIL_STORE_SALVAGE_ITEM_WRITE_FAILED",
                kind, subject, null, 0, diagnostics.AsReadOnly());
        } finally {
            workspace?.Dispose();
        }
    }

    private long ResolveDataOffset(ZipEntry entry) {
        if (entry.DataOffset.HasValue) return entry.DataOffset.Value;
        var header = new byte[LocalHeaderLength];
        if (entry.LocalHeaderOffset < 0 || ReadAvailable(entry.LocalHeaderOffset, header, LocalHeaderLength) < LocalHeaderLength ||
            EmailBinary.ReadUInt32(header, 0) != LocalHeaderSignature)
            throw new InvalidDataException("The central directory points at a missing or damaged local entry header.");
        return entry.LocalHeaderOffset + LocalHeaderLength + EmailBinary.ReadUInt16(header, 26) + EmailBinary.ReadUInt16(header, 28);
    }

    private Stream OpenPayload(ZipEntry entry, long dataOffset, bool tolerateTruncation = false) {
        long length = Math.Max(0, Math.Min(entry.CompressedSize, _length - dataOffset));
        if (!tolerateTruncation && length != entry.CompressedSize)
            throw new InvalidDataException("The file ends inside the entry data.");
        Stream raw = new SliceStream(this, dataOffset, length);
        return entry.Method == 8 ? new DeflateStream(raw, CompressionMode.Decompress) : raw;
    }

    private void DecodedLimit(ZipEntry entry) {
        _stoppedAtLimit = true;
        Add("EMAIL_STORE_OLM_SALVAGE_DECODED_LIMIT", "The archive reached " +
            _decodedLimitName + "; this entry was not recovered.",
            OfficeDiagnosticSeverity.Warning, entry.LocalHeaderOffset, entry.Name);
    }

    private void SourceItemLimit(ZipEntry entry) {
        _stoppedAtLimit = true;
        Add("EMAIL_STORE_OLM_SALVAGE_SOURCE_ITEM_LIMIT", "The archive reached " +
            nameof(EmailStoreReaderOptions.MaxItems) + "; later records in this entry were not examined.",
            OfficeDiagnosticSeverity.Warning, entry.LocalHeaderOffset, entry.Name);
    }

    /// <summary>Copies verified entry bytes and checks them again, so a changed source cannot slip in.</summary>
    private void CopyVerified(Stream input, Stream output, long length, uint expectedCrc) {
        var buffer = new byte[81920];
        uint crc = OfficeCrc32.Begin();
        long remaining = length;
        while (remaining > 0) {
            _cancellationToken.ThrowIfCancellationRequested();
            int read = input.Read(buffer, 0, (int)Math.Min(buffer.Length, remaining));
            if (read == 0) throw new IOException("The OLM source changed during recovery.");
            crc = OfficeCrc32.Append(crc, buffer, 0, read);
            output.Write(buffer, 0, read);
            remaining -= read;
        }
        if (OfficeCrc32.Complete(crc) != expectedCrc) throw new IOException("The OLM source changed during recovery.");
    }

    private void Damaged(string normalized, ZipEntry entry, string code, string message, bool isXml) {
        _damagedEntries[normalized] = entry.LocalHeaderOffset;
        Add(code, message, OfficeDiagnosticSeverity.Error, entry.LocalHeaderOffset, normalized);
        if (isXml) EntryNotRecovered(normalized, entry, code, message);
    }

    /// <summary>
    /// Finds the data descriptor that follows an unsized entry. Descriptors may omit their signature and use
    /// eight-byte sizes for ZIP64 entries, so candidates ending at the next header are tried in every layout
    /// (ZIP64 first when the local header carries a ZIP64 field) before falling back to a signed descriptor
    /// anywhere later. A candidate is accepted only when its compressed size equals its distance from the data;
    /// the CRC-32 is checked when the entry is verified.
    /// </summary>
    private bool TryFindDataDescriptor(long dataOffset, bool zip64, out uint crc, out long compressed,
        out long expanded, out long end) {
        // The EOF layout costs a few bytes, so it is tried even after the search budget runs out.
        bool atEnd = TryDescriptorEndingAt(dataOffset, _length, zip64, out uint endCrc, out long endCompressed,
            out long endExpanded);
        long limit = Math.Min(_length, dataOffset + Math.Max(0, _descriptorSearchBudget));
        long search = dataOffset;
        while (true) {
            long header = FindHeader(search, limit);
            if (header < 0) break;
            if (TryDescriptorEndingAt(dataOffset, header, zip64, out crc, out compressed, out expanded)) {
                ChargeDescriptorSearch(header + 4 - dataOffset);
                end = header;
                return true;
            }
            search = header + 1;
        }
        if (atEnd) {
            ChargeDescriptorSearch(limit - dataOffset);
            crc = endCrc;
            compressed = endCompressed;
            expanded = endExpanded;
            end = _length;
            return true;
        }
        search = dataOffset;
        var descriptor = new byte[24];
        while (true) {
            long candidate = FindSignature(search, DataDescriptorSignature, limit);
            if (candidate < 0) break;
            int read = ReadAvailable(candidate, descriptor, descriptor.Length);
            long distance = candidate - dataOffset;
            foreach (bool wide in zip64 ? new[] { true, false } : new[] { false, true }) {
                int length = wide ? 24 : 16;
                if (read < length || ReadSize(descriptor, 8, wide) != distance) continue;
                ChargeDescriptorSearch(limit - dataOffset + candidate + 4 - dataOffset);
                crc = EmailBinary.ReadUInt32(descriptor, 4);
                compressed = distance;
                expanded = ReadSize(descriptor, wide ? 16 : 12, wide);
                end = candidate + length;
                return true;
            }
            search = candidate + 1;
        }
        ChargeDescriptorSearch(2 * (limit - dataOffset));
        if (limit < _length && !_descriptorSearchExhausted) {
            _descriptorSearchExhausted = true;
            _stoppedAtLimit = true;
            Add("EMAIL_STORE_OLM_SALVAGE_SEARCH_LIMIT",
                "The archive has more entries without recorded sizes than recovery can search for data descriptors; " +
                "later entries without a descriptor in reach cannot be verified.",
                OfficeDiagnosticSeverity.Warning, dataOffset);
        }
        crc = 0;
        compressed = expanded = end = 0;
        return false;
    }

    private void ChargeDescriptorSearch(long bytes) => _descriptorSearchBudget -= Math.Max(0, bytes);

    private bool TryDescriptorEndingAt(long dataOffset, long end, bool zip64, out uint crc, out long compressed,
        out long expanded) {
        var bytes = new byte[24];
        foreach (bool wide in zip64 ? new[] { true, false } : new[] { false, true }) {
            foreach (bool signed in new[] { true, false }) {
                int length = (wide ? 20 : 12) + (signed ? 4 : 0);
                long start = end - length;
                if (start < dataOffset || ReadAvailable(start, bytes, length) < length) continue;
                int field = signed ? 4 : 0;
                if (signed && EmailBinary.ReadUInt32(bytes, 0) != DataDescriptorSignature) continue;
                if (ReadSize(bytes, field + 4, wide) != start - dataOffset) continue;
                crc = EmailBinary.ReadUInt32(bytes, field);
                compressed = start - dataOffset;
                expanded = ReadSize(bytes, field + (wide ? 12 : 8), wide);
                return true;
            }
        }
        crc = 0;
        compressed = expanded = 0;
        return false;
    }

    private static long ReadSize(byte[] bytes, int offset, bool wide) =>
        wide ? (long)BinaryPrimitives.ReadUInt64LittleEndian(bytes.AsSpan(offset, 8)) : EmailBinary.ReadUInt32(bytes, offset);

    private long FindHeader(long start, long limit) {
        var buffer = new byte[SearchBufferLength];
        long position = start;
        while (position + 4 <= limit) {
            _cancellationToken.ThrowIfCancellationRequested();
            int read = ReadFull(position, buffer, limit);
            for (int index = 0; index + 4 <= read; index++) {
                uint value = EmailBinary.ReadUInt32(buffer, index);
                if (value == LocalHeaderSignature || value == CentralHeaderSignature ||
                    value == EndOfCentralDirectorySignature) return position + index;
            }
            if (position + read >= limit) break;
            position += read - 3;
        }
        return -1;
    }

    private static bool HasZip64Extra(byte[] extra) {
        int offset = 0;
        while (offset + 4 <= extra.Length) {
            if (BinaryPrimitives.ReadUInt16LittleEndian(extra.AsSpan(offset, 2)) == 1) return true;
            offset += 4 + BinaryPrimitives.ReadUInt16LittleEndian(extra.AsSpan(offset + 2, 2));
        }
        return false;
    }

    private long FindSignature(long start, uint signature, long limit = -1) {
        if (limit < 0) limit = _length;
        var buffer = new byte[SearchBufferLength];
        long position = start;
        while (position + 4 <= limit) {
            _cancellationToken.ThrowIfCancellationRequested();
            int read = ReadFull(position, buffer, limit);
            for (int index = 0; index + 4 <= read; index++)
                if (EmailBinary.ReadUInt32(buffer, index) == signature) return position + index;
            if (position + read >= limit) break;
            position += read - 3;
        }
        return -1;
    }

    private static void ReadZip64Sizes(byte[] extra, ref long expanded, ref long compressed) {
        int offset = 0;
        while (offset + 4 <= extra.Length) {
            int id = BinaryPrimitives.ReadUInt16LittleEndian(extra.AsSpan(offset, 2));
            int size = BinaryPrimitives.ReadUInt16LittleEndian(extra.AsSpan(offset + 2, 2));
            if (offset + 4 + size > extra.Length) return;
            if (id == 1) {
                int field = offset + 4;
                if (expanded == uint.MaxValue && field + 8 <= offset + 4 + size) {
                    expanded = (long)BinaryPrimitives.ReadUInt64LittleEndian(extra.AsSpan(field, 8));
                    field += 8;
                }
                if (compressed == uint.MaxValue && field + 8 <= offset + 4 + size)
                    compressed = (long)BinaryPrimitives.ReadUInt64LittleEndian(extra.AsSpan(field, 8));
                return;
            }
            offset += 4 + size;
        }
    }

    private static string DecodeName(byte[] bytes) => Encoding.UTF8.GetString(bytes);

    /// <summary>Reads a search window; a short read means the source shrank, which would stall the search.</summary>
    private int ReadFull(long position, byte[] buffer, long limit) {
        int expected = (int)Math.Min(buffer.Length, limit - position);
        int read = ReadAvailable(position, buffer, expected);
        if (read != expected) throw new IOException("The OLM source changed length during recovery.");
        return read;
    }

    private int ReadAvailable(long offset, byte[] buffer, int count) {
        if (offset >= _length || offset < 0) return 0;
        count = (int)Math.Min(count, _length - offset);
        _source.Position = offset;
        int total = 0;
        while (total < count) {
            int read = _source.Read(buffer, total, count - total);
            if (read == 0) break;
            total += read;
        }
        return total;
    }

    private void Add(string code, string message, OfficeDiagnosticSeverity severity, long? offset,
        string? location = null) =>
        _diagnostics.Add(EmailDiagnostic.ForStore(code, message, severity,
            location ?? (offset.HasValue ? "offset 0x" + offset.Value.ToString("x", CultureInfo.InvariantCulture) : null),
            severity == OfficeDiagnosticSeverity.Error ? OfficeConversionLossKind.Omission : OfficeConversionLossKind.Approximation,
            operation: "salvage", byteOffset: offset));

    private sealed class ZipEntry {
        internal ZipEntry(string name, ushort flags, ushort method, uint crc, long compressedSize, long expandedSize,
            long localHeaderOffset, long? dataOffset, bool nameTooLong = false, byte[]? directoryNameBytes = null,
            long payloadUpperBound = 0, bool directoryUsesZip64Sizes = false) {
            NameTooLong = nameTooLong;
            Name = name;
            Flags = flags;
            Method = method;
            Crc = crc;
            CompressedSize = compressedSize;
            ExpandedSize = expandedSize;
            LocalHeaderOffset = localHeaderOffset;
            DataOffset = dataOffset;
            DirectoryNameBytes = directoryNameBytes;
            PayloadUpperBound = payloadUpperBound;
            DirectoryUsesZip64Sizes = directoryUsesZip64Sizes;
        }

        internal byte[]? DirectoryNameBytes { get; }
        internal long PayloadUpperBound { get; }
        internal bool DirectoryUsesZip64Sizes { get; }

        /// <summary>The name is longer than recovery keeps; <see cref="Name"/> holds only its start.</summary>
        internal bool NameTooLong { get; }
        internal string Name { get; }
        internal ushort Flags { get; }
        internal ushort Method { get; }
        internal uint Crc { get; }
        internal long CompressedSize { get; }
        /// <summary>Declared decoded size, or -1 when no size could be established.</summary>
        internal long ExpandedSize { get; }
        internal long LocalHeaderOffset { get; }
        internal long? DataOffset { get; }
    }

    private readonly struct RecoveryEntry {
        internal RecoveryEntry(string path, long? offset, string folderId, OutlookItemKind kind) {
            Path = path;
            Offset = offset;
            FolderId = folderId;
            Kind = kind;
        }

        internal string Path { get; }
        internal long? Offset { get; }
        internal string FolderId { get; }
        internal OutlookItemKind Kind { get; }
    }

    private readonly struct Outcome {
        internal Outcome(int entryIndex, int index) {
            EntryIndex = entryIndex;
            Index = index;
            Failure = null;
        }

        internal Outcome(int index, EmailStoreSalvageEntry failure) {
            EntryIndex = -1;
            Index = index;
            Failure = failure;
        }

        internal int EntryIndex { get; }
        internal int Index { get; }
        internal EmailStoreSalvageEntry? Failure { get; }

        internal long? GetOffset(List<RecoveryEntry> entries) =>
            Failure != null ? Failure.SourceOffset : entries[EntryIndex].Offset;
    }

    private readonly struct Repair {
        internal Repair(long offset, string reason) {
            Offset = offset;
            Reason = reason;
        }

        internal long Offset { get; }
        internal string Reason { get; }
    }

    /// <summary>Read-only view of one byte range of the shared source.</summary>
    private sealed class SliceStream : Stream {
        private readonly OlmSalvage _owner;
        private readonly long _start;
        private readonly long _length;
        private long _position;

        internal SliceStream(OlmSalvage owner, long start, long length) {
            _owner = owner;
            _start = start;
            _length = length;
        }

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => _length;
        public override long Position { get => _position; set => throw new NotSupportedException(); }

        public override int Read(byte[] buffer, int offset, int count) {
            long remaining = _length - _position;
            if (remaining <= 0 || count == 0) return 0;
            _owner._source.Position = _start + _position;
            int read = _owner._source.Read(buffer, offset, (int)Math.Min(count, remaining));
            _position += read;
            _owner._payloadReadBudget -= read;
            return read;
        }

        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }

    /// <summary>Counts decoded bytes and stops a damaged entry at the configured entry bound.</summary>
    private sealed class CountingStream : Stream {
        private readonly Stream _inner;
        private readonly long _maximum;

        private readonly string _limitName;

        internal CountingStream(Stream inner, long maximum, string limitName) {
            _inner = inner;
            _maximum = maximum;
            _limitName = limitName;
        }

        internal long BytesRead { get; private set; }
        internal bool ReachedLimit { get; private set; }
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => BytesRead; set => throw new NotSupportedException(); }

        public override int Read(byte[] buffer, int offset, int count) {
            if (BytesRead >= _maximum) {
                ReachedLimit = true;
                throw new InvalidDataException("The damaged entry exceeds " + _limitName + ".");
            }
            int read = _inner.Read(buffer, offset, (int)Math.Min(count, _maximum - BytesRead));
            BytesRead += read;
            return read;
        }

        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        protected override void Dispose(bool disposing) {
            if (disposing) _inner.Dispose();
            base.Dispose(disposing);
        }
    }
}
