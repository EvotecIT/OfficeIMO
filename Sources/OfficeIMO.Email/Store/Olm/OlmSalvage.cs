using System.IO.Compression;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Email.Store;

/// <summary>
/// Recovers an OLM archive whose ZIP structure is damaged. Entries come from the central directory when it is
/// intact and from local entry headers otherwise; each entry is verified against its CRC-32 before it is copied to
/// a rebuilt archive inside the destination root, which the normal OLM reader then projects.
/// </summary>
internal sealed partial class OlmSalvage {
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

    /// <summary>Applies the outcome bound; the stop diagnostic is reported once.</summary>
    private bool AtItemLimit() {
        if (_results.Count < _options.MaxRecoveredItems) return false;
        if (!_stoppedAtLimit || !_diagnostics.Any(diagnostic => diagnostic.Code == "EMAIL_STORE_SALVAGE_ITEM_LIMIT"))
            Add("EMAIL_STORE_SALVAGE_ITEM_LIMIT", "Recovery stopped at the configured item bound.",
                OfficeDiagnosticSeverity.Warning, null);
        _stoppedAtLimit = true;
        return true;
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
    private sealed class SliceStream : OfficeForwardReadStream {
        private readonly OlmSalvage _owner;
        private readonly long _start;
        private readonly long _length;
        private long _position;

        internal SliceStream(OlmSalvage owner, long start, long length) {
            _owner = owner;
            _start = start;
            _length = length;
        }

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
    }

    /// <summary>Counts decoded bytes and stops a damaged entry at the configured entry bound.</summary>
    private sealed class CountingStream : OfficeForwardReadStream {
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

        protected override void Dispose(bool disposing) {
            if (disposing) _inner.Dispose();
            base.Dispose(disposing);
        }
    }
}
