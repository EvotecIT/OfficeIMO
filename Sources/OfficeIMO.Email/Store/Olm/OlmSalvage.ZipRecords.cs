using System.Buffers.Binary;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Email.Store;

// Finds the entries: the central directory, local headers and data descriptors.
internal sealed partial class OlmSalvage {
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
}
