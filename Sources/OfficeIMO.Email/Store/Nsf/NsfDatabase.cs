namespace OfficeIMO.Email.Store;

/// <summary>Finds and reads notes and attachment objects of an unencrypted NSF database.</summary>
/// <remarks>
/// All positions count 256-byte pages. A note identifier leads through a record relocation vector (RRV) bucket to a page
/// of the file or to a slot of a shared bucket. Every note repeats its identifier, so a wrong lookup is never returned.
/// Objects, such as the content of an attachment, have no identifier in their header.
/// </remarks>
internal sealed class NsfDatabase {
    private const int FileHeaderLength = 1024;
    private const int PageShift = 8;
    private const int SuperblockHeaderLength = 100;
    private const int DescriptorBlockHeaderLength = 66;
    private const int BlockFooterLength = 12;
    private const int MaximumStructureLength = 64 * 1024 * 1024;
    private const int MapPageLength = 8192;
    private const int SectorLength = 512;
    private const int SummaryDescriptorLength = 14;
    private const int SummaryMapPrefixLength = 210;
    private const int SummaryPageEntryOffset = 250;
    private const int SummaryPageEntryCount = 567;
    private const int NonSummaryDescriptorLength = 6;
    private const int NonSummaryMapPrefixLength = 64;
    private const int NonSummaryPageEntryOffset = 104;
    private const int NonSummaryPageEntryCount = 1344;
    private const int BitmapDescriptorLength = 20;
    private const int RrvHeaderLength = 32;
    private const int RrvEntryLength = 8;
    private const int BucketHeaderLength = 66;
    private const int MaximumBucketLength = 64 * 1024;
    private const int MaximumCachedBuckets = 128;
    // Items refer to their field with a 16-bit number.
    private const int MaximumFieldCount = 65536;
    private const uint SlotFlag = 0x80000000;
    private const int ShortObjectHeaderLength = 22;
    private const int LongObjectHeaderLength = 115;
    private const int ObjectChecksumOffset = 24;
    private const int ObjectChecksumLength = 40;

    private readonly NsfSource _source;
    private readonly int _rrvBucketLength;
    private readonly List<uint> _summaryBuckets = new List<uint>();
    private readonly List<uint> _nonSummaryBuckets = new List<uint>();
    private readonly List<RrvDescriptor> _rrvBuckets = new List<RrvDescriptor>();
    private readonly List<NsfFieldName> _fields = new List<NsfFieldName>();
    private readonly Dictionary<uint, byte[]> _bucketCache = new Dictionary<uint, byte[]>();
    private readonly byte[]? _currentRrvBucket;
    private byte[]? _loadedRrvBucket;
    private int _loadedRrvIndex = -1;

    internal NsfDatabase(NsfSource source, Action<EmailDiagnostic> report, CancellationToken cancellationToken) {
        _source = source;
        if (source.Length < FileHeaderLength) throw NsfSource.Invalid("The file header is truncated.");
        byte[] header = source.Read(0, FileHeaderLength, cancellationToken);
        if (!HasSignature(header, header.Length)) throw NsfSource.Invalid("The file header is invalid.");
        uint version = EmailBinary.ReadUInt32(header, 6);
        if (version is not (43 or 52 or 53 or 55)) {
            throw NsfSource.Invalid("On-disk structure (ODS) version " + version.ToString(CultureInfo.InvariantCulture) +
                " is not supported. Versions 43, 52, 53 and 55 are; compact a copy of the database in Notes or Domino to one of them.");
        }
        if (version is 53 or 55) {
            report(EmailDiagnostic.ForStore("EMAIL_STORE_NSF_VERSION_WITHOUT_MAIL_CHECK", "The database has on-disk structure (ODS) version " +
                version.ToString(CultureInfo.InvariantCulture) + ". Reading this version was checked only on application databases, not on mail.",
                OfficeDiagnosticSeverity.Information, "nsf:header"));
        }
        bool encrypted = EmailBinary.ReadUInt32(header, 640) != 0;
        _rrvBucketLength = EmailBinary.ReadUInt16(header, 76);
        if (_rrvBucketLength < SectorLength || _rrvBucketLength % SectorLength != 0)
            throw NsfSource.Invalid("The note index has an invalid bucket size.");

        try {
            _currentRrvBucket = ReadSuperblock(header, report, cancellationToken);
            ReadBucketDescriptorBlock(header, cancellationToken);
        } catch (InvalidDataException) when (encrypted) {
            throw Encrypted();
        }
        if (encrypted || !HasReadableIndex(cancellationToken)) throw Encrypted();
    }

    /// <summary>Notes in the trash according to the database.</summary>
    internal uint TrashCount { get; private set; }

    internal IReadOnlyList<NsfFieldName> Fields => _fields;
    internal NsfSource Source => _source;

    internal static bool HasSignature(byte[] header, int length) {
        if (length < 10 || header[0] != 0x1A || header[1] != 0) return false;
        uint headerLength = EmailBinary.ReadUInt32(header, 2);
        uint version = EmailBinary.ReadUInt32(header, 6);
        return headerLength >= SectorLength && headerLength <= 65536 && headerLength % 4 == 0 && version >= 16 && version < 256;
    }

    /// <summary>Lists every identifier in use, in creation order.</summary>
    /// <param name="reportDamaged">Called for every index bucket that is left out because it is damaged.</param>
    /// <param name="cancellationToken">Cancels the enumeration.</param>
    internal IEnumerable<uint> EnumerateIdentifiers(Action reportDamaged, CancellationToken cancellationToken) {
        for (int bucketIndex = 0; bucketIndex < _rrvBuckets.Count; bucketIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            byte[]? bucket = TryLoadRrvBucket(bucketIndex, cancellationToken);
            if (bucket == null) {
                reportDamaged();
                continue;
            }
            uint first = _rrvBuckets[bucketIndex].FirstIdentifier;
            uint end = bucketIndex + 1 < _rrvBuckets.Count ? _rrvBuckets[bucketIndex + 1].FirstIdentifier : uint.MaxValue;
            bool hasEntriesOfNext = false;
            for (int entry = 0; entry < EntriesPerRrvBucket; entry++) {
                if (!IsInUse(bucket, entry)) continue;
                uint identifier = first + 4 * (uint)entry;
                if (identifier < end) yield return identifier;
                else hasEntriesOfNext = true;
            }
            if (hasEntriesOfNext) reportDamaged();
        }
    }

    /// <summary>Opens the record of an identifier, or returns null when nothing is stored for it.</summary>
    internal NsfRecord? OpenRecord(uint identifier, CancellationToken cancellationToken) {
        int bucketIndex = FindRrvBucket(identifier);
        if (bucketIndex < 0) return null;
        uint distance = identifier - _rrvBuckets[bucketIndex].FirstIdentifier;
        if (distance % 4 != 0) return null;
        byte[] bucket = TryLoadRrvBucket(bucketIndex, cancellationToken) ?? throw NsfSource.Invalid("A note index bucket is damaged.");
        int entry = (int)(distance / 4);
        if (!IsInUse(bucket, entry)) return null;
        uint location = EmailBinary.ReadUInt32(bucket, RrvHeaderLength + entry * RrvEntryLength);
        uint slot = EmailBinary.ReadUInt32(bucket, RrvHeaderLength + entry * RrvEntryLength + 4);
        return (location & SlotFlag) != 0
            ? OpenSlot(_summaryBuckets, location & 0xFFFFFF, (int)(slot & 0x7FF), cancellationToken)
            : new NsfRecord(_source, (long)location << PageShift);
    }

    /// <summary>Opens the contents of an object, or returns null when they are not in the database.</summary>
    /// <param name="identifier">Identifier of the object.</param>
    /// <param name="checksum">SHA-1 field of the longer header as text, or null for the shorter header. Only files fill it.</param>
    /// <param name="cancellationToken">Cancels the read.</param>
    internal NsfRecord? OpenObject(uint identifier, out string? checksum, CancellationToken cancellationToken) {
        checksum = null;
        NsfRecord? record = OpenRecord(identifier, cancellationToken);
        if (record == null || !record.IsInFile) return null;
        // The header names the class of the note and the kind of object, but not the object's identifier.
        byte[] header = record.Read(0, (int)Math.Max(ShortObjectHeaderLength, Math.Min(LongObjectHeaderLength, record.Length)), cancellationToken);
        int headerLength = header[1] != 0 ? 0 : header[0] == 0x07 ? ShortObjectHeaderLength
            : header[0] == 0x1B && header.Length == LongObjectHeaderLength ? LongObjectHeaderLength : 0;
        long length = EmailBinary.ReadUInt32(header, 2) - (long)headerLength;
        if (headerLength == 0 || length <= 0 || headerLength + length > record.Length) throw NsfSource.Invalid("An object record is damaged.");
        if (headerLength == LongObjectHeaderLength)
            checksum = System.Text.Encoding.ASCII.GetString(header, ObjectChecksumOffset, ObjectChecksumLength);
        return new NsfRecord(_source, record.Offset + headerLength, length);
    }

    /// <summary>Opens the separately stored values of a note.</summary>
    internal NsfRecord OpenNonSummary(uint location, CancellationToken cancellationToken) =>
        (location & SlotFlag) != 0
            ? OpenSlot(_nonSummaryBuckets, location & 0xFFFFFF, (int)(location >> 24 & 0x7F), cancellationToken)
            : new NsfRecord(_source, (long)location << PageShift);

    private int EntriesPerRrvBucket => (_rrvBucketLength - RrvHeaderLength) / RrvEntryLength;

    private byte[]? ReadSuperblock(byte[] fileHeader, Action<EmailDiagnostic> report,
        CancellationToken cancellationToken) {
        var copies = new List<(uint WriteCount, long Offset, byte[] Header)>();
        for (int index = 0; index < 4; index++) {
            long offset = (long)EmailBinary.ReadUInt32(fileHeader, 560 + 8 * index) << PageShift;
            if (offset == 0 || offset > _source.Length - SuperblockHeaderLength) continue;
            byte[] header = _source.Read(offset, SuperblockHeaderLength, cancellationToken);
            if (header[0] == 0x0E && header[1] == 0) copies.Add((EmailBinary.ReadUInt32(header, 60), offset, header));
        }
        copies.Sort((left, right) => right.WriteCount.CompareTo(left.WriteCount));

        InvalidDataException? failure = null;
        for (int index = 0; index < copies.Count; index++) {
            (_, long offset, byte[] header) = copies[index];
            try {
                byte[] body = ReadBody(offset, header, SuperblockHeaderLength, EmailBinary.ReadUInt32(header, 10),
                    EmailBinary.ReadUInt32(header, 64), compressed: header[68] != 0, cancellationToken);
                byte[]? current = ReadBucketMaps(header, body, EmailBinary.ReadUInt16(fileHeader, 0x3C), cancellationToken);
                TrashCount = EmailBinary.ReadUInt32(header, 78);
                if (index > 0) {
                    report(EmailDiagnostic.ForStore("EMAIL_STORE_NSF_SUPERBLOCK_DAMAGED",
                        "The newest copy of the database index is damaged. An older copy was used, so the newest messages can be missing.",
                        OfficeDiagnosticSeverity.Warning, "nsf:superblock", OfficeConversionLossKind.Approximation, operation: "open-store",
                        suggestedAction: "Repair a copy of the database with Notes or Domino and read it again."));
                }
                return current;
            } catch (InvalidDataException exception) {
                failure ??= exception;
            }
        }
        throw failure ?? NsfSource.Invalid("It has no usable superblock.");
    }

    private byte[] ReadBody(long offset, byte[] header, int headerLength, uint bodyLength, uint storedLength,
        bool compressed, CancellationToken cancellationToken) {
        if (storedLength < headerLength + BlockFooterLength || storedLength > MaximumStructureLength ||
            bodyLength > MaximumStructureLength) throw NsfSource.Invalid("A database index declares an invalid size.");
        byte[] stored = _source.Read(offset + headerLength, (int)storedLength - headerLength - BlockFooterLength, cancellationToken);
        if (compressed) return NsfCompression.DecodeCxSegments(stored, 0, stored.Length, (int)bodyLength);
        if (stored.Length < bodyLength) throw NsfSource.Invalid("A database index ends early.");
        return stored;
    }

    private byte[]? ReadBucketMaps(byte[] header, byte[] body, int bitmapCount, CancellationToken cancellationToken) {
        long residentSummary = EmailBinary.ReadUInt32(header, 14);
        long residentNonSummary = EmailBinary.ReadUInt32(header, 18);
        long summaryPages = EmailBinary.ReadUInt32(header, 70);
        long nonSummaryPages = EmailBinary.ReadUInt32(header, 74);
        if (summaryPages < 1 || summaryPages > body.Length / SummaryDescriptorLength ||
            nonSummaryPages > body.Length / NonSummaryDescriptorLength)
            throw NsfSource.Invalid("The bucket map declares an invalid size.");
        // The last page of both maps is in the superblock. All others are pages of their own in the file.
        if (summaryPages - 1 + Math.Max(0, nonSummaryPages - 1) > _source.Length / MapPageLength)
            throw NsfSource.Invalid("The bucket map has more pages than the file can hold.");

        _summaryBuckets.Clear();
        _nonSummaryBuckets.Clear();
        for (int page = 0; page < summaryPages - 1; page++) {
            ReadMapPage(body, page * SummaryDescriptorLength, SummaryPageEntryOffset, SummaryPageEntryCount,
                SummaryDescriptorLength, _summaryBuckets, cancellationToken);
        }
        long offset = summaryPages * SummaryDescriptorLength;
        ReadMap(body, offset + SummaryMapPrefixLength, residentSummary, SummaryDescriptorLength, _summaryBuckets);
        offset += MapPageLength;

        if (nonSummaryPages > 0) {
            for (int page = 0; page < nonSummaryPages - 1; page++) {
                ReadMapPage(body, checked((int)offset) + page * NonSummaryDescriptorLength, NonSummaryPageEntryOffset,
                    NonSummaryPageEntryCount, NonSummaryDescriptorLength, _nonSummaryBuckets, cancellationToken);
            }
            offset += nonSummaryPages * NonSummaryDescriptorLength;
            ReadMap(body, offset + NonSummaryMapPrefixLength, residentNonSummary, NonSummaryDescriptorLength, _nonSummaryBuckets);
            offset += MapPageLength;
        }

        // The newest note index bucket is kept here, and its copy in the file can lack the newest notes. The header has the
        // size of the bucket, or zero when all buckets are only in the file.
        if (EmailBinary.ReadUInt32(header, 26) == 0) return null;
        offset += (long)bitmapCount * BitmapDescriptorLength;
        if (offset > body.Length - _rrvBucketLength) throw NsfSource.Invalid("The newest note index is missing.");
        var current = new byte[_rrvBucketLength];
        Buffer.BlockCopy(body, (int)offset, current, 0, current.Length);
        if (!IsRrvBucket(current)) throw NsfSource.Invalid("The newest note index is damaged.");
        return current;
    }

    private void ReadMapPage(byte[] body, int descriptorOffset, int entryOffset, int entryCount, int entryLength,
        List<uint> buckets, CancellationToken cancellationToken) {
        if (descriptorOffset > body.Length - 4) throw NsfSource.Invalid("The bucket map ends early.");
        byte[] page = _source.Read((long)EmailBinary.ReadUInt32(body, descriptorOffset) << PageShift, MapPageLength, cancellationToken);
        if (page[0] != 0x11 || page[1] != 0) throw NsfSource.Invalid("A bucket map page is damaged.");
        for (int sector = 0; sector < MapPageLength / SectorLength; sector++) {
            byte packed = page[22 + sector / 2];
            RestoreNibble(page, sector * SectorLength + 40, sector % 2 == 0 ? packed >> 4 : packed & 0xF);
        }
        ReadMap(page, entryOffset, entryCount, entryLength, buckets);
    }

    private static void ReadMap(byte[] bytes, long offset, long count, int entryLength, List<uint> buckets) {
        if (count > bytes.Length || offset + count * entryLength > bytes.Length) throw NsfSource.Invalid("The bucket map ends early.");
        for (long index = 0; index < count; index++) buckets.Add(EmailBinary.ReadUInt32(bytes, (int)(offset + index * entryLength)));
    }

    private void ReadBucketDescriptorBlock(byte[] fileHeader, CancellationToken cancellationToken) {
        var copies = new List<(uint WriteCount, long Offset, byte[] Header)>();
        for (int index = 0; index < 2; index++) {
            long offset = (long)EmailBinary.ReadUInt32(fileHeader, 628 + 8 * index) << PageShift;
            if (offset == 0 || offset > _source.Length - DescriptorBlockHeaderLength) continue;
            byte[] header = _source.Read(offset, DescriptorBlockHeaderLength, cancellationToken);
            if (header[0] == 1 && header[1] == 0) copies.Add((EmailBinary.ReadUInt32(header, 10), offset, header));
        }
        copies.Sort((left, right) => right.WriteCount.CompareTo(left.WriteCount));

        InvalidDataException? failure = null;
        foreach ((_, long offset, byte[] header) in copies) {
            try {
                byte[] body = ReadBody(offset, header, DescriptorBlockHeaderLength, EmailBinary.ReadUInt32(header, 6),
                    EmailBinary.ReadUInt32(header, 14), compressed: true, cancellationToken);
                ReadDescriptors(header, body);
                return;
            } catch (InvalidDataException exception) {
                failure ??= exception;
            }
        }
        throw failure ?? NsfSource.Invalid("It has no usable bucket descriptor block.");
    }

    private void ReadDescriptors(byte[] header, byte[] body) {
        const int rrvDescriptorLength = 8;
        const int fieldDescriptorLength = 10;
        long rrvCount = EmailBinary.ReadUInt32(header, 38);
        long fieldCount = EmailBinary.ReadUInt32(header, 26);
        long fieldOffset = rrvCount * rrvDescriptorLength;
        long nameOffset = fieldOffset + fieldCount * fieldDescriptorLength + 4 * Math.Max(1L, EmailBinary.ReadUInt32(header, 30));
        if (nameOffset > body.Length) throw NsfSource.Invalid("The bucket descriptor block ends early.");
        if (fieldCount > MaximumFieldCount) throw NsfSource.Invalid("It declares too many fields.");

        _rrvBuckets.Clear();
        _fields.Clear();
        for (int index = 0; index < rrvCount; index++) {
            // The lowest bit separates buckets of documents from those of other notes and objects.
            uint page = EmailBinary.ReadUInt32(body, index * rrvDescriptorLength) & ~1u;
            _rrvBuckets.Add(new RrvDescriptor(page, EmailBinary.ReadUInt32(body, index * rrvDescriptorLength + 4)));
        }
        _rrvBuckets.Sort((left, right) => left.FirstIdentifier.CompareTo(right.FirstIdentifier));
        // A bucket can begin before the end of the previous one. Its identifiers then belong to it, and Notes leaves the
        // entries at the end of the previous bucket unused.
        for (int index = 1; index < _rrvBuckets.Count; index++) {
            if (_rrvBuckets[index].FirstIdentifier == _rrvBuckets[index - 1].FirstIdentifier)
                throw NsfSource.Invalid("Two note index buckets have the same identifiers.");
        }
        uint span = 4 * (uint)EntriesPerRrvBucket;
        if (_rrvBuckets.Count > 0 && _rrvBuckets[_rrvBuckets.Count - 1].FirstIdentifier > uint.MaxValue - span)
            throw NsfSource.Invalid("A note index bucket has an invalid identifier.");

        long remainingNames = body.Length - nameOffset;
        for (int index = 0; index < fieldCount; index++) {
            int offset = (int)fieldOffset + index * fieldDescriptorLength;
            long start = nameOffset + EmailBinary.ReadUInt32(body, offset);
            int length = EmailBinary.ReadUInt16(body, offset + 4);
            if (start + length > body.Length) throw NsfSource.Invalid("A field name lies outside the bucket descriptor block.");
            // Every name is stored once, so together they cannot be longer than the space they are stored in.
            if ((remainingNames -= length) < 0) throw NsfSource.Invalid("Its field names overlap.");
            // The type is stored with its class in the high byte, as in the item values.
            int type = body[offset + 7] << 8 | body[offset + 6];
            _fields.Add(new NsfFieldName(NsfText.Decode(body, (int)start, length), type));
        }
    }

    private bool HasReadableIndex(CancellationToken cancellationToken) {
        for (int index = 0; index < _rrvBuckets.Count; index++) {
            byte[]? bucket = ReadRrvBucket(index, cancellationToken);
            if (bucket != null && IsRrvBucket(bucket)) return true;
        }
        return _rrvBuckets.Count == 0;
    }

    // Finds the last bucket that begins at or before the identifier.
    private int FindRrvBucket(uint identifier) {
        int low = 0;
        int high = _rrvBuckets.Count - 1;
        while (low <= high) {
            int middle = low + (high - low) / 2;
            if (identifier < _rrvBuckets[middle].FirstIdentifier) high = middle - 1;
            else low = middle + 1;
        }
        return high >= 0 && identifier - _rrvBuckets[high].FirstIdentifier < 4 * (uint)EntriesPerRrvBucket ? high : -1;
    }

    private byte[]? TryLoadRrvBucket(int index, CancellationToken cancellationToken) {
        if (_loadedRrvIndex == index) return _loadedRrvBucket;
        byte[]? bucket = ReadRrvBucket(index, cancellationToken);
        if (bucket == null || !IsRrvBucket(bucket) || EmailBinary.ReadUInt32(bucket, 6) != _rrvBuckets[index].FirstIdentifier) return null;
        _loadedRrvBucket = bucket;
        _loadedRrvIndex = index;
        return bucket;
    }

    private byte[]? ReadRrvBucket(int index, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        RrvDescriptor descriptor = _rrvBuckets[index];
        return _currentRrvBucket != null && EmailBinary.ReadUInt32(_currentRrvBucket, 6) == descriptor.FirstIdentifier
            ? _currentRrvBucket
            : (long)descriptor.Page << PageShift > _source.Length - _rrvBucketLength ? null
            : _source.Read((long)descriptor.Page << PageShift, _rrvBucketLength, cancellationToken);
    }

    private static bool IsRrvBucket(byte[] bucket) => bucket[0] == 6 && bucket[1] == 0x20;

    private static bool IsInUse(byte[] bucket, int entry) {
        uint location = EmailBinary.ReadUInt32(bucket, RrvHeaderLength + entry * RrvEntryLength);
        if (location == 0 || location == 0x7FFFFFFF || location == uint.MaxValue) return false;
        uint slotBucket = location & 0xFFFFFF;
        return (location & SlotFlag) == 0 || slotBucket != 0 && slotBucket != 0xFFFFFF;
    }

    private NsfRecord OpenSlot(List<uint> map, uint bucketNumber, int slot, CancellationToken cancellationToken) {
        if (bucketNumber == 0 || bucketNumber > map.Count) throw NsfSource.Invalid("A note refers to a missing bucket.");
        byte[] bucket = LoadBucket(map[(int)bucketNumber - 1], cancellationToken);
        long table = bucket.Length - (long)EmailBinary.ReadUInt32(bucket, 50);
        long entry = table - 4L * slot;
        if (slot == 0 || slot > EmailBinary.ReadUInt32(bucket, 44) || table > bucket.Length - 4 || entry < BucketHeaderLength)
            throw NsfSource.Invalid("A note refers to a missing bucket slot.");
        int offset = EmailBinary.ReadUInt16(bucket, (int)entry);
        int length = EmailBinary.ReadUInt16(bucket, (int)entry + 2);
        if (offset < BucketHeaderLength || offset + length > entry) throw NsfSource.Invalid("A bucket slot is damaged.");
        return new NsfRecord(_source, bucket, offset, length);
    }

    private byte[] LoadBucket(uint page, CancellationToken cancellationToken) {
        if (_bucketCache.TryGetValue(page, out byte[]? cached)) return cached;
        long offset = (long)page << PageShift;
        byte[] header = _source.Read(offset, BucketHeaderLength, cancellationToken);
        uint length = EmailBinary.ReadUInt32(header, 6);
        if (header[0] != 2 || header[1] != 0x42 || length < SectorLength || length > MaximumBucketLength || length % SectorLength != 0)
            throw NsfSource.Invalid("A bucket is damaged.");
        byte[] bucket = _source.Read(offset, (int)length, cancellationToken);
        // Notes replaces one nibble of every sector with a marker and keeps the originals at the end of the bucket.
        for (int sector = 0; sector < bucket.Length / SectorLength; sector++) {
            byte packed = bucket[bucket.Length - 1 - sector / 2];
            RestoreNibble(bucket, sector * SectorLength + BucketHeaderLength, sector % 2 == 0 ? packed >> 4 : packed & 0xF);
        }
        if (_bucketCache.Count >= MaximumCachedBuckets) _bucketCache.Clear();
        _bucketCache.Add(page, bucket);
        return bucket;
    }

    private static void RestoreNibble(byte[] bytes, int offset, int nibble) =>
        bytes[offset] = (byte)(bytes[offset] & 0xF0 | nibble);

    private static InvalidDataException Encrypted() =>
        NsfSource.Invalid("It is encrypted. Remove the local encryption from a copy in Notes and compact it first.");

    private readonly struct RrvDescriptor {
        internal RrvDescriptor(uint page, uint firstIdentifier) {
            Page = page;
            FirstIdentifier = firstIdentifier;
        }
        internal uint Page { get; }
        internal uint FirstIdentifier { get; }
    }
}

/// <summary>Name and default value type of an NSF field.</summary>
internal readonly struct NsfFieldName {
    internal NsfFieldName(string name, int type) {
        Name = name;
        Type = type;
    }
    internal string Name { get; }
    internal int Type { get; }
}

/// <summary>A stored record, either in the file or in a loaded bucket.</summary>
internal sealed class NsfRecord {
    private readonly NsfSource _source;
    private readonly byte[]? _bucket;

    internal NsfRecord(NsfSource source, long offset) : this(source, offset, source.Length - offset) {
    }

    internal NsfRecord(NsfSource source, long offset, long length) {
        _source = source;
        Offset = offset;
        Length = length;
    }

    internal NsfRecord(NsfSource source, byte[] bucket, int offset, int length) {
        _source = source;
        _bucket = bucket;
        Offset = offset;
        Length = length;
    }

    /// <summary>Position in the file or in the bucket.</summary>
    internal long Offset { get; }

    /// <summary>Bytes the record can occupy at most.</summary>
    internal long Length { get; }

    internal bool IsInFile => _bucket == null;

    internal byte[] Read(long offset, int count, CancellationToken cancellationToken) {
        if (offset < 0 || count < 0 || offset > Length - count) throw NsfSource.Invalid("A record ends before its declared size.");
        if (_bucket == null) return _source.Read(Offset + offset, count, cancellationToken);
        _source.Charge(count);
        var result = new byte[count];
        Buffer.BlockCopy(_bucket, (int)(Offset + offset), result, 0, count);
        return result;
    }
}
