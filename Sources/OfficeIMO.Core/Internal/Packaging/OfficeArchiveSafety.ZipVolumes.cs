namespace OfficeIMO.Core.Internal;

internal static partial class OfficeArchiveSafety {
    /// <summary>The scan error for one part of a split ZIP that was opened without the others.</summary>
    internal const string SplitZipError = "This file is one part of a ZIP archive that is split into several files. All of its parts are needed.";

    /// <summary>Looks for a terminal-length classic ZIP end record as a format hint. The directory
    /// scan still validates the complete interpretation. The seekable source position is restored.</summary>
    internal static bool HasTerminalZipEndRecord(Stream source, CancellationToken token) =>
        HasTerminalZipEndRecord(source, token, out _);

    /// <summary>Also says whether the record belongs to the last part of a split archive.</summary>
    internal static bool HasTerminalZipEndRecord(Stream source, CancellationToken token, out bool split) {
        split = false;
        token.ThrowIfCancellationRequested();
        long length = source.Length;
        if (length < 22) return false;
        long originalPosition = source.Position;
        try {
            byte[] tail = ReadZipTerminalTail(source, length);
            int record = FindTerminalZipEndRecord(tail, 0, token);
            if (record < 0) return false;
            split = ReadZipUInt16(tail, record + 4) is not (0 or ushort.MaxValue);
            // A long comment leaves no room in the tail for the ZIP64 locator in front of the end record.
            long locatorOffset = length - tail.Length + record - 20;
            if (!split && locatorOffset >= 0) {
                var locator = new byte[20];
                ReadExactlyAt(source, locatorOffset, locator, locator.Length);
                split = ReadZipUInt32(locator, 0) == Zip64EndOfCentralDirectoryLocatorSignature && ReadZipUInt32(locator, 16) > 1;
            }
            return true;
        } finally {
            source.Position = originalPosition;
        }
    }

    /// <summary>Resolves an explicitly ordered ZIP source whose physical parts occupy one seekable address
    /// space. Disk-local and passive-prefix adjustments apply only to this reader profile. A successful scan
    /// appends one unambiguous directory in authored order and restores the source position.</summary>
    internal static ZipCentralDirectoryScanResult ScanZipVolumeDirectory(Stream source, IReadOnlyList<long> volumeStarts,
        int maximumPrefixBytes, int entryLimit, ICollection<ZipCentralDirectoryRecord> records, CancellationToken token,
        long maximumMetadataBytes) {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(volumeStarts);
        ArgumentNullException.ThrowIfNull(records);
        ArgumentOutOfRangeException.ThrowIfNegative(maximumPrefixBytes);
        ArgumentOutOfRangeException.ThrowIfNegative(entryLimit);
        ArgumentOutOfRangeException.ThrowIfNegative(maximumMetadataBytes);
        if (!source.CanRead || !source.CanSeek)
            throw new ArgumentException("ZIP volume inspection requires a readable seekable stream.", nameof(source));
        long length = source.Length;
        if (volumeStarts.Count == 0 || volumeStarts[0] != 0)
            throw new ArgumentException("ZIP volume starts must begin at zero.", nameof(volumeStarts));
        for (int i = 1; i < volumeStarts.Count; i++) {
            if (volumeStarts[i] <= volumeStarts[i - 1] || volumeStarts[i] >= length)
                throw new ArgumentException("ZIP volume starts must describe nonempty ordered parts.", nameof(volumeStarts));
        }

        long originalPosition = source.Position;
        try {
            token.ThrowIfCancellationRequested();
            if (length < 22) return ZipCentralDirectoryScanResult.Invalid("The ZIP archive is truncated or corrupt: its end-of-central-directory record was not found.");
            byte[] tail = ReadZipTerminalTail(source, length);
            long tailStart = length - tail.Length;
            var buffer = new byte[56];
            ReadExactlyAt(source, 0, buffer, 4);
            bool splitMarker = ReadZipUInt32(buffer, 0) == 0x08074b50U;
            long remainingMetadata = maximumMetadataBytes;
            List<ZipCentralDirectoryRecord>? accepted = null;
            ZipCentralDirectoryScanResult result = ZipCentralDirectoryScanResult.Invalid("The ZIP archive is truncated or corrupt: its end-of-central-directory record was not found.");
            ZipPrefixTooLongException? prefixTooLong = null;
            int firstEnd = FindTerminalZipEndRecord(tail, 0, token);
            bool competingEnd = firstEnd >= 0 && FindTerminalZipEndRecord(tail, firstEnd + 1, token) >= 0;
            for (int index = firstEnd; index >= 0; index = FindTerminalZipEndRecord(tail, index + 1, token)) {
                long eocd = tailStart + index;
                (ZipVolumeEnd? Classic, ZipVolumeEnd? Zip64) candidates;
                try {
                    candidates = ReadZipVolumeEnds(source, volumeStarts, tail, index, eocd, buffer);
                } catch (InvalidDataException error) {
                    if (accepted == null) result = ZipCentralDirectoryScanResult.Invalid(error.Message);
                    continue;
                }
                // Different counts can only represent a saturated classic field. Give the
                // ZIP64 replacement priority once the full directory and member framing validate.
                bool verifyZip64CountsFirst = candidates.Classic is { } classic && candidates.Zip64 is { } zip64 &&
                    (classic.EntriesOnEndDisk != zip64.EntriesOnEndDisk || classic.TotalEntries != zip64.TotalEntries);
                ZipVolumeEnd? first = verifyZip64CountsFirst ? candidates.Zip64 : candidates.Classic;
                ZipVolumeEnd? second = verifyZip64CountsFirst ? candidates.Classic : candidates.Zip64;
                for (int interpretation = 0; interpretation < 2; interpretation++) {
                    if ((interpretation == 0 ? first : second) is not { } end) continue;
                    try {
                        // Relative offsets already establish a lower bound before any member metadata is read.
                        if (end.Bias > maximumPrefixBytes)
                            throw new ZipPrefixTooLongException(end.Bias, maximumPrefixBytes);
                        if (end.TotalEntries > (ulong)entryLimit) {
                            if (competingEnd || first.HasValue && second.HasValue) {
                                // Rule out impossible directory framing without admitting extra entries.
                                ValidateOverLimitZipDirectory(source, end, buffer, token, ref remainingMetadata, maximumMetadataBytes);
                            } else {
                                ReadZipVolumeCentralHeader(source, end, end.DirectoryStart, buffer);
                            }
                            return ZipCentralDirectoryScanResult.Exceeded((long)Math.Min(end.TotalEntries, (ulong)long.MaxValue));
                        }
                        var entries = ReadZipVolumeEntries(source, end, maximumPrefixBytes, splitMarker, buffer, token,
                            ref remainingMetadata, maximumMetadataBytes);
                        if (accepted != null)
                            return ZipCentralDirectoryScanResult.Invalid("The ZIP source has more than one admissible directory interpretation.");
                        accepted = entries;
                        result = ZipCentralDirectoryScanResult.Valid(entries.Count,
                            entries.Any(entry => (entry.Flags & ZipEncryptionFlags) != 0), eocd + 22,
                            ReadZipUInt16(tail, index + 20), hasDirectorySignature: false);
                        if (verifyZip64CountsFirst && interpretation == 0) break;
                    } catch (InvalidDataException error) {
                        if (accepted == null) result = ZipCentralDirectoryScanResult.Invalid(error.Message);
                    } catch (ZipPrefixTooLongException error) {
                        // A smaller one can be another end record inside the real prefix.
                        if (prefixTooLong == null || error.PrefixLength > prefixTooLong.PrefixLength) prefixTooLong = error;
                    }
                }
            }
            if (accepted != null) {
                foreach (var entry in accepted) records.Add(entry);
            } else if (prefixTooLong != null) {
                // The caller can raise this setting, so no other mistake in the file hides it.
                return ZipCentralDirectoryScanResult.Invalid(prefixTooLong.Message);
            }
            return result;
        } finally {
            source.Position = originalPosition;
        }
    }

    private static byte[] ReadZipTerminalTail(Stream source, long length) {
        var tail = new byte[(int)Math.Min(length, 22L + ushort.MaxValue)];
        ReadExactlyAt(source, length - tail.Length, tail, tail.Length);
        return tail;
    }

    private static int FindTerminalZipEndRecord(byte[] tail, int start, CancellationToken token) {
        for (int index = start; index <= tail.Length - 22; index++) {
            token.ThrowIfCancellationRequested();
            if (IsTerminalZipEndRecord(tail, index)) return index;
        }
        return -1;
    }

    private static bool IsTerminalZipEndRecord(byte[] tail, int index) =>
        ReadZipUInt32(tail, index) == EndOfCentralDirectorySignature &&
        index + 22 + ReadZipUInt16(tail, index + 20) == tail.Length;

    private static (ZipVolumeEnd? Classic, ZipVolumeEnd? Zip64) ReadZipVolumeEnds(Stream source, IReadOnlyList<long> starts,
        byte[] tail, int index, long eocd, byte[] buffer) {
        var fields = new ZipVolumeEndFields(ReadZipUInt16(tail, index + 4), ReadZipUInt16(tail, index + 6),
            ReadZipUInt16(tail, index + 8), ReadZipUInt16(tail, index + 10),
            ReadZipUInt32(tail, index + 12), ReadZipUInt32(tail, index + 16));
        long locator = eocd - 20;
        uint locatorDisk = 0;
        uint diskCount = 0;
        ulong zip64Offset = 0;
        bool hasLocator = false;
        if (locator >= 0) {
            ReadExactlyAt(source, locator, buffer, 20);
            hasLocator = ReadZipUInt32(buffer, 0) == Zip64EndOfCentralDirectoryLocatorSignature;
            if (hasLocator) {
                locatorDisk = ReadZipUInt32(buffer, 4);
                zip64Offset = ReadZipUInt64(buffer, 8);
                diskCount = ReadZipUInt32(buffer, 16);
            }
        }

        bool trueSplit = starts.Count > 1 && (fields.Disk == ushort.MaxValue ? diskCount > 1 : fields.Disk != 0);
        var layout = new ZipVolumeLayout(starts, source.Length, trueSplit);
        if (eocd < layout.FinalStart)
            throw new InvalidDataException("A split ZIP end record and comment must lie on its final disk.");
        bool requiresZip64 = fields.Size == uint.MaxValue || fields.Offset == uint.MaxValue ||
            fields.Disk == ushort.MaxValue || fields.DirectoryDisk == ushort.MaxValue;
        ZipVolumeEnd? classic = requiresZip64 ? null : ResolveZipVolumeEnd(layout, fields, eocd);
        if (!hasLocator) {
            if (requiresZip64) throw new InvalidDataException("A masked ZIP end record requires a ZIP64 locator.");
            return (classic ?? throw new InvalidDataException("The ZIP end record disagrees with the volume sequence or directory bounds."), null);
        }

        try {
            ZipVolumeEnd zip64 = ReadZip64VolumeEnd(source, layout, fields, locator, locatorDisk, diskCount, zip64Offset, buffer);
            // A valid empty ZIP64 tail also fits an empty classic record after an apparent prefix.
            // Keep the ZIP64 interpretation when the supposed prefix is the tail just validated.
            if (classic is { Bias: > 0 } && fields.Size == 0) classic = null;
            return (classic, zip64);
        } catch (InvalidDataException) when (classic.HasValue) {
            return (classic, null);
        }
    }

    private static ZipVolumeEnd ReadZip64VolumeEnd(Stream source, ZipVolumeLayout layout, ZipVolumeEndFields fields,
        long locator, uint locatorDisk, uint diskCount, ulong zip64Offset, byte[] buffer) {
        // In the fixed V1 profile the physical ending follows directly from the locator's position.
        long zip64Position = locator - 56;
        if (locator < layout.FinalStart || diskCount != layout.FinalDisk + 1U ||
            !layout.TryTranslate(locatorDisk, zip64Offset, out long declaredZip64Position) ||
            declaredZip64Position > zip64Position)
            throw new InvalidDataException("The ZIP64 locator must be on the final disk and address the preceding end record.");
        long locatorBias = zip64Position - declaredZip64Position;
        if (locatorBias != 0 && !layout.AllowsPrefix)
            throw new InvalidDataException("Relative ZIP64 coordinates require the supported single-disk prefix profile.");
        ReadExactlyAt(source, zip64Position, buffer, 56);
        if (ReadZipUInt32(buffer, 0) != Zip64EndOfCentralDirectorySignature || ReadZipUInt64(buffer, 4) != 44)
            throw new InvalidDataException("The ZIP64 end record is malformed or has an unsupported extension.");
        // APPNOTE 4.3.14-16: each end record reports the disk where it starts.
        // If they differ, the final disk contains no central entries.
        ReadZip64Mirror(fields.Disk, ushort.MaxValue, layout.FinalDisk);
        uint endDisk = ReadZipUInt32(buffer, 16);
        if (endDisk != locatorDisk)
            throw new InvalidDataException("The ZIP64 end record disagrees with its locator disk.");
        ulong entriesHere = ReadZipUInt64(buffer, 24);
        ReadZip64Mirror(fields.EntriesHere, ushort.MaxValue, endDisk == layout.FinalDisk ? entriesHere : 0UL);
        var extended = new ZipVolumeEndFields(
            endDisk,
            ReadZip64Mirror(fields.DirectoryDisk, ushort.MaxValue, ReadZipUInt32(buffer, 20)),
            entriesHere,
            ReadZip64Mirror(fields.TotalEntries, ushort.MaxValue, ReadZipUInt64(buffer, 32)),
            ReadZip64Mirror(fields.Size, uint.MaxValue, ReadZipUInt64(buffer, 40)),
            ReadZip64Mirror(fields.Offset, uint.MaxValue, ReadZipUInt64(buffer, 48)));
        return ResolveZipVolumeEnd(layout, extended, zip64Position, locatorBias)
            ?? throw new InvalidDataException("The ZIP64 directory does not match the declared disk and offset.");
    }

    private static ZipVolumeEnd? ResolveZipVolumeEnd(ZipVolumeLayout layout, ZipVolumeEndFields fields, long directoryEnd,
        long? locatorBias = null) {
        if ((!locatorBias.HasValue && fields.Disk != layout.FinalDisk) || fields.EntriesHere > fields.TotalEntries || fields.TotalEntries > fields.Size / 46 ||
            !layout.TryTranslate(fields.DirectoryDisk, fields.Offset, out long declaredStart) || fields.Size > (ulong)directoryEnd)
            return null;
        long physicalStart = directoryEnd - (long)fields.Size;
        long bias = physicalStart - declaredStart;
        if (bias < 0 || !layout.AllowsPrefix && bias != 0 || locatorBias.HasValue && bias != locatorBias.Value) return null;
        return new ZipVolumeEnd(layout, layout.StartOfDisk(fields.Disk), fields.DirectoryDisk, physicalStart, directoryEnd, bias, fields.EntriesHere,
            fields.TotalEntries, locatorBias.HasValue);
    }

    private static uint ReadZip64Mirror(uint legacy, uint sentinel, uint extended) =>
        (uint)ReadZip64Mirror((ulong)legacy, sentinel, extended);

    private static ulong ReadZip64Mirror(ulong legacy, ulong sentinel, ulong extended) {
        if (legacy != sentinel && legacy != extended)
            throw new InvalidDataException("The ZIP64 directory disagrees with the classic end record.");
        return extended;
    }

    private static List<ZipCentralDirectoryRecord> ReadZipVolumeEntries(Stream source, ZipVolumeEnd end, int maximumPrefixBytes,
        bool splitMarker, byte[] header, CancellationToken token, ref long remainingMetadata, long maximumMetadataBytes) {
        long directorySize = end.DirectoryEnd - end.DirectoryStart;
        ChargeZipVolumeMetadata(directorySize, ref remainingMetadata, maximumMetadataBytes);
        var records = new List<ZipCentralDirectoryRecord>();
        long cursor = end.DirectoryStart;
        ulong entriesOnEndDisk = 0;
        for (ulong index = 0; index < end.TotalEntries; index++) {
            token.ThrowIfCancellationRequested();
            var (nameLength, extraLength, recordLength) = ReadZipVolumeCentralHeader(source, end, cursor, header);
            var rawName = new byte[nameLength];
            var extra = new byte[extraLength];
            ReadExactlyAt(source, cursor + 46, rawName, rawName.Length);
            ReadExactlyAt(source, cursor + 46 + nameLength, extra, extra.Length);
            if (!TryReadZipEntryCoordinates(header, 0, extra, 0, extra.Length, out var coordinates) ||
                !end.Layout.TryTranslate(coordinates.Disk, coordinates.Offset, out long declaredLocal) ||
                (end.Layout.TrueSplit || end.Zip64 && maximumPrefixBytes > 0) && !HasExactZip64MemberCoordinates(header, extra) ||
                declaredLocal >= end.DirectoryStart - end.Bias)
                throw new InvalidDataException("The ZIP member has invalid or unsupported local coordinates.");

            records.Add(CreateZipCentralRecord(header, coordinates, rawName, extra, declaredLocal + end.Bias,
                end.DirectoryStart, cursor, recordLength));
            if (cursor >= end.EndDiskStart) entriesOnEndDisk++;
            cursor += recordLength;
        }

        ValidateZipVolumeDirectoryEnd(end, cursor, entriesOnEndDisk);
        ValidateZipVolumeMembers(source, records, end, maximumPrefixBytes, splitMarker, token,
            ref remainingMetadata, maximumMetadataBytes);
        return records;
    }

    private static void ValidateOverLimitZipDirectory(Stream source, ZipVolumeEnd end, byte[] header,
        CancellationToken token, ref long remainingMetadata, long maximumMetadataBytes) {
        ChargeZipVolumeMetadata(end.DirectoryEnd - end.DirectoryStart, ref remainingMetadata, maximumMetadataBytes);
        long cursor = end.DirectoryStart;
        ulong entriesOnEndDisk = 0;
        for (ulong index = 0; index < end.TotalEntries; index++) {
            token.ThrowIfCancellationRequested();
            int length = ReadZipVolumeCentralHeader(source, end, cursor, header).RecordLength;
            if (cursor >= end.EndDiskStart) entriesOnEndDisk++;
            cursor += length;
        }
        ValidateZipVolumeDirectoryEnd(end, cursor, entriesOnEndDisk);
    }

    private static void ValidateZipVolumeDirectoryEnd(ZipVolumeEnd end, long cursor, ulong entriesOnEndDisk) {
        // Info-ZIP undercounts the final disk by one when complete central records span several disks.
        bool infoZipCount = end.Layout.TrueSplit && !end.Zip64 && end.DirectoryDisk < end.Layout.FinalDisk &&
            end.EntriesOnEndDisk + 1 == entriesOnEndDisk;
        if (cursor != end.DirectoryEnd || end.EntriesOnEndDisk != entriesOnEndDisk && !infoZipCount)
            throw new InvalidDataException("The ZIP directory's byte span or disk count differs from the end record.");
    }

    private static bool HasExactZip64MemberCoordinates(byte[] header, byte[] extra) {
        bool replacesOffset = ReadZipUInt32(header, 42) == uint.MaxValue;
        bool replacesDisk = ReadZipUInt16(header, 34) == ushort.MaxValue;
        int expectedBytes = (replacesOffset ? 8 : 0) + (replacesDisk ? 4 : 0);
        if (ReadZipUInt32(header, 20) == uint.MaxValue) expectedBytes += 8;
        if (ReadZipUInt32(header, 24) == uint.MaxValue) expectedBytes += 8;
        if (expectedBytes == 0) return true;
        return TryFindZip64Extra(extra, 0, extra.Length, out int offset, out int length) &&
            offset >= 0 && length == expectedBytes;
    }

    private static (int NameLength, int ExtraLength, int RecordLength) ReadZipVolumeCentralHeader(Stream source,
        ZipVolumeEnd end, long cursor, byte[] header) {
        long recordBound = Math.Min(end.DirectoryEnd, end.Layout.EndOfDisk(cursor));
        if (cursor > recordBound - 46)
            throw new InvalidDataException("A ZIP central header is truncated or crosses a ZIP disk seam.");
        ReadExactlyAt(source, cursor, header, 46);
        if (ReadZipUInt32(header, 0) != CentralDirectoryFileHeaderSignature)
            throw new InvalidDataException("The ZIP central directory does not contain the declared file headers.");

        int nameLength = ReadZipUInt16(header, 28);
        int extraLength = ReadZipUInt16(header, 30);
        int recordLength = 46 + nameLength + extraLength + ReadZipUInt16(header, 32);
        if (recordLength > recordBound - cursor)
            throw new InvalidDataException("A ZIP central header exceeds the directory or crosses a ZIP disk seam.");
        return (nameLength, extraLength, recordLength);
    }

    private sealed class ZipPrefixTooLongException(long length, int maximum) : Exception(FormattableString.Invariant(
        $"The ZIP archive has {length} bytes in front of it, more than the {maximum} that ArchiveReaderOptions.MaxPrefixBytes allows.")) {
        internal long PrefixLength { get; } = length;
    }

    private static void ValidateZipVolumeMembers(Stream source, List<ZipCentralDirectoryRecord> records, ZipVolumeEnd end,
        int maximumPrefixBytes, bool splitMarker, CancellationToken token, ref long remainingMetadata, long maximumMetadataBytes) {
        var order = new int[records.Count];
        for (int index = 0; index < order.Length; index++) order[index] = index;
        Array.Sort(order, (left, right) => records[left].LocalHeaderOffset.CompareTo(records[right].LocalHeaderOffset));
        long first = order.Length == 0 ? end.DirectoryStart : records[order[0]].LocalHeaderOffset;
        bool marked = splitMarker && first == 4 && end.Bias == 0 && end.Layout.EndOfDisk(0) >= 4;
        long prefixLength = marked ? 0 : first;
        bool prefixed = prefixLength != 0;
        if (prefixed && (!end.Layout.AllowsPrefix || end.Zip64 && order.Length == 0))
            throw new InvalidDataException("The ZIP archive has data in front of it, which is not supported for this kind of ZIP.");
        if (prefixLength > maximumPrefixBytes) throw new ZipPrefixTooLongException(prefixLength, maximumPrefixBytes);
        if (end.Bias != 0 && end.Bias != prefixLength)
            throw new InvalidDataException("ZIP offsets must include the complete prefix or be relative to the embedded archive.");

        var header = new byte[30];
        for (int index = 0; index < order.Length; index++) {
            token.ThrowIfCancellationRequested();
            int ordinal = order[index];
            var record = records[ordinal];
            long offset = record.LocalHeaderOffset;
            long bound = index + 1 == order.Length ? end.DirectoryStart : records[order[index + 1]].LocalHeaderOffset;
            long headerBound = Math.Min(bound, end.Layout.EndOfDisk(offset));
            ChargeZipVolumeMetadata(header.Length, ref remainingMetadata, maximumMetadataBytes);
            ReadZipLocalHeader(source, offset, headerBound, header);
            int variableLength = ReadZipUInt16(header, 26) + ReadZipUInt16(header, 28);
            if (variableLength > headerBound - offset - header.Length)
                throw new InvalidDataException("A ZIP local header exceeds member bounds or crosses a ZIP disk seam.");
            bool hasDescriptor = (record.Flags & 8) != 0;
            ChargeZipVolumeMetadata(variableLength + (hasDescriptor ? 24 : 0), ref remainingMetadata, maximumMetadataBytes);
            long payload = ValidateZipLocalHeader(source, record, header, bound, requireZeroLocalCrc: false);
            bool encrypted = (record.Flags & ZipEncryptionFlags) != 0;
            byte[] extra = ValidateLocalIntegrity(source, header, offset, payload, bound, record.Crc32, record.CompressedSize,
                record.UncompressedSize, record.UsesZip64Sizes, out long localEnd, encrypted,
                strictDescriptorSizes: !encrypted && RequiresExactZipDescriptor(record.CompressionMethod), volumeProfile: true,
                allowWideDescriptorForZip64Offset: !encrypted && record.CompressionMethod == 14 && record.UsesZip64Offset);
            if (prefixed)
                ValidatePrefixedZipMember(end.Zip64, record, header, extra, encrypted, hasDescriptor, localEnd == bound);
            if (hasDescriptor)
                ValidateSplitZipDescriptor(end.Layout, record, header, payload + record.CompressedSize, localEnd, bound, encrypted);
            // Keep the owning member reader within the framing already verified for this directory interpretation.
            records[ordinal] = record with { PayloadUpperBound = localEnd };
        }
    }

    private static void ValidatePrefixedZipMember(bool zip64, ZipCentralDirectoryRecord record, byte[] header, byte[] extra,
        bool encrypted, bool hasDescriptor, bool endsAtBoundary) {
        // The volume integrity check already verifies that both local sentinels occur together and their values agree.
        bool localZip64 = TryFindZip64Extra(extra, 0, extra.Length, out int localZip64Offset, out _) && localZip64Offset >= 0;
        if (record.UsesZip64 && (!zip64 || !record.UsesZip64Offset && !record.UsesZip64Sizes) ||
            localZip64 && (!zip64 || ReadZipUInt32(header, 18) != uint.MaxValue))
            throw new InvalidDataException("The prefixed ZIP has unsupported ZIP64 member metadata.");
        if (zip64 && (encrypted || hasDescriptor || record.CompressionMethod is not (0 or 8) || !endsAtBoundary))
            throw new InvalidDataException("A prefixed ZIP64 member must be unencrypted Stored or Deflate with a complete local size record.");
    }

    private static void ValidateSplitZipDescriptor(ZipVolumeLayout layout, ZipCentralDirectoryRecord record, byte[] header,
        long start, long end, long memberBound, bool encrypted) {
        long seam = layout.EndOfDisk(start);
        long length = end - start;
        if (end <= seam || length == 16) return; // Keep the existing signed classic descriptor profile.

        bool localZip64Sizes = ReadZipUInt32(header, 18) == uint.MaxValue;
        bool classic = length == 12 && !localZip64Sizes && !record.UsesZip64Sizes;
        bool zip64 = length is 20 or 24 && (localZip64Sizes || record.UsesZip64Sizes);
        if (encrypted || record.CompressionMethod is not (0 or 8) ||
            end != memberBound || end > layout.EndOfDisk(seam) ||
            !(classic || zip64))
            throw new InvalidDataException("The ZIP data descriptor is outside the supported cross-disk width or layout.");
    }

    private static void ChargeZipVolumeMetadata(long amount, ref long remaining, long maximum) {
        if (amount > remaining)
            throw OfficeInspectionLimit.Exceeded("archives", "MaxMetadataBytes", maximum);
        remaining -= amount;
    }

    private readonly record struct ZipVolumeEndFields(uint Disk, uint DirectoryDisk, ulong EntriesHere, ulong TotalEntries,
        ulong Size, ulong Offset);

    private readonly record struct ZipVolumeEnd(ZipVolumeLayout Layout, long EndDiskStart, uint DirectoryDisk, long DirectoryStart,
        long DirectoryEnd, long Bias, ulong EntriesOnEndDisk, ulong TotalEntries, bool Zip64);

    private readonly struct ZipVolumeLayout(IReadOnlyList<long> starts, long length, bool trueSplit) {
        internal bool TrueSplit { get; } = trueSplit;
        internal bool AllowsPrefix => starts.Count == 1;
        internal uint FinalDisk => TrueSplit ? (uint)(starts.Count - 1) : 0;
        internal long FinalStart => StartOfDisk(FinalDisk);
        internal long StartOfDisk(uint disk) => starts[(int)disk];

        internal bool TryTranslate(uint disk, ulong relative, out long position) {
            position = 0;
            if (disk > FinalDisk) return false;
            long start = starts[(int)disk];
            long end = disk == FinalDisk ? length : starts[(int)disk + 1];
            if (relative >= (ulong)(end - start)) return false;
            position = start + (long)relative;
            return true;
        }

        internal long EndOfDisk(long position) {
            if (!TrueSplit) return length;
            int first = 1;
            int last = starts.Count;
            while (first < last) {
                int middle = first + (last - first) / 2;
                if (starts[middle] <= position) first = middle + 1;
                else last = middle;
            }
            return first == starts.Count ? length : starts[first];
        }
    }
}
