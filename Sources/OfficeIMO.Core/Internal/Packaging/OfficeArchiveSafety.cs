using System.IO.Compression;

namespace OfficeIMO.Core.Internal;

/// <summary>
/// Centralizes archive-entry safety rules shared by ZIP-backed OfficeIMO format owners.
/// </summary>
internal static partial class OfficeArchiveSafety {
    private const uint CentralDirectoryFileHeaderSignature = 0x02014b50U;
    private const uint CentralDirectoryDigitalSignature = 0x05054b50U;
    private const uint EndOfCentralDirectorySignature = 0x06054b50U;
    private const uint Zip64EndOfCentralDirectorySignature = 0x06064b50U;
    private const uint Zip64EndOfCentralDirectoryLocatorSignature = 0x07064b50U;
    // General-purpose bit 0 marks an encrypted member and bit 6 strong encryption.
    private const ushort ZipEncryptionFlags = 0x0041;

    /// <summary>Normalizes an archive entry name to forward-slash notation.</summary>
    internal static string NormalizeEntryName(string? fullName) {
        string value = fullName ?? string.Empty;
        if (string.IsNullOrWhiteSpace(value)) return string.Empty;

        string normalized = value.Replace('\\', '/').Trim();
        while (normalized.StartsWith("./", StringComparison.Ordinal)) {
            normalized = normalized.Substring(2);
        }

        return normalized;
    }

    /// <summary>Returns true when an entry name is absolute, traverses parents, or contains a NUL.</summary>
    internal static bool IsUnsafePath(string fullName) {
        if (fullName.Length == 0) return true;
        if (fullName[0] == '/' || fullName[0] == '\\') return true;
        if (ContainsNull(fullName)) return true;
        if (fullName.Length >= 2 && char.IsLetter(fullName[0]) && fullName[1] == ':') return true;

        int segmentStart = 0;
        for (int index = 0; index <= fullName.Length; index++) {
            if (index < fullName.Length && fullName[index] != '/') continue;

            int segmentLength = index - segmentStart;
            if (segmentLength == 1 && fullName[segmentStart] == '.') return true;
            if (segmentLength == 2
                && fullName[segmentStart] == '.'
                && fullName[segmentStart + 1] == '.') {
                return true;
            }
            segmentStart = index + 1;
        }

        return false;
    }

    /// <summary>Returns the logical path depth of an archive entry.</summary>
    internal static int ComputeDepth(string fullName, bool isDirectory) {
        string normalized = isDirectory ? fullName.TrimEnd('/') : fullName;
        if (normalized.Length == 0) return 0;

        int depth = 1;
        for (int i = 0; i < normalized.Length; i++) {
            if (normalized[i] == '/') depth++;
        }

        return depth;
    }

    /// <summary>Reads an entry's declared uncompressed length without allowing metadata failures to escape.</summary>
    internal static bool TryGetLength(ZipArchiveEntry entry, out long length) {
        try {
            length = entry.Length;
            return true;
        } catch {
            length = 0;
            return false;
        }
    }

    /// <summary>Checks an entry's declared expansion ratio.</summary>
    internal static bool IsCompressionRatioExceeded(ZipArchiveEntry entry, long uncompressedLength, double maxRatio) {
        if (maxRatio <= 0 || uncompressedLength <= 0) return false;

        long compressedLength;
        try {
            compressedLength = entry.CompressedLength;
        } catch {
            return true;
        }

        return IsCompressionRatioExceeded(compressedLength, uncompressedLength, maxRatio);
    }

    /// <summary>Checks declared lengths, treating missing or invalid compressed-size metadata on a non-empty entry as exceeded.</summary>
    internal static bool IsCompressionRatioExceeded(long compressedLength, long uncompressedLength, double maxRatio) {
        if (maxRatio <= 0 || uncompressedLength <= 0) return false;
        if (compressedLength <= 0) return true;
        return (double)uncompressedLength / compressedLength > maxRatio;
    }

    /// <summary>
    /// Reads exactly the declared entry length and rejects truncated or
    /// over-expanding payloads before materializing bytes beyond that bound.
    /// </summary>
    internal static byte[] ReadEntryBytes(Stream source, long declaredLength, long maximumLength) =>
        ReadEntryBytes(source, declaredLength, maximumLength, CancellationToken.None);

    internal static byte[] ReadEntryBytes(Stream source,
        long declaredLength, long maximumLength, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        if (declaredLength < 0 || declaredLength > maximumLength
            || maximumLength < 0 || declaredLength > int.MaxValue) {
            throw new InvalidDataException(
                "The archive entry has an invalid declared length.");
        }

        byte[] bytes = declaredLength == 0 ? Array.Empty<byte>() : new byte[checked((int)declaredLength)];
        int offset = 0;
        while (offset < bytes.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int requested = Math.Min(81920, bytes.Length - offset);
            int read = source.Read(bytes, offset, requested);
            if (read <= 0 || read > requested) {
                throw new InvalidDataException(
                    "The archive entry is shorter than its declared length.");
            }
            offset += read;
        }

        cancellationToken.ThrowIfCancellationRequested();
        // Use the same read overload so stream wrappers account for the probe.
        int trailing = source.Read(new byte[1], 0, 1);
        cancellationToken.ThrowIfCancellationRequested();
        if (trailing != 0) {
            throw new InvalidDataException(
                "The archive entry exceeds its declared expansion length.");
        }
        return bytes;
    }

    /// <summary>
    /// Scans ZIP central-directory records without materializing entry metadata.
    /// </summary>
    internal static ZipCentralDirectoryScanResult ScanZipCentralDirectory(
        byte[] bytes, int entryLimit) => ScanZipCentralDirectory(bytes, 0,
        bytes?.Length ?? 0, entryLimit);

    /// <summary>
    /// Scans ZIP central-directory records from a seekable stream using bounded buffers,
    /// rejecting layouts that other readers could resolve to a different directory.
    /// The source position is restored before this method returns.
    /// </summary>
    internal static ZipCentralDirectoryScanResult ScanZipCentralDirectory(
        Stream source, long archiveLength, int entryLimit,
        CancellationToken cancellationToken = default) =>
        ScanZipCentralDirectory(source, archiveLength, entryLimit, cancellationToken, null);

    /// <summary>
    /// Scans like <see cref="ScanZipCentralDirectory(Stream, long, int, CancellationToken)"/>, appends each file header
    /// in directory order. All overloads reject a later end-of-central-directory signature, ZIP64 values that disagree
    /// with unmasked classic fields, and file headers continuing past the declared directory size. Extractors use it so these records describe exactly the
    /// entries that <see cref="ZipArchive"/> opens.
    /// </summary>
    internal static ZipCentralDirectoryScanResult ScanZipCentralDirectoryForExtraction(
        Stream source, long archiveLength, int entryLimit, ICollection<ZipCentralDirectoryRecord> records,
        CancellationToken cancellationToken = default, long maximumMetadataBytes = long.MaxValue) {
        ArgumentNullException.ThrowIfNull(records);
        return ScanZipCentralDirectory(source, archiveLength, entryLimit, cancellationToken, records, maximumMetadataBytes);
    }

    internal static bool IsAscii(byte[] bytes) {
        foreach (byte value in bytes) {
            if (value >= 0x80) return false;
        }
        return true;
    }

    /// <summary>
    /// Whether the package's central directory names an entry that <paramref name="match"/> accepts, read from the
    /// raw name bytes; null when the scan does not accept the directory, so the caller decides with its own reader.
    /// </summary>
    internal static bool? HasEntryName(byte[] bytes, int entryLimit, Func<byte[], bool> match) {
        ArgumentNullException.ThrowIfNull(bytes);
        ArgumentNullException.ThrowIfNull(match);
        if (ReadEntries(bytes, entryLimit) is not { } records) return null;
        foreach (ZipCentralDirectoryRecord record in records) {
            if (match(record.NameBytes)) return true;
        }
        return false;
    }

    /// <summary>
    /// The largest uncompressed length the package's central directory declares for an entry; null when the scan does
    /// not accept the directory.
    /// </summary>
    internal static long? LargestEntryLength(byte[] bytes, int entryLimit) {
        ArgumentNullException.ThrowIfNull(bytes);
        if (ReadEntries(bytes, entryLimit) is not { } records) return null;
        long largest = 0;
        foreach (ZipCentralDirectoryRecord record in records) largest = Math.Max(largest, record.UncompressedSize);
        return largest;
    }

    /// <summary>The most bytes that one byte of Deflate data can expand to: 258 bytes from two bits.</summary>
    internal const int MaximumDeflateRatio = 1032;

    /// <summary>
    /// The uncompressed length that the central directory of the archive in <paramref name="source"/> declares for all
    /// entries together; null when the scan does not accept the directory. The stream position is left unchanged.
    /// </summary>
    internal static long? TotalEntryLength(Stream source, int entryLimit) {
        ArgumentNullException.ThrowIfNull(source);
        long position = source.Position;
        try {
            source.Position = 0;
            if (ReadEntries(source, entryLimit) is not { } records) return null;
            long total = 0;
            foreach (ZipCentralDirectoryRecord record in records) {
                if (record.UncompressedSize > long.MaxValue - total) return long.MaxValue;
                total += record.UncompressedSize;
            }
            return total;
        } finally {
            source.Position = position;
        }
    }

    private static List<ZipCentralDirectoryRecord>? ReadEntries(byte[] bytes, int entryLimit) {
        using var source = new MemoryStream(bytes, 0, bytes.Length, writable: false, publiclyVisible: true);
        return ReadEntries(source, entryLimit);
    }

    private static List<ZipCentralDirectoryRecord>? ReadEntries(Stream source, int entryLimit) {
        var records = new List<ZipCentralDirectoryRecord>();
        try {
            ZipCentralDirectoryScanResult scan = ScanZipCentralDirectoryForExtraction(source, source.Length - source.Position, entryLimit, records);
            return scan.IsValid && !scan.LimitExceeded ? records : null;
        } catch (Exception exception) when (exception is InvalidDataException or IOException or OverflowException) {
            return null;
        }
    }

    private static ZipCentralDirectoryScanResult ScanZipCentralDirectory(
        Stream source, long archiveLength, int entryLimit,
        CancellationToken cancellationToken, ICollection<ZipCentralDirectoryRecord>? records, long maximumMetadataBytes = long.MaxValue) {
        ArgumentNullException.ThrowIfNull(source);
        if (!source.CanRead || !source.CanSeek) throw new ArgumentException(
            "ZIP central-directory inspection requires a readable seekable stream.", nameof(source));
        if (archiveLength < 0 || archiveLength > source.Length - source.Position) {
            throw new ArgumentOutOfRangeException(nameof(archiveLength));
        }
        ArgumentOutOfRangeException.ThrowIfNegative(entryLimit);

        long originalPosition = source.Position;
        byte[]? tail = null;
#if NET8_0_OR_GREATER
        byte[]? rented = null;
#endif
        try {
            cancellationToken.ThrowIfCancellationRequested();
            if (archiveLength < 22) {
                return ZipCentralDirectoryScanResult.Invalid(
                    "The ZIP archive is truncated or corrupt: its end-of-central-directory record was not found.");
            }

            int tailLength = checked((int)Math.Min(archiveLength, 22L + ushort.MaxValue));
            // An archive in memory is read where it is; the tail of any other source is copied.
            int tailStart = 0;
            if (source is MemoryStream memory && memory.GetType() == typeof(MemoryStream) && memory.TryGetBuffer(out ArraySegment<byte> buffer)) {
                tail = buffer.Array!;
                tailStart = checked(buffer.Offset + (int)(originalPosition + archiveLength - tailLength));
            } else {
#if NET8_0_OR_GREATER
                tail = rented = System.Buffers.ArrayPool<byte>.Shared.Rent(tailLength);
#else
                tail = new byte[tailLength];
#endif
                ReadExactlyAt(source, originalPosition + archiveLength - tailLength, tail, tailLength);
            }
            int endOfCentralDirectory = FindEndOfCentralDirectory(tail, tailStart, tailLength);
            if (endOfCentralDirectory < 0) {
                return ZipCentralDirectoryScanResult.Invalid(
                    "The ZIP archive is truncated or corrupt: its end-of-central-directory record was not found.");
            }
            // Readers that take the last signature without checking the comment length would select a later record.
            if (HasLaterEndOfCentralDirectorySignature(tail, endOfCentralDirectory, tailStart + tailLength)) {
                return ZipCentralDirectoryScanResult.Invalid(
                    "The ZIP comment contains another end-of-central-directory signature.");
            }

            long endOfCentralDirectoryOffset = archiveLength - tailLength + endOfCentralDirectory - tailStart;
            ushort diskNumber = ReadZipUInt16(tail, endOfCentralDirectory + 4);
            ushort centralDirectoryDisk = ReadZipUInt16(tail, endOfCentralDirectory + 6);
            ushort entriesOnDisk16 = ReadZipUInt16(tail, endOfCentralDirectory + 8);
            ushort totalEntries16 = ReadZipUInt16(tail, endOfCentralDirectory + 10);
            uint centralDirectorySize32 = ReadZipUInt32(tail, endOfCentralDirectory + 12);
            uint centralDirectoryOffset32 = ReadZipUInt32(tail, endOfCentralDirectory + 16);

            ulong declaredEntries = 0;
            ulong centralDirectorySize = 0;
            ulong centralDirectoryOffset = 0;
            bool zip64Required = centralDirectorySize32 == uint.MaxValue
                || centralDirectoryOffset32 == uint.MaxValue;
            bool zip64 = false;
            // A locator-looking sequence inside a declared classic directory record is ordinary metadata.
            // Masked counts still receive the whole-source ambiguity check below for Framework readers.
            bool locatorOverlapsClassicDirectory = !zip64Required
                && (ulong)centralDirectoryOffset32 + centralDirectorySize32 > (ulong)Math.Max(0, endOfCentralDirectoryOffset - 20);
            bool hasZip64Locator = !locatorOverlapsClassicDirectory && HasZip64Locator(source,
                originalPosition, endOfCentralDirectoryOffset);
            if (!hasZip64Locator && !zip64Required && totalEntries16 > entryLimit)
                return ZipCentralDirectoryScanResult.Exceeded(totalEntries16);
            if (!hasZip64Locator && totalEntries16 == ushort.MaxValue
                && HasEarlierZip64Locator(source, originalPosition, endOfCentralDirectoryOffset, cancellationToken)) {
                return ZipCentralDirectoryScanResult.Invalid("A saturated classic ZIP count has an earlier ZIP64 locator that readers may follow.");
            }
            // .NET Framework searches backwards through the whole file for a locator when a classic field is masked,
            // so a masked layout must keep its locator in the standard position immediately before this record.
            // A count of 65,535 is also a valid classic count; the exact scanned count below disambiguates it.
            if (!hasZip64Locator && (zip64Required || diskNumber == ushort.MaxValue
                || centralDirectoryDisk == ushort.MaxValue)) {
                return ZipCentralDirectoryScanResult.Invalid(
                    "A masked ZIP end-of-central-directory field requires a ZIP64 locator immediately before it.");
            }
            if (zip64Required || hasZip64Locator) {
                bool parsedZip64 = TryReadZip64Directory(source, originalPosition, archiveLength,
                    endOfCentralDirectoryOffset,
                    out uint zip64DiskNumber,
                    out uint zip64CentralDirectoryDisk,
                    out ulong zip64EntriesOnDisk,
                    out ulong zip64TotalEntries,
                    out ulong zip64CentralDirectorySize,
                    out ulong zip64CentralDirectoryOffset,
                    out string? zip64Error);
                bool supportedZip64 = parsedZip64
                    && zip64DiskNumber == 0 && zip64CentralDirectoryDisk == 0
                    && zip64EntriesOnDisk == zip64TotalEntries;
                if (!supportedZip64 && (zip64Required || hasZip64Locator)) {
                    return ZipCentralDirectoryScanResult.Invalid(zip64Error
                        ?? (zip64DiskNumber != 0 ? SplitZipError : "The ZIP64 central directory is malformed."));
                }
                // Readers that consult ZIP64 data only for masked classic fields must reach the same directory.
                if ((totalEntries16 != ushort.MaxValue && totalEntries16 != zip64TotalEntries
                    || entriesOnDisk16 != ushort.MaxValue && entriesOnDisk16 != zip64EntriesOnDisk
                    || centralDirectorySize32 != uint.MaxValue && centralDirectorySize32 != zip64CentralDirectorySize
                    || centralDirectoryOffset32 != uint.MaxValue && centralDirectoryOffset32 != zip64CentralDirectoryOffset
                    || diskNumber != ushort.MaxValue && diskNumber != 0
                    || centralDirectoryDisk != ushort.MaxValue && centralDirectoryDisk != 0)) {
                    return ZipCentralDirectoryScanResult.Invalid(
                        "The ZIP64 directory disagrees with the classic end-of-central-directory fields.");
                }
                if (supportedZip64) {
                    zip64 = true;
                    declaredEntries = zip64TotalEntries;
                    centralDirectorySize = zip64CentralDirectorySize;
                    centralDirectoryOffset = zip64CentralDirectoryOffset;
                }
            }
            if (!zip64) {
                if (diskNumber != 0 || centralDirectoryDisk != 0
                    || entriesOnDisk16 != totalEntries16) {
                    return ZipCentralDirectoryScanResult.Invalid(SplitZipError);
                }
                declaredEntries = totalEntries16;
                centralDirectorySize = centralDirectorySize32;
                centralDirectoryOffset = centralDirectoryOffset32;
            }

            if (declaredEntries > (ulong)entryLimit) {
                return ZipCentralDirectoryScanResult.Exceeded(checked((long)
                    Math.Min(declaredEntries, (ulong)long.MaxValue)));
            }
            if (centralDirectoryOffset > (ulong)archiveLength
                || centralDirectorySize > (ulong)archiveLength - centralDirectoryOffset) {
                return ZipCentralDirectoryScanResult.Invalid(
                    "The ZIP central-directory bounds exceed the package.", originalPosition + endOfCentralDirectoryOffset);
            }

            long cursor = checked((long)centralDirectoryOffset);
            long end = checked(cursor + (long)centralDirectorySize);
            if (end > endOfCentralDirectoryOffset)
                return ZipCentralDirectoryScanResult.Invalid("The ZIP central directory must precede its end record.",
                    originalPosition + endOfCentralDirectoryOffset);
            if (centralDirectorySize > (ulong)maximumMetadataBytes)
                throw OfficeInspectionLimit.Exceeded("archives", "MaxMetadataBytes", maximumMetadataBytes);
            // A list of records grows once to the declared count, which a file header of at least 46 bytes bounds by the
            // directory's size. Past a few thousand entries the list grows as records are read, so a declared count
            // reserves memory only up to that point.
            if (records is List<ZipCentralDirectoryRecord> list) {
                int reserve = (int)Math.Min(Math.Min(declaredEntries, centralDirectorySize / 46), 4096UL);
                if (reserve > list.Capacity - list.Count) list.Capacity = list.Count + reserve;
            }
            long actualEntries = 0;
            bool foundDigitalSignature = false;
            bool hasEncryptedEntries = false;
            bool hasNamesNetFrameworkZipRejects = false;
            var header = new byte[46];
            while (cursor < end) {
                cancellationToken.ThrowIfCancellationRequested();
                if (cursor > end - 4) {
                    return ZipCentralDirectoryScanResult.Invalid(
                        "The ZIP central directory ends inside a record signature.", originalPosition + cursor);
                }
                bool whole = cursor <= end - 46;
                ReadExactlyAt(source, originalPosition + cursor, header, whole ? header.Length : 4);
                uint signature = ReadZipUInt32(header, 0);
                if (signature == CentralDirectoryFileHeaderSignature) {
                    if (foundDigitalSignature) {
                        return ZipCentralDirectoryScanResult.Invalid(
                            "The ZIP central directory contains a file header after its digital-signature record.", originalPosition + cursor);
                    }
                    if (!whole) {
                        return ZipCentralDirectoryScanResult.Invalid(
                            "A ZIP central-directory file header is truncated.", originalPosition + cursor);
                    }
                    long recordLength = 46L
                        + ReadZipUInt16(header, 28)
                        + ReadZipUInt16(header, 30)
                        + ReadZipUInt16(header, 32);
                    if (recordLength > end - cursor) {
                        return ZipCentralDirectoryScanResult.Invalid(
                            "A ZIP central-directory file header exceeds the declared directory bounds.", originalPosition + cursor);
                    }
                    ZipEntryCoordinates coordinates = default;
                    byte[] extra = Array.Empty<byte>();
                    if (records != null || ReadZipUInt16(header, 34) == ushort.MaxValue) {
                        extra = NewBytes(ReadZipUInt16(header, 30));
                        ReadExactlyAt(source, originalPosition + cursor + 46 + ReadZipUInt16(header, 28), extra, extra.Length);
                        if (!TryReadZipEntryCoordinates(header, 0, extra, 0, extra.Length, out coordinates) || coordinates.Disk != 0)
                            return ZipCentralDirectoryScanResult.Invalid("Invalid or multi-disk ZIP member metadata.", originalPosition + cursor);
                    } else if (ReadZipUInt16(header, 34) != 0) {
                        return ZipCentralDirectoryScanResult.Invalid("Multi-disk ZIP members are not supported.", originalPosition + cursor);
                    }
                    actualEntries++;
                    if (actualEntries > entryLimit) {
                        return ZipCentralDirectoryScanResult.Exceeded(actualEntries);
                    }
                    hasEncryptedEntries |= (ReadZipUInt16(header, 8) & ZipEncryptionFlags) != 0;
                    var name = new byte[ReadZipUInt16(header, 28)];
                    ReadExactlyAt(source, originalPosition + cursor + 46, name, name.Length);
                    hasNamesNetFrameworkZipRejects |= IsNameNetFrameworkZipRejects(name);
                    if (records != null) {
                        records.Add(CreateZipCentralRecord(header, coordinates, name, extra,
                            checked(originalPosition + (long)coordinates.Offset), checked(originalPosition + (long)centralDirectoryOffset),
                            originalPosition + cursor, (int)recordLength));
                    }
                    cursor += recordLength;
                } else if (signature == CentralDirectoryDigitalSignature) {
                    if (foundDigitalSignature) {
                        return ZipCentralDirectoryScanResult.Invalid(
                            "The ZIP central directory contains more than one digital-signature record.", originalPosition + cursor);
                    }
                    if (cursor > end - 6) {
                        return ZipCentralDirectoryScanResult.Invalid(
                            "The ZIP central-directory digital signature is truncated.", originalPosition + cursor);
                    }
                    ReadExactlyAt(source, originalPosition + cursor, header, 6);
                    long recordLength = 6L + ReadZipUInt16(header, 4);
                    if (recordLength > end - cursor) {
                        return ZipCentralDirectoryScanResult.Invalid(
                            "The ZIP central-directory digital signature exceeds the declared directory bounds.", originalPosition + cursor);
                    }
                    cursor += recordLength;
                    foundDigitalSignature = true;
                } else {
                    return ZipCentralDirectoryScanResult.Invalid(
                        $"The ZIP central directory contains unexpected signature 0x{signature:X8}.", originalPosition + cursor);
                }
            }

            if (actualEntries != checked((long)declaredEntries)) {
                return ZipCentralDirectoryScanResult.Invalid(
                    $"The ZIP central directory declares {declaredEntries} entries but contains {actualEntries}.",
                    originalPosition + endOfCentralDirectoryOffset);
            }
            // Readers that stop at the first non-file-header signature must not find more file headers here.
            if (end <= archiveLength - 4) {
                ReadExactlyAt(source, originalPosition + end, header, 4);
                if (ReadZipUInt32(header, 0) == CentralDirectoryFileHeaderSignature) {
                    return ZipCentralDirectoryScanResult.Invalid(
                        "ZIP central-directory file headers continue beyond the declared directory size.", originalPosition + end);
                }
            }
            return ZipCentralDirectoryScanResult.Valid(actualEntries, hasEncryptedEntries,
                originalPosition + endOfCentralDirectoryOffset + 22, ReadZipUInt16(tail, endOfCentralDirectory + 20), foundDigitalSignature,
                hasNamesNetFrameworkZipRejects);
        } finally {
#if NET8_0_OR_GREATER
            if (rented != null) {
                Array.Clear(rented, 0, (int)Math.Min(rented.Length, archiveLength));
                System.Buffers.ArrayPool<byte>.Shared.Return(rented);
            }
#endif
            source.Position = originalPosition;
        }
    }

    // On .NET Framework, ZipArchive validates every entry name as a path while it reads the central directory and throws
    // ArgumentException for a control character or one of " < > |. All of them are ASCII, and UTF-8 and code page 437
    // encode ASCII the same, so the raw name bytes are enough.
    private static bool IsNameNetFrameworkZipRejects(byte[] name) {
        foreach (byte value in name) {
            if (value < 0x20 || value is (byte)'"' or (byte)'<' or (byte)'>' or (byte)'|') return true;
        }
        return false;
    }

    // Any signature overlapping the comment counts, including a prefix in the last three header bytes.
    // Numeric fields wholly inside the fixed header are not comments. .NET 10 also considers positions too close to the end for a complete record,
    // so such bytes would make readers disagree or fail on some targets. Rejecting them keeps every target consistent.
    private static bool HasLaterEndOfCentralDirectorySignature(byte[] tail, int endOfCentralDirectory, int length) {
        int start = endOfCentralDirectory + 19;
        return start <= length - 4 && IndexOfEndOfCentralDirectorySignature(tail, start, length - start) >= 0;
    }

    /// <summary>
    /// Scans a ZIP slice without copying it or materializing entry metadata.
    /// </summary>
    internal static ZipCentralDirectoryScanResult ScanZipCentralDirectory(
        byte[] bytes, int archiveOffset, int archiveLength,
        int entryLimit) {
        ArgumentNullException.ThrowIfNull(bytes);
        if (archiveOffset < 0 || archiveLength < 0 || archiveOffset > bytes.Length - archiveLength)
            throw new ArgumentOutOfRangeException(nameof(archiveOffset));
        using var source = new MemoryStream(bytes, archiveOffset, archiveLength, writable: false, publiclyVisible: true);
        return ScanZipCentralDirectory(source, archiveLength, entryLimit, CancellationToken.None);
    }

    private static int FindEndOfCentralDirectory(byte[] bytes,
        int archiveOffset, int archiveLength) {
        if (archiveLength < 22) return -1;
        int archiveEnd = checked(archiveOffset + archiveLength);
        int minimumOffset = Math.Max(archiveOffset,
            archiveEnd - (22 + ushort.MaxValue));
        int candidate = -1;
        int signatures = 0;
        int lastSignature = -1;
        // Every signature from the last possible record position back to the start of the tail, latest first. The
        // signature cannot overlap itself, so a vectorized search finds the same offsets a byte-by-byte walk would.
        int searchEnd = archiveEnd - 22 + 4;
        while (true) {
            int found = LastIndexOfEndOfCentralDirectorySignature(bytes, minimumOffset, searchEnd - minimumOffset);
            if (found < 0) break;
            int offset = minimumOffset + found;
            searchEnd = offset + 3;
            signatures++;
            if (lastSignature < 0) lastSignature = offset;
            ushort commentLength = ReadZipUInt16(bytes, offset + 20);
            if ((long)offset + 22L + commentLength == archiveEnd) {
                // Retain the earliest self-consistent candidate. A nested later candidate must not hide
                // the enclosing comment from HasLaterEndOfCentralDirectorySignature.
                candidate = offset;
            }
        }
        // Bytes appended after the record and its comment, such as a trailing newline, leave no self-consistent
        // candidate. The record is still unambiguous when it is the only signature in the tail and its comment fits.
        if (candidate < 0 && signatures == 1
            && (long)lastSignature + 22L + ReadZipUInt16(bytes, lastSignature + 20) <= archiveEnd) {
            candidate = lastSignature;
        }
        return candidate;
    }

#if NET8_0_OR_GREATER
    private static ReadOnlySpan<byte> EndOfCentralDirectorySignatureBytes => new byte[] { 0x50, 0x4B, 0x05, 0x06 };

    private static int IndexOfEndOfCentralDirectorySignature(byte[] bytes, int start, int length) =>
        bytes.AsSpan(start, length).IndexOf(EndOfCentralDirectorySignatureBytes);

    private static int LastIndexOfEndOfCentralDirectorySignature(byte[] bytes, int start, int length) =>
        bytes.AsSpan(start, length).LastIndexOf(EndOfCentralDirectorySignatureBytes);
#else
    private static int IndexOfEndOfCentralDirectorySignature(byte[] bytes, int start, int length) {
        for (int i = 0; i <= length - 4; i++) {
            if (IsEndOfCentralDirectorySignature(bytes, start + i)) return i;
        }
        return -1;
    }

    private static int LastIndexOfEndOfCentralDirectorySignature(byte[] bytes, int start, int length) {
        for (int i = length - 4; i >= 0; i--) {
            if (IsEndOfCentralDirectorySignature(bytes, start + i)) return i;
        }
        return -1;
    }

    private static bool IsEndOfCentralDirectorySignature(byte[] bytes, int offset) =>
        bytes[offset] == 0x50 && bytes[offset + 1] == 0x4B && bytes[offset + 2] == 0x05 && bytes[offset + 3] == 0x06;
#endif

    private static bool HasZip64Locator(Stream source, long archiveOffset,
        long endOfCentralDirectory) {
        long locatorOffset = endOfCentralDirectory - 20;
        if (locatorOffset < 0) return false;
        var signature = new byte[4];
        ReadExactlyAt(source, archiveOffset + locatorOffset,
            signature, signature.Length);
        return ReadZipUInt32(signature, 0)
            == Zip64EndOfCentralDirectoryLocatorSignature;
    }

    private static bool TryReadZip64Directory(Stream source,
        long archiveOffset, long archiveLength, long endOfCentralDirectory,
        out uint diskNumber,
        out uint centralDirectoryDisk, out ulong entriesOnDisk,
        out ulong totalEntries, out ulong centralDirectorySize,
        out ulong centralDirectoryOffset, out string? error) {
        diskNumber = centralDirectoryDisk = 0;
        entriesOnDisk = totalEntries = centralDirectorySize = centralDirectoryOffset = 0;
        error = null;
        long locatorOffset = endOfCentralDirectory - 20;
        if (locatorOffset < 0) {
            error = "The ZIP64 end-of-central-directory locator was not found.";
            return false;
        }
        var locator = new byte[20];
        ReadExactlyAt(source, archiveOffset + locatorOffset, locator, locator.Length);
        if (ReadZipUInt32(locator, 0) != Zip64EndOfCentralDirectoryLocatorSignature) {
            error = "The ZIP64 end-of-central-directory locator was not found.";
            return false;
        }
        if (ReadZipUInt32(locator, 4) != 0 || ReadZipUInt32(locator, 16) != 1) {
            error = ReadZipUInt32(locator, 4) == 0 && ReadZipUInt32(locator, 16) == 0
                ? "The ZIP64 end-of-central-directory locator declares no disk." : SplitZipError;
            return false;
        }

        ulong zip64Offset = ReadZipUInt64(locator, 8);
        if (archiveLength < 56 || zip64Offset > (ulong)archiveLength - 56UL) {
            error = "The ZIP64 end-of-central-directory record exceeds the package bounds.";
            return false;
        }
        var record = new byte[56];
        ReadExactlyAt(source, checked(archiveOffset + (long)zip64Offset), record, record.Length);
        if (ReadZipUInt32(record, 0) != Zip64EndOfCentralDirectorySignature) {
            error = "The ZIP64 end-of-central-directory record was not found at its declared offset.";
            return false;
        }
        ulong recordSize = ReadZipUInt64(record, 4);
        if (recordSize < 44UL || recordSize > (ulong)archiveLength - zip64Offset - 12UL) {
            error = "The ZIP64 end-of-central-directory record has invalid bounds.";
            return false;
        }

        diskNumber = ReadZipUInt32(record, 16);
        centralDirectoryDisk = ReadZipUInt32(record, 20);
        entriesOnDisk = ReadZipUInt64(record, 24);
        totalEntries = ReadZipUInt64(record, 32);
        centralDirectorySize = ReadZipUInt64(record, 40);
        centralDirectoryOffset = ReadZipUInt64(record, 48);
        ulong locatorOffsetRelative = checked((ulong)(endOfCentralDirectory - 20));
        ulong recordEnd = zip64Offset + 12UL + recordSize;
        if (recordEnd != locatorOffsetRelative
            || centralDirectoryOffset > zip64Offset
            || centralDirectorySize > zip64Offset - centralDirectoryOffset) {
            error = "The ZIP64 central-directory structure is inconsistent.";
            return false;
        }
        return true;
    }

    private static void ReadExactlyAt(Stream source, long position,
        byte[] buffer, int count) {
        source.Position = position;
        int offset = 0;
        while (offset < count) {
            int read = source.Read(buffer, offset, count - offset);
            if (read <= 0) throw new InvalidDataException(
                "The ZIP package ended before its declared metadata.");
            offset += read;
        }
    }

    private static byte[] NewBytes(int length) => length == 0 ? Array.Empty<byte>() : new byte[length];

    private static ushort ReadZipUInt16(byte[] data, int offset) =>
        (ushort)(data[offset] | (data[offset + 1] << 8));

    private static uint ReadZipUInt32(byte[] data, int offset) =>
        (uint)(data[offset]
            | (data[offset + 1] << 8)
            | (data[offset + 2] << 16)
            | (data[offset + 3] << 24));

    private static ulong ReadZipUInt64(byte[] data, int offset) =>
        (ulong)ReadZipUInt32(data, offset)
        | (ulong)ReadZipUInt32(data, offset + 4) << 32;

    /// <summary>Fixed fields and raw name bytes of one ZIP central-directory file header.
    /// Size and offset fields include resolved ZIP64 values.</summary>
    internal readonly struct ZipCentralDirectoryRecord {
        internal ZipCentralDirectoryRecord(ushort flags, ushort compressionMethod, uint crc32,
            long compressedSize, long uncompressedSize, byte[] nameBytes, long localHeaderOffset, long payloadUpperBound, bool usesZip64, ushort dosTime = 0, ushort dosDate = 0, byte[]? centralExtra = null,
            ushort madeBy = 0, uint externalAttributes = 0, long centralHeaderOffset = 0, int centralHeaderLength = 0,
            bool usesZip64Sizes = false, bool usesZip64Offset = false) {
            Flags = flags;
            CompressionMethod = compressionMethod;
            Crc32 = crc32;
            CompressedSize = compressedSize;
            UncompressedSize = uncompressedSize;
            NameBytes = nameBytes;
            LocalHeaderOffset = localHeaderOffset;
            PayloadUpperBound = payloadUpperBound;
            DosTime = dosTime; DosDate = dosDate;
            UsesZip64 = usesZip64;
            CentralExtra = centralExtra ?? Array.Empty<byte>();
            MadeBy = madeBy; ExternalAttributes = externalAttributes;
            CentralHeaderOffset = centralHeaderOffset; CentralHeaderLength = centralHeaderLength;
            UsesZip64Sizes = usesZip64Sizes;
            UsesZip64Offset = usesZip64Offset;
        }

        internal ushort Flags { get; }
        /// <summary>
        /// The flags to check for support. .NET stores an empty entry and still sets the Deflate level bits, which mean nothing
        /// without compressed data.
        /// </summary>
        internal ushort SupportFlags => CompressionMethod == 0 && CompressedSize == 0 && UncompressedSize == 0 ? (ushort)(Flags & ~0x0006) : Flags;
        internal ushort CompressionMethod { get; }
        internal uint Crc32 { get; }
        internal long CompressedSize { get; }
        internal long UncompressedSize { get; }
        internal byte[] NameBytes { get; }
        internal long LocalHeaderOffset { get; }
        internal long PayloadUpperBound { get; init; }
        internal ushort DosTime { get; }
        internal ushort DosDate { get; }
        internal ushort MadeBy { get; }
        internal uint ExternalAttributes { get; }
        internal long CentralHeaderOffset { get; }
        internal int CentralHeaderLength { get; }
        internal bool UsesZip64 { get; }
        internal bool UsesZip64Sizes { get; }
        internal bool UsesZip64Offset { get; }
        /// <summary>The raw extra field of the central-directory file header for WinZip AES members (method 99), for
        /// members with a UTC time and for unflagged names with non-ASCII bytes or a Unicode Path; empty for every other member.</summary>
        internal byte[] CentralExtra { get; }
    }

    internal readonly struct ZipCentralDirectoryScanResult {
        private ZipCentralDirectoryScanResult(bool isValid,
            bool limitExceeded, long entryCount, string? error, bool hasEncryptedEntries = false,
            long commentOffset = 0, ushort commentLength = 0, bool hasDirectorySignature = false,
            bool hasNamesNetFrameworkZipRejects = false) {
            IsValid = isValid;
            LimitExceeded = limitExceeded;
            EntryCount = entryCount;
            Error = error;
            HasEncryptedEntries = hasEncryptedEntries;
            CommentOffset = commentOffset;
            CommentLength = commentLength;
            HasDirectorySignature = hasDirectorySignature;
            HasNamesNetFrameworkZipRejects = hasNamesNetFrameworkZipRejects;
        }

        internal bool IsValid { get; }
        internal bool LimitExceeded { get; }
        internal long EntryCount { get; }
        internal string? Error { get; }
        /// <summary>Archive offset of the record that made the directory invalid, when known.</summary>
        internal long? ErrorOffset { get; private init; }
        /// <summary>At least one file header sets the traditional or strong ZIP encryption flag.</summary>
        internal bool HasEncryptedEntries { get; }
        internal long CommentOffset { get; }
        internal ushort CommentLength { get; }
        internal bool HasDirectorySignature { get; }
        /// <summary>
        /// An entry name contains a control character or one of <c>" &lt; &gt; |</c>, which ZipArchive on .NET Framework
        /// rejects while it reads the central directory.
        /// </summary>
        internal bool HasNamesNetFrameworkZipRejects { get; }

        internal static ZipCentralDirectoryScanResult Valid(
            long entryCount, bool hasEncryptedEntries, long commentOffset, ushort commentLength, bool hasDirectorySignature,
            bool hasNamesNetFrameworkZipRejects = false) =>
            new(true, false, entryCount, null, hasEncryptedEntries, commentOffset, commentLength, hasDirectorySignature,
                hasNamesNetFrameworkZipRejects);

        internal static ZipCentralDirectoryScanResult Exceeded(
            long entryCount) => new(true, true, entryCount, null);

        internal static ZipCentralDirectoryScanResult Invalid(
            string error, long? errorOffset = null) => new(false, false, 0, error) { ErrorOffset = errorOffset };
    }

    private static bool ContainsNull(string value) {
        return value.IndexOf('\0') >= 0;
    }
}
