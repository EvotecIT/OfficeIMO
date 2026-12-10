using OfficeIMO.Archives.Compression;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives;

/// <summary>A member that <see cref="ZipArchiveRecovery"/> recovered and wrote to the repaired archive.</summary>
public sealed class ZipRecoveredMember {
    internal ZipRecoveredMember(string path, bool isDirectory, long offset, long length) {
        Path = path; IsDirectory = isDirectory; Offset = offset; Length = length;
    }

    /// <summary>The member path, as stored in its local header.</summary>
    public string Path { get; }
    /// <summary>Whether the member is a directory.</summary>
    public bool IsDirectory { get; }
    /// <summary>Offset of the member's local header in the damaged input.</summary>
    public long Offset { get; }
    /// <summary>Decoded length in bytes, verified against the member's CRC-32.</summary>
    public long Length { get; }
}

/// <summary>A range of the damaged input that held no recoverable member.</summary>
public sealed class ZipSkippedRange {
    internal ZipSkippedRange(long offset, long length, string reason) {
        Offset = offset; Length = length; Reason = reason;
    }

    /// <summary>Offset of the first skipped byte.</summary>
    public long Offset { get; }
    /// <summary>Number of skipped bytes.</summary>
    public long Length { get; }
    /// <summary>Why the range was skipped, for example a checksum mismatch or the original central directory.</summary>
    public string Reason { get; }
}

/// <summary>What <see cref="ZipArchiveRecovery.Recover"/> recovered and what it skipped.</summary>
public sealed class ZipRecoveryReport {
    internal ZipRecoveryReport(IReadOnlyList<ZipRecoveredMember> members, IReadOnlyList<ZipSkippedRange> skipped) {
        Members = members; SkippedRanges = skipped;
    }

    /// <summary>Recovered members in input order, as written to the repaired archive.</summary>
    public IReadOnlyList<ZipRecoveredMember> Members { get; }
    /// <summary>Input ranges, in order, that did not contribute a member. Every input byte is either part of a recovered
    /// member or in one of these ranges.</summary>
    public IReadOnlyList<ZipSkippedRange> SkippedRanges { get; }
}

/// <summary>Recovers members from a damaged ZIP whose central directory is missing or unusable, or whose members are
/// partly corrupt. Recovery is opt-in: inspection and extraction never guess past damage.</summary>
/// <remarks>The input is scanned for local file headers. A member is recovered only when its payload decodes completely
/// and matches its CRC-32: stored and Deflate members, with sizes in the local header, in a ZIP64 extra field, or in a
/// data descriptor after a Deflate payload. Encrypted members, other methods, stored members whose sizes are only in a
/// data descriptor, unsafe or duplicate paths and members beyond the limits are skipped and reported. Unflagged non-ASCII
/// names need <see cref="ArchiveReaderOptions.ZipLegacyCodePage"/>, as for extraction. Recovered members
/// are written to a new deterministic archive by <see cref="ZipArchiveWriter"/>, so the repaired archive passes the
/// normal inspection and extraction checks; their last-write times come from the local headers.</remarks>
public static class ZipArchiveRecovery {
    private const uint LocalHeaderSignature = 0x04034b50;
    private const uint DescriptorSignature = 0x08074b50;
    private const int LocalHeaderBytes = 30;

    /// <summary>Writes every verifiable member of <paramref name="source"/>, from its current position, to a new ZIP in
    /// <paramref name="destination"/> and reports what was recovered and skipped.</summary>
    /// <param name="source">The damaged ZIP. A nonseekable stream is first read through its end within the input limit.</param>
    /// <param name="destination">Receives the repaired archive.</param>
    /// <param name="options">Input, entry, expansion, entry-count and work limits; the defaults apply when null.</param>
    /// <param name="writerOptions">Settings for the repaired archive, such as the compression level.</param>
    /// <param name="cancellationToken">Cancels the scan and the write.</param>
    /// <returns>The recovered members and skipped ranges.</returns>
    /// <exception cref="OfficeInspectionResourceLimitException">A configured limit is exceeded.</exception>
    public static ZipRecoveryReport Recover(Stream source, Stream destination, ArchiveExtractionOptions? options = null,
        ZipArchiveWriterOptions? writerOptions = null, CancellationToken cancellationToken = default) {
        CompressedInput.CheckStreams(source, destination);
        cancellationToken.ThrowIfCancellationRequested();
        var limits = new ArchiveLimits(options ?? new ArchiveExtractionOptions());
        using CompressedInput input = CompressedInput.Open(source, limits, "ZIP", cancellationToken);
        Stream data = input.Stream;
        var settings = writerOptions ?? new ZipArchiveWriterOptions();
        var members = new List<ZipRecoveredMember>();
        var skipped = new List<ZipSkippedRange>();
        var names = new HashSet<string>(StringComparer.Ordinal);
        var budget = new ArchiveBlockBudget(limits);
        long expanded = 0, metadata = 0;
        using (var writer = new ZipArchiveWriter(destination, settings, leaveOpen: true)) {
            long length = data.Length, position = 0, gapStart = 0;
            string? gapReason = null;
            var header = new byte[LocalHeaderBytes];
            var scanner = new SignatureScanner(data, length);
            while (true) {
                cancellationToken.ThrowIfCancellationRequested();
                long candidate = scanner.Find(position, cancellationToken);
                if (candidate < 0) break;
                Member? member = null;
                string? reason;
                try {
                    reason = TryRead(data, candidate, length, header, limits, budget, ref expanded, ref metadata, out member,
                        cancellationToken);
                } catch (Exception error) when (error is InvalidDataException or NotSupportedException) {
                    // ArchiveCorruptionException derives from IOException, not InvalidDataException.
                    reason = error.Message;
                } catch (ArchiveCorruptionException error) {
                    reason = error.Message;
                }
                if (member != null && names.Contains(member.Path)) { reason = "The member repeats an earlier path."; member = null; }
                if (member != null) {
                    if (members.Count >= limits.Entries)
                        throw ArchiveLimits.Exceeded(nameof(ArchiveExtractionOptions.MaxEntryCount), limits.Entries);
                    limits.Operation.AdmitEntries(1);
                    try {
                        // The writer checks the path before it writes or registers anything, so a refused path does not
                        // affect later members.
                        if (member.IsDirectory) writer.AddDirectory(member.Path, member.Time);
                        else {
                            // The stream overload observes cancellation while a large member is recompressed.
                            using var content = new MemoryStream(member.Content!, writable: false);
                            writer.AddFile(member.Path, content, member.Time, cancellationToken);
                        }
                        names.Add(member.Path);
                    } catch (Exception error) when (error is ArgumentException or InvalidDataException) {
                        reason = error.Message;
                        member = null;
                    }
                }
                if (member == null) {
                    gapReason ??= reason;
                    position = candidate + 4;
                    continue;
                }
                if (candidate > gapStart) skipped.Add(new ZipSkippedRange(gapStart, candidate - gapStart, gapReason ?? Describe(data, gapStart)));
                members.Add(new ZipRecoveredMember(member.Path, member.IsDirectory, candidate, member.Content?.LongLength ?? 0));
                position = gapStart = member.End;
                gapReason = null;
            }
            if (length > gapStart) skipped.Add(new ZipSkippedRange(gapStart, length - gapStart, gapReason ?? Describe(data, gapStart)));
            writer.Finish();
        }
        return new ZipRecoveryReport(members.AsReadOnly(), skipped.AsReadOnly());
    }

    private sealed class Member {
        internal string Path = "";
        internal bool IsDirectory;
        internal byte[]? Content;
        internal DateTimeOffset? Time;
        internal long End;
    }

    /// <summary>Reads the member whose local header starts at <paramref name="offset"/>. Returns null with the member, or
    /// the reason it cannot be recovered.</summary>
    private static string? TryRead(Stream data, long offset, long length, byte[] header, ArchiveLimits limits,
        ArchiveBlockBudget budget, ref long expanded, ref long metadata, out Member? member, CancellationToken token) {
        member = null;
        if (length - offset < LocalHeaderBytes) return "A local header is truncated.";
        ArchiveLimits.Add(ref metadata, LocalHeaderBytes, limits.Metadata, nameof(ArchiveExtractionOptions.MaxMetadataBytes));
        Read(data, offset, header);
        ushort flags = U16(header, 6), method = U16(header, 8);
        uint crc = U32(header, 14);
        long packed = U32(header, 18), plain = U32(header, 22);
        int nameLength = U16(header, 26), extraLength = U16(header, 28);
        long payload = offset + LocalHeaderBytes + nameLength + extraLength;
        if (payload > length) return "A local header's name or extra field is truncated.";
        if ((flags & 0x0001) != 0) return "The member is encrypted.";
        if (method != 0 && method != 8) return $"The member uses compression method {method}, which recovery does not decode.";
        // Every examined header, name and extra field counts, so overlapping candidates cannot reread metadata without limit.
        ArchiveLimits.Add(ref metadata, nameLength + (long)extraLength, limits.Metadata, nameof(ArchiveExtractionOptions.MaxMetadataBytes));
        var name = new byte[nameLength];
        Read(data, offset + LocalHeaderBytes, name);
        var extra = new byte[extraLength];
        Read(data, offset + LocalHeaderBytes + nameLength, extra);
        if (nameLength == 0) return "The member has no name.";
        string path = ArchiveZipNames.Decode(name, flags, limits.ZipLegacyCodePage, "name", extra);
        bool descriptor = (flags & 0x0008) != 0;
        if (!descriptor && (packed == uint.MaxValue || plain == uint.MaxValue)) {
            if (!TryZip64Sizes(extra, plain == uint.MaxValue, packed == uint.MaxValue, ref plain, ref packed))
                return "The ZIP64 extra field is missing or malformed.";
        }
        if (descriptor && method == 0) return "A stored member with sizes only in its data descriptor cannot be delimited.";

        long remaining = Math.Min(limits.Entry, limits.Expanded - expanded);
        long consumed, produced;
        if (method == 8) {
            data.Position = payload;
            bool measured = OfficeDeflateStreamValidator.TryMeasure(data, length - payload, remaining, out consumed, out produced,
                out bool exceeded, token);
            // Charge the inflate work even for rejected candidates, so crafted streams cannot decode without limit.
            budget.Charge(0, consumed + produced);
            // Every decoded byte counts toward MaxExpandedBytes, accepted or not, so rejected candidates cannot decode
            // the same allowance again. Later candidates see a smaller allowance and are skipped once it is used up.
            expanded += produced;
            if (!measured) return exceeded ? "The member exceeds the entry or expansion limit." : "The Deflate data is invalid or truncated.";
            if (!descriptor && (consumed != packed || produced != plain)) return "The Deflate data does not match the declared sizes.";
        } else {
            if (plain != packed) return "A stored member declares different packed and plain sizes.";
            if (packed > length - payload) return "The stored data is truncated.";
            if (plain > remaining) return "The member exceeds the entry or expansion limit.";
            consumed = produced = packed;
            expanded += produced;
        }
        if (produced > int.MaxValue - 64) return "The member is too large to recover in memory.";
        budget.Charge(produced, method == 8 ? 0 : consumed);
        long end = payload + consumed;
        byte[] content = Decode(data, payload, consumed, produced, method, token);
        uint actual = OfficeCrc32.Compute(content, 0, content.Length);
        if (descriptor) {
            if (!TryDescriptor(data, end, length, actual, consumed, produced, out long descriptorEnd))
                return "The data descriptor is missing or does not match the decoded data.";
            end = descriptorEnd;
        } else if (actual != crc) {
            return "The member's CRC-32 does not match its data.";
        }
        bool directory = path.EndsWith("/", StringComparison.Ordinal);
        if (directory && produced != 0) return "A directory member has content.";
        member = new Member {
            Path = directory ? path.TrimEnd('/') : path, IsDirectory = directory, Content = directory ? null : content,
            Time = DosTime(U16(header, 12), U16(header, 10)), End = end
        };
        return null;
    }

    private static byte[] Decode(Stream data, long payload, long consumed, long produced, ushort method, CancellationToken token) {
        var content = new byte[produced];
        using Stream source = method == 8
            ? OfficeDeflateStreamValidator.OpenInflateStream(new SeekableReadWindowStream(data, payload, consumed, cancellationToken: token), produced, token)
            : new SeekableReadWindowStream(data, payload, consumed, cancellationToken: token);
        int total = 0, read;
        while (total < content.Length && (read = source.Read(content, total, content.Length - total)) > 0) total += read;
        if (total != content.Length) throw new ArchiveCorruptionException("The member ended before its decoded length.");
        return content;
    }

    /// <summary>Accepts a classic or ZIP64 data descriptor, with or without its signature, that matches the data.</summary>
    private static bool TryDescriptor(Stream data, long offset, long length, uint crc, long packed, long plain, out long end) {
        end = 0;
        var bytes = new byte[24];
        int available = (int)Math.Min(bytes.Length, length - offset);
        if (available < 12) return false;
        Read(data, offset, bytes, available);
        foreach (int start in new[] { 4, 0 }) {
            if (start == 4 && (available < 16 || U32(bytes, 0) != DescriptorSignature)) continue;
            if (start + 4 > available || U32(bytes, start) != crc) continue;
            // A ZIP64 descriptor of a small member also matches as a classic one, so try the wider form first.
            if (start + 20 <= available && U64(bytes, start + 4) == (ulong)packed && U64(bytes, start + 12) == (ulong)plain) {
                end = offset + start + 20;
                return true;
            }
            if (start + 12 <= available && U32(bytes, start + 4) == packed && U32(bytes, start + 8) == plain) {
                end = offset + start + 12;
                return true;
            }
        }
        return false;
    }

    private static bool TryZip64Sizes(byte[] extra, bool plainInExtra, bool packedInExtra, ref long plain, ref long packed) {
        for (int index = 0; index + 4 <= extra.Length;) {
            int id = U16(extra, index), size = U16(extra, index + 2);
            if (index + 4 + size > extra.Length) return false;
            if (id == 1) {
                int field = index + 4, end = field + size;
                if (plainInExtra) { if (field + 8 > end) return false; plain = (long)U64(extra, field); field += 8; }
                if (packedInExtra) { if (field + 8 > end) return false; packed = (long)U64(extra, field); }
                return plain >= 0 && packed >= 0;
            }
            index += 4 + size;
        }
        return false;
    }

    private static DateTimeOffset? DosTime(ushort date, ushort time) {
        int year = 1980 + (date >> 9), month = (date >> 5) & 15, day = date & 31;
        int hour = time >> 11, minute = (time >> 5) & 63, second = (time & 31) * 2;
        if (month is < 1 or > 12 || day < 1 || day > DateTime.DaysInMonth(year, month) || hour > 23 || minute > 59 || second > 59) return null;
        return new DateTimeOffset(year, month, day, hour, minute, second, TimeSpan.Zero);
    }

    private static string Describe(Stream data, long offset) {
        if (data.Length - offset >= 4) {
            var signature = new byte[4];
            Read(data, offset, signature);
            uint value = U32(signature, 0);
            if (value is 0x02014b50 or 0x06054b50 or 0x06064b50 or 0x07064b50 or 0x05054b50) return "The original central directory.";
        }
        return "The bytes contain no local header.";
    }

    /// <summary>Finds local header signatures, reading each input window once however many false signatures it holds.</summary>
    private sealed class SignatureScanner {
        private readonly Stream _data;
        private readonly long _length;
        private readonly byte[] _buffer = new byte[64 * 1024];
        private long _start = -1;
        private int _count;

        internal SignatureScanner(Stream data, long length) { _data = data; _length = length; }

        internal long Find(long from, CancellationToken token) {
            for (long position = from; position <= _length - 4;) {
                token.ThrowIfCancellationRequested();
                if (_start < 0 || position < _start || position + 4 > _start + _count) {
                    _start = position;
                    _count = (int)Math.Min(_buffer.Length, _length - position);
                    Read(_data, _start, _buffer, _count);
                }
                int index = (int)(position - _start), last = _count - 4;
                for (; index <= last; index++)
                    if (_buffer[index] == 0x50 && _buffer[index + 1] == 0x4b && U32(_buffer, index) == LocalHeaderSignature)
                        return _start + index;
                position = _start + index; // the first offset whose signature does not fit in this window
            }
            return -1;
        }
    }

    private static void Read(Stream data, long offset, byte[] buffer, int? count = null) {
        int wanted = count ?? buffer.Length, total = 0, read;
        data.Position = offset;
        while (total < wanted && (read = data.Read(buffer, total, wanted - total)) > 0) total += read;
        if (total != wanted) throw new ArchiveCorruptionException("The ZIP input ended unexpectedly.");
    }

    private static ushort U16(byte[] bytes, int offset) => (ushort)(bytes[offset] | bytes[offset + 1] << 8);
    private static uint U32(byte[] bytes, int offset) => (uint)(bytes[offset] | bytes[offset + 1] << 8 | bytes[offset + 2] << 16 | bytes[offset + 3] << 24);
    private static ulong U64(byte[] bytes, int offset) => U32(bytes, offset) | (ulong)U32(bytes, offset + 4) << 32;
}
