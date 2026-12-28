using OfficeIMO.Archives.Compression;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives;

public static partial class ArchiveRecovery {
    private const uint LocalHeaderSignature = 0x04034b50;
    private const uint DescriptorSignature = 0x08074b50;
    private const int LocalHeaderBytes = 30;

    private static (string?, long?) RecoverZip(Stream data, ArchiveLimits limits, Sink sink, CancellationToken cancellationToken) {
        ArchiveBlockBudget budget = sink.Work;
        long metadata = 0;
        long length = data.Length, position = 0, gapStart = 0;
        string? gapReason = null;
        var header = new byte[LocalHeaderBytes];
        var scanner = new SignatureScanner(data, length);
        bool readsLinks = limits.Include != null || limits.Links != ArchiveExtractionLink.Refuse;
        Dictionary<long, (long End, bool Link, DateTimeOffset? Time)> index;
        try {
            index = LocalRecords(data, limits, cancellationToken);
        } catch (OfficeLimitExceededException) when (!readsLinks) {
            // Without the directory only its times are missing. The local headers, which have limits of their own, still count.
            index = new();
        }
        while (true) {
            cancellationToken.ThrowIfCancellationRequested();
            long candidate = scanner.Find(position, cancellationToken);
            if (candidate < 0) break;
            Member? member;
            string? reason;
            try {
                reason = ReadHeader(data, candidate, length, header, limits, sink, ref metadata, out member);
            } catch (Exception error) when (error is InvalidDataException or NotSupportedException or OfficeInvalidFileException) {
                member = null;
                reason = error.Message;
            }
            if (member != null) {
                // A member the directory still lists keeps the time that the reader shows for it.
                if (index.TryGetValue(candidate, out var record)) member.Time = record.Time?.ToLocalTime();
                var kind = member.IsDirectory ? ArchiveEntryKind.Directory :
                    readsLinks && record.Link ? ArchiveEntryKind.SymbolicLink : ArchiveEntryKind.File;
                bool selected = sink.Select(member.Path, kind);
                try {
                    if (!selected && record.End > candidate) {
                        member.End = record.End;
                        reason = null;
                    } else {
                        reason = ReadPayload(data, member, length, limits, budget, sink, selected, cancellationToken);
                    }
                } catch (Exception error) when (error is InvalidDataException or NotSupportedException or OfficeInvalidFileException) {
                    reason = error.Message;
                }
                if (!selected && reason != null) {
                    // A broken size or descriptor cannot establish the end. Resynchronize without
                    // counting the deliberately omitted record as damage.
                    long next = scanner.Find(member.Payload, cancellationToken);
                    member.End = next < 0 ? length : next;
                    reason = null;
                }
                if (reason == null && selected) {
                    long size = member.Content?.LongLength ?? 0;
                    ArchiveWriteEntry? entry = null;
                    try {
                        entry = kind switch {
                            ArchiveEntryKind.Directory => ArchiveWriteEntry.Directory(member.Path, member.Time),
                            ArchiveEntryKind.SymbolicLink => ArchiveWriteEntry.SymbolicLink(member.Path,
                                new System.Text.UTF8Encoding(false, true).GetString(member.Content!), member.Time),
                            _ => ArchiveWriteEntry.File(member.Path, member.Content!, member.Time)
                        };
                    } catch (ArgumentException error) {
                        reason = error.Message;
                    }
                    if (entry != null)
                        reason = sink.TryAdd(entry, candidate, size, ArchiveIntegrityChecks.Structure | ArchiveIntegrityChecks.Checksum,
                            charged: true, cancellationToken);
                }
                if (reason != null) member = null;
            }
            if (member == null) {
                gapReason ??= reason;
                position = candidate + 4;
                continue;
            }
            if (candidate > gapStart) sink.SkippedRanges.Add(new ArchiveSkippedRange(gapStart, candidate - gapStart, gapReason ?? DescribeZip(data, gapStart)));
            position = gapStart = member.End;
            gapReason = null;
        }
        if (length > gapStart) sink.SkippedRanges.Add(new ArchiveSkippedRange(gapStart, length - gapStart, gapReason ?? DescribeZip(data, gapStart)));
        return (null, null);
    }

    // Unix file types and some UTC times live only in the directory. Associate them with a local record only
    // when the directory and its corresponding local header both pass validation.
    private static Dictionary<long, (long End, bool Link, DateTimeOffset? Time)> LocalRecords(Stream data, ArchiveLimits limits, CancellationToken token) {
        var index = new Dictionary<long, (long, bool, DateTimeOffset?)>();
        var records = new List<OfficeArchiveSafety.ZipCentralDirectoryRecord>();
        var scan = OfficeArchiveSafety.ScanZipCentralDirectoryForExtraction(data, data.Length, limits.Entries, records, token, limits.Metadata);
        if (!scan.IsValid) return index;
        long metadata = 0;
        var lengths = new byte[4];
        foreach (var record in records) {
            token.ThrowIfCancellationRequested();
            try {
                // Several records can name one local header, or headers that overlap, and each reads its name and extra field.
                if (record.LocalHeaderOffset > data.Length - LocalHeaderBytes) continue;
                Read(data, record.LocalHeaderOffset + 26, lengths);
                ArchiveLimits.Add(ref metadata, LocalHeaderBytes + (long)ArchiveLittleEndian.Read16(lengths, 0) + ArchiveLittleEndian.Read16(lengths, 2),
                    limits.Metadata, nameof(ArchiveExtractionOptions.MaxMetadataBytes));
                ZipEncryption.ValidatePayload(data, record, ZipEncryption.Describe(record, allowReadOnlyMethods: true), out long end);
                index[record.LocalHeaderOffset] = (end, ZipArchiveContent.IsSymbolicLink(record),
                    ArchiveTimestamp.ReadZip(record.DosDate, record.DosTime, record.CentralExtra).Value);
            } catch (Exception error) when (error is InvalidDataException or NotSupportedException or OfficeInvalidFileException) {
                // A damaged index cannot identify the type of this local record.
            }
        }
        return index;
    }

    private sealed class Member {
        internal long Payload, Packed, Plain;
        internal ushort Method;
        internal uint Crc;
        internal bool Descriptor, Encrypted;
        internal string Path = "";
        internal bool IsDirectory;
        internal byte[]? Content;
        internal DateTimeOffset? Time;
        internal long End;
    }

    private static string? ReadHeader(Stream data, long offset, long length, byte[] header, ArchiveLimits limits,
        Sink sink, ref long metadata, out Member? member) {
        member = null;
        if (length - offset < LocalHeaderBytes) return "A local header is truncated.";
        ArchiveLimits.Add(ref metadata, LocalHeaderBytes, limits.Metadata, nameof(ArchiveExtractionOptions.MaxMetadataBytes));
        Read(data, offset, header);
        ushort flags = ArchiveLittleEndian.Read16(header, 6), method = ArchiveLittleEndian.Read16(header, 8);
        uint crc = ArchiveLittleEndian.Read32(header, 14);
        long packed = ArchiveLittleEndian.Read32(header, 18), plain = ArchiveLittleEndian.Read32(header, 22);
        int nameLength = ArchiveLittleEndian.Read16(header, 26), extraLength = ArchiveLittleEndian.Read16(header, 28);
        long payload = offset + LocalHeaderBytes + nameLength + extraLength;
        if (payload > length) return "A local header's name or extra field is truncated.";
        // Avoid interpreting random signature hits as variable-length metadata. Only
        // read names of otherwise unsupported records when selection needs them.
        if (limits.Include == null && limits.Links != ArchiveExtractionLink.Skip) {
            if ((flags & 1) != 0) return "The member is encrypted.";
            if (method != 0 && method != 8) return $"The member uses compression method {method}, which recovery does not decode.";
        }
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
        bool directory = ZipArchiveContent.IsDirectory(path);
        if (directory && ArchivePaths.IsRoot(path)) return "The member names the archive's root, which holds nothing of its own.";
        string normalized = sink.Normalize(directory ? path.Substring(0, path.Length - 1) : path);
        sink.AdmitZipRecord();
        member = new Member {
            Path = normalized, IsDirectory = directory,
            Time = ArchiveTimestamp.ReadZip(ArchiveLittleEndian.Read16(header, 12), ArchiveLittleEndian.Read16(header, 10), extra).Value?.ToLocalTime(),
            Payload = payload, Packed = packed, Plain = plain, Method = method, Descriptor = descriptor, Encrypted = (flags & 1) != 0, Crc = crc
        };
        return null;
    }

    private static string? ReadPayload(Stream data, Member member, long length, ArchiveLimits limits,
        ArchiveBlockBudget budget, Sink sink, bool selected, CancellationToken token) {
        long packed = member.Packed, plain = member.Plain, payload = member.Payload;
        bool descriptor = member.Descriptor;
        ushort method = member.Method;
        if (member.Encrypted) return "The member is encrypted.";
        if (method != 0 && method != 8) return $"The member uses compression method {method}, which recovery does not decode.";
        // Skipped payloads consume work but never occupy the selected output buffer.
        long remaining = selected ? sink.Remaining : limits.DecompressionWork.MaxBytes - budget.Work;
        uint actual = 0;
        if (descriptor && method == 0) {
            long measured = FindStoredLength(data, payload, length, selected ? Math.Min(remaining, int.MaxValue - 64L) : remaining,
                budget, token, out actual);
            if (measured < 0) return "No stored ZIP descriptor matches the payload length and checksum.";
            packed = plain = measured;
        }

        long consumed = 0, produced = 0;
        if (method == 8) {
            data.Position = payload;
            // Charge the work and the operation's expansion even for rejected or excluded candidates, so crafted streams
            // cannot decode without limit.
            bool measured, exceeded, charged = false;
            try {
                measured = OfficeDeflateStreamValidator.TryMeasure(data, length - payload, remaining, budget.RemainingWork, out consumed, out produced,
                    out exceeded, out bool tooMuchWork, token);
                if (tooMuchWork) throw budget.WorkExceeded();
                budget.Charge(produced, consumed + produced);
                charged = true;
            } finally {
                if (!charged) budget.Spend(consumed + produced);
            }
            // Every decoded byte of a selected member counts toward MaxExpandedBytes, accepted or not, so rejected candidates cannot decode
            // the same allowance again. Later candidates see a smaller allowance and are skipped once it is used up.
            if (selected) sink.Charge(produced);
            if (!measured) return exceeded ? "The member exceeds the entry or expansion limit." : "The Deflate data is invalid or truncated.";
            if (!descriptor && (consumed != packed || produced != plain)) return "The Deflate data does not match the declared sizes.";
        } else {
            if (plain != packed) return "A stored member declares different packed and plain sizes.";
            if (packed > length - payload) return "The stored data is truncated.";
            if (selected && plain > remaining) return "The member exceeds the entry or expansion limit.";
            consumed = produced = packed;
            if (selected) sink.Charge(produced);
        }
        byte[]? content = null;
        if (selected) {
            if (produced > int.MaxValue - 64) return "The member is too large to recover in memory.";
            if (method == 0) budget.Charge(produced, consumed);
            content = new byte[produced];
        } else if (method == 0 && !descriptor) {
            budget.Charge(0, consumed);
        }
        // FindStoredLength already verified Store descriptors. Every other excluded
        // extent needs a checksum before we may skip over other candidate headers.
        if (selected || method != 0 || !descriptor)
            actual = DecodeChecksum(data, payload, consumed, produced, method, content, token);
        long end = payload + consumed;
        if (descriptor) {
            if (!TryDescriptor(data, end, length, actual, consumed, produced, out long descriptorEnd))
                return "The data descriptor is missing or does not match the decoded data.";
            end = descriptorEnd;
        } else if (actual != member.Crc) {
            return "The member's CRC-32 does not match its data.";
        }
        if (selected && member.IsDirectory && produced != 0) return "A directory member has content.";
        member.Content = member.IsDirectory ? null : content;
        member.End = end;
        return null;
    }

    // Store has no end marker. Accept a signed descriptor only at a record boundary and only
    // when both lengths and the CRC agree. Keep the running CRC across candidate signatures.
    private static long FindStoredLength(Stream data, long payload, long length, long remaining,
        ArchiveBlockBudget budget, CancellationToken token, out uint checksum) {
        checksum = 0;
        const int block = 64 * 1024;
        const int lookahead = 24 + 4;
        long last = Math.Min(remaining, length - payload - 16);
        if (last < 0) return -1;
        var buffer = new byte[block + lookahead];
        uint crc = OfficeCrc32.Begin();
        for (long offset = 0; offset <= last; offset += block) {
            token.ThrowIfCancellationRequested();
            int count = (int)Math.Min(block, last - offset + 1);
            long available = length - payload - offset;
            int read = (int)Math.Min(count + lookahead, available);
            budget.Charge(0, read);
            Read(data, payload + offset, buffer, read);
            int hashed = 0;
            for (int i = 0; i < count; i++) {
                if (buffer[i] != 0x50 || ArchiveLittleEndian.Read32(buffer, i) != DescriptorSignature) continue;
                long size = offset + i;
                if (ArchiveLittleEndian.Read32(buffer, i + 8) != unchecked((uint)size)) continue;
                bool classic = ArchiveLittleEndian.Read32(buffer, i + 12) == size && Boundary(i + 16);
                bool wide = available - i >= 24 && ArchiveLittleEndian.Read64(buffer, i + 8) == (ulong)size &&
                    ArchiveLittleEndian.Read64(buffer, i + 16) == (ulong)size && Boundary(i + 24);
                if (!classic && !wide) continue;
                crc = OfficeCrc32.Append(crc, buffer, hashed, i - hashed);
                hashed = i;
                checksum = OfficeCrc32.Complete(crc);
                if (ArchiveLittleEndian.Read32(buffer, i + 4) == checksum) return size;
            }
            crc = OfficeCrc32.Append(crc, buffer, hashed, count - hashed);

            bool Boundary(int end) => end == available ||
                (end <= read - 4 && IsRecord(ArchiveLittleEndian.Read32(buffer, end)));
        }
        return -1;
    }

    private static bool IsRecord(uint signature) => signature is LocalHeaderSignature or 0x02014b50 or 0x06054b50 or 0x06064b50;

    private static uint DecodeChecksum(Stream data, long payload, long consumed, long produced, ushort method,
        byte[]? content, CancellationToken token) {
        using Stream source = method == 8
            ? OfficeDeflateStreamValidator.OpenInflateStream(new SeekableReadWindowStream(data, payload, consumed, cancellationToken: token), produced, token)
            : new SeekableReadWindowStream(data, payload, consumed, cancellationToken: token);
        byte[] buffer = content ?? new byte[Math.Min(produced, 64 * 1024)];
        uint crc = OfficeCrc32.Begin();
        for (long total = 0; total < produced;) {
            token.ThrowIfCancellationRequested();
            int offset = content == null ? 0 : (int)total;
            int read = source.Read(buffer, offset, (int)Math.Min(buffer.Length - offset, produced - total));
            if (read == 0) throw ArchiveCorruption.Create("The member ended before its decoded length.");
            crc = OfficeCrc32.Append(crc, buffer, offset, read);
            total += read;
        }
        return OfficeCrc32.Complete(crc);
    }

    /// <summary>Accepts a classic or ZIP64 data descriptor, with or without its signature, that matches the data.</summary>
    private static bool TryDescriptor(Stream data, long offset, long length, uint crc, long packed, long plain, out long end) {
        end = 0;
        var bytes = new byte[24];
        int available = (int)Math.Min(bytes.Length, length - offset);
        if (available < 12) return false;
        Read(data, offset, bytes, available);
        foreach (int start in new[] { 4, 0 }) {
            if (start == 4 && (available < 16 || ArchiveLittleEndian.Read32(bytes, 0) != DescriptorSignature)) continue;
            if (start + 4 > available || ArchiveLittleEndian.Read32(bytes, start) != crc) continue;
            // A ZIP64 descriptor of a small member also matches as a classic one, so try the wider form first.
            if (start + 20 <= available && ArchiveLittleEndian.Read64(bytes, start + 4) == (ulong)packed && ArchiveLittleEndian.Read64(bytes, start + 12) == (ulong)plain) {
                end = offset + start + 20;
                return true;
            }
            if (start + 12 <= available && ArchiveLittleEndian.Read32(bytes, start + 4) == packed && ArchiveLittleEndian.Read32(bytes, start + 8) == plain) {
                end = offset + start + 12;
                return true;
            }
        }
        return false;
    }

    private static bool TryZip64Sizes(byte[] extra, bool plainInExtra, bool packedInExtra, ref long plain, ref long packed) {
        for (int index = 0; index + 4 <= extra.Length;) {
            int id = ArchiveLittleEndian.Read16(extra, index), size = ArchiveLittleEndian.Read16(extra, index + 2);
            if (index + 4 + size > extra.Length) return false;
            if (id == 1) {
                int field = index + 4, end = field + size;
                if (plainInExtra) { if (field + 8 > end) return false; plain = (long)ArchiveLittleEndian.Read64(extra, field); field += 8; }
                if (packedInExtra) { if (field + 8 > end) return false; packed = (long)ArchiveLittleEndian.Read64(extra, field); }
                return plain >= 0 && packed >= 0;
            }
            index += 4 + size;
        }
        return false;
    }

    private static string DescribeZip(Stream data, long offset) {
        if (data.Length - offset >= 4) {
            var signature = new byte[4];
            Read(data, offset, signature);
            uint value = ArchiveLittleEndian.Read32(signature, 0);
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
                    if (_buffer[index] == 0x50 && _buffer[index + 1] == 0x4b && ArchiveLittleEndian.Read32(_buffer, index) == LocalHeaderSignature)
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
        if (total != wanted) throw ArchiveCorruption.Create("The ZIP input ended unexpectedly.");
    }
}
