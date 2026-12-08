using System.IO.Compression;
using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.SharedSource.Packaging;
using Xunit;

namespace OfficeIMO.Shared.Tests;

public sealed class OfficeZipWriterZip64Tests {
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void MoreThan65535EntriesAreReadableThroughTheZip64EndRecord(bool seekable) {
        const int count = 70_000;
        using var archive = new MemoryStream();
        Stream destination = seekable ? archive : new ForwardOnlyStream(archive);
        using (var writer = new OfficeZipWriter(destination, new DateTime(2026, 12, 7))) {
            for (int index = 0; index < count; index++) {
                using Stream entry = writer.OpenEntry(EntryName(index), index % 2 == 0 ? CompressionLevel.NoCompression : CompressionLevel.Fastest);
                byte[] content = Encoding.ASCII.GetBytes(index.ToString(System.Globalization.CultureInfo.InvariantCulture));
                entry.Write(content, 0, content.Length);
            }
        }

        // The classic end record can only say "see ZIP64": both entry counts are 0xFFFF.
        byte[] bytes = archive.ToArray();
        Assert.Equal(0xFFFF, BitConverter.ToUInt16(bytes, bytes.Length - 22 + 8));
        Assert.Equal(0xFFFF, BitConverter.ToUInt16(bytes, bytes.Length - 22 + 10));
        AssertLocalRecordsMatchDescriptors(archive, count);

        archive.Position = 0;
        using (OfficeZipPackageReader reader = OfficeZipPackageReader.Open(archive, leaveOpen: true)) {
            Assert.Equal(count, reader.Count);
            foreach (int index in new[] { 0, 1, 65_534, 65_535, 65_536, count - 1 }) {
                Assert.True(reader.TryRead(EntryName(index), out OfficePooledBytes content));
                using (content) Assert.Equal(index.ToString(System.Globalization.CultureInfo.InvariantCulture), Encoding.ASCII.GetString(content.Array, 0, content.Length));
            }
        }

        archive.Position = 0;
        using var zip = new ZipArchive(archive, ZipArchiveMode.Read, leaveOpen: true);
        Assert.Equal(count, zip.Entries.Count);
        for (int index = 0; index < count; index += 9_999) {
            ZipArchiveEntry entry = zip.Entries[index];
            Assert.Equal(EntryName(index), entry.FullName);
            using var reader = new StreamReader(entry.Open(), Encoding.ASCII);
            Assert.Equal(index.ToString(System.Globalization.CultureInfo.InvariantCulture), reader.ReadToEnd());
        }
    }

    // The large entry's bytes are never stored: the destination keeps only what the writer puts before and after
    // them and serves the entry's range from the same pattern on read, so both readers stream the whole archive.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void EntryLargerThan4GiBIsReadableWithZip64SizesAndOffsets(bool seekable) {
        const long largeSize = (long)uint.MaxValue + 65_537;
        byte[] trailing = Encoding.ASCII.GetBytes("written after the large entry");
        using var archive = new PatternArchiveStream();
        Stream destination = seekable ? archive : new ForwardOnlyStream(archive);
        using (var writer = new OfficeZipWriter(destination, new DateTime(2026, 12, 7))) {
            using (Stream entry = writer.OpenEntry("large.bin", CompressionLevel.NoCompression)) {
                for (long written = 0; written < largeSize; written += PatternArchiveStream.Period) {
                    entry.Write(PatternArchiveStream.Pattern, 0, (int)Math.Min(PatternArchiveStream.Period, largeSize - written));
                }
            }
            using (Stream entry = writer.OpenEntry("after.txt", CompressionLevel.Optimal)) entry.Write(trailing, 0, trailing.Length);
        }
        Assert.Equal(largeSize, archive.PatternLength);

        var records = new List<OfficeArchiveSafety.ZipCentralDirectoryRecord>();
        archive.Position = 0;
        OfficeArchiveSafety.ZipCentralDirectoryScanResult scan = OfficeArchiveSafety.ScanZipCentralDirectoryForExtraction(
            archive, archive.Length, 16, records);
        Assert.True(scan.IsValid, scan.Error);
        Assert.Equal(2, records.Count);
        AssertLocalRecordsMatchDescriptors(archive, records);
        OfficeArchiveSafety.ZipCentralDirectoryRecord large = records[0], after = records[1];
        Assert.True(large.UsesZip64Sizes);
        Assert.Equal(largeSize, large.UncompressedSize);
        Assert.Equal(largeSize, large.CompressedSize);
        Assert.True(after.UsesZip64Offset);
        Assert.True(after.LocalHeaderOffset > uint.MaxValue);
        Assert.True(after.CentralHeaderOffset > uint.MaxValue);
        // The classic end record defers the directory offset to the ZIP64 end record.
        byte[] end = new byte[22];
        archive.Position = archive.Length - end.Length;
        for (int offset = 0, count; offset < end.Length; offset += count) {
            count = archive.Read(end, offset, end.Length - offset);
            Assert.True(count > 0);
        }
        Assert.Equal(uint.MaxValue, BitConverter.ToUInt32(end, 16));

        // Our reader validates each local header and data descriptor, then streams the payload.
        uint crc = OfficePngCrc32.Begin();
        long read = 0;
        byte[] buffer = new byte[PatternArchiveStream.Period];
        using (Stream payload = OfficeArchiveSafety.OpenEntryPayload(archive, large)) {
            for (int count; (count = payload.Read(buffer, 0, buffer.Length)) > 0; read += count) crc = OfficePngCrc32.Append(crc, buffer, 0, count);
        }
        Assert.Equal(largeSize, read);
        Assert.Equal(large.Crc32, OfficePngCrc32.Complete(crc));
        using (Stream payload = OfficeArchiveSafety.OpenEntryPayload(archive, after))
        using (var text = new StreamReader(payload, Encoding.ASCII)) {
            Assert.Equal(Encoding.ASCII.GetString(trailing), text.ReadToEnd());
        }

        // System.IO.Compression on .NET checks the CRC-32 itself when a stream is read to its end.
        archive.Position = 0;
        using var zip = new ZipArchive(archive, ZipArchiveMode.Read, leaveOpen: true);
        ZipArchiveEntry zipLarge = zip.GetEntry("large.bin")!;
        Assert.Equal(largeSize, zipLarge.Length);
#if NET
        Assert.Equal(large.Crc32, zipLarge.Crc32);
#endif
        read = 0;
        using (Stream content = zipLarge.Open()) {
            for (int count; (count = content.Read(buffer, 0, buffer.Length)) > 0; read += count) { }
        }
        Assert.Equal(largeSize, read);
        using (var text = new StreamReader(zip.GetEntry("after.txt")!.Open(), Encoding.ASCII)) {
            Assert.Equal(Encoding.ASCII.GetString(trailing), text.ReadToEnd());
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void CopiedMemberWithZip64SizesHasACompleteLocalHeader(bool seekable) {
        // The copy takes the member's CRC and sizes on trust, so its payload need not inflate to the declared size.
        const long declaredSize = (long)uint.MaxValue + 1;
        byte[] payload = Encoding.ASCII.GetBytes("deflated member payload");
        using var archive = new MemoryStream();
        Stream destination = seekable ? archive : new ForwardOnlyStream(archive);
        using (var writer = new OfficeZipWriter(destination, new DateTime(2026, 12, 7))) {
            writer.WriteStored("copied.bin", method: 8, deflateOption: 0, dosTime: 0, dosDate: 0x5B87, crc: 0x1234_5678,
                size: declaredSize, payload, 0, payload.Length);
            using Stream entry = writer.OpenEntry("after.txt", CompressionLevel.Optimal);
            entry.Write(payload, 0, payload.Length);
        }

        byte[] bytes = archive.ToArray();
        Assert.Equal(0, BitConverter.ToUInt16(bytes, 6) & 0x0008);
        Assert.Equal(uint.MaxValue, BitConverter.ToUInt32(bytes, 22));
        Assert.Equal(declaredSize, (long)BitConverter.ToUInt64(bytes, 30 + "copied.bin".Length + 4));
        AssertLocalRecordsMatchDescriptors(archive, 2);

        archive.Position = 0;
        using var zip = new ZipArchive(archive, ZipArchiveMode.Read, leaveOpen: true);
        Assert.Equal(declaredSize, zip.GetEntry("copied.bin")!.Length);
        using var text = new StreamReader(zip.GetEntry("after.txt")!.Open(), Encoding.ASCII);
        Assert.Equal(Encoding.ASCII.GetString(payload), text.ReadToEnd());
    }

    private static void AssertLocalRecordsMatchDescriptors(Stream archive, int expectedCount) {
        var records = new List<OfficeArchiveSafety.ZipCentralDirectoryRecord>();
        archive.Position = 0;
        OfficeArchiveSafety.ZipCentralDirectoryScanResult scan = OfficeArchiveSafety.ScanZipCentralDirectoryForExtraction(
            archive, archive.Length, expectedCount, records);
        Assert.True(scan.IsValid, scan.Error);
        Assert.Equal(expectedCount, records.Count);
        AssertLocalRecordsMatchDescriptors(archive, records);
    }

    /// <summary>
    /// Walks each local record as a streaming reader would (APPNOTE 4.3.9.2): a local ZIP64 extra field means a data
    /// descriptor with 8-byte sizes, otherwise 4-byte sizes, and the next record starts right after it.
    /// </summary>
    private static void AssertLocalRecordsMatchDescriptors(Stream archive, IReadOnlyList<OfficeArchiveSafety.ZipCentralDirectoryRecord> records) {
        for (int index = 0; index < records.Count; index++) {
            OfficeArchiveSafety.ZipCentralDirectoryRecord record = records[index];
            byte[] header = ReadAt(archive, record.LocalHeaderOffset, 30);
            Assert.Equal(0x0403_4B50u, BitConverter.ToUInt32(header, 0));
            ushort flags = BitConverter.ToUInt16(header, 6);
            int nameLength = BitConverter.ToUInt16(header, 26), extraLength = BitConverter.ToUInt16(header, 28);
            byte[] extra = ReadAt(archive, record.LocalHeaderOffset + 30 + nameLength, extraLength);
            bool localZip64 = false;
            for (int field = 0; field + 4 <= extra.Length; field += 4 + BitConverter.ToUInt16(extra, field + 2)) {
                localZip64 |= BitConverter.ToUInt16(extra, field) == 0x0001;
            }
            Assert.Equal(localZip64, BitConverter.ToUInt32(header, 18) == uint.MaxValue);
            Assert.Equal(localZip64, BitConverter.ToUInt32(header, 22) == uint.MaxValue);
            Assert.True(BitConverter.ToUInt16(header, 4) >= (localZip64 ? 45 : 20));

            long end = record.LocalHeaderOffset + 30 + nameLength + extraLength + record.CompressedSize;
            if ((flags & 0x0008) != 0) {
                byte[] descriptor = ReadAt(archive, end, localZip64 ? 24 : 16);
                Assert.Equal(0x0807_4B50u, BitConverter.ToUInt32(descriptor, 0));
                Assert.Equal(record.Crc32, BitConverter.ToUInt32(descriptor, 4));
                Assert.Equal(record.CompressedSize, localZip64 ? (long)BitConverter.ToUInt64(descriptor, 8) : BitConverter.ToUInt32(descriptor, 8));
                Assert.Equal(record.UncompressedSize, localZip64 ? (long)BitConverter.ToUInt64(descriptor, 16) : BitConverter.ToUInt32(descriptor, 12));
                end += descriptor.Length;
            } else if (localZip64) {
                Assert.Equal(record.UncompressedSize, (long)BitConverter.ToUInt64(extra, 4));
                Assert.Equal(record.CompressedSize, (long)BitConverter.ToUInt64(extra, 12));
            }
            long next = index + 1 < records.Count ? records[index + 1].LocalHeaderOffset : records[0].CentralHeaderOffset;
            Assert.Equal(next, end);
        }
    }

    private static byte[] ReadAt(Stream archive, long offset, int length) {
        byte[] bytes = new byte[length];
        archive.Position = offset;
        for (int read = 0, count; read < length; read += count) {
            count = archive.Read(bytes, read, length - read);
            Assert.True(count > 0);
        }
        return bytes;
    }

    private static string EntryName(int index) => "parts/" + index.ToString("D5", System.Globalization.CultureInfo.InvariantCulture) + ".txt";

    private sealed class ForwardOnlyStream(Stream inner) : Stream {
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Write(byte[] buffer, int offset, int count) => inner.Write(buffer, offset, count);
        public override void Flush() => inner.Flush();
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
    }

    /// <summary>
    /// A seekable archive that stores everything except one run of large writes, which must repeat <see cref="Pattern"/>
    /// from the run's start; reads inside the run are served from the pattern.
    /// </summary>
    private sealed class PatternArchiveStream : Stream {
        internal const int Period = 1 << 20;
        internal static readonly byte[] Pattern = CreatePattern();
        private readonly MemoryStream _before = new();
        private readonly MemoryStream _after = new();
        private long _patternStart = -1;
        private long _length;
        private long _position;

        internal long PatternLength { get; private set; }

        private static byte[] CreatePattern() {
            var pattern = new byte[Period];
            new Random(4_294_967).NextBytes(pattern);
            return pattern;
        }

        public override bool CanRead => true;
        public override bool CanSeek => true;
        public override bool CanWrite => true;
        public override long Length => _length;
        public override long Position { get => _position; set => _position = value; }

        public override void Write(byte[] buffer, int offset, int count) {
            if (count >= 64 * 1024 && (_patternStart < 0 || _position == _patternStart + PatternLength)) {
                if (_patternStart < 0) _patternStart = _position;
                long relative = _position - _patternStart;
                Assert.Equal(0, relative % Period);
                Assert.True(buffer.AsSpan(offset, count).SequenceEqual(Pattern.AsSpan(0, count)), "The entry bytes differ from what was written.");
                PatternLength += count;
            } else if (_patternStart < 0 || _position + count <= _patternStart) {
                Store(_before, _position, buffer, offset, count);
            } else {
                long patternEnd = _patternStart + PatternLength;
                Assert.True(_position >= patternEnd, "A small write landed inside the entry's bytes.");
                Store(_after, _position - patternEnd, buffer, offset, count);
            }
            _position += count;
            _length = Math.Max(_length, _position);
        }

        public override int Read(byte[] buffer, int offset, int count) {
            count = (int)Math.Min(count, _length - _position);
            if (count <= 0) return 0;
            long patternEnd = _patternStart < 0 ? 0 : _patternStart + PatternLength;
            if (_patternStart < 0 || _position < _patternStart) {
                count = (int)Math.Min(count, (_patternStart < 0 ? _length : _patternStart) - _position);
                Copy(_before, _position, buffer, offset, count);
            } else if (_position < patternEnd) {
                long relative = _position - _patternStart;
                int start = (int)(relative % Period);
                count = (int)Math.Min(count, Math.Min(Period - start, patternEnd - _position));
                Buffer.BlockCopy(Pattern, start, buffer, offset, count);
            } else {
                Copy(_after, _position - patternEnd, buffer, offset, count);
            }
            _position += count;
            return count;
        }

        public override long Seek(long offset, SeekOrigin origin) => _position = origin switch {
            SeekOrigin.Begin => offset,
            SeekOrigin.Current => _position + offset,
            _ => _length + offset
        };

        private static void Store(MemoryStream target, long position, byte[] buffer, int offset, int count) {
            target.Position = position;
            target.Write(buffer, offset, count);
        }

        private static void Copy(MemoryStream source, long position, byte[] buffer, int offset, int count) {
            Assert.True(position + count <= source.Length, "A read reached bytes that were never written.");
            Buffer.BlockCopy(source.GetBuffer(), (int)position, buffer, offset, count);
        }

        public override void Flush() { }
        public override void SetLength(long value) => throw new NotSupportedException();

        protected override void Dispose(bool disposing) {
            if (disposing) {
                _before.Dispose();
                _after.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
