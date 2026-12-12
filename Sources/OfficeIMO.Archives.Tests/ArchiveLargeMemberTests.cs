using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

/// <summary>Members above 4 GiB. Each test writes and reads several gigabytes on disk, so they run only when
/// OFFICEIMO_RUN_LARGE_ARCHIVE_TESTS is set.</summary>
public sealed class ArchiveLargeMemberTests {
    private const long LargeLength = 4L * 1024 * 1024 * 1024 + 4097;

    [LargeArchiveFact]
    public void Zip64MemberAboveFourGibibytesRoundTripsWithItsChecksum() {
        using var fixture = new ArchiveFixtures();
        string path = Path.Combine(fixture.Root, "large.zip");
        TestArchives.Write(ArchiveFormat.Zip, path, new[] {
            ArchiveWriteEntry.File("large.bin", () => new PatternStream(LargeLength), compression: ArchiveCompression.Stored),
            ArchiveWriteEntry.File("after.txt", Encoding.ASCII.GetBytes("after"))
        });
        var options = new ArchiveReaderOptions();
        options.UseTrustedInputLimits();

        using ArchiveReader reader = ArchiveReader.Open(path, options);
        ArchiveEntry large = Assert.Single(reader.Entries, entry => entry.Path == "large.bin");
        Assert.Equal(LargeLength, large.Length);
        using (var hash = new HashingStream()) {
            reader.CopyTo(large.Ordinal, hash);
            Assert.Equal(PatternHash(LargeLength), hash.Finish());
        }
        using var after = new StreamReader(reader.OpenRead(Assert.Single(reader.Entries, entry => entry.Path == "after.txt").Ordinal));
        Assert.Equal("after", after.ReadToEnd());
    }

    [LargeArchiveFact]
    public void StoredTarMemberAboveFourGibibytesIsReadInPlace() {
        using var fixture = new ArchiveFixtures();
        string path = Path.Combine(fixture.Root, "large.tar");
        TestArchives.Write(ArchiveFormat.Tar, path, new[] { ArchiveWriteEntry.File("large.bin", () => new PatternStream(LargeLength)) });
        var options = new ArchiveReaderOptions();
        options.UseTrustedInputLimits();
        // No temporary storage: a member this size can only be returned as a view of the archive.
        options.MaxTemporaryBytes = 0;

        using ArchiveReader reader = ArchiveReader.Open(path, options);
        using Stream content = reader.OpenRead(Assert.Single(reader.Entries).Ordinal);
        Assert.Equal(LargeLength, content.Length);
        using var hash = new HashingStream();
        content.CopyTo(hash, 1024 * 1024);
        Assert.Equal(PatternHash(LargeLength), hash.Finish());
    }

    private static byte[] PatternHash(long length) {
        using var hash = new HashingStream();
        new PatternStream(length).CopyTo(hash, 1024 * 1024);
        return hash.Finish();
    }

    internal sealed class LargeArchiveFactAttribute : FactAttribute {
        public LargeArchiveFactAttribute() {
            if (string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("OFFICEIMO_RUN_LARGE_ARCHIVE_TESTS")))
                Skip = "Set OFFICEIMO_RUN_LARGE_ARCHIVE_TESTS to write and read members above 4 GiB.";
        }
    }

    /// <summary>Deterministic, non-repeating-per-block bytes so a misplaced range changes the hash.</summary>
    private sealed class PatternStream(long length) : Stream {
        private long _position;
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => length;
        public override long Position { get => _position; set => throw new NotSupportedException(); }
        public override int Read(byte[] buffer, int offset, int count) {
            int read = (int)Math.Min(count, length - _position);
            for (int index = 0; index < read; index++) {
                long at = _position + index;
                buffer[offset + index] = (byte)(at ^ (at >> 8) ^ (at >> 24) ^ (at >> 32));
            }
            _position += read;
            return read;
        }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }

    private sealed class HashingStream : Stream {
        private readonly IncrementalHash _hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Write(byte[] buffer, int offset, int count) => _hash.AppendData(buffer, offset, count);
        public byte[] Finish() => _hash.GetHashAndReset();
        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        protected override void Dispose(bool disposing) { if (disposing) _hash.Dispose(); base.Dispose(disposing); }
    }
}
