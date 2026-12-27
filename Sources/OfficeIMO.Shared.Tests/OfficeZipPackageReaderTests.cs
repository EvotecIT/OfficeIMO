using System.IO.Compression;
using OfficeIMO.Core.Internal.OpenXml;
using Xunit;

namespace OfficeIMO.Shared.Tests;

public sealed class OfficeZipPackageReaderTests {
    [Fact]
    public void ALargeMemberOfAFileIsReadInSmallPieces() {
        var expected = new byte[17 * 1024 * 1024];
        new Random(17).NextBytes(expected);
        using var packed = new MemoryStream();
        using (var archive = new ZipArchive(packed, ZipArchiveMode.Create, leaveOpen: true)) {
            using Stream entry = archive.CreateEntry("large.bin", CompressionLevel.Fastest).Open();
            entry.Write(expected, 0, expected.Length);
        }
        byte[] zip = packed.ToArray();

        var source = new FileLikeStream(zip);
        using (OfficeZipPackageReader reader = OfficeZipPackageReader.Open(source)) {
            Assert.True(reader.TryRead("large.bin", out OfficePooledBytes content));
            using (content) Assert.True(expected.AsSpan().SequenceEqual(content.Array.AsSpan(0, content.Length)));
        }
        Assert.InRange(source.LargestRead, 1, 1024 * 1024);

        zip[zip.Length / 2] ^= 1;
        using OfficeZipPackageReader damaged = OfficeZipPackageReader.Open(new FileLikeStream(zip));
        Assert.Throws<InvalidDataException>(() => damaged.TryRead("large.bin", out _));
    }

    /// <summary>Hides that the bytes are in memory and records the largest read.</summary>
    private sealed class FileLikeStream(byte[] bytes) : MemoryStream(bytes, writable: false) {
        internal int LargestRead { get; private set; }

        public override int Read(byte[] buffer, int offset, int count) {
            LargestRead = Math.Max(LargestRead, count);
            return base.Read(buffer, offset, count);
        }

#if NET8_0_OR_GREATER
        public override int Read(Span<byte> buffer) {
            LargestRead = Math.Max(LargestRead, buffer.Length);
            return base.Read(buffer);
        }
#endif
    }
}
