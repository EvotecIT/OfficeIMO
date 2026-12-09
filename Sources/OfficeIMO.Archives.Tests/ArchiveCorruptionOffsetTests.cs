using System.Buffers.Binary;

namespace OfficeIMO.Archives.Tests;

/// <summary>Damaged containers name the format and the byte offset of the structure that failed.</summary>
public sealed class ArchiveCorruptionOffsetTests {
    private static readonly ArchiveWriteEntry[] TwoFiles = {
        ArchiveWriteEntry.File("first.txt", new byte[] { 1, 2, 3 }, new DateTimeOffset(2020, 1, 1, 0, 0, 0, TimeSpan.Zero)),
        ArchiveWriteEntry.File("second.txt", new byte[] { 4, 5, 6 }, new DateTimeOffset(2020, 1, 1, 0, 0, 0, TimeSpan.Zero))
    };

    [Fact]
    public void ZipCentralRecordWithAForeignSignatureIsReportedAtThatRecord() {
        byte[] zip = Write(stream => TestArchives.Write(ArchiveFormat.Zip, stream, TwoFiles));
        int end = zip.Length - 22;
        int first = (int)BinaryPrimitives.ReadUInt32LittleEndian(zip.AsSpan(end + 16));
        int second = first + 46 + BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan(first + 28))
            + BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan(first + 30)) + BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan(first + 32));
        zip[second] = 0x51;

        ArchiveCorruptionException error = Assert.Throws<ArchiveCorruptionException>(() => ArchiveReader.Open(new MemoryStream(zip)));

        Assert.Equal("ZIP", error.Format);
        Assert.Equal(second, error.Offset);
    }

    [Fact]
    public void ZipLocalHeaderThatDisagreesWithTheDirectoryIsReportedAtTheLocalHeader() {
        byte[] zip = Write(stream => TestArchives.Write(ArchiveFormat.Zip, stream, TwoFiles));
        int end = zip.Length - 22;
        int first = (int)BinaryPrimitives.ReadUInt32LittleEndian(zip.AsSpan(end + 16));
        int second = first + 46 + BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan(first + 28))
            + BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan(first + 30)) + BinaryPrimitives.ReadUInt16LittleEndian(zip.AsSpan(first + 32));
        int local = (int)BinaryPrimitives.ReadUInt32LittleEndian(zip.AsSpan(second + 42));
        zip[local + 30] ^= 0x20; // first character of the local name

        using ArchiveReader inspection = ArchiveReader.Open(new MemoryStream(zip));
        ArchiveCorruptionException error = Assert.Throws<ArchiveCorruptionException>(() => inspection.ReadFiles().ToList());

        Assert.Equal("ZIP", error.Format);
        Assert.Equal(local, error.Offset);
    }

    [Fact]
    public void TarHeaderWithABadChecksumIsReportedAtItsBlock() {
        byte[] tar = Write(stream => TestArchives.Write(ArchiveFormat.Tar, stream, TwoFiles));
        tar[1024] ^= 0x01; // the second header follows one header block and one data block

        ArchiveCorruptionException error = Assert.Throws<ArchiveCorruptionException>(() => ArchiveReader.Open(new MemoryStream(tar)));

        Assert.Equal("TAR", error.Format);
        Assert.Equal(1024, error.Offset);
    }

    [Fact]
    public void GZipReservedFlagsAndTrailerChecksumAreReportedWhereTheyAre() {
        byte[] gzip = Compress(new byte[] { 1, 2, 3, 4 });
        byte[] flags = (byte[])gzip.Clone();
        flags[3] = 0x20;
        byte[] trailer = (byte[])gzip.Clone();
        trailer[trailer.Length - 8] ^= 0xFF;

        ArchiveCorruptionException flagError = Assert.Throws<ArchiveCorruptionException>(
            () => GZipArchive.Decompress(new MemoryStream(flags), Stream.Null));
        ArchiveCorruptionException crcError = Assert.Throws<ArchiveCorruptionException>(
            () => GZipArchive.Decompress(new MemoryStream(trailer), Stream.Null));

        Assert.Equal(("gzip", 3L), (flagError.Format, flagError.Offset!.Value));
        Assert.Equal(("gzip", (long)gzip.Length - 8), (crcError.Format, crcError.Offset!.Value));
    }

    [Fact]
    public void SevenZipNextHeaderWithABadChecksumIsReportedAtTheHeader() {
        byte[] archive = Write(stream => TestArchives.Write(ArchiveFormat.SevenZip, stream, TwoFiles));
        long header = 32 + BinaryPrimitives.ReadInt64LittleEndian(archive.AsSpan(12));
        archive[header + 1] ^= 0xFF;

        ArchiveCorruptionException error = Assert.Throws<ArchiveCorruptionException>(() => ArchiveReader.Open(new MemoryStream(archive)));

        Assert.Equal("7z", error.Format);
        Assert.Equal(header, error.Offset);
    }

    private static byte[] Compress(byte[] data) {
        using var output = new MemoryStream();
        GZipArchive.Compress(new MemoryStream(data), output);
        return output.ToArray();
    }

    private static byte[] Write(Action<Stream> write) {
        using var output = new MemoryStream();
        write(output);
        return output.ToArray();
    }
}
